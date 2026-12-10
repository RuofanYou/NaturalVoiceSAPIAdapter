"""Windows 上录制新旧 SAPI 输出，再比较响度、峰值和音量档位。比较可在 macOS 执行。"""

import argparse
from array import array
import base64
import json
import math
import os
from pathlib import Path
import re
import subprocess
import sys
import wave


CORPUS = ["快躲开。", "开减伤。", "五，四，三，二，一。", "准备分担，坦克接怪，治疗注意全团血量。"]
VOLUMES = [0, 25, 50, 100]


def record(directory, voice_id, boost):
    if os.name != "nt":
        raise SystemExit("录音需要已安装对应语音包的 Windows；当前平台只能执行 compare。")
    if directory.exists():
        raise SystemExit("录音目录已存在，请指定新目录以保留原始证据。")
    directory.mkdir(parents=True)
    config = json.dumps({"directory": str(directory.resolve()), "voice_id": voice_id, "boost": boost,
                         "texts": CORPUS, "volumes": VOLUMES}, ensure_ascii=False).replace("'", "''")
    script = r'''
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false)
$config = ConvertFrom-Json '__CONFIG__'
$voice = New-Object -ComObject SAPI.SpVoice
$tokens = $voice.GetVoices()
$matchingVoices = @()
$available = @()
$descriptionPattern = '*晓晓 离线*'
if ($config.boost) { $descriptionPattern += "（$($config.boost)倍增益）*" }
for ($i = 0; $i -lt $tokens.Count; $i++) {
    $token = $tokens.Item($i)
    $description = $token.GetDescription()
    $available += @{ id = $token.Id; description = $description }
    if (($config.voice_id -and $token.Id -eq $config.voice_id) -or
        (-not $config.voice_id -and $description -like $descriptionPattern)) { $matchingVoices += $token }
}
if ($matchingVoices.Count -ne 1) {
    throw ('请用 --boost 或 --voice-id 指定唯一语音：' + (ConvertTo-Json -InputObject $available -Compress))
}
$voice.Voice = $matchingVoices[0]
$voice.Rate = 0
$records = @()
foreach ($volume in $config.volumes) {
    $voice.Volume = [int]$volume
    for ($i = 0; $i -lt $config.texts.Count; $i++) {
        $name = 'case{0}-v{1}.wav' -f $i, $volume
        $stream = New-Object -ComObject SAPI.SpFileStream
        $stream.Format.Type = 26 # SAFT24kHz16BitMono
        try {
            $stream.Open((Join-Path $config.directory $name), 3, $false)
            $voice.AudioOutputStream = $stream
            $timer = [Diagnostics.Stopwatch]::StartNew()
            $null = $voice.Speak([string]$config.texts[$i], 0)
            $timer.Stop()
            $records += @{ file = $name; text = $config.texts[$i]; volume = $volume; synthesis_ms = $timer.Elapsed.TotalMilliseconds }
        } finally {
            $stream.Close()
        }
    }
}
$modules = @((Get-Process -Id $PID).Modules | Where-Object { $_.ModuleName -eq 'NaturalVoiceSAPIAdapter.dll' } | ForEach-Object { $_.FileName })
if ($modules.Count -ne 1) { throw '没有加载预期 NaturalVoiceSAPIAdapter.dll，不能作为本任务验收。' }
$result = @{ voice_id = $matchingVoices[0].Id; description = $matchingVoices[0].GetDescription(); boost = $config.boost; engine_module = $modules[0]; pid = $PID; records = $records }
$json = ConvertTo-Json -InputObject $result -Depth 5
[IO.File]::WriteAllText((Join-Path $config.directory 'recording.json'), $json, (New-Object System.Text.UTF8Encoding($false)))
Write-Output $json
'''.replace("__CONFIG__", config)
    encoded = base64.b64encode(script.encode("utf-16le")).decode("ascii")
    result = subprocess.run(["powershell.exe", "-NoProfile", "-NonInteractive", "-EncodedCommand", encoded],
                            capture_output=True)
    (directory / "capture.log").write_bytes(result.stdout + result.stderr)
    if result.returncode:
        raise SystemExit(f"SAPI 录音失败，查看 {directory / 'capture.log'}")
    print(result.stdout.decode("utf-8", errors="replace"))


def metrics(path):
    with wave.open(str(path), "rb") as audio:
        if (audio.getnchannels(), audio.getsampwidth(), audio.getframerate()) != (1, 2, 24000):
            raise ValueError(f"unexpected_pcm_format: {path}")
        frames = audio.getnframes()
        samples = array("h", audio.readframes(frames))
    if sys.byteorder != "little":
        samples.byteswap()
    if not frames or len(samples) != frames:
        raise ValueError(f"empty_or_truncated_audio: {path}")
    energy = sum(int(sample) ** 2 for sample in samples)
    return {"frames": frames, "energy": energy, "rms": math.sqrt(energy / frames),
            "peak": max(abs(int(sample)) for sample in samples)}


def compare(baseline, enhanced, minimum_gain):
    before = json.loads((baseline / "recording.json").read_text(encoding="utf-8-sig"))
    after = json.loads((enhanced / "recording.json").read_text(encoding="utf-8-sig"))
    def base_voice_id(recording):
        return re.sub(r"-STTBoost[0-9]+$", "", recording["voice_id"])

    if base_voice_id(before) != base_voice_id(after):
        raise ValueError("voice_mismatch")
    expected = {(f"case{i}-v{volume}.wav", text, volume)
                for i, text in enumerate(CORPUS) for volume in VOLUMES}
    for manifest in (before, after):
        actual = {(entry["file"], entry["text"], entry["volume"]) for entry in manifest["records"]}
        if actual != expected or len(manifest["records"]) != len(expected):
            raise ValueError("recording_corpus_mismatch")
    failures = []
    rows = []
    total_before = total_after = frames_before = frames_after = 0
    ceiling_db = -0.9 if after.get("boost") in (10, 20) else -1.0
    ceiling = 32767 * 10 ** (ceiling_db / 20)
    for i, text in enumerate(CORPUS):
        levels = []
        for volume in VOLUMES:
            name = f"case{i}-v{volume}.wav"
            old, new = metrics(baseline / name), metrics(enhanced / name)
            if new["peak"] > ceiling:
                failures.append(f"peak_exceeded: {name}")
            if volume == 0 and new["peak"] != 0:
                failures.append(f"not_muted: {name}")
            levels.append(new["rms"])
            rows.append({"file": name, "old": old, "new": new})
            if volume == 100:
                if old["energy"] == 0:
                    failures.append(f"silent_baseline: {name}")
                if abs(new["frames"] - old["frames"]) > 240:
                    failures.append(f"duration_changed_over_10ms: {name}")
                total_before += old["energy"]
                total_after += new["energy"]
                frames_before += old["frames"]
                frames_after += new["frames"]
        if not all(levels[j] < levels[j + 1] for j in range(3)):
            failures.append(f"volume_not_increasing: {text}")
    gain_db = 10 * math.log10((total_after / frames_after) / (total_before / frames_before)) if total_before and total_after else None
    if gain_db is None or gain_db < minimum_gain:
        failures.append(f"rms_gain_below_{minimum_gain:g}db")
    report = {"rms_gain_db": gain_db, "ceiling_dbfs": ceiling_db, "failures": failures, "recordings": rows,
              "listening_and_wow_acceptance": "pending", "latency_acceptance": "pending"}
    print(json.dumps(report, ensure_ascii=False, indent=2))
    return bool(failures)


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    parser = argparse.ArgumentParser(description=__doc__)
    commands = parser.add_subparsers(dest="command", required=True)
    recording = commands.add_parser("record")
    recording.add_argument("directory", type=Path)
    selector = recording.add_mutually_exclusive_group()
    selector.add_argument("--voice-id", default="")
    selector.add_argument("--boost", type=int, choices=(5, 10, 20))
    comparison = commands.add_parser("compare")
    comparison.add_argument("baseline", type=Path)
    comparison.add_argument("enhanced", type=Path)
    comparison.add_argument("--minimum-gain", type=float, default=6)
    args = parser.parse_args()
    if args.command == "record":
        record(args.directory, args.voice_id, args.boost)
    else:
        sys.exit(compare(args.baseline, args.enhanced, args.minimum_gain))
