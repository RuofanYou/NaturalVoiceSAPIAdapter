#include "AudioLimiter.h"

#include <chrono>
#include <iostream>
#include <random>

using Samples = std::vector<std::int16_t>;

static std::vector<std::uint8_t> Bytes(const Samples& samples)
{
    std::vector<std::uint8_t> bytes;
    for (const auto sample : samples)
    {
        const auto bits = static_cast<std::uint16_t>(sample);
        bytes.push_back(static_cast<std::uint8_t>(bits));
        bytes.push_back(static_cast<std::uint8_t>(bits >> 8));
    }
    return bytes;
}

static Samples Render(const Samples& input, const std::vector<std::size_t>& chunks,
                      unsigned volume = 100, unsigned boost = 20)
{
    AudioLimiter limiter(boost);
    limiter.Reset(volume);
    const auto bytes = Bytes(input);
    Samples output, block;
    std::size_t chunkIndex = 0;
    for (std::size_t offset = 0; offset < bytes.size();)
    {
        const auto count = (std::min)(chunks[chunkIndex++ % chunks.size()], bytes.size() - offset);
        limiter.Process(bytes.data() + offset, count, block);
        output.insert(output.end(), block.begin(), block.end());
        offset += count;
        assert(limiter.PendingSamples() <= limiter.DelaySamples());
    }
    limiter.Finish(block);
    output.insert(output.end(), block.begin(), block.end());
    assert(output.size() == input.size());
    assert(limiter.Stats().inputSamples == input.size());
    assert(limiter.Stats().outputSamples == input.size());
    for (const auto sample : output)
        assert(std::abs(int(sample)) <= limiter.Ceiling());
    limiter.Finish(block);
    assert(block.empty());
    return output;
}

static double Rms(const Samples& samples)
{
    double energy = 0;
    for (const auto sample : samples)
        energy += double(sample) * sample;
    return std::sqrt(energy / samples.size());
}

int main()
{
    // 低电平必须确实放大；声音充足时由限制器降低增益。
    Samples quiet, loud;
    for (unsigned i = 0; i < AudioLimiter::SampleRate; ++i)
    {
        const double sine = std::sin(i * 2.0 * 3.141592653589793 * 433.0 / AudioLimiter::SampleRate);
        quiet.push_back(static_cast<std::int16_t>(sine * 1000));
        loud.push_back(static_cast<std::int16_t>(sine * 32000));
    }
    for (unsigned boost : {5u, 10u, 20u})
    {
        const auto quietOutput = Render(quiet, {2048}, 100, boost);
        assert(std::abs(Rms(quietOutput) / Rms(quiet) - boost) < 0.01);
    }
    assert(Render(quiet, {2048}, 100, 99) == Render(quiet, {2048}, 100, 5));
    const auto loudOutput = Render(loud, {4096});
    assert(Rms(loudOutput) > 0);

    // 相同音频换成逐字节、奇数块或大块输入，输出必须逐采样一致。
    std::mt19937 random(20260909);
    Samples mixed = quiet;
    mixed.insert(mixed.end(), 337, 0);
    mixed.insert(mixed.end(), loud.begin(), loud.end());
    for (unsigned i = 0; i < 7000; ++i)
        mixed.push_back(static_cast<std::int16_t>(int(random() % 65536) - 32768));
    mixed.insert(mixed.end(), {32767, -32768, 0, 1, -1});
    const auto expected = Render(mixed, {mixed.size() * 2});
    for (const auto& chunks : std::vector<std::vector<std::size_t>>{{1}, {2}, {240}, {241}, {1, 511, 16384, 3, 120}})
        assert(Render(mixed, chunks) == expected);

    // 音量必须在限制之后衰减，0/25/50/100 不能被限制器拉回相似响度。
    for (unsigned volume : {0, 25, 50})
    {
        const auto output = Render(mixed, {901}, volume);
        for (std::size_t i = 0; i < output.size(); ++i)
            assert(std::abs(double(output[i]) - double(expected[i]) * volume / 100.0) <= 1.0);
        if (!volume)
            assert(std::all_of(output.begin(), output.end(), [](auto sample) { return sample == 0; }));
    }

    // 前视不能插入静音或移动脉冲位置；结束时必须排出不足 5 ms 的尾音。
    Samples impulse(500, 0);
    impulse[0] = 1000;
    impulse[123] = -32768;
    impulse.back() = 32767;
    const auto impulseOutput = Render(impulse, {2});
    for (std::size_t i = 0; i < impulse.size(); ++i)
        assert((impulse[i] == 0) == (impulseOutput[i] == 0));
    for (std::size_t length : {0, 1, 119, 120, 121})
        assert(Render(Samples(length, 1000), {1}) == Samples(length, 20000));
    assert(Render(Samples(1000, 0), {77}) == Samples(1000, 0));

    // 恒定低电平遇到突发峰值时，增益应提前平滑下降，随后逐渐恢复。
    Samples transient(4000, 600);
    transient[1000] = 30000;
    const auto limited = Render(transient, {16384});
    assert(limited[879] == 12000);
    assert(limited[990] < limited[950] && limited[950] < limited[900]);
    for (std::size_t i = 900; i < 1000; ++i)
        assert(std::abs(int(limited[i]) - limited[i - 1]) <= 180);
    assert(limited[1001] < limited[1100] && limited[1100] < limited[2200]);

    AudioLimiter limiter(20);
    Samples block;
    // 两个原采样均低于上限，但采样之间的重建波形仍需要衰减。
    Samples intersample(256, 0);
    intersample[100] = intersample[101] = 1400;
    const auto intersampleBytes = Bytes(intersample);
    limiter.Reset(100);
    limiter.Process(intersampleBytes.data(), intersampleBytes.size(), block);
    limiter.Finish(block);
    assert(limiter.Stats().minimumGain == 1.0);
    assert(limiter.Stats().minimumOutputGain < 0.9);
    assert(limiter.Stats().outputSamples == intersample.size());

    // 取消时丢弃尚未输出的尾部，再次播报不能带入上次衰减或半个采样。
    const auto delay = limiter.DelaySamples();
    auto bytes = Bytes(Samples(delay, 32767));
    limiter.Reset(100);
    limiter.Process(bytes.data(), bytes.size(), block);
    assert(block.empty() && limiter.PendingSamples() == delay);
    limiter.Discard();
    limiter.Finish(block);
    assert(block.empty());
    limiter.Reset(100);
    bytes = Bytes(Samples(delay + 1, 1000));
    limiter.Process(bytes.data(), bytes.size(), block);
    assert(block == Samples(1, 20000));
    limiter.Finish(block);
    assert(block == Samples(delay, 20000));

    bool rejected = false;
    limiter.Reset(100);
    limiter.Process(bytes.data(), 1, block);
    try { limiter.Finish(block); }
    catch (const std::invalid_argument&) { rejected = true; }
    assert(rejected);
    limiter.Reset(100);
    rejected = false;
    try { limiter.Process(nullptr, 1, block); }
    catch (const std::invalid_argument&) { rejected = true; }
    assert(rejected);
    rejected = false;
    try { limiter.Reset(101); }
    catch (const std::invalid_argument&) { rejected = true; }
    assert(rejected);

    const auto start = std::chrono::steady_clock::now();
    for (unsigned i = 0; i < 10; ++i)
        Render(loud, {2048});
    const double milliseconds = std::chrono::duration<double, std::milli>(std::chrono::steady_clock::now() - start).count();
    std::cout << "PASS: presets=5,10,20 peak_ceiling_20x=" << limiter.Ceiling()
              << " lookahead_samples_20x=" << limiter.DelaySamples()
              << " processing_ms_per_audio_second=" << milliseconds / 10.0 << '\n';
}
