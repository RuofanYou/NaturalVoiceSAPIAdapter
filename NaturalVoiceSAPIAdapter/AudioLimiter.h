#pragma once

#include <algorithm>
#include <array>
#include <cassert>
#include <cmath>
#include <cstddef>
#include <cstdint>
#include <stdexcept>
#include <vector>

// 固定为引擎已有的 24 kHz、16 位、单声道 PCM；不改变采样数和事件偏移。
class AudioLimiter
{
public:
    static constexpr unsigned SampleRate = 24000;
    static constexpr unsigned LookaheadMs = 5;
    static constexpr std::size_t LookaheadSamples = SampleRate * LookaheadMs / 1000;

    struct Preset
    {
        unsigned boost;
        double ceilingDb;
        unsigned releaseMs;
    };

    static constexpr Preset Presets[] = {
        {5, -1.0, 50},
        {10, -2.5, 25},
        {20, -2.5, 25},
    };

    explicit AudioLimiter(unsigned boost = Presets[0].boost) noexcept
        : m_preset(FindPreset(boost)),
          m_ceiling(32767.0 * std::pow(10.0, m_preset.ceilingDb / 20.0)),
          m_release(std::exp(-1.0 / (SampleRate * m_preset.releaseMs / 1000.0)))
    {
    }

    const Preset& GetPreset() const noexcept { return m_preset; }
    double Ceiling() const noexcept { return m_ceiling; }

    struct Statistics
    {
        std::uint64_t inputSamples = 0;
        std::uint64_t outputSamples = 0;
        int inputPeak = 0;
        int outputPeak = 0;
        double minimumGain = 1.0;
    };

    void Reset(unsigned volume)
    {
        if (volume > 100)
            throw std::invalid_argument("volume_out_of_range");
        Discard();
        m_volume = volume / 100.0;
        m_statistics = {};
    }

    void Discard() noexcept
    {
        m_head = 0;
        m_size = 0;
        m_hasLowByte = false;
        m_gain = 1.0;
    }

    std::size_t PendingSamples() const noexcept { return m_size; }
    const Statistics& Stats() const noexcept { return m_statistics; }

    void Process(const std::uint8_t* data, std::size_t bytes, std::vector<std::int16_t>& output)
    {
        if (!data && bytes)
            throw std::invalid_argument("null_pcm");
        output.clear();
        output.reserve((bytes + 1) / 2);
        for (std::size_t i = 0; i < bytes; ++i)
        {
            // SDK 回调可以在一个采样的两个字节之间分块。
            if (!m_hasLowByte)
            {
                m_lowByte = data[i];
                m_hasLowByte = true;
                continue;
            }
            const unsigned bits = m_lowByte | (unsigned(data[i]) << 8);
            const int sample = bits < 0x8000 ? int(bits) : int(bits) - 0x10000;
            m_hasLowByte = false;
            ++m_statistics.inputSamples;
            m_statistics.inputPeak = (std::max)(m_statistics.inputPeak, std::abs(sample));
            const double peak = std::abs(sample) * m_preset.boost;
            m_pending[(m_head + m_size) % m_pending.size()] = {
                static_cast<std::int16_t>(sample), peak > m_ceiling ? m_ceiling / peak : 1.0 };
            ++m_size;
            if (m_size > LookaheadSamples)
                Emit(output);
        }
    }

    void Finish(std::vector<std::int16_t>& output)
    {
        output.clear();
        if (m_hasLowByte)
            throw std::invalid_argument("truncated_pcm_sample");
        output.reserve(m_size);
        while (m_size)
            Emit(output);
    }

private:
    static constexpr Preset FindPreset(unsigned boost) noexcept
    {
        for (const auto& preset : Presets)
        {
            if (preset.boost == boost)
                return preset;
        }
        return Presets[0];
    }

    struct PendingSample
    {
        std::int16_t sample = 0;
        double allowedGain = 1.0;
    };

    void Emit(std::vector<std::int16_t>& output)
    {
        double target = 1.0;
        // ponytail: 每采样最多扫描 121 项；实测成为热点后再换滑动最小值算法。
        for (std::size_t distance = 0; distance < m_size; ++distance)
        {
            const double allowed = m_pending[(m_head + distance) % m_pending.size()].allowedGain;
            // 在峰值到达前线性降增益；峰值所在采样必须满足上限，不能靠硬截断兜底。
            const double ramp = allowed + (1.0 - allowed) * double(distance) / LookaheadSamples;
            target = (std::min)(target, ramp);
        }
        m_gain = (std::min)(target, 1.0 - (1.0 - m_gain) * m_release);
        m_statistics.minimumGain = (std::min)(m_statistics.minimumGain, m_gain);
        // 玩家音量最后执行，限制器不会把玩家主动调低的声音重新抬高。
        const double value = double(m_pending[m_head].sample) * m_preset.boost * m_gain * m_volume;
        assert(std::isfinite(value) && std::abs(value) <= m_ceiling + 1e-8);
        const auto sample = static_cast<std::int16_t>(value);
        output.push_back(sample);
        ++m_statistics.outputSamples;
        m_statistics.outputPeak = (std::max)(m_statistics.outputPeak, std::abs(int(sample)));
        m_head = (m_head + 1) % m_pending.size();
        --m_size;
    }

    std::array<PendingSample, LookaheadSamples + 1> m_pending{};
    std::size_t m_head = 0;
    std::size_t m_size = 0;
    std::uint8_t m_lowByte = 0;
    bool m_hasLowByte = false;
    double m_gain = 1.0;
    double m_volume = 1.0;
    Preset m_preset;
    double m_ceiling;
    double m_release;
    Statistics m_statistics;
};
