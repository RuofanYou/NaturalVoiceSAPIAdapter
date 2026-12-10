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
    static constexpr double TruePeakCeilingDb = -0.9;

    struct Preset
    {
        unsigned boost;
        double ceilingDb;
        unsigned attackMs;
        unsigned releaseMs;
        bool protectTruePeak;
    };

    static constexpr Preset Presets[] = {
        {5, -1.0, LookaheadMs, 50, false},
        {10, -0.25, LookaheadMs, 20, true},
        {20, -0.1, 3, 16, true},
    };

    explicit AudioLimiter(unsigned boost = Presets[0].boost) noexcept
        : m_preset(FindPreset(boost)),
          m_ceiling(32767.0 * std::pow(10.0, m_preset.ceilingDb / 20.0)),
          m_release(std::exp(-1.0 / (SampleRate * m_preset.releaseMs / 1000.0))),
          m_attackSamples(SampleRate * m_preset.attackMs / 1000)
    {
    }

    const Preset& GetPreset() const noexcept { return m_preset; }
    double Ceiling() const noexcept { return m_preset.protectTruePeak ? OutputCeiling : m_ceiling; }
    std::size_t DelaySamples() const noexcept
    {
        return m_attackSamples + (m_preset.protectTruePeak ? TruePeakGuard::DelaySamples : 0);
    }

    struct Statistics
    {
        std::uint64_t inputSamples = 0;
        std::uint64_t outputSamples = 0;
        int inputPeak = 0;
        int outputPeak = 0;
        double minimumGain = 1.0;
        double minimumOutputGain = 1.0;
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
        m_outputGuard.Discard();
    }

    std::size_t PendingSamples() const noexcept { return m_size + m_outputGuard.PendingSamples(); }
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
            if (m_size > m_attackSamples)
                Emit(output);
        }
    }

    void Finish(std::vector<std::int16_t>& output)
    {
        output.clear();
        if (m_hasLowByte)
            throw std::invalid_argument("truncated_pcm_sample");
        output.reserve(PendingSamples());
        while (m_size)
            Emit(output);
        if (m_preset.protectTruePeak)
        {
            m_outputGuard.PrepareFinish();
            while (m_outputGuard.PendingSamples())
                WriteProtectedSample(output);
        }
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

    static inline const double OutputCeiling = 32767.0 * std::pow(10.0, TruePeakCeilingDb / 20.0);

    static double RampGain(double limit, std::size_t distance, std::size_t attackSamples) noexcept
    {
        return limit + (1.0 - limit) * double(distance) / double(attackSamples);
    }

    // 限幅后的波形也可能有采样间过冲。用 4× 插值估算输出峰值，再衰减原采样。
    class TruePeakGuard
    {
    public:
        static constexpr std::size_t Taps = 32;
        static constexpr std::size_t HalfTaps = Taps / 2;
        static constexpr std::size_t AttackSamples = 30; // 24 kHz 下的 1.25 ms
        static constexpr std::size_t DelaySamples = AttackSamples + HalfTaps;

        void Discard() noexcept
        {
            m_head = 0;
            m_size = 0;
            m_gain = 1.0;
        }

        void Push(std::int16_t sample) noexcept
        {
            At(m_size) = {sample, AllowedGain(std::abs(int(sample)))};
            ++m_size;
            if (m_size > HalfTaps)
                ProtectInterval(m_size - HalfTaps - 1);
        }

        void PrepareFinish() noexcept
        {
            const auto first = m_size > HalfTaps ? m_size - HalfTaps : 0;
            for (auto left = first; left < m_size; ++left)
                ProtectInterval(left);
        }

        bool Ready() const noexcept { return m_size > DelaySamples; }
        std::size_t PendingSamples() const noexcept { return m_size; }
        double Gain() const noexcept { return m_gain; }

        double Pop() noexcept
        {
            double target = 1.0;
            const auto count = (std::min)(m_size, AttackSamples + 1);
            for (std::size_t distance = 0; distance < count; ++distance)
                target = (std::min)(target, RampGain(At(distance).allowedGain, distance, AttackSamples));
            m_gain = (std::min)(target, 1.0 - (1.0 - m_gain) * Release);
            const double sample = At(0).sample * m_gain;
            m_head = (m_head + 1) % m_pending.size();
            --m_size;
            return sample;
        }

    private:
        static double AllowedGain(double peak) noexcept
        {
            return peak > OutputCeiling ? OutputCeiling / peak : 1.0;
        }

        PendingSample& At(std::size_t index) noexcept
        {
            return m_pending[(m_head + index) % m_pending.size()];
        }

        void ProtectInterval(std::size_t left) noexcept
        {
            std::array<double, 3> peaks{};
            for (std::size_t tap = 0; tap < Taps; ++tap)
            {
                const auto offset = left + tap;
                if (offset < HalfTaps - 1 || offset - (HalfTaps - 1) >= m_size)
                    continue;
                const double sample = At(offset - (HalfTaps - 1)).sample;
                for (std::size_t phase = 0; phase < peaks.size(); ++phase)
                    peaks[phase] += sample * Kernel[phase][tap];
            }
            const double peak = (std::max)(std::abs(peaks[0]), (std::max)(std::abs(peaks[1]), std::abs(peaks[2])));
            const double gain = AllowedGain(peak);
            At(left).allowedGain = (std::min)(At(left).allowedGain, gain);
            if (left + 1 < m_size)
                At(left + 1).allowedGain = (std::min)(At(left + 1).allowedGain, gain);
        }

        // 三个 Lanczos 插值相位位于两个原采样之间，归一化后保留直流增益。
        static inline const std::array<std::array<double, Taps>, 3> Kernel = []
        {
            std::array<std::array<double, Taps>, 3> result{};
            const double pi = std::acos(-1.0);
            for (std::size_t phase = 0; phase < result.size(); ++phase)
            {
                double sum = 0;
                for (std::size_t tap = 0; tap < Taps; ++tap)
                {
                    const double position = double(HalfTaps - 1) + double(phase + 1) / 4 - double(tap);
                    const double angle = pi * position;
                    const double windowAngle = angle / HalfTaps;
                    result[phase][tap] = (std::sin(angle) / angle) * (std::sin(windowAngle) / windowAngle);
                    sum += result[phase][tap];
                }
                for (auto& tap : result[phase])
                    tap /= sum;
            }
            return result;
        }();
        static inline const double Release = std::exp(-1.0 / (SampleRate * 12.0 / 1000.0));

        std::array<PendingSample, DelaySamples + 1> m_pending{};
        std::size_t m_head = 0;
        std::size_t m_size = 0;
        double m_gain = 1.0;
    };

    void Emit(std::vector<std::int16_t>& output)
    {
        double target = 1.0;
        // ponytail: 每采样最多扫描 121 项；实测成为热点后再换滑动最小值算法。
        for (std::size_t distance = 0; distance < m_size; ++distance)
        {
            const double allowed = m_pending[(m_head + distance) % m_pending.size()].allowedGain;
            // 在峰值到达前线性降增益；峰值所在采样必须满足上限，不能靠硬截断兜底。
            target = (std::min)(target, RampGain(allowed, distance, m_attackSamples));
        }
        m_gain = (std::min)(target, 1.0 - (1.0 - m_gain) * m_release);
        m_statistics.minimumGain = (std::min)(m_statistics.minimumGain, m_gain);
        const double value = double(m_pending[m_head].sample) * m_preset.boost * m_gain;
        assert(std::isfinite(value) && std::abs(value) <= m_ceiling + 1e-8);
        m_head = (m_head + 1) % m_pending.size();
        --m_size;
        if (m_preset.protectTruePeak)
        {
            m_outputGuard.Push(static_cast<std::int16_t>(value));
            if (m_outputGuard.Ready())
                WriteProtectedSample(output);
        }
        else
        {
            WriteSample(value, output);
        }
    }

    void WriteProtectedSample(std::vector<std::int16_t>& output)
    {
        const auto value = m_outputGuard.Pop();
        m_statistics.minimumOutputGain = (std::min)(m_statistics.minimumOutputGain, m_outputGuard.Gain());
        WriteSample(value, output);
    }

    void WriteSample(double value, std::vector<std::int16_t>& output)
    {
        // 玩家音量最后执行，限制器不会把玩家主动调低的声音重新抬高。
        value *= m_volume;
        assert(std::isfinite(value) && std::abs(value) <= Ceiling() + 1e-8);
        const auto sample = static_cast<std::int16_t>(value);
        output.push_back(sample);
        ++m_statistics.outputSamples;
        m_statistics.outputPeak = (std::max)(m_statistics.outputPeak, std::abs(int(sample)));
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
    std::size_t m_attackSamples;
    TruePeakGuard m_outputGuard;
    Statistics m_statistics;
};
