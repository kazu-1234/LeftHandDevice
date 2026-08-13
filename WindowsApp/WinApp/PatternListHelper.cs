// PatternListHelper.cs
// v2.2.4
using System.Collections.Generic;
using System.Linq;

namespace LeftHandDevice
{
    public static class PatternListHelper
    {
        public const int TriggerShort = 0;
        public const int TriggerLong = 1;
        public const int TriggerSimul = 2;
        public const int TriggerDouble = 3;
        public const int TriggerVolume = 4;

        public static bool IsPowerStepType(string? type)
        {
            return type == "POWER_SHUTDOWN"
                || type == "POWER_REBOOT"
                || type == "POWER_SLEEP";
        }

        public static bool IsKeepStepWithoutData(string? type)
        {
            return type == "NONE" || IsPowerStepType(type);
        }

        public const string KeyHankakuZenkakuDisplay = "半角/全角";
        public const string KeyHankakuZenkakuFirmware = "HankakuZenkaku";

        public static string ToDisplayKeyData(string? data)
        {
            return ReplaceKeyToken(data, new[] { KeyHankakuZenkakuFirmware, "Kanji" }, KeyHankakuZenkakuDisplay);
        }

        public static string ToFirmwareKeyData(string? data)
        {
            return ReplaceKeyToken(data, new[] { KeyHankakuZenkakuDisplay, "Kanji" }, KeyHankakuZenkakuFirmware);
        }

        public static void NormalizeKeyDisplayNames(List<PatternMacroConfig> patterns)
        {
            foreach (var p in patterns)
            {
                foreach (var step in p.Steps)
                {
                    if (step.Type != "KEY") continue;
                    string shown = ToDisplayKeyData(step.Data);
                    if (shown != step.Data)
                        step.Data = shown;
                }
            }
        }

        private static string ReplaceKeyToken(string? data, string[] fromTokens, string toToken)
        {
            if (string.IsNullOrEmpty(data)) return data ?? "";
            int plus = data.LastIndexOf('+');
            string mods = plus >= 0 ? data.Substring(0, plus + 1) : "";
            string key = plus >= 0 ? data.Substring(plus + 1) : data;
            foreach (string from in fromTokens)
            {
                if (key == from)
                    return mods + toToken;
            }
            return data;
        }

        /// <summary>
        /// 旧トリガー番号 (0単/1同時/2複数/3音量) を新番号へ変換。
        /// 既に type 4 がある場合は新スキーマとみなして何もしない。
        /// </summary>
        public static bool MigrateLegacyTriggers(List<PatternMacroConfig> patterns)
        {
            if (patterns.Any(p => p.TriggerType == TriggerVolume))
                return false;

            bool changed = false;
            foreach (var p in patterns)
            {
                if (p.TriggerType == 3)
                {
                    p.TriggerType = TriggerVolume;
                    p.TriggerParam2 = 0;
                    changed = true;
                }
                else if (p.TriggerType == 2)
                {
                    p.TriggerType = TriggerDouble;
                    p.TriggerParam2 = 2;
                    changed = true;
                }
                else if (p.TriggerType == 1)
                {
                    p.TriggerType = TriggerSimul;
                    changed = true;
                }
            }
            return changed;
        }

        public static void MigrateVolumePatterns(List<PatternMacroConfig> patterns)
        {
            var volList = patterns.Where(p => p.TriggerType == TriggerVolume).ToList();
            if (volList.Count == 0) return;

            var keep = volList.FirstOrDefault(p => p.TriggerParam2 == 1)
                ?? volList.FirstOrDefault(p => p.Name != null && p.Name.Contains("右"))
                ?? volList[0];

            foreach (var p in volList)
            {
                if (p.PotMin != 0 && keep.PotMin == 0) keep.PotMin = p.PotMin;
                if (p.PotMax != 4095 && keep.PotMax == 4095) keep.PotMax = p.PotMax;
                if (p.VolLimit != 100 && keep.VolLimit == 100) keep.VolLimit = p.VolLimit;
                if (p.Steps.Count > 0 && keep.Steps.Count == 0)
                    keep.Steps = new List<MacroStepConfig>(p.Steps);
            }

            keep.TriggerType = TriggerVolume;
            keep.TriggerParam1 = 1;
            keep.TriggerParam2 = 0;
            keep.Name = "ボリューム";
            PreservePotEndpoints(keep);

            foreach (var p in volList)
            {
                if (p != keep) patterns.Remove(p);
            }
        }

        public static void EnsureVolumePattern(List<PatternMacroConfig> patterns)
        {
            MigrateVolumePatterns(patterns);
            if (!patterns.Any(p => p.TriggerType == TriggerVolume && p.TriggerParam1 == 1))
            {
                patterns.Add(new PatternMacroConfig
                {
                    TriggerType = TriggerVolume,
                    TriggerParam1 = 1,
                    TriggerParam2 = 0,
                    Name = "ボリューム",
                    VolLimit = 100,
                    PotMin = 0,
                    PotMax = 4095
                });
            }
        }

        public static PatternMacroConfig? GetVolumePattern(List<PatternMacroConfig> patterns)
        {
            return patterns.FirstOrDefault(p => p.TriggerType == TriggerVolume && p.TriggerParam1 == 1);
        }

        public static void PreservePotEndpoints(PatternMacroConfig vol)
        {
            _ = vol;
        }

        public static void NormalizePotEndpoints(PatternMacroConfig vol) => PreservePotEndpoints(vol);

        public static int AdcToVolumePercent(int adc, int potMin, int potMax)
        {
            int range = potMax - potMin;
            if (range == 0) return 0;

            int percent = (adc - potMin) * 100 / range;
            return System.Math.Clamp(percent, 0, 100);
        }

        public static int NormalizeVolumeStepPercent(int percent)
        {
            if (percent == 2 || percent == 4 || percent == 6 || percent == 8 || percent == 10)
                return percent;
            return 2;
        }

        public static int MaxVolumeSteps(int volLimitPercent)
        {
            int steps = volLimitPercent / 2;
            return steps < 1 ? 1 : steps;
        }
    }
}
