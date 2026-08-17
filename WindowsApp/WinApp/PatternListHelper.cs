// PatternListHelper.cs
// v2.3.0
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

        public static string FormatKeyChord(bool ctrl, bool shift, bool alt, bool win, string keyToken)
        {
            string s = "";
            if (ctrl) s += "Ctrl+";
            if (shift) s += "Shift+";
            if (alt) s += "Alt+";
            if (win) s += "Win+";
            return s + keyToken;
        }

        /// <summary>修飾キーは null。ファームの lookupNamedKey と同じトークン。</summary>
        public static string? VirtualKeyToToken(int vk, uint scan, bool extended)
        {
            if (vk == 0x11 || vk == 0xA2 || vk == 0xA3) return null; // Ctrl
            if (vk == 0x10 || vk == 0xA0 || vk == 0xA1) return null; // Shift
            if (vk == 0x12 || vk == 0xA4 || vk == 0xA5) return null; // Alt
            if (vk == 0x5B || vk == 0x5C) return null; // Win

            if (vk >= 0x60 && vk <= 0x69) return "NumPad" + (vk - 0x60);
            if (vk == 0x6E) return "NumPadDot";
            if (vk == 0x6B) return "NumPadAdd";
            if (vk == 0x6D) return "NumPadSubtract";
            if (vk == 0x6A) return "NumPadMultiply";
            if (vk == 0x6F) return "NumPadDivide";
            if (vk == 0x0D && extended) return "NumPadEnter";
            if (vk == 0xF3 || vk == 0xF4 || scan == 0x29) return KeyHankakuZenkakuDisplay;
            if (vk >= 0x41 && vk <= 0x5A) return ((char)('a' + (vk - 0x41))).ToString();
            if (vk >= 0x30 && vk <= 0x39) return ((char)('0' + (vk - 0x30))).ToString();
            if (vk >= 0x70 && vk <= 0x7B) return "F" + (vk - 0x6F);
            return vk switch
            {
                0x0D => "Enter",
                0x1B => "Esc",
                0x20 => "Space",
                0x09 => "Tab",
                0x08 => "Backspace",
                0x2E => "Delete",
                0x2D => "Insert",
                0x24 => "Home",
                0x23 => "End",
                0x21 => "PageUp",
                0x22 => "PageDown",
                0x25 => "Left",
                0x27 => "Right",
                0x26 => "Up",
                0x28 => "Down",
                0x14 => "CapsLock",
                0x2C => "PrintScreen",
                0x91 => "ScrollLock",
                0x13 => "Pause",
                0x5D => "Menu",
                0xBA => ";",
                0xBB => "=",
                0xBC => ",",
                0xBD => "-",
                0xBE => ".",
                0xBF => "/",
                0xC0 => "`",
                0xDB => "[",
                0xDC => "\\",
                0xDD => "]",
                0xDE => "'",
                0xE2 => "\\",
                _ => null
            };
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

        /// <summary>同時押し (type 2) を長押しへ寄せる。長押しが既にあればその追加パターンを捨てる。</summary>
        public static bool MigrateSimulToLongPress(List<PatternMacroConfig> patterns)
        {
            bool changed = false;
            var simul = patterns.Where(p => p.TriggerType == TriggerSimul).ToList();
            foreach (var p in simul)
            {
                bool longExists = patterns.Any(o =>
                    o != p
                    && o.TriggerType == TriggerLong
                    && o.TriggerParam1 == p.TriggerParam1);
                if (longExists)
                {
                    patterns.Remove(p);
                    changed = true;
                    continue;
                }

                p.TriggerType = TriggerLong;
                p.TriggerParam2 = 0;
                if (string.IsNullOrWhiteSpace(p.Name) || p.Name.Contains("とボタン"))
                    p.Name = $"ボタン{p.TriggerParam1} 長押し";
                changed = true;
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
