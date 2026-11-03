// v2.5.0
using System;
using System.IO;
using Newtonsoft.Json.Linq;
using WinUiShared;

namespace LeftHandDevice
{
    public class Settings : AppHostSettingsBase
    {
        // ウィンドウ型なのでトレイ・起動時の通知・自動起動は使わない
        // （基底の HideTrayIcon / ShowStartupNotification / AutoStart / UseLogonTask は既定値のまま保存されるだけで、使われない）

        /// <summary>旧 WPF 版の exe 隣 app_settings.json（テーマ移行用）。</summary>
        private static string LegacyAppSettingsPath
        {
            get
            {
                string baseDir = Path.GetDirectoryName(Environment.ProcessPath)
                    ?? AppDomain.CurrentDomain.BaseDirectory;
                return Path.Combine(baseDir, "app_settings.json");
            }
        }

        public static Settings Load()
        {
            // 読み込みは共通処理（壊れていれば 1 つ前の保存版 .bak で救済。どちらも無ければ null）
            var settings = JsonSettingsFile.Load<Settings>(GetDefaultPath());
            if (settings != null)
            {
                settings.TryMigrateLastUpdateCheckFromLegacy();
                return settings;
            }

            var defaults = new Settings();
            defaults.TryMigrateThemeFromLegacy();
            defaults.TryMigrateLastUpdateCheckFromLegacy();
            return defaults;
        }

        /// <summary>旧 app_settings.json の LastUpdateCheck を初回のみ取り込む。</summary>
        private void TryMigrateLastUpdateCheckFromLegacy()
        {
            if (LastUpdateCheckUtc != null)
                return;

            try
            {
                if (!File.Exists(LegacyAppSettingsPath))
                    return;

                var json = JObject.Parse(File.ReadAllText(LegacyAppSettingsPath));
                string? legacy = json["LastUpdateCheck"]?.ToString();
                if (string.IsNullOrWhiteSpace(legacy))
                    return;

                if (DateTime.TryParse(legacy, out DateTime local))
                    LastUpdateCheckUtc = local.ToUniversalTime();
            }
            catch
            {
                // 移行失敗は無視
            }
        }

        /// <summary>旧 app_settings.json の theme を初回のみ取り込む。</summary>
        private void TryMigrateThemeFromLegacy()
        {
            try
            {
                if (!File.Exists(LegacyAppSettingsPath))
                    return;

                var json = JObject.Parse(File.ReadAllText(LegacyAppSettingsPath));
                string? theme = json["theme"]?.ToString();
                ThemePreference = theme switch
                {
                    "light" => AppThemePreference.Light,
                    "dark" => AppThemePreference.Dark,
                    _ => AppThemePreference.System
                };
            }
            catch
            {
                // 移行失敗は無視
            }
        }
    }
}
