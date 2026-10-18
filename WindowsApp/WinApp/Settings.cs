// v2.4.0
using System;
using System.IO;
using Newtonsoft.Json.Linq;
using WinUiShared;

namespace LeftHandDevice
{
    public class Settings : IAppHostSettings
    {
        /// <summary>デフォルトはシステム連動。</summary>
        public AppThemePreference ThemePreference { get; set; } = AppThemePreference.System;

        public int WindowWidth { get; set; } = 960;
        public int WindowHeight { get; set; } = 680;

        /// <summary>未保存時は -1。次回起動で位置を復元する。</summary>
        public int WindowX { get; set; } = -1;

        /// <summary>未保存時は -1。次回起動で位置を復元する。</summary>
        public int WindowY { get; set; } = -1;

        /// <summary>前回終了時に最大化されていたか。</summary>
        public bool WindowMaximized { get; set; }

        /// <summary>起動時（初回 MainWindow 表示時）に更新を自動確認する。</summary>
        public bool AutoCheckUpdateOnStartup { get; set; } = true;

        /// <summary>最後に更新確認した UTC 時刻。未確認は null。</summary>
        public DateTime? LastUpdateCheckUtc { get; set; }

        // ウィンドウ型なのでトレイ・自動起動は使わない。明示的な実装にして JSON には出さない（既存の settings.json と同じ形を保つ）
        bool IAppHostSettings.HideTrayIcon => false;
        bool IAppHostSettings.AutoStart => false;

        private static string SettingsFilePath =>
            Path.Combine(AppSetup.Profile.AppDataDirectory, "settings.json");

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
            var settings = JsonSettingsFile.Load<Settings>(SettingsFilePath);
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

        /// <summary>保存（一時ファイル → 差し替えで、途中で落ちても壊れない）。失敗は無視する。</summary>
        public void Save() => JsonSettingsFile.Save(SettingsFilePath, this);
    }
}
