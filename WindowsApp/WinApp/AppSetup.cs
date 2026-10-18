using WinUiShared;

namespace LeftHandDevice
{
    /// <summary>
    /// このアプリの「型」と識別名（共通基盤 WinUiShared に渡す値はすべてここに集約する）。
    /// LeftHandDevice はウィンドウ型: トレイ・自動起動なし、× でプロセスごと終了する。
    /// </summary>
    internal static class AppSetup
    {
        /// <summary>%AppData% のフォルダ名・Mutex 名・User-Agent などに使う識別名。公開後は変えない。</summary>
        public const string AppName = "LeftHandDevice";

        public static readonly AppProfile Profile = new()
        {
            AppName = AppName,
            // 旧版と同じ Mutex / イベント名（Global\LeftHandDevice_SingleInstance_v1）にして、インストーラの --exit を届かせる
            InstanceNameVersion = "v1",
            LatestReleaseApiUrl = "https://api.github.com/repos/kazu-1234/LeftHandDevice/releases/latest",

            // ウィンドウ型（トレイ・自動起動・スリープ復帰の再適用は使わない）
            CloseBehavior = WindowCloseBehavior.ExitProcess,
            UseTray = false,
            UseResumeMonitor = false,
            SyncAutostart = null,

            GetString = Strings.Get,
            FormatString = Strings.Format
        };
    }
}
