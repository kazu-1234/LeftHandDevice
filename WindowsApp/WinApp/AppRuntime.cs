// v2.5.0
using Microsoft.UI.Xaml;
using WinUiShared;

namespace LeftHandDevice
{
    /// <summary>
    /// プロセス寿命（二重起動イベント・DeviceService・MainWindow）を管理する。
    /// 共通処理は WinUiShared.AppRuntimeBase。ウィンドウ型（AppSetup.Profile）なので、
    /// トレイ常駐・自動起動はせず、ウィンドウを閉じたらアプリ終了する。
    /// </summary>
    public sealed class AppRuntime : AppRuntimeBase
    {
        private readonly Settings _settings;
        private readonly AppState _appState;
        private readonly DeviceService _device;

        public AppRuntime(Application app, Settings settings)
            : base(app, settings)
        {
            _settings = settings;
            // シリアル受信などの BG スレッドから UI へ戻すため、UI スレッドの Dispatcher を渡す
            _device = new DeviceService(UiDispatcher);
            _appState = new AppState(_settings, _device);
        }

        public AppState AppState => _appState;
        public Settings Settings => _settings;
        public DeviceService Device => _device;

        protected override Window CreateMainWindow() => new MainWindow(this);

        /// <summary>窓を閉じた後に呼ばれる。シリアル Close 待ちで UI を固めない（Dispose 内は非同期切断）。</summary>
        protected override void OnExitCore()
        {
            try { _device.Dispose(); } catch { }
        }
    }
}
