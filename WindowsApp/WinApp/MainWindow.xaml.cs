using Microsoft.UI.Xaml;
using Microsoft.UI.Xaml.Controls;
using System;
using LeftHandDevice.Views;
using WinUiShared;

namespace LeftHandDevice
{
    /// <summary>
    /// メインウィンドウ。テーマ・タイトルバー・窓の位置の保存と復元・左ナビのページ移動・閉じる処理は
    /// 共通部の MainWindowShell が行う。このファイルには、このアプリ固有の値（サイズ・ページ表）と、
    /// タイトルの音量表示・連続実行の警告・閉じる前の後始末だけを書く。
    /// </summary>
    public sealed partial class MainWindow : Window, IAppMainWindow
    {
        // 保存値が無いときの窓の大きさ（物理ピクセル）と最小サイズ（DIP）
        private const int DefaultClientWidth = 960;
        private const int DefaultClientHeight = 680;
        private const double MinimumWindowWidth = 870;
        private const double MinimumWindowHeight = 600;

        private readonly AppState _appState;
        private readonly MainWindowShell _shell;
        private readonly string _baseTitle;

        public MainWindow(AppRuntime runtime)
        {
            _appState = runtime.AppState;

            InitializeComponent();

            _shell = new MainWindowShell(this, new MainWindowShellOptions
            {
                RootElement = RootGrid,
                TitleBar = AppTitleBar,
                NavView = NavView,
                ContentFrame = ContentFrame,
                PlacementSettings = runtime.Settings,
                DefaultWidth = DefaultClientWidth,
                DefaultHeight = DefaultClientHeight,
                MinimumWidth = MinimumWindowWidth,
                MinimumHeight = MinimumWindowHeight,
                DefaultPageTag = "Home",
                ResolvePageType = ResolvePageType,
                NavigationParameter = () => runtime.AppState,
                OnBeforeClose = OnBeforeClose
            });

            // 音量のヒントを付ける前のタイトル（Shell がアプリ名を入れたあとの値）
            _baseTitle = Title;

            _appState.Device.VolumeHintChanged += OnVolumeHintChanged;
            _appState.Device.ContinuousWarningRequested += OnContinuousWarning;
            Activated += MainWindow_Activated;
        }

        public void PrepareAndActivate(string? initialPageTag = null) => _shell.PrepareAndActivate(initialPageTag);

        public void NavigateToPageTag(string tag) => _shell.NavigateToPageTag(tag);

        public void SaveWindowBoundsFromRuntime() => _shell.SaveWindowBounds();

        /// <summary>左ナビのタグ → ページの型（知らないタグはホーム）。ページを足したらここと XAML の項目を足す。</summary>
        private static Type ResolvePageType(string tag) => tag switch
        {
            "Info" => typeof(InfoPage),
            "Settings" => typeof(SettingsPage),
            _ => typeof(HomePage)
        };

        /// <summary>
        /// 閉じる直前（位置保存のあと）の後始末。以後の位置保存を止め（閉じる途中の位置変更で上書きしないように）、
        /// デバイスの通知の購読とページ内のフックを外す（終了時に固まらないように）。
        /// </summary>
        private void OnBeforeClose()
        {
            _shell.StopSavingWindowBounds();

            try
            {
                _appState.Device.VolumeHintChanged -= OnVolumeHintChanged;
                _appState.Device.ContinuousWarningRequested -= OnContinuousWarning;
                Activated -= MainWindow_Activated;
            }
            catch { }

            try
            {
                if (ContentFrame.Content is HomePage home)
                    home.PrepareForClose();
            }
            catch { }
        }

        private void MainWindow_Activated(object sender, WindowActivatedEventArgs args)
        {
            if (args.WindowActivationState == WindowActivationState.Deactivated)
                _appState.Device.RequestContinuousWarning();
        }

        private void OnVolumeHintChanged(string? hint)
        {
            Title = string.IsNullOrEmpty(hint) ? _baseTitle : $"{_baseTitle} — {hint}";
            AppTitleBar.Title = Title;
        }

        private void OnContinuousWarning()
        {
            // HomePage 側でオーバーレイ表示するため、ナビ状態を維持しつつイベントは Device から配信済み
        }

        private void NavView_ItemInvoked(NavigationView sender, NavigationViewItemInvokedEventArgs args) =>
            _shell.OnNavItemInvoked(sender, args);
    }
}
