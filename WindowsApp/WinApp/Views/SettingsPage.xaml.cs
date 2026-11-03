// v2.5.0
using Microsoft.UI.Xaml;
using Microsoft.UI.Xaml.Controls;
using Microsoft.UI.Xaml.Navigation;
using WinUiShared;

namespace LeftHandDevice.Views
{
    public sealed partial class SettingsPage : Page
    {
        private AppState? _state;
        private bool _isInitializing;
        // テーマ選択の初期化と保存は共通部品（選択中の文言に合わせた幅も共通部品が付ける）
        private readonly ThemeComboBoxBinder _theme;

        public SettingsPage()
        {
            InitializeComponent();
            _theme = new ThemeComboBoxBinder(
                ThemeComboBox,
                get: () => _state?.Settings.ThemePreference ?? AppThemePreference.System,
                set: value => { if (_state != null) _state.Settings.ThemePreference = value; },
                save: () =>
                {
                    _state?.Settings.Save();
                    // 選んだ文言の長さに合わせて幅を取り直す（以前と同じ）
                    CompactComboBoxHelper.RefreshFitToSelectedText(ThemeComboBox);
                });
            CompactComboBoxHelper.AttachFitToSelectedText(ActiveButtonCombo);
        }

        protected override void OnNavigatedTo(NavigationEventArgs e)
        {
            base.OnNavigatedTo(e);
            _state = e.Parameter as AppState;
            if (_state == null)
                return;

            _isInitializing = true;

            _theme.Load();

            int count = _state.Device.ActiveButtonCount;
            foreach (ComboBoxItem item in ActiveButtonCombo.Items)
            {
                if (item.Tag?.ToString() == count.ToString())
                {
                    ActiveButtonCombo.SelectedItem = item;
                    break;
                }
            }

            WarningSoundToggle.IsOn = _state.Device.WarningSound;
            _isInitializing = false;

            DispatcherQueue.TryEnqueue(() =>
            {
                ThemeComboBox.HorizontalAlignment = HorizontalAlignment.Right;
                ActiveButtonCombo.HorizontalAlignment = HorizontalAlignment.Right;
                CompactComboBoxHelper.RefreshFitToSelectedText(ThemeComboBox);
                CompactComboBoxHelper.RefreshFitToSelectedText(ActiveButtonCombo);
            });
        }

        private void ActiveButtonCombo_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (_isInitializing || _state == null)
                return;

            if (ActiveButtonCombo.SelectedItem is ComboBoxItem item
                && int.TryParse(item.Tag?.ToString(), out int val))
            {
                _state.Device.SetActiveButtonCount(val);
            }

            CompactComboBoxHelper.RefreshFitToSelectedText(ActiveButtonCombo);
        }

        private void WarningSoundToggle_Toggled(object sender, RoutedEventArgs e)
        {
            if (_isInitializing || _state == null)
                return;

            _state.Device.SetWarningSound(WarningSoundToggle.IsOn);
        }
    }
}
