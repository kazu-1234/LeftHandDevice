// v2.4.2
using Microsoft.UI.Xaml;
using System;
using System.Diagnostics;
using WinUiShared;

namespace LeftHandDevice
{
    public partial class App : Application
    {
        private AppRuntime? _runtime;

        internal static AppRuntime Runtime =>
            (Current as App)?._runtime
            ?? throw new InvalidOperationException("App runtime is not initialized.");

        public App()
        {
            InitializeComponent();
            // DeviceService 等のプロセス寿命管理のため明示終了まで落とさない
            DispatcherShutdownMode = DispatcherShutdownMode.OnExplicitShutdown;
            UnhandledException += App_UnhandledException;
        }

        private void App_UnhandledException(object sender, Microsoft.UI.Xaml.UnhandledExceptionEventArgs e)
        {
            Debug.WriteLine(e.Exception);
        }

        protected override void OnLaunched(LaunchActivatedEventArgs args)
        {
            try
            {
                System.IO.File.AppendAllText(
                    System.IO.Path.Combine(AppContext.BaseDirectory, "startup.log"),
                    $"[{DateTime.Now:HH:mm:ss.fff}] OnLaunched begin{Environment.NewLine}");
            }
            catch { }

            var settings = Settings.Load();

            bool launchInBackground = AppBootstrap.HasCommandLineArg(AppBootstrap.BackgroundArg);
            bool requestInteractiveShow = !launchInBackground;

            if (!SingleInstance.TryBecomePrimaryInstance(requestInteractiveShow))
            {
                try
                {
                    System.IO.File.AppendAllText(
                        System.IO.Path.Combine(AppContext.BaseDirectory, "startup.log"),
                        $"[{DateTime.Now:HH:mm:ss.fff}] secondary instance -> Exit{Environment.NewLine}");
                }
                catch { }
                Exit();
                return;
            }

            _runtime = new AppRuntime(this, settings);
            try
            {
                System.IO.File.AppendAllText(
                    System.IO.Path.Combine(AppContext.BaseDirectory, "startup.log"),
                    $"[{DateTime.Now:HH:mm:ss.fff}] runtime.Start{Environment.NewLine}");
            }
            catch { }
            _runtime.Start(launchInBackground, requestInteractiveShow);
            try
            {
                System.IO.File.AppendAllText(
                    System.IO.Path.Combine(AppContext.BaseDirectory, "startup.log"),
                    $"[{DateTime.Now:HH:mm:ss.fff}] OnLaunched end{Environment.NewLine}");
            }
            catch { }
        }
    }
}
