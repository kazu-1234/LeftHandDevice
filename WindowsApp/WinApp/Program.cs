using System;
using WinUiShared;

namespace LeftHandDevice
{
    public static class Program
    {
        [STAThread]
        static void Main(string[] args)
        {
            // --exit（インストーラからの終了依頼）と WinUI の起動は共通処理（WinUiShared.AppBootstrap）。
            // このアプリには WinUI 起動前に処理する固有の引数は無い
            AppBootstrap.RunMain(args, AppSetup.Profile, handlePreLaunchArgs: null, () => new App());
        }
    }
}
