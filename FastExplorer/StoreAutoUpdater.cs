using System;
using System.Threading;
using System.Runtime.InteropServices;
using System.Windows;
using Windows.Services.Store;
using Microsoft.Extensions.Logging;
using FastExplorer.Helpers;

namespace FastExplorer
{
    public static class StoreAutoUpdater
    {
        public enum UpdateCheckStatus
        {
            SkippedUnpackaged,  // アプリがパッケージ化されていないためスキップ
            NoUpdate,           // 更新なし
            UpdateAvailable,    // 更新あり
            Error               // エラー発生
        }

        public static async Task<UpdateCheckStatus> CheckForUpdatesAsync()
        {
            if (!IsPackaged())
                return UpdateCheckStatus.SkippedUnpackaged;

            try
            {
                var context = StoreContext.GetDefault();
                var updates = await context.GetAppAndOptionalStorePackageUpdatesAsync();
                if (updates == null || updates.Count == 0)
                {
                    return UpdateCheckStatus.NoUpdate;
                }

                return UpdateCheckStatus.UpdateAvailable;
            }
            catch (ThreadAbortException ex)
            {
                // 終了/中断に伴うもの：エラーとして扱わない
                try
                {
                    var loggerFactory = App.Services.GetService(typeof(ILoggerFactory)) as ILoggerFactory;
                    if (loggerFactory != null)
                    {
                        var logger = loggerFactory.CreateLogger("FastExplorer.StoreAutoUpdater");
                        logger.LogWarning(ex, "CheckForUpdatesAsync was aborted.");
                    }
                }
                catch
                {
                    // ログ処理中の例外でアプリを落とさない
                }
                return UpdateCheckStatus.NoUpdate;
            }
            catch (Exception ex)
            {
                try
                {
                    var loggerFactory = App.Services.GetService(typeof(ILoggerFactory)) as ILoggerFactory;
                    if (loggerFactory != null)
                    {
                        var logger = loggerFactory.CreateLogger("FastExplorer.StoreAutoUpdater");
                        logger.LogError(ex, "CheckForUpdatesAsync failed.");
                    }
                }
                catch
                {
                    // ログ処理中の例外でアプリを落とさない
                }
                return UpdateCheckStatus.Error;
            }
        }

        private static bool IsPackaged()
        {
            // Package.Current は通常の exe 起動で WinRT の例外を発生させる。
            // バッファーなしの問い合わせでは、パッケージがある場合に必要な長さが返る。
            const int ErrorInsufficientBuffer = 122;
            uint length = 0;
            return GetCurrentPackageFullName(ref length, IntPtr.Zero) == ErrorInsufficientBuffer;
        }

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, ExactSpelling = true)]
        private static extern int GetCurrentPackageFullName(ref uint packageFullNameLength, IntPtr packageFullName);

        /// <summary>
        /// Microsoft Storeのアプリページを開きます
        /// </summary>
        /// <returns>成功した場合はtrue、失敗した場合はfalse</returns>
        public static bool OpenStorePage()
        {
            try
            {
                System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo
                {
                    FileName = "ms-windows-store://pdp/?productid=9N5BQSLB4NXF",
                    UseShellExecute = true
                });
                return true;
            }
            catch
            {
                return false;
            }
        }

        /// <summary>
        /// 更新がある場合に確認ダイアログを表示し、ユーザーが「はい」を選んだらストアを開きます
        /// </summary>
        /// <param name="owner">ダイアログのオーナーウィンドウ（nullの場合はオーナーなし）</param>
        /// <returns>ストアを開いた場合はtrue</returns>
        public static async Task<bool> ShowUpdateAvailableDialogAsync(Window? owner = null)
        {
            var messageBox = new Wpf.Ui.Controls.MessageBox
            {
                Title = LocalizationHelper.GetString("UpdateAvailableTitle", "Update Available"),
                Content = LocalizationHelper.GetString("NewVersionAvailableOpenStoreMessage"),
                PrimaryButtonText = LocalizationHelper.GetString("OpenMicrosoftStore", "Open Microsoft Store"),
                CloseButtonText = LocalizationHelper.GetString("Later", "Later")
            };

            if (owner != null)
            {
                messageBox.Owner = owner;
            }

            var result = await messageBox.ShowCenteredAsync();
            if (result == Wpf.Ui.Controls.MessageBoxResult.Primary)
            {
                return OpenStorePage();
            }

            return false;
        }
    }
}
