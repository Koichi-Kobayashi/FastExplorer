using System;
using System.Collections.Generic;
using System.Text;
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

        public enum UpdateOutcome
        {
            SkippedUnpackaged,  // アプリがパッケージ化されていないためスキップ
            NoUpdate,           // 更新なし
            Started,            // ダウンロード/インストール開始（進行中含む）
            Completed,          // 完了
            Canceled,           // ユーザーによってキャンセルされた
            Error               // エラー発生
        }

        public sealed record UpdateCheckResult(UpdateCheckStatus Status, IReadOnlyList<StorePackageUpdate>? Updates);

        public static async Task<UpdateOutcome> CheckAndUpdateAsync()
        {
            var checkResult = await CheckForUpdatesAsync();
            if (checkResult.Status == UpdateCheckStatus.SkippedUnpackaged)
                return UpdateOutcome.SkippedUnpackaged;
            if (checkResult.Status == UpdateCheckStatus.NoUpdate)
                return UpdateOutcome.NoUpdate;
            if (checkResult.Status == UpdateCheckStatus.Error)
                return UpdateOutcome.Error;

            return await InstallUpdatesAsync(checkResult.Updates);
        }

        public static async Task<UpdateCheckResult> CheckForUpdatesAsync()
        {
            if (!IsPackaged())
                return new UpdateCheckResult(UpdateCheckStatus.SkippedUnpackaged, null);

            try
            {
                var context = StoreContext.GetDefault();
                var updates = await context.GetAppAndOptionalStorePackageUpdatesAsync();
                if (updates == null || updates.Count == 0)
                {
                    return new UpdateCheckResult(UpdateCheckStatus.NoUpdate, null);
                }

                return new UpdateCheckResult(UpdateCheckStatus.UpdateAvailable, updates);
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
                // ここに来るのが「本当のエラー」
                return new UpdateCheckResult(UpdateCheckStatus.Error, null);
            }
        }

        public static async Task<UpdateOutcome> InstallUpdatesAsync(IReadOnlyList<StorePackageUpdate>? updates)
        {
            if (!IsPackaged())
                return UpdateOutcome.SkippedUnpackaged;

            if (updates == null || updates.Count == 0)
            {
                return UpdateOutcome.NoUpdate;
            }

            try
            {
                var context = StoreContext.GetDefault();
                var result = await context.RequestDownloadAndInstallStorePackageUpdatesAsync(updates);

                return result.OverallState switch
                {
                    StorePackageUpdateState.Completed => UpdateOutcome.Completed,
                    StorePackageUpdateState.Canceled => UpdateOutcome.Canceled,

                    // Pending / Downloading / Deploying は「開始済み・進行中」
                    StorePackageUpdateState.Pending or
                    StorePackageUpdateState.Downloading or
                    StorePackageUpdateState.Deploying
                        => UpdateOutcome.Started,

                    _ => UpdateOutcome.Error
                };
            }
            catch
            {
                // ここに来るのが「本当のエラー」
                return UpdateOutcome.Error;
            }
        }

        private static bool IsPackaged()
        {
            try
            {
                _ = Windows.ApplicationModel.Package.Current; // unpackagedだと例外になりがち
                return true;
            }
            catch
            {
                return false;
            }
        }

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
                Title = LocalizationHelper.GetString("Information"),
                Content = LocalizationHelper.GetString("NewVersionAvailableOpenStoreMessage"),
                PrimaryButtonText = LocalizationHelper.GetString("Yes"),
                CloseButtonText = LocalizationHelper.GetString("No")
            };

            if (owner != null)
            {
                messageBox.Owner = owner;
            }

            var result = await messageBox.ShowDialogAsync();
            if (result == Wpf.Ui.Controls.MessageBoxResult.Primary)
            {
                return OpenStorePage();
            }

            return false;
        }
    }
}
