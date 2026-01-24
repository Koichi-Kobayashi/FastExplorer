using System;
using System.Collections.Generic;
using System.Text;
using Windows.Services.Store;
using Microsoft.Extensions.Logging;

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
    }
}
