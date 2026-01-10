using System;
using System.Collections.Generic;
using System.Text;
using Windows.Services.Store;

namespace FastExplorer
{
    public static class StoreAutoUpdater
    {
        public enum UpdateOutcome
        {
            NoUpdate,
            Started,        // ダウンロード/インストール開始（進行中含む）
            Completed,      // 完了
            Canceled,
            Error
        }

        public static async Task<UpdateOutcome> CheckAndUpdateAsync()
        {
            try
            {
                var context = StoreContext.GetDefault();

                var updates = await context.GetAppAndOptionalStorePackageUpdatesAsync();
                if (updates == null || updates.Count == 0)
                {
                    return UpdateOutcome.NoUpdate;
                }

                var result =
                    await context.RequestDownloadAndInstallStorePackageUpdatesAsync(updates);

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
    }
}
