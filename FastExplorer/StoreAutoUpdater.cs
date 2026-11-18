using System;
using System.Threading;
using System.Runtime.InteropServices;
using System.Windows;
using Windows.Services.Store;
using Microsoft.Extensions.Logging;
using FastExplorer.Helpers;
using FastExplorer.Services;
using System.Windows.Interop;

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

        public static async Task<UpdateCheckStatus> CheckForUpdatesAsync(Window? owner = null)
        {
            if (!IsPackaged())
                return UpdateCheckStatus.SkippedUnpackaged;

            try
            {
                var context = CreateStoreContext(owner ?? Application.Current?.MainWindow);
                using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(30));
                var updates = await context.GetAppAndOptionalStorePackageUpdatesAsync().AsTask(timeout.Token)
                    .WaitAsync(timeout.Token);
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

        internal static bool IsPackaged()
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

        private static StoreContext CreateStoreContext(Window? owner)
        {
            var context = StoreContext.GetDefault();
            if (owner != null)
                WinRT.Interop.InitializeWithWindow.Initialize(context, new WindowInteropHelper(owner).EnsureHandle());
            return context;
        }

        private static bool _updatePromptActive;

        /// <summary>Storeアプリを開かず、Windowsの更新APIでダウンロードと適用を要求する。</summary>
        /// <returns>更新が完了した場合はtrue。適用時はOSによってプロセスが終了する場合があります。</returns>
        public static async Task<bool> ShowUpdateAvailableDialogAsync(Window? owner = null)
        {
            if (_updatePromptActive || !IsPackaged()) return false;
            owner ??= DialogPresentation.ActiveOwner();
            if (owner is { IsVisible: false }) return false;
            _updatePromptActive = true;
            try
            {
                var messageBox = new Wpf.Ui.Controls.MessageBox
                {
                    Title = LocalizationHelper.GetString("UpdateAvailableTitle", "Update Available"),
                    Content = LocalizationHelper.GetString("InstallUpdateMessage"),
                    PrimaryButtonText = LocalizationHelper.GetString("InstallUpdateNow"),
                    CloseButtonText = LocalizationHelper.GetString("Later", "Later")
                };
                if (await messageBox.ShowCenteredOnOwnerAsync(owner) != Wpf.Ui.Controls.MessageBoxResult.Primary ||
                    owner is { IsVisible: false })
                    return false;

                var state = await InstallUpdatesAsync(owner);
                if (state == StorePackageUpdateState.Completed) return true;
                if (state == StorePackageUpdateState.Canceled) return false;

                var errorBox = new Wpf.Ui.Controls.MessageBox
                {
                    Title = LocalizationHelper.GetString("UpdateAvailableTitle", "Update Available"),
                    Content = LocalizationHelper.GetString("InstallUpdateFailedMessage"),
                    PrimaryButtonText = LocalizationHelper.GetString("OpenMicrosoftStore", "Open Microsoft Store"),
                    CloseButtonText = LocalizationHelper.GetString("Later", "Later")
                };
                if (await errorBox.ShowCenteredOnOwnerAsync(owner) == Wpf.Ui.Controls.MessageBoxResult.Primary && OpenStorePage())
                {
                    (Application.Current as App)?.PrepareForExit();
                    Application.Current?.MainWindow?.Close();
                }
                return false;
            }
            finally { _updatePromptActive = false; }
        }

        private static async Task<StorePackageUpdateState> InstallUpdatesAsync(Window? owner)
        {
            var app = Application.Current;
            var resident = (app as App)?.Resident;
            try
            {
                resident?.SetUpdating(true);
                var dialog = new StoreUpdateProgressDialog(owner ?? app?.MainWindow,
                    LocalizationHelper.GetString("UpdateAvailableTitle", "Update Available"),
                    LocalizationHelper.GetString("Cancel", "Cancel"));
                return await dialog.RunAsync(async (report, cancellation) =>
                {
                    try
                    {
                        report(LocalizationHelper.GetString("UpdateWaitingForFileWork", "Waiting for file operations to finish…"));
                        var history = App.Services.GetService(typeof(UndoRedoService)) as UndoRedoService;
                        using var preparation = CancellationTokenSource.CreateLinkedTokenSource(cancellation);
                        preparation.CancelAfter(TimeSpan.FromSeconds(30));
                        while (history?.IsExecuting == true || BackgroundFileWork.IsRunning)
                            await Task.WhenAll(history?.CurrentOperation ?? Task.CompletedTask, BackgroundFileWork.WaitForCompletionAsync())
                                .WaitAsync(preparation.Token);

                        report(LocalizationHelper.GetString("CheckingForUpdates", "Checking for updates…"));
                        // Store consent belongs to the enabled progress window.
                        var context = CreateStoreContext(dialog);
                        var updates = await context.GetAppAndOptionalStorePackageUpdatesAsync().AsTask(preparation.Token)
                            .WaitAsync(preparation.Token);
                        if (updates.Count == 0) return StorePackageUpdateState.Completed;

                        // Save the full per-process session and register before the Store can terminate us.
                        if (app is App explorerApp &&
                            (!explorerApp.CanEndForStoreUpdate() || !explorerApp.SaveStoreRestartSession() || !explorerApp.RegisterStoreRestart()))
                            throw new InvalidOperationException("Cannot safely prepare the Store update restart.");

                        cancellation.ThrowIfCancellationRequested();
                        report(LocalizationHelper.GetString("UpdateInstalling", "Downloading and installing the update… Fast Explorer may close when it is applied."));
                        using var installation = CancellationTokenSource.CreateLinkedTokenSource(cancellation);
                        installation.CancelAfter(TimeSpan.FromMinutes(15));
                        var progress = new Progress<StorePackageUpdateStatus>(status => dialog.ReportProgress(status.TotalDownloadProgress));
                        var runningPackage = Windows.ApplicationModel.Package.Current.Id;
                        string runningPackageName = runningPackage.FullName;
                        bool updatesMainPackage = updates.Any(update => update.Package.Id.FamilyName == runningPackage.FamilyName);
                        var operation = context.CanSilentlyDownloadStorePackageUpdates
                            ? context.TrySilentDownloadAndInstallStorePackageUpdatesAsync(updates)
                            : context.RequestDownloadAndInstallStorePackageUpdatesAsync(updates);
                        var result = await operation.AsTask(installation.Token, progress).WaitAsync(installation.Token);
                        if (result.OverallState == StorePackageUpdateState.Completed && updatesMainPackage)
                        {
                            // Completed can return without terminating this process. It does not
                            // prove that the running executable switched to the new package.
                            // Never start an old WindowsApps executable or race Restart Manager.
                            LogUpdateFailure(new InvalidOperationException(
                                "The main-package Store update returned Completed while Fast Explorer is still running. " +
                                "Restart Manager has not restarted this process; a manual restart may be required. " +
                                "Running package: " + runningPackageName),
                                "Store update completed without restarting the running main package.");
                        }
                        return result.OverallState;
                    }
                    catch (OperationCanceledException ex) when (!cancellation.IsCancellationRequested)
                    {
                        throw new TimeoutException("The Store update operation did not complete within its time limit.", ex);
                    }
                });
            }
            catch (OperationCanceledException ex)
            {
                // User cancellation restores modality and resident state.
                LogUpdateFailure(ex);
                return StorePackageUpdateState.Canceled;
            }
            catch (Exception ex)
            {
                LogUpdateFailure(ex);
                return StorePackageUpdateState.OtherError;
            }
            finally
            {
                resident?.SetUpdating(false);
            }
        }

        private static void LogUpdateFailure(Exception ex, string message = "Installing Store updates failed or was canceled.")
        {
            try
            {
                (App.Services.GetService(typeof(ILoggerFactory)) as ILoggerFactory)?
                    .CreateLogger("FastExplorer.StoreAutoUpdater").LogError(ex, "{Message}", message);
            }
            catch { /* 診断失敗でもUIと常駐状態を復元する。 */ }
        }
    }
}
