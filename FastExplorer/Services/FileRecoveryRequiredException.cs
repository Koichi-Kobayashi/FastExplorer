using System.IO;
using System.Windows;
using FastExplorer.Helpers;
using Microsoft.Extensions.Logging;

namespace FastExplorer.Services;

internal sealed class FileRecoveryRequiredException(string destination, string backup, Exception cause)
    : IOException($"上書きに失敗し、自動復元を確認できませんでした。保存先: {destination}\n元の内容の退避先: {backup}\n退避ファイルを削除せず、接続・アクセス権と両方のファイルを確認してください。", cause)
{
    internal string DestinationPath => destination;
    internal string BackupPath => backup;

    internal void Report()
    {
        // Services may return a partial/failure result. Preserve the recovery
        // details in the application log and notify independently of that result.
        try
        {
            (App.Services.GetService(typeof(ILoggerFactory)) as ILoggerFactory)?
                .CreateLogger("FastExplorer.FileRecovery").LogError(this, "{RecoveryDetails}", Message);
        }
        catch { System.Diagnostics.Trace.TraceError(ToString()); }
        Application.Current?.Dispatcher.BeginInvoke(new Action(async () =>
        {
            try
            {
                await new Wpf.Ui.Controls.MessageBox
                {
                    Title = LocalizationHelper.GetString("FileRecoveryRequiredTitle"),
                    Content = LocalizationHelper.GetString("FileRecoveryRequiredDetails", new object[] { DestinationPath, BackupPath }),
                    CloseButtonText = LocalizationHelper.GetString("Close")
                }.ShowCenteredAsync();
            }
            catch (Exception ex) { System.Diagnostics.Trace.TraceError(ex.ToString()); }
        }));
    }
}
