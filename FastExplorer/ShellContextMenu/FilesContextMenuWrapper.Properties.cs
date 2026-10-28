using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Interop;
using FastExplorer.Helpers;
using Microsoft.Extensions.Logging;

namespace FastExplorer.ShellContextMenu;

public partial class FilesContextMenuWrapper
{
    internal static Func<string[], IntPtr, Task> PropertiesInvoker { get; set; } = FilesContextMenu.ShowPropertiesAsync;
    internal static Func<Exception, Task>? PropertiesErrorOverride { get; set; }

    internal static async Task ShowSelectionPropertiesAsync(string[] paths, Window owner)
    {
        try
        {
            await PropertiesInvoker(paths.ToArray(), new WindowInteropHelper(owner).EnsureHandle());
        }
        catch (OperationCanceledException) { }
        catch (COMException ex) when (ex.HResult == unchecked((int)0x800704C7)) { }
        catch (Exception ex)
        {
            try
            {
                (App.Services.GetService(typeof(ILoggerFactory)) as ILoggerFactory)?
                    .CreateLogger("FastExplorer.Properties").LogError(ex,
                        "Properties failed for {Selection}; HRESULT 0x{HResult:X8}", string.Join("; ", paths), ex.HResult);
            }
            catch { System.Diagnostics.Trace.TraceError(ex.ToString()); }
            if (PropertiesErrorOverride is { } report) { await report(ex); return; }
            await new Wpf.Ui.Controls.MessageBox
            {
                Title = LocalizationHelper.GetString("Error", "エラー"),
                Content = $"プロパティを表示できませんでした。\n{ex.Message}\nHRESULT: 0x{ex.HResult:X8}",
                Owner = owner, CloseButtonText = "OK"
            }.ShowCenteredAsync();
        }
    }
}