using FastExplorer.Helpers;
using FastExplorer.Services;

namespace FastExplorer.ViewModels.Pages;

public partial class ExplorerViewModel
{
    internal Func<string, CancellationToken, Task<IReadOnlyList<FastExplorer.Models.FileSystemItem>>> NetworkItemsLoader { get; set; } =
        DefaultNetworkLoader;
    internal bool UsesDefaultNetworkLoader => NetworkItemsLoader == DefaultNetworkLoader;
    private static readonly Func<string, CancellationToken, Task<IReadOnlyList<FastExplorer.Models.FileSystemItem>>> DefaultNetworkLoader =
        (path, token) => NetworkBrowserService.Shared.GetItemsAsync(path, token);
    internal Func<string, Task> NetworkErrorNotifier { get; set; } = ShowNetworkErrorAsync;
    internal Func<FastExplorer.Models.FileSystemItem, Task>? NetworkDeviceInvokerOverride { get; set; }
    public bool IsNetworkContainer => NetworkBrowserService.IsNetworkContainer(CurrentPath);
    public bool IsNetworkRoot => NetworkBrowserService.IsRoot(CurrentPath);
    private string? _pendingNetworkPath;

    private static async Task ShowNetworkErrorAsync(string message)
    {
        var dialog = new Wpf.Ui.Controls.MessageBox
        {
            Title = LocalizationHelper.GetString("Network", "ネットワーク"),
            Content = message,
            CloseButtonText = LocalizationHelper.GetString("Close", "閉じる")
        };
        await dialog.ShowCenteredAsync();
    }
}
