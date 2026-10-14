using FastExplorer.Helpers;
using FastExplorer.Services;

namespace FastExplorer.ViewModels.Pages;

public partial class ExplorerViewModel
{
    internal Func<string, CancellationToken, Task<IReadOnlyList<FastExplorer.Models.FileSystemItem>>> NetworkItemsLoader { get; set; } =
        (path, token) => new NetworkBrowserService().GetItemsAsync(path, token);
    internal Func<string, Task> NetworkErrorNotifier { get; set; } = ShowNetworkErrorAsync;
    public bool IsNetworkContainer => NetworkBrowserService.IsNetworkContainer(CurrentPath);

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
