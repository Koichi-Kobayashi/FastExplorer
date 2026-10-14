using System.Windows;
using System.Windows.Controls;
using FastExplorer.Helpers;
using FastExplorer.ViewModels.Pages;

namespace FastExplorer.Views.Pages;

public partial class ExplorerPage
{
    private void ShowNetworkContextMenu(ExplorerViewModel vm, string? path, FrameworkElement target)
    {
        var menu = new ContextMenu { PlacementTarget = target };
        ContextMenuPresentation.Apply(menu, target);
        if (path != null)
        {
            var open = new MenuItem { Header = LocalizationHelper.GetString("Open", "開く") };
            open.Click += async (_, _) =>
            {
                var item = vm.Items.FirstOrDefault(item => item.FullPath == path);
                if (item != null) await vm.NavigateToItemCommand.ExecuteAsync(item);
            };
            menu.Items.Add(open);
            var copy = new MenuItem { Header = LocalizationHelper.GetString("CopyPath", "パスをコピー") };
            copy.Click += (_, _) =>
            {
                try { Clipboard.SetText(path); }
                catch (System.Runtime.InteropServices.ExternalException) { }
            };
            menu.Items.Add(copy);
        }
        else
        {
            var refresh = new MenuItem { Header = LocalizationHelper.GetString("Refresh", "最新の情報に更新") };
            refresh.Click += async (_, _) => await vm.Refresh();
            menu.Items.Add(refresh);
        }
        _isShowingContextMenu = true;
        menu.Closed += (_, _) =>
        {
            _isShowingContextMenu = false;
            _previewMouseRightButtonDownHandled = false;
            _clickedOnEmptyColumnArea = false;
        };
        menu.IsOpen = true;
    }
}
