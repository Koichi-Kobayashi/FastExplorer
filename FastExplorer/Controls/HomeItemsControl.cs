using System.Windows.Automation.Peers;
using System.Windows.Controls;
using FastExplorer.Models;

namespace FastExplorer.Controls;

public sealed class HomeItemsControl : ItemsControl
{
    // WPF also asks for a temporary container when UI Automation queries an item
    // after its visible container is gone. A plain ContentPresenter has no peer.
    protected override DependencyObject GetContainerForItemOverride() => new HomeItemPresenter();

    private sealed class HomeItemPresenter : ContentPresenter
    {
        protected override AutomationPeer OnCreateAutomationPeer() => new HomeItemPeer(this);
    }

    private sealed class HomeItemPeer(HomeItemPresenter owner) : FrameworkElementAutomationPeer(owner)
    {
        protected override string GetNameCore() => owner.Content switch
        {
            FavoriteItem folder => folder.DisplayName,
            DriveInfoModel drive => drive.Name,
            FileSystemItem file => file.Name,
            _ => base.GetNameCore()
        };
    }
}
