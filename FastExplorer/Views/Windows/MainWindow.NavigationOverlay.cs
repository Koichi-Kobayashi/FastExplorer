using FastExplorer.Controls;

namespace FastExplorer.Views.Windows;

public partial class MainWindow
{
    private NavigationPaneOverlay? _navigationOverlay;
    private bool _temporaryNavigationPane => _navigationOverlay?.IsTemporary == true;
    private void InitializeNavigationOverlay() => _navigationOverlay = new NavigationPaneOverlay(this, RootNavigation);
    private void EndNavigationOverlay() => _navigationOverlay?.EndNavigationOverlay();
}
