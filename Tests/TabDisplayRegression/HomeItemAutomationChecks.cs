using System.Collections.ObjectModel;
using System.IO;
using System.Reflection;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Automation.Peers;
using System.Windows.Automation.Provider;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Interop;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Pages;

internal static partial class Program
{
    private static void CheckHomeItemAutomation(WindowSettingsService settings, string root)
    {
        foreach (bool split in new[] { false, true })
        {
            var vm = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: settings)
            {
                IsSplitPaneEnabled = split,
                TabDisplayMode = split ? TabDisplayMode.Side : TabDisplayMode.Top
            };
            var tab = Tab("Home automation", settings);
            if (split)
            {
                vm.LeftPaneTabs.Add(tab);
                vm.SelectedLeftPaneTab = tab;
            }
            else
            {
                vm.Tabs.Add(tab);
                vm.SelectedTab = tab;
            }

            var page = new ExplorerPage(vm);
            SetField(page, "_cachedWindowSettingsService", settings);
            var window = new Window
            {
                Content = page, Width = 1200, Height = 650, Left = -10000, Top = -10000,
                ShowActivated = false, ShowInTaskbar = false
            };
            try
            {
                window.Show();
                var model = tab.ViewModel;
                model.IsHomePage = true;
                Pump();
                CheckHomeSections(page, tab);
                CheckRetiredHomeItem(page, model.PinnedFolders,
                    new FavoriteItem { Name = "Pinned folder", Path = root }, "Pinned folder");
                CheckRetiredHomeItem(page, model.RecentFoldersList,
                    new FavoriteItem { Name = "Recent folder", Path = root }, "Recent folder");
                CheckRetiredHomeItem(page, model.Drives,
                    new DriveInfoModel { Name = "Fixture drive", Path = root }, "Fixture drive");
                CheckRetiredHomeItem(page, model.RecentFilesList,
                    new FileSystemItem { Name = "Recent file", FullPath = Path.Combine(root, "recent.txt") }, "Recent file");
            }
            finally { window.Close(); Pump(); }
        }
    }

    private static void CheckHomeSections(ExplorerPage page, ExplorerTab tab)
    {
        var sections = Descendants<Expander>(page)
            .Where(section => section.IsVisible && ReferenceEquals(section.DataContext, tab)).ToArray();
        Func<bool>[] expandedStates =
        [
            () => tab.IsHomeQuickAccessExpanded,
            () => tab.IsHomeDrivesExpanded,
            () => tab.IsHomeNetworkPlacesExpanded,
            () => tab.IsHomeRecentFilesExpanded
        ];
        Assert(sections.Length == expandedStates.Length, "Home displays four section headers");

        for (int i = 0; i < sections.Length; i++)
        {
            var section = sections[i];
            var content = (FrameworkElement)section.Content;
            Assert(section.IsExpanded && content.IsVisible, $"{section.Header} starts expanded");
            var header = Descendants<ToggleButton>(section)
                .Single(button => ReferenceEquals(button.TemplatedParent, section));
            var toggle = (IToggleProvider)UIElementAutomationPeer.CreatePeerForElement(header)!
                .GetPattern(PatternInterface.Toggle)!;

            toggle.Toggle();
            Assert(SpinWait.SpinUntil(() => { Pump(); return !content.IsVisible; }, TimeSpan.FromSeconds(2)) &&
                section.IsVisible && !expandedStates[i]() && sections.Count(other => other.IsExpanded) == sections.Length - 1,
                $"{section.Header} hides only its own content and updates the tab state");

            toggle.Toggle();
            Pump();
            Assert(section.IsExpanded && content.IsVisible && expandedStates[i](),
                $"{section.Header} restores its content and updates the tab state");
        }
    }

    private static void CheckRetiredHomeItem<T>(ExplorerPage page, ObservableCollection<T> items, T item, string name)
        where T : class
    {
        items.Clear();
        items.Add(item);
        Pump();
        var widget = Descendants<ItemsControl>(page).Single(control =>
            control.IsVisible && ReferenceEquals(control.ItemsSource, items));
        var widgetPeer = UIElementAutomationPeer.CreatePeerForElement(widget)!;
        var peer = widgetPeer.GetChildren().OfType<ItemAutomationPeer>().Single();
        // Start provider lookup from the window root, even when no external client has queried this window yet.
        var source = (HwndSource)PresentationSource.FromVisual(widget)!;
        var getRootPeer = typeof(UIElementAutomationPeer).GetMethod("GetRootAutomationPeer", BindingFlags.Static | BindingFlags.NonPublic)!;
        var rootPeer = (AutomationPeer)getRootPeer.Invoke(null, [source.RootVisual, source.Handle])!;
        var wrap = typeof(AutomationPeer).GetMethod("ProviderFromPeer", BindingFlags.Instance | BindingFlags.NonPublic)!;
        var provider = (IRawElementProviderSimple)wrap.Invoke(rootPeer, [peer])!;
        var displayedName = provider.GetPropertyValue(AutomationElement.NameProperty.Id);

        // Keep the data alive while the client asks for a removed item's name.
        items.Clear();
        Pump();
        Assert(widget.ItemContainerGenerator.ContainerFromItem(item) == null, "The home item container is gone after refresh");
        Assert(Equals(provider.GetPropertyValue(AutomationElement.NameProperty.Id), name),
            "A delayed UI Automation request can read the removed home item's name safely");
        Assert(Equals(displayedName, name), "The live home item exposes its displayed name");
        GC.KeepAlive(item);
        GC.KeepAlive(peer);
    }
}
