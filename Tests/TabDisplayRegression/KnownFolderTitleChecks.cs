using System.Collections.ObjectModel;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Runtime.CompilerServices;
using System.Text.Json;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Media;
using System.Xml.Linq;
using FastExplorer.Controls;
using FastExplorer.Helpers;
using FastExplorer.Helpers.Converter;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.ViewModels.Windows;
using Wpf.Ui.Controls;
using TextBlock = System.Windows.Controls.TextBlock;

internal static partial class Program
{
    private static void CheckKnownFolderTitles(Application app, string root)
    {
        var originalLanguage = LocalizationHelper.CurrentLanguageCode;
        var service = FakeService(Path.Combine(root, "known-folder-titles.json"));
        CheckLayout(app, service, "Light");
        var vm = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service);
        var titleMethod = typeof(ExplorerPageViewModel).GetMethod("GetTabTitleFromPath", BindingFlags.Instance | BindingFlags.NonPublic)!;
        string Title(string path) => (string)titleMethod.Invoke(vm, [path])!;
        var classifier = typeof(KnownFolderDisplayNames).GetMethod("FindResourceKey", BindingFlags.Static | BindingFlags.NonPublic)!;
        var redirected = new Dictionary<string, string>
        {
            ["Downloads"] = @"D:\Relocated\Inbox",
            ["Documents"] = @"C:\Users\Example\OneDrive\Documents"
        };
        string? Key(string path) => (string?)classifier.Invoke(null, [path, redirected]);
        Assert(Key(@"d:/relocated/inbox/") == "Downloads", "Known Folder redirects use exact canonical paths, independent of directory name");
        Assert(Key(@"C:\Users\Example\OneDrive\Documents") == "Documents", "Redirected OneDrive Documents identified by registered path");
        foreach (var path in new[] { @"D:\Projects\Documents", @"D:\OneDrive\Documents", @"C:\Users\Example\Downloads", @"D:\Relocated\Inbox\Child", "Documents", "shell:Downloads" })
            Assert(Key(path) == null, "Same-name or child folders do not impersonate Known Folders: " + path);
        try
        {
            var sourceRoot = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "../../../../.."));
            foreach (var locale in Directory.GetDirectories(Path.Combine(sourceRoot, "FastExplorer", "Strings")))
            {
                var language = Path.GetFileName(locale); LocalizationHelper.LoadLanguage(language);
                var resources = XDocument.Load(Path.Combine(locale, "Resources.resw"));
                var navigation = (MainWindowViewModel)RuntimeHelpers.GetUninitializedObject(typeof(MainWindowViewModel));
                var favorites = (FavoriteService)RuntimeHelpers.GetUninitializedObject(typeof(FavoriteService));
                SetField(favorites, "_favorites", KnownFolderDisplayNames.Paths
                    .Where(pair => !string.IsNullOrEmpty(pair.Value))
                    .Select(pair => new FavoriteItem { Path = pair.Value, NameResourceKey = pair.Key })
                    .ToList());
                var pinned = new NavigationViewItem();
                SetField(navigation, "_favoriteService", favorites);
                SetField(navigation, "_pinnedGroup", pinned);
                Invoke(navigation, "RefreshPinnedFavorites");
                foreach (var pair in KnownFolderDisplayNames.Paths.Where(pair => !string.IsNullOrEmpty(pair.Value)))
                {
                    var expected = resources.Descendants("data").Single(e => (string?)e.Attribute("name") == pair.Key).Element("value")!.Value;
                    Assert(KnownFolderDisplayNames.TryGetDisplayName(pair.Value, out var name) && name == expected && Title(pair.Value) == expected,
                        language + ": Known Folder tab uses app-language RESW " + pair.Key);
                    Assert(Title(pair.Value.TrimEnd('\\', '/') + "\\") == expected && Title(pair.Value.ToUpperInvariant()) == expected,
                        language + ": trailing separator and case preserve Known Folder identity");
                    var item = pinned.MenuItems.OfType<NavigationViewItem>().FirstOrDefault(i => Equals(i.Tag, pair.Value));
                    if (Directory.Exists(pair.Value)) Assert(item != null && Equals(item.Content, name), language + ": NavigationView and tab labels agree for " + pair.Key);
                    var crumbs = (List<BreadcrumbItem>)new PathToBreadcrumbItemsConverter().Convert(pair.Value, typeof(object), null!, CultureInfo.InvariantCulture);
                    Assert(crumbs.Last().Name == expected && string.Equals(crumbs.Last().Path, pair.Value, StringComparison.OrdinalIgnoreCase), language + ": Breadcrumb shares Known Folder label and actual path");
                }
                foreach (var folder in new[] { "Documents", "Downloads", "Pictures", "Music", "Desktop" })
                {
                    var ordinary = Path.Combine(root, "Projects", folder);
                    var cloud = Path.Combine(root, "OneDrive", folder);
                    Assert(Title(ordinary) == folder && Title(cloud) == folder, language + ": ordinary and same-name OneDrive folders retain actual names");
                }
                Assert(Title(string.Empty) == LocalizationHelper.GetString("Home") && Title("shell:RecycleBinFolder") == LocalizationHelper.GetString("RecycleBin"), language + ": existing virtual-folder titles preserved");
            }

            foreach (var language in new[] { "ja-JP", "en-US" })
            {
                LocalizationHelper.LoadLanguage(language);
                var paths = KnownFolderDisplayNames.Paths.Where(pair => !string.IsNullOrEmpty(pair.Value)).Select(pair => pair.Value).ToList();
                Assert(paths.Count >= 5, "Windows resolves tested Known Folder locations");
                var settings = service.GetSettings();
                settings.TabPaths = new(paths); settings.LeftPaneTabPaths = new(paths); settings.RightPaneTabPaths = new(paths.AsEnumerable().Reverse());
                settings.TabLocks = Enumerable.Repeat(false, paths.Count).ToList(); settings.TabLocks[0] = true;
                settings.LeftPaneTabLocks = new(settings.TabLocks); settings.RightPaneTabLocks = new(settings.TabLocks);
                settings.TabGroups = [new TabGroupSession { Id = "known-group", Header = "Unchanged group", Color = "#FFFF7F50" }];
                settings.LeftPaneTabGroups = new(settings.TabGroups); settings.RightPaneTabGroups = new(settings.TabGroups);
                settings.TabGroupIds = Enumerable.Repeat<string?>("known-group", paths.Count).ToList();
                settings.LeftPaneTabGroupIds = new(settings.TabGroupIds); settings.RightPaneTabGroupIds = new(settings.TabGroupIds);
                service.SaveSettings(settings);
                foreach (bool split in new[] { false, true })
                {
                    var restored = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service) { IsSplitPaneEnabled = split };
                    Invoke(restored, "RestoreTabs");
                    foreach (var tabs in split ? new[] { restored.LeftPaneTabs, restored.RightPaneTabs } : new[] { restored.Tabs })
                    {
                        foreach (var tab in tabs)
                        {
                            Models.Add(tab.ViewModel);
                            Assert(tab.Title == Title(tab.CurrentPath) && tab.TagToolTip == tab.CurrentPath && tab.GroupId == "known-group", language + ": session restores localized caption, full path and membership");
                        }
                        var selected = tabs[0]; var wasLocked = selected.IsLocked;
                        var actualPath = selected.CurrentPath;
                        selected.Title = "Stale title"; selected.ViewModel.CurrentPath = Path.Combine(root, "Projects");
                        Assert(selected.Title == "Projects" && selected.CurrentPath.EndsWith("Projects"), language + ": path notification updates tab when leaving Known Folder");
                        selected.ViewModel.CurrentPath = actualPath;
                        Assert(selected.Title == Title(actualPath) && selected.IsLocked == wasLocked && selected.GroupId == "known-group", language + ": path notification re-resolves Known Folder without changing lock/group");
                        typeof(ExplorerTab).GetMethod("SetFolderTags", BindingFlags.Instance | BindingFlags.NonPublic)!.Invoke(selected, [new[] { "Important", "Work" }]);
                        Assert(selected.TagToolTip.StartsWith(actualPath + "\n") && selected.TagToolTip.Contains("Important"), language + ": tooltip retains real full path and tags");
                        foreach (var mode in new[] { TabDisplayMode.Top, TabDisplayMode.Side })
                            CheckKnownFolderHeader(app, tabs, selected, service, mode, language);
                    }
                    var snapshot = new WindowSettings(); restored.SaveTabSession(snapshot);
                    var savedPaths = split ? snapshot.LeftPaneTabPaths.Concat(snapshot.RightPaneTabPaths) : snapshot.TabPaths;
                    var options = new JsonSerializerOptions { NumberHandling = System.Text.Json.Serialization.JsonNumberHandling.AllowNamedFloatingPointLiterals };
                    var decoded = JsonSerializer.Deserialize<WindowSettings>(JsonSerializer.Serialize(snapshot, options), options)!;
                    Assert(savedPaths.All(paths.Contains) && (split ? decoded.LeftPaneTabPaths.SequenceEqual(snapshot.LeftPaneTabPaths) : decoded.TabPaths.SequenceEqual(snapshot.TabPaths)), language + ": session keeps actual paths with compatible format");
                }
            }
        }
        finally { LocalizationHelper.LoadLanguage(originalLanguage); }
    }

    private static void CheckKnownFolderHeader(Application app, ObservableCollection<ExplorerTab> tabs, ExplorerTab selected,
        WindowSettingsService service, TabDisplayMode mode, string language)
    {
        var owner = new TabView { ItemsSource = tabs, SelectedItem = selected, CanReorderTabs = false };
        var style = new Style(typeof(TabViewItem));
        style.Setters.Add(new Setter(HeaderedContentControl.HeaderProperty, new Binding(nameof(ExplorerTab.Title))));
        owner.ItemContainerStyle = style;
        var strip = new SideTabStrip { Owner = owner, Mode = mode, SettingsService = service };
        var panel = new DockPanel(); DockPanel.SetDock(strip, Dock.Left); panel.Children.Add(strip); panel.Children.Add(owner);
        var window = new Window { Content = panel, Width = 800, Height = 420, Left = -10000, Top = -10000, ShowInTaskbar = false, ShowActivated = false };
        try
        {
            window.Show(); Pump();
            var container = (TabViewItem)owner.ItemContainerGenerator.ContainerFromItem(selected);
            Assert(Equals(container.Header, selected.Title), language + mode + ": Top owner binds the shared localized Title");
            if (mode == TabDisplayMode.Side)
            {
                var list = (ListBox)strip.FindName("TabList");
                var item = (ListBoxItem)list.ItemContainerGenerator.ContainerFromItem(selected);
                Assert(Descendants<TextBlock>(item).Any(t => t.Text == selected.Title) && Equals(item.ToolTip, selected.TagToolTip), language + ": Side displays same caption and full-path/tag tooltip");
            }
        }
        finally { window.Close(); Pump(); }
    }
}
