using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using FastExplorer.Controls;
using FastExplorer.Data;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ShellContextMenu;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Pages;
using Microsoft.Data.Sqlite;
using UiMenuItem = Wpf.Ui.Controls.MenuItem;

internal static partial class Program
{
    private static void WaitForTags(Func<bool> condition)
    {
        var timer = Stopwatch.StartNew();
        while (!condition())
        {
            if (timer.Elapsed > TimeSpan.FromSeconds(20)) throw new TimeoutException("Tag update did not complete.");
            Pump(); Thread.Sleep(1);
        }
    }

    private static void CheckStartupTabTags(WindowSettingsService service, string root)
    {
        const BindingFlags hidden = BindingFlags.Instance | BindingFlags.NonPublic;
        var path = Path.Combine(root, "startup-tab-tags.db");
        using var conn = new SqliteConnection(new SqliteConnectionStringBuilder { DataSource = path, Pooling = false }.ToString());
        conn.Open();
        var bootstrap = typeof(DbInitializer).Assembly.GetType("FastExplorer.Data.DbBootstrapper")!;
        Await((Task)bootstrap.GetMethod("EnsureDatabaseAsync")!.Invoke(null, [conn, "StartupTagTest", "1", CancellationToken.None])!);
        var database = (TagDatabaseService)Activator.CreateInstance(typeof(TagDatabaseService), hidden, null, [path, 2], null)!;

        var folder = Path.Combine(root, "startup-tagged-folder");
        Directory.CreateDirectory(folder);
        Await(TagAssignmentsRepository.AssignTagAsync(conn, folder, "home"));
        var owner = new ExplorerPageViewModel(new FileSystemService((_, _) => { }), windowSettingsService: service)
            { TabDisplayMode = TabDisplayMode.Side };
        var tabs = new[] { Tab("Current", service), Tab("Saved", service) };
        foreach (var tab in tabs)
        {
            typeof(ExplorerViewModel).GetProperty("TagDatabase", hidden)!.SetValue(tab.ViewModel, database);
            tab.ViewModel.CurrentPath = folder;
            tab.ViewModel.IsHomePage = false;
            tab.IsItemsLoaded = true;
            owner.Tabs.Add(tab);
        }
        owner.SelectedTab = tabs[0];
        var page = new ExplorerPage(owner); SetField(page, "_cachedWindowSettingsService", service);
        var window = new Window { Content = page, Width = 1100, Height = 550, ShowActivated = false, ShowInTaskbar = false };
        var generation = typeof(ExplorerTab).GetProperty("TagLoadGeneration", hidden)!;
        int Generation(ExplorerTab tab) => (int)generation.GetValue(tab)!;
        try
        {
            // 復元時の要求が残っている状態でページを表示し、同じタブに対する照会を数える。
            foreach (var tab in tabs) tab.CurrentPath = folder;
            var prior = tabs.Select(Generation).ToArray();
            window.Show();
            WaitForTags(() => tabs.All(tab => tab.TagToolTip.EndsWith("\nHome", StringComparison.Ordinal)));
            Pump();
            Assert(tabs.All(tab => tab.FolderTagLabel == "[Hom]"), "Both restored tabs must show the folder tag.");
            var lookups = tabs.Select((tab, i) => Generation(tab) - prior[i]).ToArray();
            Console.WriteLine($"Startup tag lookups per restored tab: {string.Join(", ", lookups)}");
            Assert(lookups.All(count => count == 1), "Path restoration and page loading must share the same tag lookup.");
        }
        finally { window.Close(); }
    }

    private static void CheckFolderTags(Application app, WindowSettingsService service, string root, string theme)
    {
        const BindingFlags hidden = BindingFlags.Instance | BindingFlags.NonPublic;
        var dbPath = Path.Combine(root, "folder-tags;" + theme + ".db");
        using var conn = new SqliteConnection(new SqliteConnectionStringBuilder { DataSource = dbPath, Pooling = false }.ToString());
        conn.Open();
        var bootstrap = typeof(DbInitializer).Assembly.GetType("FastExplorer.Data.DbBootstrapper")!;
        Await((Task)bootstrap.GetMethod("EnsureDatabaseAsync")!.Invoke(null, [conn, "FolderTagTest", "1", CancellationToken.None])!);
        var database = (TagDatabaseService)Activator.CreateInstance(typeof(TagDatabaseService), hidden, null, [dbPath, 2], null)!;
        string Create(string name, int order) { var task = TagKeysRepository.CreateTagKeyAsync(conn, name, "#123456", order); Await(task); return task.Result; }
        var personal = Create("個人開発", -30); var important = Create("重要", -20); var working = Create("作業中", -10);
        var folder = Path.Combine(root, "projects-" + theme); Directory.CreateDirectory(folder);
        var one = Path.Combine(folder, "one.txt"); var two = Path.Combine(folder, "two.txt");
        File.WriteAllText(one, "one"); File.WriteAllText(two, "two");

        var presentation = typeof(ExplorerTab).Assembly.GetType("FastExplorer.Services.TabTagPresentation")!;
        string Label(params string[] names) => (string)presentation.GetMethod("Label", BindingFlags.Static | BindingFlags.NonPublic)!.Invoke(null, [names])!;
        Assert(Label() == "" && Label("業務") == "[業務]" && Label("個人開発", "重要", "作業中") == "[個人開 +2]", theme + ": no/one/multiple tag labels");
        Assert(Label("👨‍👩‍👧‍👦e\u0301🇯🇵XYZ") == "[👨‍👩‍👧‍👦e\u0301🇯🇵]", theme + ": emoji, flags and combining marks are complete graphemes");
        bool CanTag(string path) => (bool)presentation.GetMethod("CanTag", BindingFlags.Static | BindingFlags.NonPublic)!.Invoke(null, [path])!;
        Assert(CanTag(folder) && !CanTag("") && !CanTag("shell:NetworkPlacesFolder") && !CanTag("tag:" + personal), theme + ": virtual folders cannot be assigned");

        var menuHost = new Window { Width = 200, Height = 100, Left = -10000, Top = -10000, ShowActivated = false, ShowInTaskbar = false, Content = new Border() };
        menuHost.Show();
        Await(TagAssignmentsRepository.AssignTagAsync(conn, one, personal));
        var suppliedPaths = new[] { one, two };
        var menu = new ContextMenu { PlacementTarget = (UIElement)menuHost.Content };
        var tags = FilesContextMenuWrapper.CreateTagAssignMenuItem(suppliedPaths, Brushes.White, Brushes.Gray, Brushes.Black, menuHost, null, menu, database);
        menu.Items.Add(tags); suppliedPaths[0] = "wrong-target";
        UiMenuItem OpenTag(string key)
        {
            menu.IsOpen = true; tags.IsSubmenuOpen = true;
            WaitForTags(() => tags.Items.OfType<UiMenuItem>().Any(item => item.Tag as string == key));
            return tags.Items.OfType<UiMenuItem>().Single(item => item.Tag as string == key);
        }
        int assignments = 0;
        EventHandler onAssignments = (_, e) => { if (e is TagChangeEventArgs changed && changed.Keys?.Contains(personal) == true) assignments++; };
        TagAssignmentsChangeNotifier.TagAssignmentsChanged += onAssignments;
        try
        {
            var mixed = OpenTag(personal);
            Assert(mixed.IsCheckable && !mixed.IsChecked, theme + ": mixed selection uses unchecked fallback");
            Assert(tags.Items.OfType<UiMenuItem>().Any(item => Equals(item.Header, FastExplorer.Helpers.LocalizationHelper.GetString("CreateNewTag"))) &&
                   tags.Items.OfType<UiMenuItem>().Any(item => Equals(item.Header, FastExplorer.Helpers.LocalizationHelper.GetString("ManageTags"))), theme + ": reuse create and manage menu entries");
            Invoke(mixed, "OnClick"); WaitForTags(() => assignments == 1);
            var pathsTask = TagAssignmentsRepository.GetPathsByTagKeyAsync(conn, personal); Await(pathsTask);
            Assert(pathsTask.Result.Contains(one) && pathsTask.Result.Contains(two) && !pathsTask.Result.Contains("wrong-target"), theme + ": mixed click assigns every original target once");
            var all = OpenTag(personal); Assert(all.IsChecked, theme + ": reopening reflects committed state");
            Invoke(all, "OnClick"); WaitForTags(() => assignments == 2);
            pathsTask = TagAssignmentsRepository.GetPathsByTagKeyAsync(conn, personal); Await(pathsTask);
            Assert(pathsTask.Result.Count == 0, theme + ": checked click removes from every target");
            OpenTag(personal);
            var manage = tags.Items.OfType<UiMenuItem>().Single(item => Equals(item.Header, FastExplorer.Helpers.LocalizationHelper.GetString("ManageTags")));
            bool managed = false;
            Exception? managementFailure = null;
            var timer = new System.Windows.Threading.DispatcherTimer { Interval = TimeSpan.FromMilliseconds(50) };
            timer.Tick += (_, _) =>
            {
                var settingsWindow = app.Windows.OfType<FastExplorer.Views.Windows.SettingsWindow>().FirstOrDefault();
                if (settingsWindow?.FindName("SettingsContentFrame") is not Frame { Content: FastExplorer.Views.Pages.SettingsPage.TagsSettingsPage { IsLoaded: true } }) return;
                timer.Stop();
                try
                {
                    Assert(settingsWindow.Owner == menuHost && !menu.IsOpen, theme + ": manage opens the existing Tags settings page after closing the menu");
                    managed = true;
                }
                catch (Exception ex) { managementFailure = ex; }
                finally { settingsWindow.Close(); }
            };
            timer.Start();
            try
            {
                Invoke(manage, "OnClick");
                WaitForTags(() => managed || managementFailure != null);
            }
            finally { timer.Stop(); }
            if (managementFailure != null) throw managementFailure;
            Assert(managed && assignments == 2, theme + $": management navigation does not change assignments (managed={managed}, notifications={assignments})");
        }
        finally { TagAssignmentsChangeNotifier.TagAssignmentsChanged -= onAssignments; menu.IsOpen = false; menuHost.Close(); }

        var owner = new ExplorerPageViewModel(new FileSystemService((_, _) => { }), windowSettingsService: service);
        ExplorerTab Fixture(string title, string path)
        {
            var tab = Tab(title, service);
            typeof(ExplorerViewModel).GetProperty("TagDatabase", hidden)!.SetValue(tab.ViewModel, database);
            typeof(ExplorerViewModel).GetProperty("WindowsRecentFilePaths", hidden)!.SetValue(tab.ViewModel, (Func<CancellationToken, IEnumerable<string>>)(_ => []));
            tab.ViewModel.CurrentPath = path; tab.CurrentPath = path; tab.ViewModel.IsHomePage = false;
            return tab;
        }
        var active = Fixture("Search", "tag:" + personal);
        var unrelated = Fixture("Other search", "tag:" + important);
        var target = Fixture("Projects", folder); target.IsLocked = true;
        var duplicate = Fixture("Projects copy", folder);
        foreach (var tab in new[] { active, unrelated, target, duplicate }) owner.Tabs.Add(tab);
        owner.SelectedTab = active;
        Await(active.ViewModel.Refresh()); Await(unrelated.ViewModel.Refresh());
        var page = new ExplorerPage(owner); SetField(page, "_cachedWindowSettingsService", service);
        var window = new Window { Content = page, Width = 1200, Height = 600, Left = -10000, Top = -10000, ShowActivated = false, ShowInTaskbar = false };
        try
        {
            window.Show(); Pump();
            int unrelatedNavigation = (int)GetField(unrelated.ViewModel, "_loadingIndicatorNonce")!;
            Await(database.AssignCreatedTagAsync(personal, new[] { one }));
            WaitForTags(() => active.ViewModel.Items.Count == 1);
            Assert((int)GetField(unrelated.ViewModel, "_loadingIndicatorNonce")! == unrelatedNavigation, theme + ": unrelated search is not requeried");
            var retained = active.ViewModel.Items[0]; active.ViewModel.SelectedItem = retained;
            active.ViewModel.SortByColumn("Descending");
            Await(TagAssignmentsRepository.AssignTagAsync(conn, two, personal)); // No notification: exercise the actual F5 path.
            var key = new KeyEventArgs(Keyboard.PrimaryDevice, PresentationSource.FromVisual(window), 0, Key.F5) { RoutedEvent = Keyboard.PreviewKeyDownEvent };
            Invoke(page, "ExplorerPage_PreviewKeyDown", page, key);
            WaitForTags(() => active.ViewModel.Items.Count == 2 && !active.ViewModel.IsLoading);
            Assert(key.Handled && ReferenceEquals(active.ViewModel.SelectedItem, retained) && ReferenceEquals(active.ViewModel.Items[1], retained), theme + ": F5 reloads DB and retains selection/sort");
            Await(TagKeysRepository.UpdateTagKeyAsync(conn, personal, "名前変更", "#654321", -30));
            TagChangeNotifier.NotifyTagsChanged(new[] { personal });
            WaitForTags(() => active.ViewModel.Items.All(item => item.TagsText.Contains("名前変更")));
            Assert(active.ViewModel.CurrentPath == "tag:" + personal, theme + ": renamed search keeps stable tag key");
            Await(TagAssignmentsRepository.UnassignTagAsync(conn, one, personal));
            Await(TagAssignmentsRepository.UnassignTagAsync(conn, two, personal));
            Invoke(page, "RefreshButton_Click", new Button { DataContext = active }, new RoutedEventArgs());
            WaitForTags(() => active.ViewModel.Items.Count == 0);
            Await(Task.WhenAll(active.ViewModel.Refresh(), active.ViewModel.Refresh(), active.ViewModel.Refresh()));
            Assert(active.ViewModel.Items.Count == 0, theme + ": zero-result toolbar and repeated refresh are valid");

            Await(TagKeysRepository.UpdateTagKeyAsync(conn, personal, "個人開発", "#123456", -30));
            foreach (var tagKey in new[] { personal, important, working }) Await(database.AssignCreatedTagAsync(tagKey, new[] { folder }));
            WaitForTags(() => target.FolderTagLabel == "[個人開 +2]" && duplicate.FolderTagLabel == target.FolderTagLabel);
            Assert(target.TagToolTip == folder + "\n\n" + FastExplorer.Helpers.LocalizationHelper.GetString("Tags") + ":\n個人開発\n重要\n作業中", theme + ": tooltip includes full path and all ordered tags");

            var topOwner = Descendants<Wpf.Ui.Controls.TabView>(page).Single(view => view.Name == "SinglePaneTabControl");
            Assert(topOwner.TryCreateTabGroup(target, out var group), theme + ": tagged locked folder can belong to a tab group");
            Assert(topOwner.TryEditTabGroup(group!, "作業", Colors.MediumPurple), theme + ": group color remains separate from tags");
            var groupColor = group!.Color;
            CheckGroupedTagVisibility(owner, page, window, topOwner, target, duplicate, group, theme);

            foreach (var mode in new[] { TabDisplayMode.Top, TabDisplayMode.Side })
            {
                owner.ChangeTabDisplayModeCommand.Execute(mode); Pump(); window.UpdateLayout();
                FrameworkElement row = mode == TabDisplayMode.Top
                    ? Descendants<Wpf.Ui.Controls.TabViewItem>(page).Single(item => ReferenceEquals(item.DataContext, target) && item.IsVisible)
                    : Descendants<ListBoxItem>(page).Single(item => ReferenceEquals(item.DataContext, target) && item.IsVisible);
                if (mode == TabDisplayMode.Top)
                {
                    var right = new MouseButtonEventArgs(Mouse.PrimaryDevice, 0, MouseButton.Right) { RoutedEvent = Mouse.MouseUpEvent };
                    Invoke(page, "TabArea_MouseRightButtonUp", row, right);
                }
                else
                {
                    var right = new MouseButtonEventArgs(Mouse.PrimaryDevice, 0, MouseButton.Right) { RoutedEvent = Mouse.PreviewMouseDownEvent };
                    row.RaiseEvent(right);
                }
                Pump();
                Assert(ReferenceEquals(owner.SelectedTab, active), theme + " " + mode + ": right-click leaves active tab selected");
                var tabMenu = row.ContextMenu!;
                Invoke(page, "TabContextMenu_Opened", tabMenu, new RoutedEventArgs());
                var tagMenu = tabMenu.Items.OfType<UiMenuItem>().Single(item => item.Name == "FolderTagsMenu");
                tabMenu.IsOpen = true; tagMenu.IsSubmenuOpen = true;
                WaitForTags(() => tagMenu.Items.OfType<UiMenuItem>().Any(item => item.Tag as string == working));
                var action = tagMenu.Items.OfType<UiMenuItem>().Single(item => item.Tag as string == working);
                Assert(action.IsChecked && target.IsLocked, theme + " " + mode + ": locked inactive folder has checked tags");
                Invoke(action, "OnClick");
                WaitForTags(() => target.FolderTagLabel == "[個人開 +1]");
                Assert(ReferenceEquals(owner.SelectedTab, active) && row.ToolTip as string == target.TagToolTip, theme + " " + mode + ": assignment updates tooltip without selecting target");
                Await(database.AssignCreatedTagAsync(working, new[] { folder }));
                WaitForTags(() => target.FolderTagLabel == "[個人開 +2]");
                Assert(group.Color == groupColor && group.IsExpanded, theme + " " + mode + ": tag edits preserve group color and expansion");
                var label = Descendants<TextBlock>(row).Single(block => block.Text == target.FolderTagLabel);
                Assert(label.FontSize == 12 && ReferenceEquals(label.Foreground, app.FindResource("TextFillColorSecondaryBrush")),
                    theme + " " + mode + ": label uses small neutral theme text rather than the tag color");
                var themeKeys = new[] { "AccentFillColorDefaultBrush", "TextFillColorSecondaryBrush" };
                var localKeys = app.Resources.Keys.Cast<object>().ToHashSet();
                var originalBrushes = themeKeys.ToDictionary(resourceKey => resourceKey, resourceKey => app.TryFindResource(resourceKey));
                try
                {
                    app.Resources[themeKeys[0]] = Brushes.Orange;
                    app.Resources[themeKeys[1]] = Brushes.Gray;
                    Pump();
                    Assert(ReferenceEquals(label.Foreground, Brushes.Gray) && group.Color == groupColor && group.IsExpanded,
                        theme + " " + mode + ": accent/theme changes update neutral text without changing group color");
                }
                finally
                {
                    foreach (var resourceKey in themeKeys)
                        if (localKeys.Contains(resourceKey)) app.Resources[resourceKey] = originalBrushes[resourceKey];
                        else app.Resources.Remove(resourceKey);
                    Pump();
                }
                if (mode == TabDisplayMode.Side)
                {
                    var strip = Descendants<SideTabStrip>(page).Single(item => item.IsVisible);
                    strip.Width = 220; Pump(); window.UpdateLayout();
                    Assert(label.IsVisible, theme + ": tag label is visible at normal Side width");
                    strip.Width = 96; Pump(); window.UpdateLayout();
                    Assert(label.IsVisible && label.ActualWidth > 0 && row.ToolTip as string == target.TagToolTip, theme + ": narrow Side keeps tag label and tooltip");
                    strip.Width = 220; Pump();
                }
                else
                {
                    Assert(label.IsVisible, theme + ": Top tag label is visible at normal width");
                    row.Width = 96; Pump(); window.UpdateLayout();
                    Assert(!label.IsVisible && row.ToolTip as string == target.TagToolTip, theme + ": narrow Top hides only label and keeps tooltip");
                    row.Width = double.NaN; Pump(); window.UpdateLayout();
                    row.MaxWidth = 96; Pump(); window.UpdateLayout();
                    Assert(!label.IsVisible && row.ToolTip as string == target.TagToolTip, theme + ": MaxWidth-constrained Auto Top preserves title and tooltip");
                    row.MaxWidth = double.PositiveInfinity; Pump(); window.UpdateLayout();
                }
                tabMenu.IsOpen = false;
                Pump(); window.UpdateLayout();
                var bitmap = new System.Windows.Media.Imaging.RenderTargetBitmap(1200, 600, 96, 96, PixelFormats.Pbgra32);
                bitmap.Render(page);
                var encoder = new System.Windows.Media.Imaging.PngBitmapEncoder();
                encoder.Frames.Add(System.Windows.Media.Imaging.BitmapFrame.Create(bitmap));
                using (var image = File.Create(Path.Combine(AppContext.BaseDirectory, "folder-tags-" + theme + "-" + mode + ".png"))) encoder.Save(image);
            }

            owner.ToggleSplitPaneCommand.Execute(null); Pump();
            foreach (var created in owner.RightPaneTabs) Models.Add(created.ViewModel);
            owner.RightPaneTabs.Clear();
            var rightSearch = Fixture("Right search", "tag:" + personal);
            owner.RightPaneTabs.Add(rightSearch); owner.SelectedRightPaneTab = rightSearch;
            Await(rightSearch.ViewModel.Refresh());
            Await(TagAssignmentsRepository.AssignTagAsync(conn, one, personal));
            owner.ActivePane = 0;
            Invoke(page, "ExplorerPage_PreviewKeyDown", page, new KeyEventArgs(Keyboard.PrimaryDevice, PresentationSource.FromVisual(window), 0, Key.F5) { RoutedEvent = Keyboard.PreviewKeyDownEvent });
            WaitForTags(() => active.ViewModel.Items.Count == 2);
            Assert(rightSearch.ViewModel.Items.Count == 1, theme + ": Split-left F5 refreshes only the active pane");
            owner.ActivePane = 2;
            Invoke(page, "ExplorerPage_PreviewKeyDown", page, new KeyEventArgs(Keyboard.PrimaryDevice, PresentationSource.FromVisual(window), 0, Key.F5) { RoutedEvent = Keyboard.PreviewKeyDownEvent });
            WaitForTags(() => rightSearch.ViewModel.Items.Count == 2);
            Assert(rightSearch.ViewModel.Items.Any(item => item.FullPath == one), theme + ": Split-right F5 reloads tag associations");
            var normal = Fixture("Normal folder", folder); owner.RightPaneTabs.Add(normal); owner.SelectedRightPaneTab = normal;
            Await(normal.ViewModel.Refresh());
            var extra = Path.Combine(folder, "extra.txt"); File.WriteAllText(extra, "extra");
            var nonce = (int)GetField(normal.ViewModel, "_loadingIndicatorNonce")!;
            Invoke(page, "ExplorerPage_PreviewKeyDown", page, new KeyEventArgs(Keyboard.PrimaryDevice, PresentationSource.FromVisual(window), 0, Key.F5) { RoutedEvent = Keyboard.PreviewKeyDownEvent });
            WaitForTags(() => normal.ViewModel.Items.Any(item => item.FullPath == extra));
            Assert((int)GetField(normal.ViewModel, "_loadingIndicatorNonce")! > nonce, theme + ": normal-folder F5 still performs a reload");
            CheckSplitTabTagFlows(app, service, root, theme, database, conn, owner, page, window, target, working);
            // At five or more tabs, hidden searches defer refresh by default.
            // Keep both searches visible while checking immediate deletion updates.
            owner.SelectedRightPaneTab = rightSearch; Pump();
            Await(TagAssignmentsRepository.UnassignTagAsync(conn, one, personal));

            bool refused = false;
            try { Await(TagKeysRepository.DeleteTagKeyAsync(conn, personal)); }
            catch (InvalidOperationException) { refused = true; }
            Assert(refused, theme + ": preserve existing protection against deleting assigned tags");
            Await(TagAssignmentsRepository.UnassignTagAsync(conn, folder, personal));
            Await(TagKeysRepository.DeleteTagKeyAsync(conn, personal)); TagChangeNotifier.NotifyTagsChanged(new[] { personal });
            WaitForTags(() => target.FolderTagLabel == "[重要 +1]" && duplicate.FolderTagLabel == target.FolderTagLabel && active.ViewModel.Items.Count == 0 && rightSearch.ViewModel.Items.Count == 0);
            Assert(active.ViewModel.Items.Count == 0 && !target.TagToolTip.Contains("個人開発"), theme + ": deletion updates duplicate tabs and open search");
            Await(active.ViewModel.Refresh()); Await(rightSearch.ViewModel.Refresh());
        }
        finally { window.Close(); Pump(); }
    }
}
