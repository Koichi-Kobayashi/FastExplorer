using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Threading;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Pages;
using FastExplorer.Views.Windows;
using Microsoft.Data.Sqlite;
using UiMenuItem = Wpf.Ui.Controls.MenuItem;

internal static partial class Program
{
    private static void CheckSplitTabTagFlows(Application app, WindowSettingsService service, string root, string theme,
        TagDatabaseService database, SqliteConnection conn, ExplorerPageViewModel owner, ExplorerPage page, Window window,
        ExplorerTab left, string working)
    {
        const BindingFlags hidden = BindingFlags.Instance | BindingFlags.NonPublic;
        var otherFolder = Path.Combine(root, "other-parent-" + theme, "Projects");
        Directory.CreateDirectory(otherFolder);
        var right = Tab("Projects", service);
        typeof(ExplorerViewModel).GetProperty("TagDatabase", hidden)!.SetValue(right.ViewModel, database);
        right.ViewModel.CurrentPath = otherFolder; right.CurrentPath = otherFolder;
        right.ViewModel.IsHomePage = false; right.IsLocked = true;
        owner.RightPaneTabs.Add(right);
        var selectedLeft = owner.SelectedLeftPaneTab; var selectedRight = owner.SelectedRightPaneTab;
        bool Has(string path, string key) { var task = FastExplorer.Data.TagAssignmentsRepository.HasTagAsync(conn, path, key); Await(task); return task.Result; }
        UiMenuItem Open(ExplorerTab tab, TabDisplayMode mode)
        {
            int beforePane = owner.ActivePane;
            FrameworkElement row = mode == TabDisplayMode.Top
                ? Descendants<Wpf.Ui.Controls.TabViewItem>(page).Single(item => item.IsVisible && ReferenceEquals(item.DataContext, tab))
                : Descendants<ListBoxItem>(page).Single(item => item.IsVisible && ReferenceEquals(item.DataContext, tab));
            if (mode == TabDisplayMode.Top)
            {
                row.RaiseEvent(new MouseButtonEventArgs(Mouse.PrimaryDevice, 0, MouseButton.Right) { RoutedEvent = Mouse.PreviewMouseDownEvent });
                Invoke(page, "TabArea_MouseRightButtonUp", row, new MouseButtonEventArgs(Mouse.PrimaryDevice, 0, MouseButton.Right) { RoutedEvent = Mouse.MouseUpEvent });
            }
            else row.RaiseEvent(new MouseButtonEventArgs(Mouse.PrimaryDevice, 0, MouseButton.Right) { RoutedEvent = Mouse.PreviewMouseDownEvent });
            Pump();
            var menu = row.ContextMenu!;
            Invoke(page, "TabContextMenu_Opened", menu, new RoutedEventArgs());
            menu.IsOpen = true;
            var tags = menu.Items.OfType<UiMenuItem>().Single(item => item.Name == "FolderTagsMenu");
            tags.IsSubmenuOpen = true;
            WaitForTags(() => tags.Items.OfType<UiMenuItem>().Any(item => item.Tag as string == working));
            Assert(ReferenceEquals(owner.SelectedLeftPaneTab, selectedLeft) && ReferenceEquals(owner.SelectedRightPaneTab, selectedRight) && owner.ActivePane == beforePane,
                theme + " " + mode + $": inactive Split context preserves both selections and active pane (left={ReferenceEquals(owner.SelectedLeftPaneTab, selectedLeft)}, right={ReferenceEquals(owner.SelectedRightPaneTab, selectedRight)}, pane={beforePane}->{owner.ActivePane})");
            return tags;
        }
        foreach (var mode in new[] { TabDisplayMode.Top, TabDisplayMode.Side })
        {
            owner.ChangeTabDisplayModeCommand.Execute(mode); Pump(); window.UpdateLayout();
            if (mode == TabDisplayMode.Top)
            {
                var strip = Descendants<Wpf.Ui.Controls.TabView>(page).Single(view => view.Name == "RightPaneTabControl");
                Assert(strip.TryCreateTabGroup(right, out var group) && strip.TryEditTabGroup(group!, "右側", Colors.Teal), theme + ": right target retains its own tab group");
                Pump();
            }
            foreach (var tab in new[] { left, right })
            {
                string target = tab.CurrentPath, other = ReferenceEquals(tab, left) ? otherFolder : left.CurrentPath;
                bool before = Has(target, working), otherBefore = Has(other, working);
                var tags = Open(tab, mode);
                var toggle = tags.Items.OfType<UiMenuItem>().Single(item => item.Tag as string == working);
                Assert(toggle.IsChecked == before, theme + " " + mode + ": Split menu reads target-folder assignment");
                Invoke(toggle, "OnClick"); WaitForTags(() => Has(target, working) != before);
                Assert(Has(other, working) == otherBefore, theme + " " + mode + ": toggle does not touch the other pane's folder");
                tags = Open(tab, mode);
                Invoke(tags.Items.OfType<UiMenuItem>().Single(item => item.Tag as string == working), "OnClick");
                WaitForTags(() => Has(target, working) == before);

                foreach (bool cancel in new[] { true, false })
                {
                    string name = "tab-created-" + theme.ToLowerInvariant() + "-" + mode.ToString().ToLowerInvariant() + "-" + (ReferenceEquals(tab, left) ? "left" : "right");
                    tags = Open(tab, mode);
                    var create = tags.Items.OfType<UiMenuItem>().Single(item => Equals(item.Header, FastExplorer.Helpers.LocalizationHelper.GetString("CreateNewTag")));
                    bool inspected = false;
                    TagCreateDialog? creationDialog = null;
                    string? createdKey = null;
                    Exception? failure = null;
                    var elapsed = Stopwatch.StartNew();
                    var timer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(30) };
                    timer.Tick += (_, _) =>
                    {
                        var dialog = app.Windows.OfType<TagCreateDialog>().FirstOrDefault();
                        if (dialog?.IsLoaded != true) return;
                        if (elapsed.Elapsed > TimeSpan.FromSeconds(20)) { failure = new TimeoutException("Tag dialog save timed out."); dialog.Close(); timer.Stop(); return; }
                        if (inspected) return;
                        inspected = true;
                        creationDialog = dialog;
                        try
                        {
                            Assert(dialog.Owner == window && dialog.WindowStartupLocation == WindowStartupLocation.CenterOwner, theme + " " + mode + ": tab reuses the owned creation dialog");
                            dialog.ViewModel.DisplayName = name; dialog.ViewModel.Color = "#123456"; dialog.ViewModel.SortOrder = -50;
                            Invoke(dialog, cancel ? "CancelButton_Click" : "OkButton_Click", dialog, new RoutedEventArgs());
                        }
                        catch (Exception ex) { failure = ex; dialog.Close(); }
                    };
                    timer.Start();
                    try
                    {
                        Invoke(create, "OnClick");
                        WaitForTags(() => inspected && !app.Windows.OfType<TagCreateDialog>().Any());
                        if (failure != null) throw failure;
                        createdKey = creationDialog!.ViewModel.CreatedTagKey;
                        if (!cancel) WaitForTags(() => createdKey != null && Has(target, createdKey));
                    }
                    finally { timer.Stop(); }
                    if (failure != null) throw failure;
                    var keys = FastExplorer.Data.TagKeysRepository.GetAllTagKeysAsync(conn); Await(keys);
                    Assert(cancel ? !keys.Result.Any(key => key.displayName == name) : keys.Result.Any(key => key.key == createdKey), theme + " " + mode + ": cancel creates nothing; success persists the created key");
                    Assert((createdKey == null || !Has(other, createdKey)) && ReferenceEquals(owner.SelectedLeftPaneTab, selectedLeft) && ReferenceEquals(owner.SelectedRightPaneTab, selectedRight),
                        theme + " " + mode + ": creation uses the clicked locked tab without changing selections");
                    if (cancel) continue;
                    WaitForTags(() => tab.FolderTagLabel.StartsWith("[tab") && tab.TagToolTip.Contains(name));
                    if (ReferenceEquals(tab, left)) WaitForTags(() => owner.LeftPaneTabs.Count(item => item.CurrentPath == target && item.TagToolTip.Contains(name)) >= 2);
                    Await(FastExplorer.Data.TagAssignmentsRepository.UnassignTagAsync(conn, target, createdKey!));
                    Await(FastExplorer.Data.TagKeysRepository.DeleteTagKeyAsync(conn, createdKey!));
                    TagChangeNotifier.NotifyTagsChanged(new[] { createdKey! });
                    WaitForTags(() => !tab.TagToolTip.Contains(name));
                }
            }
        }

        Await(database.AssignCreatedTagAsync(working, new[] { otherFolder }));
        var saved = FakeService(Path.Combine(root, "tag-session-" + theme + ".json"));
        saved.GetSettings().TabPaths = new() { left.CurrentPath, otherFolder, left.CurrentPath };
        saved.GetSettings().TabLocks = new() { true, false, false };
        saved.GetSettings().TabGroups = new() { new TabGroupSession { Id = "tag-restart", Header = "タグ復元", Color = "#FF9370DB" } };
        saved.GetSettings().TabGroupIds = new() { "tag-restart", null, null };
        saved.SaveSettings(saved.GetSettings());
        var reopened = (WindowSettingsService)Activator.CreateInstance(typeof(WindowSettingsService), hidden, null,
            [Path.Combine(root, "tag-session-" + theme + ".json"), null], null)!;
        var restored = new ExplorerPageViewModel(new FastExplorer.Services.FileSystemService((_, _) => { }), windowSettingsService: reopened);
        Invoke(restored, "RestoreTabs");
        foreach (var tab in restored.Tabs)
        {
            Models.Add(tab.ViewModel);
            typeof(ExplorerViewModel).GetProperty("TagDatabase", hidden)!.SetValue(tab.ViewModel, database);
            typeof(ExplorerViewModel).GetProperty("WindowsRecentFilePaths", hidden)!.SetValue(tab.ViewModel, (Func<CancellationToken, IEnumerable<string>>)(_ => []));
        }
        WaitForTags(() => restored.Tabs.Count == 3 && restored.Tabs[0].FolderTagLabel == left.FolderTagLabel &&
            restored.Tabs[1].FolderTagLabel == "[作業中]" && restored.Tabs[2].FolderTagLabel == left.FolderTagLabel);
        Assert(restored.Tabs[0].IsLocked && restored.Tabs[0].TagToolTip == left.TagToolTip && restored.Tabs[1].TagToolTip.StartsWith(otherFolder),
            theme + ": reopened session resolves path tags from SQLite, including duplicate and locked tabs");
        var restoredPage = new ExplorerPage(restored);
        SetField(restoredPage, "_cachedWindowSettingsService", reopened);
        var restoredWindow = new Window { Content = restoredPage, Width = 1200, Height = 600, Left = -10000, Top = -10000, ShowActivated = false, ShowInTaskbar = false };
        try
        {
            restoredWindow.Show(); Pump();
            foreach (var mode in new[] { TabDisplayMode.Top, TabDisplayMode.Side })
            {
                restored.ChangeTabDisplayModeCommand.Execute(mode); Pump(); restoredWindow.UpdateLayout();
                if (mode == TabDisplayMode.Side)
                {
                    Descendants<FastExplorer.Controls.SideTabStrip>(restoredPage).Single(strip => strip.IsVisible).Width = 180;
                    Pump(); restoredWindow.UpdateLayout();
                }
                foreach (var tab in restored.Tabs)
                    Assert(Descendants<TextBlock>(restoredPage).Any(block => ReferenceEquals(block.DataContext, tab)
                        && block.Text == tab.FolderTagLabel && block.IsVisible && block.ActualWidth > 0),
                        theme + " " + mode + ": restarted grouped and ungrouped tabs show database tags");
            }
        }
        finally { restoredWindow.Close(); }
    }
}
