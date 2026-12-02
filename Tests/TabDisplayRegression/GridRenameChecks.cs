using System.IO;
using System.ComponentModel;
using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Data;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Interop;
using System.Windows.Threading;
using FastExplorer.Helpers;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Pages;
using FastExplorer.ShellContextMenu;

internal static partial class Program
{
    private sealed class RenameTestModel(WindowSettingsService settings)
        : ExplorerViewModel(new FileSystemService((_, _) => { }), windowSettingsService: settings)
    {
        internal Func<List<FileSystemItem>, Task>? BeforeListingPublished { get; set; }
        protected override Task LoadTagsForItemsAsync(List<FileSystemItem> items, CancellationToken token) =>
            BeforeListingPublished?.Invoke(items) ?? Task.CompletedTask;
    }

    private static void CheckGridRename(WindowSettingsService service, string root, bool editingKeysOnly, bool newFolderOnly,
        bool navigationEscapeOnly)
    {
        var loader = typeof(FilesContextMenuWrapper).GetProperty("ShellMenuLoader", BindingFlags.Static | BindingFlags.NonPublic)!;
        var original = loader.GetValue(null);
        loader.SetValue(null, (Func<string[], string?, IntPtr, Task<FilesContextMenu?>>)((_, _, _) => Task.FromResult<FilesContextMenu?>(null)));
        try { CheckGridRenameCore(service, root, editingKeysOnly, newFolderOnly, navigationEscapeOnly); }
        finally { loader.SetValue(null, original); }
    }

    private static void CheckGridRenameCore(WindowSettingsService service, string root, bool editingKeysOnly, bool newFolderOnly,
        bool navigationEscapeOnly)
    {
        ExplorerTab RenameTab(string title)
        {
            var model = new RenameTestModel(service); Models.Add(model);
            return new ExplorerTab { Title = title, ViewModel = model, IsItemsLoaded = true };
        }
        foreach (bool split in new[] { false, true })
        foreach (var placement in new[] { TabDisplayMode.Top, TabDisplayMode.Side })
        {
            if (Environment.GetCommandLineArgs().Contains("--split-top") && (!split || placement != TabDisplayMode.Top)) continue;
            var owner = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service);
            owner.IsSplitPaneEnabled = split; owner.TabDisplayMode = placement;
            var first = RenameTab("rename");
            ExplorerTab[] tabs;
            if (split)
            {
                var right = RenameTab("rename-right");
                owner.LeftPaneTabs.Add(first); owner.SelectedLeftPaneTab = first;
                owner.RightPaneTabs.Add(right); owner.SelectedRightPaneTab = right;
                tabs = [first, right];
            }
            else { owner.Tabs.Add(first); owner.SelectedTab = first; tabs = [first]; }
            var paths = new Dictionary<ExplorerTab, string>();
            foreach (var tab in tabs)
            {
                var path = Path.Combine(root, "rename-" + Guid.NewGuid()); Directory.CreateDirectory(path);
                paths[tab] = path;
                tab.CurrentPath = path; tab.ViewModel.CurrentPath = path;
                tab.ViewModel.IsHomePage = false; tab.ViewModel.ViewMode = ViewMode.Details;
                if (navigationEscapeOnly)
                {
                    Directory.CreateDirectory(Path.Combine(path, "folder"));
                    File.WriteAllText(Path.Combine(path, "file.txt"), "");
                    continue;
                }
                if (editingKeysOnly)
                {
                    Directory.CreateDirectory(Path.Combine(path, "日本語 A1.dir"));
                    File.WriteAllText(Path.Combine(path, "日本語 A1.txt"), "");
                    File.WriteAllText(Path.Combine(path, "日本語 A1"), "");
                    File.WriteAllText(Path.Combine(path, ".dotfile"), "");
                    File.WriteAllText(Path.Combine(path, $"project.{new string('x', 120)}.backup.txt"), "");
                    continue;
                }
                for (int i = 0; i < 200; i++)
                {
                    string folder = Path.Combine(path, $"folder-{i:000}"); Directory.CreateDirectory(folder);
                    tab.ViewModel.Items.Add(new FileSystemItem { Name = Path.GetFileName(folder), FullPath = folder, IsDirectory = true });
                }
            }
            var page = new ExplorerPage(owner); SetField(page, "_cachedWindowSettingsService", service);
            var window = new Window { Content = page, Width = 1400, Height = 700, Left = 40, Top = 40, ShowInTaskbar = false };
            var navigation = navigationEscapeOnly ? HostRenameInNavigation(window) : null;
            var settings = service.GetSettings();
            bool previousSplit = settings.IsSplitPaneEnabled;
            // Navigating to the page restores the split mode from settings.
            if (navigation != null) settings.IsSplitPaneEnabled = split;
            try
            {
                window.Show();
                if (navigation != null) Assert(navigation.ReplaceContent(page), "Navigation hosts the explorer page");
                Pump();
                if (navigation != null)
                    Assert(owner.IsSplitPaneEnabled == split && owner.TabDisplayMode == placement, "Navigation preserves the fixture's pane and tab layout");
                foreach (var tab in tabs) Await(tab.ViewModel.NavigateToDirectoryAsync(paths[tab]));
                Pump();
                Console.WriteLine($"Rename: split={split}, tabs={placement}");
                foreach (var tab in tabs)
                {
                    if (split) owner.ActivePane = ReferenceEquals(tab, tabs[0]) ? 0 : 2;
                    Await(tab.ViewModel.NavigateToDirectoryAsync(paths[tab], forceRefresh: true)); Pump();
                    var grid = Descendants<DataGrid>(page).Single(g => g.IsVisible && ReferenceEquals(g.DataContext, tab));
                    if (navigation != null)
                    {
                        CheckRenameNavigationEscape(window, navigation, page, grid);
                        continue;
                    }
                    if (editingKeysOnly)
                    {
                        CheckRenameEditingEntryPoints(page, window, grid, tab);
                        continue;
                    }
                    Assert(grid.Items.Count == 200, $"Fixture is loaded: {split}/{placement}, rows={grid.Items.Count}, path={tab.ViewModel.CurrentPath}, expected={paths[tab]}");
                    if (newFolderOnly)
                    {
                        CheckNewFolderRename(page, window, tab, grid);
                        continue;
                    }
                    if (Environment.GetCommandLineArgs().Contains("--rename-pending-input-only"))
                    {
                        CheckRenameFollowedByDown(page, grid);
                        CheckRenameDuringRefresh(page, tab, grid);
                        foreach (bool click in new[] { false, true })
                            CheckInputWhileRenameFinishes(page, tab, grid, click);
                        continue;
                    }
                    foreach (bool change in new[] { true, false })
                    {
                        window.Activate();
                        var item = (FileSystemItem)grid.Items[190];
                        string oldPath = item.FullPath;
                        // Reproduce a creation/refresh restoration queued before
                        // the new rename transaction owns selection and focus.
                        grid.SelectedItem = grid.Items[0];
                        tab.ViewModel.RefreshItemView();
                        grid.SelectedItem = item;
                        typeof(ExplorerPage).GetMethod("StartRename", BindingFlags.Instance | BindingFlags.NonPublic,
                            null, [typeof(DataGrid), typeof(FileSystemItem)], null)!.Invoke(page, [grid, item]);
                        Pump(); grid.UpdateLayout(); Pump();
                        var editor = (TextBox)GetField(page, "_renameTextBox")!;
                        Assert(grid.SelectedItems.Count == 1 && ReferenceEquals(grid.SelectedItem, item),
                            "A queued refresh restore cannot replace the inline rename target with the old selection");
                        Keyboard.Focus(editor); Pump();
                        Assert(editor.IsKeyboardFocusWithin, $"Rename fixture owns keyboard focus: {split}/{placement}/{tab.Title}/{change}");
                        Assert(editor != null && ((IEditableCollectionView)grid.ItemsSource).IsEditingItem,
                            "All rename entry points open a tracked view edit");
                        int index = grid.Items.IndexOf(item);
                        string name = change ? "aaa-renamed-" + Guid.NewGuid().ToString("N") : item.Name;
                        editor!.Text = name; Pump();
                        Assert(item.FullPath == oldPath && Directory.Exists(oldPath) && grid.Items.IndexOf(item) == index,
                            "Typing never changes filesystem, model path or sort position");
                        var enter = new KeyEventArgs(Keyboard.PrimaryDevice, PresentationSource.FromVisual(editor)!, 0, Key.Enter)
                            { RoutedEvent = Keyboard.PreviewKeyDownEvent };
                        editor.RaiseEvent(enter);
                        var pending = (Task)GetField(page, "_pendingGridRename")!;
                        Assert(pending != null && enter.Handled, "Enter starts the common asynchronous commit");
                        Await(pending!);
                        if (Environment.GetCommandLineArgs().Contains("--split-top"))
                            Console.WriteLine($"COMPLETED focus={Keyboard.FocusedElement?.GetType().Name}, visible={grid.IsVisible}");
                        Pump();
                        string expected = Path.Combine(Path.GetDirectoryName(oldPath)!, name);
                        Assert(Directory.Exists(expected) && item.FullPath == expected && item.Name == name,
                            "Enter commits the native rename before publishing its path");
                        if (change) Assert(grid.Items.IndexOf(item) < index,
                            "Rename completion moves the source item into sort order before restoring keyboard focus");
                        Assert(!((IEditableCollectionView)grid.ItemsSource).IsEditingItem && GetField(page, "_renameTextBox") == null &&
                            !(bool)GetField(page, "_isRenaming")! && !(bool)GetField(page, "_isCommittingRename")!, "Commit closes both edit states");
                        Assert(ReferenceEquals(grid.SelectedItem, item) && ReferenceEquals(grid.CurrentCell.Item, item) &&
                            grid.IsKeyboardFocusWithin && Keyboard.FocusedElement is DataGridCell,
                            $"Sorted item retains selection, currency and keyboard focus: split={split}, tabs={placement}, pane={tab.Title}, change={change}, selected={ReferenceEquals(grid.SelectedItem, item)}, current={ReferenceEquals(grid.CurrentCell.Item, item)}, within={grid.IsKeyboardFocusWithin}, focus={Keyboard.FocusedElement?.GetType().Name}, active={window.IsActive}, visible={grid.IsVisible}");
                        if (change) Assert(!Directory.Exists(oldPath), "Old filesystem name is gone at commit completion");
                        // Repeated commit requests must refer to the same completed operation.
                        var duplicate = (Task)typeof(ExplorerPage).GetMethod("CommitDataGridRenameAsync", BindingFlags.Instance | BindingFlags.NonPublic)!.Invoke(page, [false])!;
                        Assert(ReferenceEquals(duplicate, pending), "Enter/LostFocus cannot execute native rename twice");
                        var focusedCell = (DataGridCell)Keyboard.FocusedElement!;
                        var open = new KeyEventArgs(Keyboard.PrimaryDevice, PresentationSource.FromVisual(focusedCell)!, 0, Key.Enter)
                            { RoutedEvent = Keyboard.PreviewKeyDownEvent };
                        focusedCell.RaiseEvent(open);
                        Await((Task)typeof(ExplorerViewModel).GetField("_activeNavigationTask", BindingFlags.Instance | BindingFlags.NonPublic)!.GetValue(tab.ViewModel)!); Pump();
                        Assert(open.Handled && tab.ViewModel.CurrentPath == expected, "Second Enter opens the renamed/unchanged folder");
                        Await(tab.ViewModel.NavigateToDirectoryAsync(paths[tab])); Pump();
                    }
                    CheckGroupedRenameEnter(page, tab, grid, enterWhilePending: false);
                    CheckGroupedRenameEnter(page, tab, grid, enterWhilePending: true);
                    CheckRenameFollowedByDown(page, grid);
                    // Drain the watcher from the preceding successful rename.
                    // The unchanged edit below should only measure its own work.
                    tab.ViewModel.CleanupFileSystemWatcher();
                    CheckRenameItemClick(page, grid, change: false);
                    CheckRenameItemClick(page, grid, change: true);
                    // Escape must discard text and leave the real path intact.
                    var cancelItem = (FileSystemItem)grid.Items[190];
                    grid.SelectedItem = cancelItem;
                    string cancelPath = cancelItem.FullPath;
                    typeof(ExplorerPage).GetMethod("StartRename", BindingFlags.Instance | BindingFlags.NonPublic,
                        null, [typeof(DataGrid), typeof(FileSystemItem)], null)!.Invoke(page, [grid, cancelItem]);
                    Pump(); ((TextBox)GetField(page, "_renameTextBox")!).Text = "must-not-exist";
                    Invoke(page, "CancelRename"); Pump();
                    Assert(cancelItem.FullPath == cancelPath && Directory.Exists(cancelPath) &&
                        !((IEditableCollectionView)grid.ItemsSource).IsEditingItem, "Escape cancels without a filesystem rename");
                    CheckLockedRenameCancellation(page, window, grid, cancelItem);
                    // Exercise the captured-target continuation and sort deferral,
                    // independently of physical mouse input.
                    foreach (int column in new[] { 0 })
                    {
                        var target = (FileSystemItem)grid.Items[190];
                        int originalIndex = grid.Items.IndexOf(target);
                        grid.SelectedItem = target;
                        typeof(ExplorerPage).GetMethod("StartRename", BindingFlags.Instance | BindingFlags.NonPublic,
                            null, [typeof(DataGrid), typeof(FileSystemItem)], null)!.Invoke(page, [grid, target]);
                        Pump();
                        ((TextBox)GetField(page, "_renameTextBox")!).Text = "aaa-context-" + Guid.NewGuid().ToString("N");
                        var clipboard = typeof(FilesContextMenuWrapper).GetProperty("CopyPathsToClipboard", BindingFlags.Static | BindingFlags.NonPublic)!;
                        var previous = clipboard.GetValue(null);
                        string? copied = null;
                        clipboard.SetValue(null, (Action<string>)(text => copied = text));
                        ContextMenu? menu = null;
                        try
                        {
                            var task = (Task)typeof(ExplorerPage).GetMethod("CompleteGridRenameRightClickAsync", BindingFlags.Instance | BindingFlags.NonPublic)!
                                .Invoke(page, [grid, tab, target, column, window, window.PointToScreen(new Point(100, 100))])!;
                            Await(task); Pump();
                            menu = (ContextMenu?)typeof(FilesContextMenuWrapper).GetField("_currentContextMenu", BindingFlags.Static | BindingFlags.NonPublic)!.GetValue(null);
                            if (column >= 1)
                                menu = PresentationSource.CurrentSources.OfType<System.Windows.Interop.HwndSource>()
                                    .Where(s => s.RootVisual != null).SelectMany(s => Descendants<ContextMenu>(s.RootVisual!))
                                    .SingleOrDefault(candidate => candidate.IsOpen);
                            Assert(menu?.IsOpen == true, $"Captured right click opens a menu after rename: column={column}, menu={menu != null}, loaded={grid.IsLoaded}, target={grid.Items.Contains(target)}, showing={GetField(page, "_isShowingContextMenu")}");
                            Assert(Directory.Exists(target.FullPath) && target.Name.StartsWith("aaa-context-"),
                                "Right click completes the filesystem rename before showing the menu");
                            Assert(grid.Items.IndexOf(target) == originalIndex,
                                "The right-click target stays in its original position while its menu is open");
                            tab.ViewModel.RefreshItemView(); Pump();
                            Assert(grid.Items.IndexOf(target) == originalIndex,
                                "Refresh requests cannot move a target during its context menu");
                            if (column == 0)
                            {
                                var copy = menu!.Items.OfType<MenuItem>().Single(entry => entry.Uid == "BuiltIn.CopyPath");
                                copy.RaiseEvent(new RoutedEventArgs(MenuItem.ClickEvent, copy));
                                if (copy.Command?.CanExecute(copy.CommandParameter) == true) copy.Command.Execute(copy.CommandParameter);
                                Assert(copied == target.FullPath && Directory.Exists(copied), "Menu commands target the renamed identity, never the recycled row or old path");
                                menu.IsOpen = false; Pump();
                                var closedTimeout = DateTime.UtcNow.AddSeconds(5);
                                while (grid.Items.IndexOf(target) == originalIndex && DateTime.UtcNow < closedTimeout)
                                { Pump(); Thread.Sleep(5); }
                                Pump();
                                Assert(grid.Items.IndexOf(target) < originalIndex && ReferenceEquals(grid.SelectedItem, target),
                                    $"Closing the menu applies the deferred sort and preserves target selection: index={grid.Items.IndexOf(target)}/{originalIndex}, selected={ReferenceEquals(grid.SelectedItem, target)}, pending={typeof(ExplorerViewModel).GetField("_itemsViewRefreshDeferrals", BindingFlags.Instance | BindingFlags.NonPublic)!.GetValue(tab.ViewModel)}");
                            }
                            else Assert(tab.ViewModel.SelectedItem == null, "Non-name right click retains existing background-menu selection semantics");
                        }
                        finally { if (menu != null) menu.IsOpen = false; clipboard.SetValue(null, previous); Pump(); }
                    }

                    // The reported race is also possible AFTER editing: a queued
                    // watcher refresh must not detach an ordinary row popup.
                    var postEditTarget = (FileSystemItem)grid.Items[190];
                    grid.SelectedItem = postEditTarget;
                    grid.ScrollIntoView(postEditTarget); grid.UpdateLayout(); Pump();
                    int resets = 0;
                    var changes = (System.Collections.Specialized.INotifyCollectionChanged)grid.ItemsSource;
                    System.Collections.Specialized.NotifyCollectionChangedEventHandler observeReset = (_, e) =>
                    { if (e.Action == System.Collections.Specialized.NotifyCollectionChangedAction.Reset) resets++; };
                    changes.CollectionChanged += observeReset;
                    ContextMenu? postEditMenu = null;
                    try
                    {
                        tab.ViewModel.BeginRename();
                        try
                        {
                            var batch = (Task<bool>)typeof(ExplorerViewModel).GetMethod("ReplaceItemsInPlaceAsync", BindingFlags.Instance | BindingFlags.NonPublic)!
                                .Invoke(tab.ViewModel, [tab.ViewModel.Items.ToArray(), CancellationToken.None])!;
                            Await(batch); Pump();
                            Assert(resets == 0,
                                "A suspended background batch must not refresh the view from its finally during rename reconciliation");
                        }
                        finally { tab.ViewModel.EndRename(); }
                        Assert(!(bool)GetField(page, "_isRenaming")!, "Ordinary menu fixture is outside inline editing");
                        grid.ScrollIntoView(postEditTarget);
                        grid.UpdateLayout();
                        var row = (DataGridRow)grid.ItemContainerGenerator.ContainerFromItem(postEditTarget);
                        Assert(row != null, "The ordinary context-menu target has a realized row after background work");
                        Invoke(page, "ShowFileContextMenu", postEditTarget.FullPath, window,
                            window.PointToScreen(new Point(100, 100)), row!, tab);
                        Pump();
                        postEditMenu = (ContextMenu?)typeof(FilesContextMenuWrapper).GetField("_currentContextMenu", BindingFlags.Static | BindingFlags.NonPublic)!.GetValue(null);
                        Assert(postEditMenu?.IsOpen == true && ReferenceEquals(postEditMenu.PlacementTarget, grid),
                            "Post-edit right-click menu uses the stable grid, not a virtualized row");
                        tab.ViewModel.RefreshItemView(); tab.ViewModel.RefreshItemView(); Pump();
                        Assert(resets == 0 && postEditMenu!.IsOpen && ReferenceEquals(grid.SelectedItem, postEditTarget),
                            "Queued refreshes keep an ordinary post-edit menu and selection intact");
                        postEditMenu!.IsOpen = false;
                        var deadline = DateTime.UtcNow.AddSeconds(5);
                        while (resets == 0 && DateTime.UtcNow < deadline) { Pump(); Thread.Sleep(5); }
                        Pump();
                        Assert(resets >= 1 && ReferenceEquals(grid.SelectedItem, postEditTarget),
                            "Post-edit menu close resumes pending refreshes and preserves selection");
                    }
                    finally
                    {
                        if (postEditMenu != null) postEditMenu.IsOpen = false;
                        changes.CollectionChanged -= observeReset;
                        Pump();
                    }

                }
            }
            finally
            {
                if (navigation != null) settings.IsSplitPaneEnabled = previousSplit;
                window.Close();
                Pump();
            }
        }
    }

    private static void CheckNewFolderRename(ExplorerPage page, Window window, ExplorerTab tab, DataGrid grid)
    {
        tab.ViewModel.CleanupFileSystemWatcher();
        var menu = new ListViewEmptyAreaContextMenu(currentPath: tab.CurrentPath, explorerViewModel: tab.ViewModel);
        var created = new TaskCompletionSource<string>();
        void OnCreated(object? _, string path) => created.TrySetResult(path);
        tab.ViewModel.NewItemCreated += OnCreated;
        window.Activate();
        try
        {
            Invoke(menu, "NewFolderMenuItem_Click", menu, new RoutedEventArgs());
            Await(created.Task.WaitAsync(TimeSpan.FromSeconds(8)));
            Pump();
        }
        finally { tab.ViewModel.NewItemCreated -= OnCreated; }

        var path = created.Task.Result;
        var folder = tab.ViewModel.Items.Single(item => item.FullPath == path);
        var editor = (TextBox?)GetField(page, "_renameTextBox");
        Assert(Directory.Exists(path) && editor?.IsVisible == true &&
            ReferenceEquals(grid.SelectedItem, folder) && ReferenceEquals(GetField(page, "_renamingTab"), tab),
            $"The new folder menu must start inline rename without watcher delivery: selected={ReferenceEquals(grid.SelectedItem, folder)}, editor={editor?.IsVisible}, tab={ReferenceEquals(GetField(page, "_renamingTab"), tab)}, inGrid={grid.Items.Contains(folder)}, row={grid.ItemContainerGenerator.ContainerFromItem(folder) != null}, edit={((IEditableCollectionView)grid.ItemsSource).IsEditingItem}, focus={Keyboard.FocusedElement?.GetType().Name}.");
        Assert(((IEditableCollectionView)grid.ItemsSource).IsEditingItem, "The new folder uses the tracked DataGrid edit.");

        const string name = "日本語 フォルダー";
        editor!.Text = name;
        var enter = new KeyEventArgs(Keyboard.PrimaryDevice, PresentationSource.FromVisual(editor)!, 0, Key.Enter)
            { RoutedEvent = Keyboard.PreviewKeyDownEvent };
        var service = (FileSystemService)FastExplorer.App.Services.GetService(typeof(FileSystemService))!;
        var updateTags = GetField(service, "_updateMovedTags");
        try
        {
            SetField(service, "_updateMovedTags", (Action<string, string>)((_, _) => { }));
            editor.RaiseEvent(enter);
            Assert(enter.Handled, "Enter commits the new folder name.");
            Await((Task)GetField(page, "_pendingGridRename")!);
        }
        finally { SetField(service, "_updateMovedTags", updateTags); }
        Pump();
        var expected = Path.Combine(tab.CurrentPath, name);
        Assert(!Directory.Exists(path) && Directory.Exists(expected) && folder.FullPath == expected,
            "The edited folder name is published and saved.");
        Assert(ReferenceEquals(grid.SelectedItem, folder) && grid.IsKeyboardFocusWithin,
            "The renamed folder retains selection and keyboard focus.");

        var f5 = new KeyEventArgs(Keyboard.PrimaryDevice, PresentationSource.FromVisual(grid)!, 0, Key.F5)
            { RoutedEvent = Keyboard.PreviewKeyDownEvent };
        grid.RaiseEvent(f5);
        Assert(f5.Handled, "F5 routes through the page after folder rename.");
        Await((Task)typeof(ExplorerViewModel).GetField("_pendingExplicitRefresh", BindingFlags.Instance | BindingFlags.NonPublic)!.GetValue(tab.ViewModel)!);
        Pump();
        Assert(grid.Items.Cast<FileSystemItem>().Count(item => item.FullPath == expected) == 1 &&
            ReferenceEquals(grid.SelectedItem, folder), "F5 retains the renamed and selected row exactly once.");
    }

    private static void CheckGroupedRenameEnter(ExplorerPage page, ExplorerTab tab, DataGrid grid, bool enterWhilePending)
    {
        var model = tab.ViewModel;
        string parent = model.CurrentPath;
        var item = model.Items.First(entry => entry.Name.StartsWith("folder-", StringComparison.Ordinal));
        string name = "zzz-folder-" + Guid.NewGuid().ToString("N");
        model.SetGroupBy("Name");
        model.SearchText = "folder";
        try
        {
            Pump();
            grid.SelectedItem = item;
            FileListDirectionalNavigation.FocusItem(grid, item);
            var inputSource = PresentationSource.FromVisual(grid)!;
            bool Press(Key key)
            {
                var input = new KeyEventArgs(Keyboard.PrimaryDevice, inputSource, 0, key)
                    { RoutedEvent = Keyboard.PreviewKeyDownEvent };
                ((UIElement)Keyboard.FocusedElement!).RaiseEvent(input);
                return input.Handled;
            }

            Assert(Press(Key.F2), "F2 opens the grouped inline editor");
            Pump();
            ((TextBox)GetField(page, "_renameTextBox")!).Text = name;
            Assert(Press(Key.Enter) && model.CurrentPath == parent, "The first Enter only confirms the grouped rename");
            var pending = (Task)GetField(page, "_pendingGridRename")!;
            if (enterWhilePending)
            {
                Assert(!pending.IsCompleted && Press(Key.Enter), "A second Enter during confirmation is accepted once");
                Await(pending); Pump();
            }
            else
            {
                Await(pending); Pump();
                Assert(ReferenceEquals(grid.SelectedItem, item) && ReferenceEquals(model.SelectedItem, item) &&
                    ReferenceEquals(grid.CurrentItem, item) && ReferenceEquals(grid.CurrentCell.Item, item) &&
                    Keyboard.FocusedElement is DataGridCell && grid.IsKeyboardFocusWithin &&
                    !((IEditableCollectionView)grid.ItemsSource).IsEditingItem,
                    $"Group migration must keep {item.Name} selected and focused. " +
                    $"Grid={(grid.SelectedItem as FileSystemItem)?.Name}, model={model.SelectedItem?.Name}, " +
                    $"current={(grid.CurrentItem as FileSystemItem)?.Name}, cell={(grid.CurrentCell.Item as FileSystemItem)?.Name}, " +
                    $"focus={Keyboard.FocusedElement?.GetType().Name}, in grid={grid.IsKeyboardFocusWithin}, " +
                    $"editing={((IEditableCollectionView)grid.ItemsSource).IsEditingItem}");
                Assert(Press(Key.Enter), "The second Enter opens the grouped item through normal input routing");
            }

            Await((Task)typeof(ExplorerViewModel).GetField("_activeNavigationTask", BindingFlags.Instance | BindingFlags.NonPublic)!.GetValue(model)!);
            Pump();
            Assert(model.CurrentPath == Path.Combine(parent, name), "The second Enter opens the renamed folder");
        }
        finally
        {
            model.SearchText = string.Empty;
            model.SetGroupBy("None");
            Await(model.NavigateToDirectoryAsync(parent)); Pump();
        }
    }

    private static void CheckRenameDuringRefresh(ExplorerPage page, ExplorerTab tab, DataGrid grid)
    {
        var parent = tab.CurrentPath;
        var directory = Path.Combine(parent, "rename-during-refresh");
        Directory.CreateDirectory(directory);
        for (int i = 1; i <= 20; i++)
            File.WriteAllText(Path.Combine(directory, $"{i:000}.txt"), "");
        Await(tab.ViewModel.NavigateToDirectoryAsync(directory));
        Pump();
        var model = (RenameTestModel)tab.ViewModel;
        var source = model.Items.Single(item => item.Name == "011.txt");
        var oldPath = source.FullPath;
        var captured = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var resume = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        model.BeforeListingPublished = items =>
        {
            if (!items.Any(item => item.FullPath == oldPath)) return Task.CompletedTask;
            captured.TrySetResult();
            return resume.Task;
        };
        var refresh = model.Refresh(showProgressRing: false);
        try
        {
            Await(captured.Task.WaitAsync(TimeSpan.FromSeconds(10)));
            grid.SelectedItem = source;
            FileListDirectionalNavigation.FocusItem(grid, source);
            var presentation = PresentationSource.FromVisual(grid)!;
            void Press(Key key)
            {
                var focused = (UIElement)Keyboard.FocusedElement;
                var args = new KeyEventArgs(Keyboard.PrimaryDevice, presentation, 0, key)
                    { RoutedEvent = Keyboard.PreviewKeyDownEvent };
                focused.RaiseEvent(args);
                if (!args.Handled)
                {
                    args.RoutedEvent = Keyboard.KeyDownEvent;
                    focused.RaiseEvent(args);
                }
            }
            Press(Key.F2);
            Pump();
            ((TextBox)GetField(page, "_renameTextBox")!).Text = "011aaa.txt";
            Press(Key.Enter);
            Await(((Task)GetField(page, "_pendingGridRename")!).WaitAsync(TimeSpan.FromSeconds(10)));
            Pump();
            var next = grid.Items[grid.Items.IndexOf(source) + 1];
            Press(Key.Down);
            Assert(ReferenceEquals(grid.CurrentCell.Item, next), "Down starts at the renamed row while the earlier listing is held");
            var alternateList = Descendants<ListView>(page).Single(list => ReferenceEquals(list.DataContext, tab) && !list.IsVisible);
            alternateList.SetCurrentValue(Selector.SelectedItemProperty, source);
            Assert(ReferenceEquals(model.SelectedItem, next) && ReferenceEquals(grid.SelectedItem, next),
                "The hidden view cannot replace the active grid selection");
            resume.TrySetResult();
            Await(refresh.WaitAsync(TimeSpan.FromSeconds(10)));
            Pump();
            Assert(model.Items.Contains(source) && model.Items.All(item => item.FullPath != oldPath) &&
                ReferenceEquals(grid.CurrentCell.Item, next),
                "A listing captured before 011.txt was renamed cannot replace the renamed row or move the cursor");
        }
        finally
        {
            model.BeforeListingPublished = null;
            resume.TrySetResult();
        }
        Await(model.NavigateToDirectoryAsync(parent));
        Pump();
    }

    private static void CheckInputWhileRenameFinishes(ExplorerPage page, ExplorerTab tab, DataGrid grid, bool click)
    {
        var directory = Path.Combine(tab.CurrentPath, click ? "rename-with-mouse" : "rename-with-keyboard");
        Directory.CreateDirectory(directory);
        var oldPath = Path.Combine(directory, "abc.txt");
        var nextPath = Path.Combine(directory, "def.txt");
        var newPath = Path.Combine(directory, click ? "abc-edited.txt" : "zzz-edited.txt");
        File.WriteAllText(oldPath, "");
        File.WriteAllText(nextPath, "");
        var lastPath = Path.Combine(directory, "ghi.txt");
        File.WriteAllText(lastPath, "");
        var parent = tab.CurrentPath;
        Await(tab.ViewModel.NavigateToDirectoryAsync(directory));
        Pump();
        var source = (FileSystemItem)grid.Items[0];
        var next = (FileSystemItem)grid.Items[1];
        Assert(source.FullPath == oldPath && next.FullPath == nextPath, "Two adjacent files are loaded");
        grid.SelectedItem = source;
        FileListDirectionalNavigation.FocusItem(grid, source);
        var presentation = PresentationSource.FromVisual(grid)!;
        void Press(Key key)
        {
            var focused = (UIElement)Keyboard.FocusedElement;
            var preview = new KeyEventArgs(Keyboard.PrimaryDevice, presentation, 0, key)
                { RoutedEvent = Keyboard.PreviewKeyDownEvent };
            focused.RaiseEvent(preview);
            if (!preview.Handled && Keyboard.FocusedElement is Window)
                preview.Handled = FileListDirectionalNavigation.RecoverFromWindow(grid, preview);
            if (!preview.Handled)
                focused.RaiseEvent(new KeyEventArgs(Keyboard.PrimaryDevice, presentation, 0, key)
                    { RoutedEvent = Keyboard.KeyDownEvent });
        }

        Press(Key.F2);
        Pump();
        var editor = (TextBox)GetField(page, "_renameTextBox")!;
        Assert(editor.IsKeyboardFocused, "F2 focuses the filename editor");
        editor.Text = Path.GetFileName(newPath);

        // Pause the worker after the physical rename, before the UI receives
        // its result, so the edit completion and watcher refresh can overlap input.
        var fs = (FileSystemService)FastExplorer.App.Services.GetService(typeof(FileSystemService))!;
        var updateTags = GetField(fs, "_updateMovedTags");
        var renamedOnDisk = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        using var release = new ManualResetEventSlim();
        Task? commit = null;
        SetField(fs, "_updateMovedTags", (Action<string, string>)((_, _) =>
        {
            renamedOnDisk.TrySetResult();
            release.Wait(TimeSpan.FromSeconds(15));
        }));
        try
        {
            Press(Key.Enter);
            commit = (Task)GetField(page, "_pendingGridRename")!;
            if (!click)
            {
                // This host uses a plain Window. Invoke the production host
                // handler before the dispatcher has a chance to close the editor.
                var host = Window.GetWindow(grid)!;
                FocusManager.SetFocusedElement(host, host);
                Keyboard.Focus(host);
                Assert(Keyboard.FocusedElement == host, "The edit handoff temporarily leaves focus on the window");
                var down = new KeyEventArgs(Keyboard.PrimaryDevice, presentation, 0, Key.Down)
                    { RoutedEvent = Keyboard.PreviewKeyDownEvent };
                Invoke(page, "HostWindow_PreviewKeyDown", host, down);
                Assert(down.Handled && !((IEditableCollectionView)grid.ItemsSource).IsEditingItem &&
                    ReferenceEquals(grid.CurrentCell.Item, next) && ReferenceEquals(grid.SelectedItem, next),
                    "The first Down closes the editor and advances one row before the handler returns");
            }
            Await(renamedOnDisk.Task.WaitAsync(TimeSpan.FromSeconds(10)));
            var sourceRow = (DataGridRow)grid.ItemContainerGenerator.ContainerFromItem(source);
            Assert(Descendants<TextBlock>(sourceRow).Any(text => text.Text == Path.GetFileName(newPath)) &&
                source.Name == Path.GetFileName(oldPath) && source.FullPath == oldPath,
                "The submitted filename stays visible immediately after Enter while the model retains the confirmed path");
            var watcherProbe = Path.Combine(directory, "watcher.txt");
            File.WriteAllText(watcherProbe, "");
            if (click)
            {
                var row = (DataGridRow)grid.ItemContainerGenerator.ContainerFromItem(next);
                var cell = Descendants<DataGridCell>(row).Single(c => c.Column.SortMemberPath == "Name");
                cell.RaiseEvent(new MouseButtonEventArgs(Mouse.PrimaryDevice, 0, MouseButton.Left)
                    { RoutedEvent = Mouse.PreviewMouseDownEvent });
                cell.RaiseEvent(new MouseButtonEventArgs(Mouse.PrimaryDevice, 0, MouseButton.Left)
                    { RoutedEvent = Mouse.MouseDownEvent });
                cell.RaiseEvent(new MouseButtonEventArgs(Mouse.PrimaryDevice, 0, MouseButton.Left)
                    { RoutedEvent = Mouse.PreviewMouseUpEvent });
            }
            Pump();
            Assert(!commit.IsCompleted && ReferenceEquals(grid.SelectedItem, next) &&
                Keyboard.FocusedElement is DataGridCell moved && ReferenceEquals(moved.DataContext, next),
                $"The {(click ? "click" : "Down key")} moves focus to def.txt while the rename result is pending");

            Press(Key.F2);
            release.Set();
            Await(commit.WaitAsync(TimeSpan.FromSeconds(10)));
            Assert(source.FullPath == newPath && grid.Items.IndexOf(source) == 0,
                "Rename completion publishes the path without moving rows under ongoing arrow navigation");
            Pump();
            Assert(ReferenceEquals(GetField(page, "_renamingItem"), next), "F2 pressed during the prior commit opens def.txt");
            Press(Key.Escape);
            Pump();
            if (click)
            {
                Press(Key.Up);
                Press(Key.Down);
            }
            Assert(ReferenceEquals(grid.CurrentCell.Item, next), "Repeated arrows establish def.txt before the refresh");
            DispatcherOperation? navigation = null;
            FileSystemItem? finalItem = null;
            void ObserveRefresh(object? sender, EventArgs e)
            {
                if (!tab.ViewModel.Items.Any(i => i.FullPath == watcherProbe) ||
                    finalItem != null) return;
                var last = tab.ViewModel.Items.Single(i => i.FullPath == lastPath);
                finalItem = last;
                navigation = grid.Dispatcher.InvokeAsync(() =>
                {
                    // WPF can temporarily move focus to the window after a reset.
                    // Its arrow recovery bypasses the list's preview input route.
                    var window = Window.GetWindow(grid)!;
                    grid.UpdateLayout();
                    FocusManager.SetFocusedElement(window, window);
                    Keyboard.Focus(window);
                    Assert(Keyboard.FocusedElement == window, "The refresh input starts at the window");
                    Press(Key.Down);
                    Assert(ReferenceEquals(grid.CurrentCell.Item, last),
                        $"The arrow moves from def.txt to the new row during refresh (actual={((FileSystemItem?)grid.CurrentCell.Item)?.Name})");
                    Assert(ReferenceEquals(grid.SelectedItem, last), $"The arrow selects ghi.txt (actual={(grid.SelectedItem as FileSystemItem)?.Name})");
                }, DispatcherPriority.Input);
            }
            tab.ViewModel.ItemsViewRefreshed += ObserveRefresh;
            try
            {
                Await(tab.ViewModel.Refresh().WaitAsync(TimeSpan.FromSeconds(10)));
                Assert(navigation != null, "The refresh publishes the new file and queues arrow navigation");
                Await(navigation!.Task);
                Pump();
            }
            finally { tab.ViewModel.ItemsViewRefreshed -= ObserveRefresh; }
            Assert(source.FullPath == newPath && File.Exists(newPath), "The finished rename is reflected in the list");
            if (!click)
                Assert(grid.Items.IndexOf(source) > grid.Items.IndexOf(next), "The deferred refresh applies the new filename order");
            Assert(finalItem != null && ReferenceEquals(grid.SelectedItem, finalItem) && ReferenceEquals(grid.CurrentCell.Item, finalItem) &&
                Keyboard.FocusedElement is DataGridCell focused && ReferenceEquals(focused.DataContext, finalItem),
                $"The watcher refresh preserves the latest row reached by repeated arrow navigation " +
                $"(selected={(grid.SelectedItem as FileSystemItem)?.Name}, current={(grid.CurrentCell.Item as FileSystemItem)?.Name}, " +
                $"focus={Keyboard.FocusedElement?.GetType().Name}/{((Keyboard.FocusedElement as FrameworkElement)?.DataContext as FileSystemItem)?.Name})");

            var rowBefore = grid.ItemContainerGenerator.ContainerFromItem(finalItem);
            var cellBefore = Keyboard.FocusedElement;
            var viewChanges = (System.Collections.Specialized.INotifyCollectionChanged)grid.ItemsSource;
            var updated = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
            var externalPath = Path.Combine(directory, "zz-external.txt");
            int resets = 0;
            void ObserveWatcher(object? sender, System.Collections.Specialized.NotifyCollectionChangedEventArgs e)
            {
                if (e.Action == System.Collections.Specialized.NotifyCollectionChangedAction.Reset &&
                    grid.Items.OfType<FileSystemItem>().Any(i => i.FullPath == externalPath)) resets++;
                if (grid.Items.OfType<FileSystemItem>().Any(i => i.FullPath == externalPath)) updated.TrySetResult();
            }
            viewChanges.CollectionChanged += ObserveWatcher;
            try
            {
                var repeat = new DispatcherTimer(DispatcherPriority.Input) { Interval = TimeSpan.FromMilliseconds(50) };
                repeat.Tick += (_, _) => tab.ViewModel.RecordFileListArrowInput();
                tab.ViewModel.RecordFileListArrowInput();
                repeat.Start();
                try
                {
                    File.WriteAllText(externalPath, "");
                    FileOperationChanges.Notify(externalPath);
                    Await(Task.Delay(350));
                    Assert(!updated.Task.IsCompleted && ReferenceEquals(Keyboard.FocusedElement, cellBefore),
                        "Explicit file operation notifications wait while arrows are repeating");
                }
                finally { repeat.Stop(); }
                Await(updated.Task.WaitAsync(TimeSpan.FromSeconds(10)));
                Await(((Task)typeof(ExplorerViewModel).GetField("_pendingExplicitRefresh", BindingFlags.Instance | BindingFlags.NonPublic)!
                    .GetValue(tab.ViewModel)!).WaitAsync(TimeSpan.FromSeconds(10)));
                Pump();
                Assert(resets == 0 && rowBefore != null &&
                    ReferenceEquals(grid.ItemContainerGenerator.ContainerFromItem(finalItem), rowBefore) &&
                    ReferenceEquals(Keyboard.FocusedElement, cellBefore),
                    $"Automatic refresh adds external changes without rebuilding the focused row (resets={resets}, " +
                    $"sameRow={ReferenceEquals(grid.ItemContainerGenerator.ContainerFromItem(finalItem), rowBefore)}, " +
                    $"focus={Keyboard.FocusedElement?.GetType().Name}, selected={(grid.SelectedItem as FileSystemItem)?.Name})");
            }
            finally { viewChanges.CollectionChanged -= ObserveWatcher; }
        }
        finally
        {
            release.Set();
            if (commit != null) Await(commit.WaitAsync(TimeSpan.FromSeconds(10)));
            SetField(fs, "_updateMovedTags", updateTags);
        }
        Await(tab.ViewModel.NavigateToDirectoryAsync(parent));
        Pump();
    }

    private static void CheckRenameFollowedByDown(ExplorerPage page, DataGrid grid)
    {
        var source = (FileSystemItem)grid.Items[10];
        grid.SelectedItem = source;
        FileListDirectionalNavigation.FocusItem(grid, source);
        var f2 = new KeyEventArgs(Keyboard.PrimaryDevice, PresentationSource.FromVisual(grid)!, 0, Key.F2)
            { RoutedEvent = Keyboard.PreviewKeyDownEvent };
        ((UIElement)Keyboard.FocusedElement).RaiseEvent(f2);
        Pump();
        var editor = (TextBox)GetField(page, "_renameTextBox")!;
        Assert(f2.Handled && editor.IsKeyboardFocused, "F2 opens the focused row's editor");
        editor.Text = source.Name + "-renamed";

        FileSystemItem? next = null;
        string originalPath = source.FullPath;
        int resets = 0;
        var view = (System.Collections.Specialized.INotifyCollectionChanged)grid.ItemsSource;
        void CountReset(object? sender, System.Collections.Specialized.NotifyCollectionChangedEventArgs e)
        {
            if (e.Action == System.Collections.Specialized.NotifyCollectionChangedAction.Reset) resets++;
        }
        void QueueDown(object? sender, PropertyChangedEventArgs e)
        {
            if (e.PropertyName != string.Empty || source.FullPath == originalPath || next != null) return;
            source.PropertyChanged -= QueueDown;
            // Start as soon as the confirmed name is published. Queue each
            // key separately so layout and other dispatcher work can interleave.
            _ = WalkDownAsync();
        }
        async Task WalkDownAsync()
        {
            var start = grid.Items.IndexOf(source);
            for (int step = 1; step <= 6; step++)
            {
                await Dispatcher.Yield(DispatcherPriority.Input);
                if (step == 1) start = grid.Items.IndexOf(source);
                var previousGrid = GetField(page, "_cachedSinglePaneDataGrid");
                // A cell-to-cell move must not invalidate all pane caches or
                // schedule a full repaint of the split view on each arrow.
                SetField(page, "_cachedSinglePaneDataGrid", grid);
                var expected = (FileSystemItem)grid.Items[start + step];
                if (Keyboard.FocusedElement is not UIElement focused) return;
                var down = new KeyEventArgs(Keyboard.PrimaryDevice, PresentationSource.FromVisual(grid)!, 0, Key.Down)
                    { RoutedEvent = Keyboard.PreviewKeyDownEvent };
                focused.RaiseEvent(down);
                if (!down.Handled && Keyboard.FocusedElement is Window)
                    down.Handled = FileListDirectionalNavigation.RecoverFromWindow(grid, down);
                if (!down.Handled)
                {
                    down.RoutedEvent = Keyboard.KeyDownEvent;
                    focused.RaiseEvent(down);
                }
                bool paneCachePreserved = ReferenceEquals(GetField(page, "_cachedSinglePaneDataGrid"), grid);
                SetField(page, "_cachedSinglePaneDataGrid", previousGrid);
                if (!paneCachePreserved) return;
                if (!ReferenceEquals(grid.CurrentCell.Item, expected)) return;
                next = expected;
            }
        }

        source.PropertyChanged += QueueDown;
        view.CollectionChanged += CountReset;
        try
        {
            editor.RaiseEvent(new KeyEventArgs(Keyboard.PrimaryDevice, PresentationSource.FromVisual(editor)!, 0, Key.Enter)
                { RoutedEvent = Keyboard.PreviewKeyDownEvent });
            Await((Task)GetField(page, "_pendingGridRename")!);
        }
        finally
        {
            source.PropertyChanged -= QueueDown;
            view.CollectionChanged -= CountReset;
        }
        Pump();
        Assert(resets == 0, "Publishing the rename in an unfiltered view keeps the existing row containers");
        Assert(next == grid.Items[grid.Items.IndexOf(source) + 6], "Six Down presses move exactly six rows after rename");
        Assert(Directory.Exists(source.FullPath) && source.Name.EndsWith("-renamed", StringComparison.Ordinal),
            "Enter applies the rename before the next edit");
        Assert(next != null && ReferenceEquals(grid.SelectedItem, next) &&
            ReferenceEquals(grid.CurrentCell.Item, next) && Keyboard.FocusedElement is DataGridCell cell &&
            ReferenceEquals(cell.DataContext, next), $"Down immediately after Enter keeps focus and selection on the next row " +
            $"(expected={next?.Name}, selected={(grid.SelectedItem as FileSystemItem)?.Name}, " +
            $"current={(grid.CurrentCell.Item as FileSystemItem)?.Name}, focus={Keyboard.FocusedElement?.GetType().Name})");

        ((UIElement)Keyboard.FocusedElement!).RaiseEvent(new KeyEventArgs(Keyboard.PrimaryDevice,
            PresentationSource.FromVisual(grid)!, 0, Key.F2) { RoutedEvent = Keyboard.PreviewKeyDownEvent });
        Pump();
        Assert(ReferenceEquals(GetField(page, "_renamingItem"), next), "The next F2 edits the row reached by Down");
        Invoke(page, "CancelRename");
        Pump();
    }

    private static void CheckRenameItemClick(ExplorerPage page, DataGrid grid, bool change)
    {
        var source = (FileSystemItem)grid.Items[185];
        var target = (FileSystemItem)grid.Items[186];
        var oldPath = source.FullPath;
        grid.SelectedItem = source;
        typeof(ExplorerPage).GetMethod("StartRename", BindingFlags.Instance | BindingFlags.NonPublic,
            null, [typeof(DataGrid), typeof(FileSystemItem)], null)!.Invoke(page, [grid, source]);
        Pump();
        var editor = (TextBox)GetField(page, "_renameTextBox")!;
        var draft = change ? "aaa-click-" + Guid.NewGuid().ToString("N") : source.Name;
        editor.Text = draft;
        grid.ScrollIntoView(target); grid.UpdateLayout();
        var row = (DataGridRow)grid.ItemContainerGenerator.ContainerFromItem(target);
        var cell = Descendants<DataGridCell>(row).Single(c => c.Column.SortMemberPath == "Name");

        var preview = new MouseButtonEventArgs(Mouse.PrimaryDevice, 0, MouseButton.Left)
            { RoutedEvent = Mouse.PreviewMouseDownEvent };
        cell.RaiseEvent(preview);
        var commit = (Task?)GetField(page, "_pendingGridRename");
        Assert(!preview.Handled && !((IEditableCollectionView)grid.ItemsSource).IsEditingItem &&
            commit is { IsCompleted: false } && Directory.Exists(oldPath),
            "The click closes the editor and reaches the target before native rename");
        cell.RaiseEvent(new MouseButtonEventArgs(Mouse.PrimaryDevice, 0, MouseButton.Left)
            { RoutedEvent = Mouse.MouseDownEvent });
        Assert(ReferenceEquals(grid.SelectedItem, target) && cell.IsKeyboardFocused,
            "The original click selects and focuses the other row before rename completion");
        cell.RaiseEvent(new MouseButtonEventArgs(Mouse.PrimaryDevice, 0, MouseButton.Left)
            { RoutedEvent = Mouse.PreviewMouseUpEvent });
        Assert(GetField(page, "_renameDelayTimer") == null, "The selection click does not also start editing");
        int resets = 0;
        var itemsView = (System.Collections.Specialized.INotifyCollectionChanged)grid.ItemsSource;
        void CountReset(object? sender, System.Collections.Specialized.NotifyCollectionChangedEventArgs e)
        {
            if (e.Action == System.Collections.Specialized.NotifyCollectionChangedAction.Reset) resets++;
        }
        itemsView.CollectionChanged += CountReset;
        try { Await(commit!); Pump(); }
        finally { itemsView.CollectionChanged -= CountReset; }
        if (!change)
        {
            Assert(resets == 0, $"Closing an unchanged editor on another row keeps the view stable (resets={resets})");
            Assert(ReferenceEquals(grid.ItemContainerGenerator.ContainerFromItem(target), row) && cell.IsKeyboardFocused,
                "The clicked row and cell retain their visual identity and focus");
        }
        Assert(source.Name == draft && Directory.Exists(source.FullPath) && Directory.Exists(oldPath) == !change,
            "Clicking another item commits the pending filesystem rename");
        Assert(ReferenceEquals(grid.SelectedItem, target) && ReferenceEquals(grid.CurrentCell.Item, target) &&
            grid.IsKeyboardFocusWithin && Keyboard.FocusedElement is DataGridCell,
            "Rename completion and sorting preserve the clicked row's selection and focus");

        var selectedRow = (DataGridRow)grid.ItemContainerGenerator.ContainerFromItem(target);
        var selectedCell = Descendants<DataGridCell>(selectedRow).Single(c => c.Column.SortMemberPath == "Name");
        SetField(page, "_renameCompletedTime", DateTime.Now);
        var secondPress = new MouseButtonEventArgs(Mouse.PrimaryDevice, 0, MouseButton.Left)
            { RoutedEvent = Mouse.PreviewMouseDownEvent };
        typeof(MouseButtonEventArgs).GetProperty(nameof(MouseButtonEventArgs.ClickCount))!.SetValue(secondPress, 1);
        selectedCell.RaiseEvent(secondPress);
        bool hadCandidate = (bool)GetField(page, "_renameCandidate")!;
        bool suppressMouseUp = (bool)GetField(page, "_suppressDelayedRenameOnMouseUp")!;
        selectedCell.RaiseEvent(new MouseButtonEventArgs(Mouse.PrimaryDevice, 0, MouseButton.Left)
            { RoutedEvent = Mouse.PreviewMouseUpEvent });
        Assert(GetField(page, "_renameDelayTimer") is DispatcherTimer { IsEnabled: true },
            $"A separate click on the selected name schedules rename just after the previous edit " +
            $"(candidate={hadCandidate}, handled={secondPress.Handled}, suppress release={suppressMouseUp})");
        var deadline = DateTime.UtcNow.AddSeconds(5);
        while (!(bool)GetField(page, "_isRenaming")! && DateTime.UtcNow < deadline)
        { Pump(); Thread.Sleep(5); }
        Pump();
        Assert((bool)GetField(page, "_isRenaming")! && ReferenceEquals(GetField(page, "_renamingItem"), target) &&
            Keyboard.FocusedElement is TextBox { IsKeyboardFocused: true },
            "The second click opens the selected item's editor");
        Invoke(page, "CancelRename"); Pump();
    }

    private static void CheckLockedRenameCancellation(ExplorerPage page, Window window, DataGrid grid, FileSystemItem item)
    {
        var source = item.FullPath;
        var originalName = item.Name;
        var draft = "must-not-be-displayed-" + Guid.NewGuid().ToString("N");
        using var held = File.Create(Path.Combine(source, "open-child.txt"));
        typeof(ExplorerPage).GetMethod("StartRename", BindingFlags.Instance | BindingFlags.NonPublic,
            null, [typeof(DataGrid), typeof(FileSystemItem)], null)!.Invoke(page, [grid, item]);
        Pump();
        var editor = (TextBox)GetField(page, "_renameTextBox")!;
        Keyboard.Focus(editor);
        editor.Text = draft;

        bool originalDuringDialog = false;
        var timer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(25) };
        timer.Tick += (_, _) =>
        {
            var dialog = Application.Current.Windows.OfType<Wpf.Ui.Controls.MessageBox>()
                .FirstOrDefault(w => w.IsVisible && w.Owner == window);
            if (dialog == null) return;
            originalDuringDialog = item.Name == originalName && item.VisibleName == originalName &&
                !((IEditableCollectionView)grid.ItemsSource).IsEditingItem;
            ((Window)dialog).Close();
        };
        timer.Start();
        try
        {
            var enter = new KeyEventArgs(Keyboard.PrimaryDevice, PresentationSource.FromVisual(editor)!, 0, Key.Enter)
                { RoutedEvent = Keyboard.PreviewKeyDownEvent };
            editor.RaiseEvent(enter);
            Await((Task)GetField(page, "_pendingGridRename")!);
            Pump();
        }
        finally { timer.Stop(); }
        Assert(originalDuringDialog && item.Name == originalName && item.FullPath == source &&
            Directory.Exists(source) && !Directory.Exists(Path.Combine(Path.GetDirectoryName(source)!, draft)),
            "The error dialog and cancellation must leave the grid and disk on the original name");
        Assert(ReferenceEquals(grid.SelectedItem, item) && ReferenceEquals(grid.CurrentCell.Item, item) &&
            grid.IsKeyboardFocusWithin && Keyboard.FocusedElement is DataGridCell,
            "Cancelling after a failed rename returns focus to the original row");
    }

    private static void CheckRenameEditingEntryPoints(ExplorerPage page, Window window, DataGrid grid, ExplorerTab tab)
    {
        void CheckEditor(string path)
        {
            var timeout = DateTime.UtcNow.AddSeconds(5);
            while (GetField(page, "_renameTextBox") == null && DateTime.UtcNow < timeout)
            { Pump(); Thread.Sleep(5); }
            Pump();
            Assert(GetField(page, "_renameTextBox") is TextBox &&
                grid.SelectedItem is FileSystemItem selected && selected.FullPath == path,
                $"Inline editing opens in {tab.Title} for {path}. " +
                $"Selected={grid.SelectedItem}, currentColumn={grid.CurrentColumn?.SortMemberPath}, " +
                $"focus={Keyboard.FocusedElement?.GetType().Name}, trackedEditor={GetField(page, "_renameTextBox") != null}");
            var editor = (TextBox)GetField(page, "_renameTextBox")!;
            var item = (FileSystemItem)grid.SelectedItem;
            Assert(editor.IsKeyboardFocused, $"Inline editor owns keyboard focus before typing: {tab.Title}/{item.Name}");
            CheckInlineRenameEditingKeys(grid, editor, item);
            editor.RaiseEvent(new KeyEventArgs(Keyboard.PrimaryDevice, PresentationSource.FromVisual(editor)!, 0, Key.Escape)
                { RoutedEvent = Keyboard.PreviewKeyDownEvent });
            Pump();
            Assert(GetField(page, "_renameTextBox") == null && Path.Exists(path),
                "Escape preserves the item at its original path");
        }

        Assert(grid.Items.Count == 5, $"Editing key fixtures are loaded in {tab.Title}");
        window.Activate();
        var nameColumn = grid.Columns.Single(column => column.SortMemberPath == "Name");
        var originalWidth = nameColumn.Width;
        foreach (var item in grid.Items.Cast<FileSystemItem>().ToArray())
        {
            // Force horizontal scrolling when the base name does not fit.
            nameColumn.Width = item.Name.Length > 100 ? new DataGridLength(200) : originalWidth;
            Pump();
            grid.SelectedItem = item;
            grid.Focus();
            var f2 = new KeyEventArgs(Keyboard.PrimaryDevice, PresentationSource.FromVisual(grid)!, 0, Key.F2)
                { RoutedEvent = Keyboard.PreviewKeyDownEvent };
            grid.RaiseEvent(f2);
            Assert(f2.Handled, "F2 enters the page's rename route");
            CheckEditor(item.FullPath);
        }
        nameColumn.Width = originalWidth;
        Pump();
        foreach (bool directory in new[] { false, true })
        {
            string path = Path.Combine(tab.CurrentPath, directory ? "New folder" : "New file.txt");
            if (directory)
                Directory.CreateDirectory(path);
            else
                File.WriteAllText(path, "");
            Await(tab.ViewModel.NavigateToDirectoryAsync(tab.CurrentPath, forceRefresh: true));
            Pump();
            Assert(grid.Items.Cast<FileSystemItem>().Any(item => item.FullPath == path), $"Creation fixture appears in {tab.Title}");
            // Exercise the page's post-creation continuation with a loaded row.
            Invoke(page, "StartRenameForNewItem", path, null!, grid, tab);
            CheckEditor(path);
        }
    }

    private static void CheckInlineRenameEditingKeys(DataGrid grid, TextBox editor, FileSystemItem item)
    {
        int extensionStart = item.IsDirectory ? -1 : item.Name.LastIndexOf('.');
        int nameLength = extensionStart > 0 ? extensionStart : item.Name.Length;
        var standard = new TextBox { Text = item.Name };
        using var standardHost = new HwndSource(new HwndSourceParameters("Standard rename editor")
            { Width = 300, Height = 30, WindowStyle = unchecked((int)0x80000000) });
        standardHost.RootVisual = standard;
        standard.ApplyTemplate();
        standard.Measure(new Size(300, 30));
        standard.Arrange(new Rect(0, 0, 300, 30));
        standard.UpdateLayout();
        standard.Select(0, nameLength);
        var currentCell = grid.CurrentCell;
        var selected = grid.SelectedItems.Cast<object>().ToArray();
        var source = PresentationSource.FromVisual(editor)!;

        static (int Start, int Length, int Caret, string Text) State(TextBox box) =>
            (box.SelectionStart, box.SelectionLength, box.CaretIndex, box.Text);

        Assert(State(editor) == State(standard), $"Initial rename selection: {item.Name}, {State(editor)}");
        foreach (var (key, command) in new (Key, RoutedCommand)[]
        {
            (Key.Left, EditingCommands.SelectLeftByCharacter),
            (Key.Left, EditingCommands.SelectLeftByCharacter),
            (Key.Right, EditingCommands.SelectRightByCharacter),
            (Key.Left, EditingCommands.MoveLeftByCharacter),
            (Key.Right, EditingCommands.MoveRightByCharacter),
            (Key.Left, EditingCommands.MoveLeftByWord),
            (Key.Right, EditingCommands.MoveRightByWord),
            (Key.Left, EditingCommands.SelectLeftByWord),
            (Key.Right, EditingCommands.SelectRightByWord),
            (Key.Home, EditingCommands.MoveToLineStart),
            (Key.End, EditingCommands.MoveToLineEnd),
            (Key.Home, EditingCommands.SelectToLineStart),
            (Key.End, EditingCommands.SelectToLineEnd),
            (Key.A, ApplicationCommands.SelectAll),
            (Key.Back, EditingCommands.Backspace),
            (Key.Delete, EditingCommands.Delete),
        })
        {
            // Route the preview separately, then execute the command WPF maps
            // the chord to. This does not depend on the desktop modifier state.
            var preview = new KeyEventArgs(Keyboard.PrimaryDevice, source, 0, key)
                { RoutedEvent = Keyboard.PreviewKeyDownEvent };
            var before = State(editor);
            editor.RaiseEvent(preview);
            Assert(!preview.Handled && State(editor) == before,
                $"Preview leaves {key} to the TextBox: {item.Name}, {before} -> {State(editor)}");
            command.Execute(null, editor);
            command.Execute(null, standard);
            Pump();
            Assert(State(editor) == State(standard) && grid.CurrentCell == currentCell &&
                grid.SelectedItems.Cast<object>().SequenceEqual(selected),
                $"{command.Name}: {item.Name}, inline={State(editor)}, WPF={State(standard)}");
        }
        editor.Text = item.Name;
    }
}
