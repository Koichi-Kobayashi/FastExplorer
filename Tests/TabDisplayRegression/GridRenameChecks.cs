using System.IO;
using System.ComponentModel;
using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Interop;
using System.Windows.Threading;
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
        protected override Task LoadTagsForItemsAsync(List<FileSystemItem> items, CancellationToken token) => Task.CompletedTask;
    }

    private static void CheckGridRename(WindowSettingsService service, string root, bool editingKeysOnly, bool newFolderOnly)
    {
        var loader = typeof(FilesContextMenuWrapper).GetProperty("ShellMenuLoader", BindingFlags.Static | BindingFlags.NonPublic)!;
        var original = loader.GetValue(null);
        loader.SetValue(null, (Func<string[], string?, IntPtr, Task<FilesContextMenu?>>)((_, _, _) => Task.FromResult<FilesContextMenu?>(null)));
        try { CheckGridRenameCore(service, root, editingKeysOnly, newFolderOnly); }
        finally { loader.SetValue(null, original); }
    }

    private static void CheckGridRenameCore(WindowSettingsService service, string root, bool editingKeysOnly, bool newFolderOnly)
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
            try
            {
                window.Show(); Pump();
                foreach (var tab in tabs) Await(tab.ViewModel.NavigateToDirectoryAsync(paths[tab]));
                Pump();
                Console.WriteLine($"Rename: split={split}, tabs={placement}");
                foreach (var tab in tabs)
                {
                    if (split) owner.ActivePane = ReferenceEquals(tab, tabs[0]) ? 0 : 2;
                    Await(tab.ViewModel.NavigateToDirectoryAsync(paths[tab], forceRefresh: true)); Pump();
                    var grid = Descendants<DataGrid>(page).Single(g => g.IsVisible && ReferenceEquals(g.DataContext, tab));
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
                            SetField(page, "_gridRenameContextMenuPending", true);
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
                        var row = (DataGridRow)grid.ItemContainerGenerator.ContainerFromItem(postEditTarget);
                        Invoke(page, "ShowFileContextMenu", postEditTarget.FullPath, window,
                            window.PointToScreen(new Point(100, 100)), row, tab);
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
            finally { window.Close(); Pump(); }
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
            originalDuringDialog = item.Name == originalName && !((IEditableCollectionView)grid.ItemsSource).IsEditingItem;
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
