using System.IO;
using System.ComponentModel;
using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Input;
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

    private static void CheckGridRename(WindowSettingsService service, string root)
    {
        var loader = typeof(FilesContextMenuWrapper).GetProperty("ShellMenuLoader", BindingFlags.Static | BindingFlags.NonPublic)!;
        var original = loader.GetValue(null);
        loader.SetValue(null, (Func<string[], string?, IntPtr, Task<FilesContextMenu?>>)((_, _, _) => Task.FromResult<FilesContextMenu?>(null)));
        try { CheckGridRenameCore(service, root); }
        finally { loader.SetValue(null, original); }
    }

    private static void CheckGridRenameCore(WindowSettingsService service, string root)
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
                    Assert(grid.Items.Count == 200, $"Fixture is loaded: {split}/{placement}, rows={grid.Items.Count}, path={tab.ViewModel.CurrentPath}, expected={paths[tab]}");
                    foreach (bool change in new[] { true, false })
                    {
                        window.Activate();
                        var item = (FileSystemItem)grid.Items[190];
                        string oldPath = item.FullPath;
                        grid.SelectedItem = item;
                        typeof(ExplorerPage).GetMethod("StartRename", BindingFlags.Instance | BindingFlags.NonPublic,
                            null, [typeof(DataGrid), typeof(FileSystemItem)], null)!.Invoke(page, [grid, item]);
                        Pump(); grid.UpdateLayout(); Pump();
                        var editor = (TextBox)GetField(page, "_renameTextBox")!;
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
                        Assert(!((IEditableCollectionView)grid.ItemsSource).IsEditingItem && GetField(page, "_renameTextBox") == null &&
                            !(bool)GetField(page, "_isRenaming")! && !(bool)GetField(page, "_isCommittingRename")!, "Commit closes both edit states");
                        Assert(ReferenceEquals(grid.SelectedItem, item) && ReferenceEquals(grid.CurrentCell.Item, item) &&
                            grid.IsKeyboardFocusWithin && Keyboard.FocusedElement is DataGridCell,
                            $"Sorted item retains selection, currency and keyboard focus: split={split}, tabs={placement}, pane={tab.Title}, change={change}, selected={ReferenceEquals(grid.SelectedItem, item)}, current={ReferenceEquals(grid.CurrentCell.Item, item)}, within={grid.IsKeyboardFocusWithin}, focus={Keyboard.FocusedElement?.GetType().Name}, active={window.IsActive}, visible={grid.IsVisible}");
                        if (change) Assert(!Directory.Exists(oldPath), "Old filesystem name is gone at commit completion");
                        // Repeated commit requests must refer to the same completed operation.
                        var duplicate = (Task)typeof(ExplorerPage).GetMethod("CommitDataGridRenameAsync", BindingFlags.Instance | BindingFlags.NonPublic)!.Invoke(page, null)!;
                        Assert(ReferenceEquals(duplicate, pending), "Enter/LostFocus cannot execute native rename twice");
                        var focusedCell = (DataGridCell)Keyboard.FocusedElement!;
                        var open = new KeyEventArgs(Keyboard.PrimaryDevice, PresentationSource.FromVisual(focusedCell)!, 0, Key.Enter)
                            { RoutedEvent = Keyboard.PreviewKeyDownEvent };
                        focusedCell.RaiseEvent(open);
                        Await((Task)typeof(ExplorerViewModel).GetField("_activeNavigationTask", BindingFlags.Instance | BindingFlags.NonPublic)!.GetValue(tab.ViewModel)!); Pump();
                        Assert(open.Handled && tab.ViewModel.CurrentPath == expected, "Second Enter opens the renamed/unchanged folder");
                        Await(tab.ViewModel.NavigateToDirectoryAsync(paths[tab])); Pump();
                    }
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
                    // Exercise the captured-target continuation after sorting and
                    // container recycling, independently of physical mouse input.
                    foreach (int column in new[] { 0 })
                    {
                        var target = (FileSystemItem)grid.Items[190];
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
                            Assert(menu?.IsOpen == true, $"Captured right click opens a menu after rename/sort: column={column}, menu={menu != null}, loaded={grid.IsLoaded}, target={grid.Items.Contains(target)}, showing={GetField(page, "_isShowingContextMenu")}");
                            if (column == 0)
                            {
                                var copy = menu!.Items.OfType<MenuItem>().Single(entry => entry.Uid == "BuiltIn.CopyPath");
                                copy.RaiseEvent(new RoutedEventArgs(MenuItem.ClickEvent, copy));
                                if (copy.Command?.CanExecute(copy.CommandParameter) == true) copy.Command.Execute(copy.CommandParameter);
                                Assert(copied == target.FullPath && Directory.Exists(copied), "Menu commands target the renamed identity, never the recycled row or old path");
                            }
                            else Assert(tab.ViewModel.SelectedItem == null, "Non-name right click retains existing background-menu selection semantics");
                        }
                        finally { if (menu != null) menu.IsOpen = false; clipboard.SetValue(null, previous); Pump(); }
                    }
                }
            }
            finally { window.Close(); Pump(); }
        }
    }
}
