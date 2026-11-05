using System.Diagnostics;
using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using CommunityToolkit.Mvvm.Input;
using FastExplorer.Models;
using FastExplorer.Controls;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Pages;

internal static partial class Program
{
    private static void CheckFileDoubleClick(string root, WindowSettingsService service)
    {
        const BindingFlags hidden = BindingFlags.Instance | BindingFlags.NonPublic;
        var vm = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service);
        var initial = Tab("Click fixture", service);
        vm.Tabs.Add(initial); vm.SelectedTab = initial;
        var page = new ExplorerPage(vm); SetField(page, "_cachedWindowSettingsService", service);
        var window = new Window { Content = page, Width = 1400, Height = 650,
            Left = -10000, Top = -10000, ShowInTaskbar = false };
        TimeSpan RenameWait() => (TimeSpan)(typeof(ExplorerPage).GetProperty("RenameDelay", BindingFlags.Static | BindingFlags.NonPublic)?.GetValue(null)
            ?? typeof(ExplorerPage).GetField("RenameDelay", BindingFlags.Static | BindingFlags.NonPublic)!.GetValue(null))!;
        MouseButtonEventArgs MouseArgs(DependencyObject source, int count, bool up = false)
        {
            var e = new MouseButtonEventArgs(Mouse.PrimaryDevice, Environment.TickCount, MouseButton.Left)
            { RoutedEvent = up ? UIElement.PreviewMouseLeftButtonUpEvent : UIElement.PreviewMouseLeftButtonDownEvent, Source = source };
            typeof(MouseButtonEventArgs).GetProperty(nameof(MouseButtonEventArgs.ClickCount))!.SetValue(e, count);
            return e;
        }
        void WaitPastRenameDelay()
        {
            var delay = RenameWait();
            var watch = Stopwatch.StartNew();
            while (watch.Elapsed < delay + TimeSpan.FromMilliseconds(100)) { Pump(); Thread.Sleep(5); }
        }
        void Prepare(ExplorerTab tab, string name)
        {
            var folder = System.IO.Path.Combine(root, name); System.IO.Directory.CreateDirectory(folder);
            System.IO.File.WriteAllText(System.IO.Path.Combine(folder, "file.txt"), "fixture");
            System.IO.Directory.CreateDirectory(System.IO.Path.Combine(folder, "child"));
            tab.CurrentPath = folder; tab.ViewModel.CurrentPath = folder;
            tab.ViewModel.IsHomePage = false; tab.ViewModel.ViewMode = ViewMode.Details;
            Await(tab.ViewModel.Refresh());
        }
        void CheckPane(ExplorerTab tab, string name)
        {
            Prepare(tab, name); Pump();
            var grid = Descendants<DataGrid>(page).Single(g => g.IsVisible && ReferenceEquals(g.DataContext, tab));
            // Synthetic event coordinates still use the physical pointer. Keep it
            // inside the column span of this off-screen fixture, not its right gutter.
            grid.Columns.Last(c => c.Visibility == Visibility.Visible).Width = 50000;
            grid.UpdateLayout();
            // Intercept the command boundary to verify exact hit targets without launching external applications.
            var commandField = typeof(ExplorerViewModel).GetField("navigateToItemCommand", hidden)!;
            var originalCommand = tab.ViewModel.NavigateToItemCommand;
            var opened = new List<FileSystemItem>();
            commandField.SetValue(tab.ViewModel, new AsyncRelayCommand<FileSystemItem?>(item => { opened.Add(item!); return Task.CompletedTask; }));
            try
            {
                foreach (var item in tab.ViewModel.Items.ToArray())
                foreach (bool selected in new[] { false, true })
                foreach (bool icon in new[] { false, true })
                {
                    grid.SelectedItem = selected ? item : null;
                    grid.ScrollIntoView(item); grid.UpdateLayout(); Pump();
                    var row = (DataGridRow)grid.ItemContainerGenerator.ContainerFromItem(item);
                    var cell = Descendants<DataGridCell>(row).First(c => c.Column.SortMemberPath == "Name");
                    DependencyObject source = icon ? Descendants<ShellIconImage>(cell).Single()
                        : Descendants<TextBlock>(cell).First(block => block.GetBindingExpression(TextBlock.TextProperty)?.ParentBinding.Path?.Path == "Name");
                    void Down(int count)
                    {
                        var e = MouseArgs(source, count);
                        Invoke(page, "ExplorerPage_PreviewMouseLeftButtonDown_PrepareFileListInput", page, e);
                        Invoke(page, "ListViewItem_PreviewMouseLeftButtonDown", row, e);
                        Invoke(page, "DataGridCell_PreviewMouseLeftButtonDown", cell, e);
                    }
                    Down(1); grid.SelectedItem = item;
                    Invoke(page, "ListView_PreviewMouseLeftButtonUp", grid, MouseArgs(source, 1, true));
                    Assert(selected == (GetField(page, "_renameDelayTimer") != null), name + ": only a previously selected item arms delayed rename");
                    if (selected && !icon)
                    {
                        var delay = RenameWait();
                        var watch = Stopwatch.StartNew();
                        while (watch.Elapsed < delay - TimeSpan.FromMilliseconds(100)) { Pump(); Thread.Sleep(5); }
                        Assert(!(bool)GetField(page, "_isRenaming")!, name + ": slow second press remains inside the double click waiting period");
                    }
                    Down(2);
                    var dbl = MouseArgs(source, 2); dbl.RoutedEvent = Control.MouseDoubleClickEvent;
                    Invoke(page, "ListView_MouseDoubleClick", grid, dbl);
                    Invoke(page, "ListView_PreviewMouseLeftButtonUp", grid, MouseArgs(source, 2, true));
                    Assert(dbl.Handled && opened.Count > 0 && ReferenceEquals(opened.Last(), item), name + $": double click opens the file/folder hit target (source={dbl.OriginalSource?.GetType().Name}, selected={vm.SelectedTab?.Title}, split={vm.IsSplitPaneEnabled}, opens={opened.Count}, handled={dbl.Handled})");
                    Assert(GetField(page, "_renameDelayTimer") == null && !(bool)GetField(page, "_renameCandidate")!, name + ": second release cannot resurrect a rename candidate");
                }
                WaitPastRenameDelay();
                Assert(!(bool)GetField(page, "_isRenaming")! && !Descendants<DataGridCell>(grid).Any(c => c.IsEditing), name + ": repeated double clicks leave no late editor");

                var file = tab.ViewModel.Items.First(i => !i.IsDirectory); grid.SelectedItem = file; grid.Focus();
                grid.ScrollIntoView(file); grid.UpdateLayout(); Pump();
                var fileRow = (DataGridRow)grid.ItemContainerGenerator.ContainerFromItem(file);
                var fileCell = Descendants<DataGridCell>(fileRow).First(c => c.Column.SortMemberPath == "Name");
                var otherCell = Descendants<DataGridCell>(fileRow).First(c => c.IsVisible && c.Column.DisplayIndex > 0);
                grid.CurrentCell = new DataGridCellInfo(file, otherCell.Column);
                Keyboard.Focus(otherCell); Pump();
                Assert(otherCell.IsKeyboardFocused, name + ": non-name cell owns keyboard focus");
                int openedBeforeEnter = opened.Count;
                var openFromOtherCell = new KeyEventArgs(Keyboard.PrimaryDevice, PresentationSource.FromVisual(window)!, 0, Key.Enter)
                    { RoutedEvent = Keyboard.PreviewKeyDownEvent };
                otherCell.RaiseEvent(openFromOtherCell); Pump();
                Assert(openFromOtherCell.Handled && opened.Count == openedBeforeEnter + 1 && ReferenceEquals(opened.Last(), file),
                    name + ": Enter on a non-name cell opens the selected file once");
                // An edit already queued on Dispatcher must also be invalidated by the next press.
                Invoke(page, "StartRenameForDataGridRow", fileRow, file, tab);
                Invoke(page, "CancelDelayedRename"); Pump();
                Assert(!fileCell.IsEditing, name + ": cancelled queued BeginEdit does not run later");
                // Exercise the actual guard route: native mouse edit blocked, next F2 remains available.
                grid.CurrentCell = new DataGridCellInfo(file, fileCell.Column);
                grid.RaiseEvent(new MouseButtonEventArgs(Mouse.PrimaryDevice, 0, MouseButton.Left) { RoutedEvent = Control.PreviewMouseDoubleClickEvent });
                Assert(!grid.BeginEdit(MouseArgs(fileCell, 2)), name + ": native mouse BeginEdit blocked");
                var f2 = new KeyEventArgs(Keyboard.PrimaryDevice, PresentationSource.FromVisual(window)!, 0, Key.F2) { RoutedEvent = Keyboard.PreviewKeyDownEvent };
                grid.Focus(); Keyboard.Focus(grid); Invoke(page, "ExplorerPage_PreviewKeyDown", page, f2); Pump();
                Assert(f2.Handled && fileCell.IsEditing, name + ": F2 after double click starts editing");
                grid.CancelEdit(); grid.CancelEdit(DataGridEditingUnit.Row); Invoke(page, "CancelRename"); Pump();
                // The context menu uses this same explicit StartRename overload.
                typeof(ExplorerPage).GetMethod("StartRename", hidden, null, [typeof(DataGrid), typeof(FileSystemItem)], null)!.Invoke(page, [grid, file]); Pump();
                Assert(fileCell.IsEditing && (bool)GetField(page, "_isRenaming")!, name + ": explicit menu rename still starts");
                var editor = Descendants<TextBox>(fileCell).Single(t => t.Name == "FileNameTextBox");
                foreach (var (handler, route) in new[]
                {
                    ("ListView_PreviewMouseDoubleClick", Control.PreviewMouseDoubleClickEvent),
                    ("ListView_MouseDoubleClick", Control.MouseDoubleClickEvent),
                })
                {
                    var doubleClick = MouseArgs(editor, 2);
                    doubleClick.RoutedEvent = route;
                    int openCount = opened.Count;
                    Invoke(page, handler, grid, doubleClick);
                    Assert(!doubleClick.Handled && fileCell.IsEditing &&
                        ReferenceEquals(GetField(page, "_renameTextBox"), editor) && opened.Count == openCount,
                        name + ": double click in the name editor belongs to the TextBox");
                }
                editor.Text = "cancelled.txt";
                var escape = new KeyEventArgs(Keyboard.PrimaryDevice, PresentationSource.FromVisual(window)!, 0, Key.Escape) { RoutedEvent = Keyboard.PreviewKeyDownEvent };
                editor.RaiseEvent(escape); Pump();
                Assert(escape.Handled && !fileCell.IsEditing && System.IO.File.Exists(file.FullPath), name + ": Esc cancels the explicit rename");

                typeof(ExplorerPage).GetMethod("StartRename", hidden, null, [typeof(DataGrid), typeof(FileSystemItem)], null)!.Invoke(page, [grid, file]); Pump();
                // Cancel can refresh the view and replace the row container.
                fileRow = (DataGridRow)grid.ItemContainerGenerator.ContainerFromItem(file);
                fileCell = Descendants<DataGridCell>(fileRow).Single(c => c.Column.SortMemberPath == "Name");
                editor = Descendants<TextBox>(fileCell).Single(t => t.Name == "FileNameTextBox");
                var enter = new KeyEventArgs(Keyboard.PrimaryDevice, PresentationSource.FromVisual(window)!, 0, Key.Enter) { RoutedEvent = Keyboard.PreviewKeyDownEvent };
                editor.RaiseEvent(enter); Pump();
                Assert(enter.Handled && !fileCell.IsEditing, name + ": Enter finishes editing");

                SetField(page, "_renameCompletedTime", DateTime.MinValue);
                grid.SelectedItem = file; grid.Focus(); Keyboard.Focus(grid); Pump();
                fileRow = (DataGridRow)grid.ItemContainerGenerator.ContainerFromItem(file);
                fileCell = Descendants<DataGridCell>(fileRow).Single(c => c.Column.SortMemberPath == "Name");
                var single = MouseArgs(fileCell, 1);
                Invoke(page, "ExplorerPage_PreviewMouseLeftButtonDown_PrepareFileListInput", page, single);
                Invoke(page, "ListViewItem_PreviewMouseLeftButtonDown", fileRow, single);
                Invoke(page, "ListView_PreviewMouseLeftButtonUp", grid, MouseArgs(fileCell, 1, true));
                WaitPastRenameDelay();
                Assert(fileCell.IsEditing && (bool)GetField(page, "_isRenaming")!, name + ": a separate selected-item click still supports delayed rename");
                Invoke(page, "CancelRename"); Pump();

                foreach (var mode in Enum.GetValues<ViewMode>().Where(m => m != ViewMode.Details))
                {
                    tab.ViewModel.ViewMode = mode; Pump();
                    var list = Descendants<ListView>(page).Single(l => l.IsVisible && ReferenceEquals(l.DataContext, tab));
                    foreach (var item in tab.ViewModel.Items.ToArray())
                    {
                        list.SelectedItem = item; list.ScrollIntoView(item); list.UpdateLayout(); Pump();
                        var row = (ListViewItem)list.ItemContainerGenerator.ContainerFromItem(item);
                        var dbl = MouseArgs(row, 2); dbl.RoutedEvent = Control.MouseDoubleClickEvent;
                        SetField(page, "_renameCompletedTime", DateTime.MinValue);
                        Invoke(page, "ListView_MouseDoubleClick", list, dbl);
                        Assert(dbl.Handled && ReferenceEquals(opened.Last(), item) && !(bool)GetField(page, "_isRenaming")!, name + " " + mode + ": file/folder double click dispatches without editing");
                    }
                }
                tab.ViewModel.ViewMode = ViewMode.Details; Pump();
            }
            finally { commandField.SetValue(tab.ViewModel, originalCommand); }
            var folderItem = tab.ViewModel.Items.Single(i => i.IsDirectory);
            grid.SelectedItem = folderItem; grid.ScrollIntoView(folderItem); grid.UpdateLayout(); Pump();
            var folderRow = (DataGridRow)grid.ItemContainerGenerator.ContainerFromItem(folderItem);
            SetField(page, "_renameCompletedTime", DateTime.MinValue);
            var folderDoubleClick = MouseArgs(folderRow, 2); folderDoubleClick.RoutedEvent = Control.MouseDoubleClickEvent;
            Invoke(page, "ListView_MouseDoubleClick", grid, folderDoubleClick);
            WaitForTags(() => tab.ViewModel.CurrentPath == folderItem.FullPath && !tab.ViewModel.IsLoading);
            Assert(folderDoubleClick.Handled && tab.ViewModel.CurrentPath == folderItem.FullPath, name + ": real folder double click navigates into the folder");
        }
        try
        {
            window.Show(); Pump(); CheckPane(initial, "click-single");
            vm.ToggleSplitPaneCommand.Execute(null); Pump();
            CheckPane(vm.SelectedLeftPaneTab!, "click-left");
            CheckPane(vm.SelectedRightPaneTab!, "click-right");
        }
        finally { window.Close(); Pump(); }
    }
}
