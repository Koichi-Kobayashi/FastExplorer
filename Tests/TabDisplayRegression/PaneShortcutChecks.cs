using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Pages;

internal static partial class Program
{
    private static void CheckPaneRefreshAndRecycleRename(string root, WindowSettingsService service)
    {
        var owner = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service);
        var initial = Tab("Shortcuts", service);
        owner.Tabs.Add(initial); owner.SelectedTab = initial;
        var page = new ExplorerPage(owner);
        SetField(page, "_cachedWindowSettingsService", service);
        var window = new Window { Content = page, Width = 1200, Height = 600, Left = -10000, Top = -10000, ShowActivated = false, ShowInTaskbar = false };
        KeyEventArgs KeyPress(Key key) => new(Keyboard.PrimaryDevice, PresentationSource.FromVisual(window)!, 0, key)
            { RoutedEvent = Keyboard.PreviewKeyDownEvent };
        void Prepare(ExplorerTab tab, string name)
        {
            var folder = Path.Combine(root, name);
            Directory.CreateDirectory(folder);
            File.WriteAllText(Path.Combine(folder, "original.txt"), "content");
            tab.CurrentPath = folder; tab.ViewModel.CurrentPath = folder;
            tab.ViewModel.IsHomePage = false; tab.ViewModel.ViewMode = ViewMode.Details;
            Await(tab.ViewModel.Refresh());
        }
        void Refresh(ExplorerTab tab, ExplorerTab? other = null)
        {
            var sentinel = new FileSystemItem { Name = "stale.txt", FullPath = Path.Combine(tab.CurrentPath, "stale.txt") };
            tab.ViewModel.Items.Add(sentinel);
            int? otherNonce = other == null ? null : (int)GetField(other.ViewModel, "_loadingIndicatorNonce")!;
            var key = KeyPress(Key.F5);
            // Window focus does not route through the page (for example after folder navigation).
            window.RaiseEvent(key);
            WaitForTags(() => !tab.ViewModel.IsLoading && !tab.ViewModel.Items.Contains(sentinel));
            Assert(key.Handled && tab.ViewModel.Items.Any(item => item.Name == "original.txt"), "F5 reloads the active pane from disk with window focus");
            if (other != null)
                Assert((int)GetField(other.ViewModel, "_loadingIndicatorNonce")! == otherNonce, "F5 leaves the other pane untouched");
        }
        try
        {
            Prepare(initial, "shortcuts-single");
            window.Show(); Pump();
            Refresh(initial);
            initial.ViewModel.IsRecycleBinView = true; Pump();
            var singleGrid = Descendants<DataGrid>(page).Single(g => g.IsVisible && ReferenceEquals(g.DataContext, initial));
            Assert(singleGrid.IsReadOnly, "Single-pane recycle bin details are read-only");
            initial.ViewModel.IsRecycleBinView = false; Pump();
            Assert(!singleGrid.IsReadOnly, "Single-pane normal folders remain editable");
            owner.ToggleSplitPaneCommand.Execute(null); Pump();
            var left = owner.SelectedLeftPaneTab!; var right = owner.SelectedRightPaneTab!;
            Prepare(left, "shortcuts-left"); Prepare(right, "shortcuts-right"); Pump();
            owner.ActivePane = 0; Refresh(left, right);
            owner.ActivePane = 2; Refresh(right, left);

            foreach (var tab in new[] { left, right })
            {
                tab.ViewModel.IsRecycleBinView = true; Pump();
                var grid = Descendants<DataGrid>(page).Single(g => g.IsVisible && ReferenceEquals(g.DataContext, tab));
                var item = tab.ViewModel.Items.First();
                grid.SelectedItem = item; grid.ScrollIntoView(item); grid.UpdateLayout();
                Assert(grid.IsReadOnly && !grid.BeginEdit(), "Recycle bin details cannot enter cell editing");
                grid.Focus(); Keyboard.Focus(grid); Pump();
                var key = KeyPress(Key.F2);
                Invoke(page, "ExplorerPage_PreviewKeyDown", page, key);
                Assert(key.Handled && GetField(page, "_renamingItem") == null, "Recycle bin F2 cannot begin a rename");
                typeof(ExplorerPage).GetMethod("StartRename", System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic,
                    null, [typeof(DataGrid), typeof(FileSystemItem)], null)!.Invoke(page, [grid, item]);
                Assert(!(bool)GetField(page, "_isRenaming")!, "Recycle bin click rename is blocked in details");
                tab.ViewModel.ViewMode = ViewMode.List; Pump();
                var list = Descendants<ListView>(page).Single(l => l.IsVisible && ReferenceEquals(l.DataContext, tab));
                list.SelectedItem = item; tab.ViewModel.SelectedItem = item;
                list.ScrollIntoView(item); list.UpdateLayout(); Pump();
                var container = (ListViewItem)list.ItemContainerGenerator.ContainerFromItem(item);
                // Exercise the shared name editor even when the current list mode uses a compact template.
                container.ContentTemplate = (DataTemplate)page.FindResource("FileNameCellTemplate");
                list.UpdateLayout(); Pump();
                Assert(container != null && Descendants<TextBox>(container).Any(t => t.Name == "FileNameTextBox"), "List rename test uses a rendered name editor");
                Invoke(page, "StartRenameForItem", container!, item, tab);
                Assert(!(bool)GetField(page, "_isRenaming")!, "Recycle bin click rename is blocked in list view");
                Await(tab.ViewModel.RenameItemCommand.ExecuteAsync((item.FullPath, "changed.txt")));
                Assert(File.Exists(item.FullPath) && !File.Exists(Path.Combine(tab.CurrentPath, "changed.txt")), "Recycle bin rename command cannot move files");
                tab.ViewModel.ViewMode = ViewMode.Details; Pump();
                tab.ViewModel.IsRecycleBinView = false; Pump();
                Assert(!grid.IsReadOnly, "Normal folders remain editable after leaving recycle bin");
            }
        }
        finally { window.Close(); Pump(); }
    }
}
