using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Pages;

internal static partial class Program
{
    private static void CheckNonNameClickFocus(WindowSettingsService service)
    {
        foreach (bool split in new[] { false, true })
        foreach (var placement in new[] { TabDisplayMode.Top, TabDisplayMode.Side })
        {
            var vm = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service) { IsCommandBarVisible = true, TabDisplayMode = placement };
            var first = Tab("click-focus", service); vm.Tabs.Add(first); vm.SelectedTab = first;
            if (split) vm.ToggleSplitPaneCommand.Execute(null);
            var tabs = split ? new[] { vm.SelectedLeftPaneTab!, vm.SelectedRightPaneTab! } : [first];
            foreach (var tab in tabs)
            {
                tab.ViewModel.IsHomePage = false; tab.ViewModel.ViewMode = ViewMode.Details;
                foreach (int i in Enumerable.Range(0, 7)) tab.ViewModel.Items.Add(new FileSystemItem { Name = $"fixture-{i}.csv", FullPath = $"C:\\click-focus\\{i}.csv" });
            }
            var page = new ExplorerPage(vm); SetField(page, "_cachedWindowSettingsService", service);
            // Production MainWindow hosts this control in the title bar, outside the page.
            var shell = new DockPanel();
            var commands = new FastExplorer.Controls.CommandBar { Height = 40 };
            DockPanel.SetDock(commands, Dock.Top); shell.Children.Add(commands); shell.Children.Add(page);
            var window = new Window { Content = shell, Width = 1200, Height = 600, Left = -10000, Top = -10000, ShowInTaskbar = false };
            try
            {
                window.Show(); Pump();
                foreach (bool firstColumnOnly in new[] { true, false })
                foreach (var tab in tabs)
                {
                    vm.IsRowSelectionFirstColumnOnly = firstColumnOnly; Pump();
                    var grid = Descendants<DataGrid>(page).Single(g => g.IsVisible && ReferenceEquals(g.DataContext, tab));
                    grid.ScrollIntoView(grid.Items[0]); grid.UpdateLayout(); Pump();
                    var sources = Descendants<TextBox>(window).Where(t => t.IsVisible && (t.Name == "CommandInput" || t.Name.StartsWith("SearchTextBox"))).Cast<UIElement>()
                        .Concat(Descendants<ButtonBase>(page).Where(b => b.IsVisible && b.Name.StartsWith("HomeButton"))).ToArray();
                    Assert(sources.OfType<TextBox>().Any(t => t.Name == "CommandInput"), "Command input is present in the focus regression");
                    foreach (string column in new[] { "Size", "Extension", "LastModified" })
                    foreach (var source in sources)
                    {
                        var targetColumn = grid.Columns.Single(c => c.SortMemberPath == column);
                        targetColumn.Visibility = Visibility.Visible;
                        grid.ScrollIntoView(grid.Items[0], targetColumn); grid.UpdateLayout(); Pump();
                        var row = (DataGridRow)grid.ItemContainerGenerator.ContainerFromItem(grid.Items[0]);
                        Keyboard.Focus(source); Pump();
                        Assert(source.IsKeyboardFocusWithin, "Start focus is in the observed command/breadcrumb/search control");
                        var cell = Descendants<DataGridCell>(row).Single(c => c.IsVisible && c.Column.SortMemberPath == column);
                        var click = new MouseButtonEventArgs(Mouse.PrimaryDevice, 0, MouseButton.Left) { RoutedEvent = Mouse.PreviewMouseDownEvent };
                        typeof(MouseButtonEventArgs).GetProperty(nameof(MouseButtonEventArgs.ClickCount))!.SetValue(click, 1);
                        cell.RaiseEvent(click);
                        // The offscreen test has no physical pointer over this cell. Supply
                        // its real layout position to the production box-selection boundary.
                        Assembly.Load("Chappy.Wpf.Controls").GetType("Chappy.Wpf.Controls.Behaviors.BoxSelectBehavior")!.GetMethod("HandleMouseDown", BindingFlags.Static | BindingFlags.NonPublic)!
                            .Invoke(null, [grid, click, cell.TranslatePoint(new Point(cell.ActualWidth / 2, cell.ActualHeight / 2), grid)]);
                        Pump(); grid.ReleaseMouseCapture();
                        Assert(grid.IsKeyboardFocusWithin, $"{split}/{placement}/{firstColumnOnly}/{column}/{((FrameworkElement)source).Name}: body column click focuses its own list (actual={Keyboard.FocusedElement})");
                        Assert(!split || vm.ActivePane == (tab == tabs[0] ? 0 : 2), "Body column click activates the correct pane");
                        var select = typeof(ExplorerPage).GetMethod("TrySelectAllShortcut", BindingFlags.Instance | BindingFlags.NonPublic)!;
                        Assert((bool)select.Invoke(page, [Key.A, ModifierKeys.Control])! && grid.SelectedItems.Count == 7, "Ctrl+A after a body column click reaches the file list");
                    }
                }
            }
            finally { window.Close(); Pump(); }
        }
    }
}
