using System.IO;
using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using FastExplorer.Controls;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Pages;

internal static partial class Program
{
    private static void CheckNavigationFocusLayouts(string root, WindowSettingsService service)
    {
        foreach (var mode in new[] { TabDisplayMode.Top, TabDisplayMode.Side })
        foreach (var split in new[] { false, true })
            CheckNavigationFocus(root, service, split, mode);
    }

    private static void CheckNavigationFocus(string root, WindowSettingsService service, bool split, TabDisplayMode mode)
    {
        string parent = Path.Combine(root, $"nav-focus-{split}-{mode}");
        string child = Path.Combine(parent, "child");
        Directory.CreateDirectory(child);
        File.WriteAllText(Path.Combine(child, "fixture.txt"), "test");
        var owner = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service);
        var tab = Tab("Navigation focus", service);
        owner.Tabs.Add(tab); owner.SelectedTab = tab;
        if (split) owner.ToggleSplitPaneCommand.Execute(null);
        owner.TabDisplayMode = mode;
        var page = new ExplorerPage(owner);
        SetField(page, "_cachedWindowSettingsService", service);
        var window = new Window { Content = page, Width = 1200, Height = 680, ShowInTaskbar = false };
        try
        {
            window.Show(); window.Activate(); Pump();
            void Check(ExplorerTab target)
            {
                var model = target.ViewModel;
                Await(model.NavigateToDirectoryAsync(parent)); Pump();
                Await(model.NavigateToDirectoryAsync(child)); Pump();
                DataGrid Grid() => Descendants<DataGrid>(page).Single(g => g.IsVisible && ReferenceEquals(g.DataContext, target));
                DataGridCell FocusRow()
                {
                    var grid = Grid();
                    grid.SelectedIndex = 0;
                    grid.ScrollIntoView(grid.Items[0]); grid.UpdateLayout();
                    var row = (DataGridRow)grid.ItemContainerGenerator.ContainerFromIndex(0);
                    var cell = Descendants<DataGridCell>(row).First(c => c.IsVisible);
                    Keyboard.Focus(cell);
                    Assert(ReferenceEquals(Keyboard.FocusedElement, cell), "Navigation starts on a realized file cell");
                    return cell;
                }
                void Complete(string expected, string action)
                {
                    WaitForTags(() => model.CurrentPath == expected && !(bool)GetField(model, "_isNavigating")!);
                    Pump();
                    Assert(model.CurrentPath == expected, $"{action} navigates to the expected path");
                    Console.WriteLine($"{mode}, split={split}, pane={owner.ActivePane}, {action}: focus={Keyboard.FocusedElement?.GetType().Name}, within={Grid().IsKeyboardFocusWithin}");
                    Assert(Grid().IsKeyboardFocusWithin, $"{action} keeps keyboard focus in the destination file list");
                    if (split)
                        Assert(owner.ActivePane == (target == owner.SelectedLeftPaneTab ? 0 : 2), "The destination pane stays active");
                }
                void History(MouseButton button, string expected)
                {
                    var cell = FocusRow();
                    var args = new MouseButtonEventArgs(Mouse.PrimaryDevice, 0, button) { RoutedEvent = Mouse.PreviewMouseDownEvent };
                    cell.RaiseEvent(args);
                    Assert(args.Handled, "Mouse history uses the routed ExplorerPage handler");
                    Complete(expected, button.ToString());
                }
                void DoubleClick(FrameworkElement source, string expected)
                {
                    var args = new MouseButtonEventArgs(Mouse.PrimaryDevice, 0, MouseButton.Left)
                    {
                        RoutedEvent = Control.MouseDoubleClickEvent,
                        Source = source
                    };
                    Invoke(page, "ListView_MouseDoubleClick", Grid(), args);
                    Assert(args.Handled, "The list handles the double-click");
                    Complete(expected, source is DataGrid ? "blank double-click" : "row double-click");
                }
                void Toolbar(string name, string expected)
                {
                    var button = Descendants<Button>(page).Single(b => b.IsVisible && b.Name.StartsWith(name) &&
                        ReferenceEquals(b.DataContext, target));
                    Keyboard.Focus(button);
                    button.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                    Complete(expected, name);
                }
                History(MouseButton.XButton1, parent);
                History(MouseButton.XButton2, child);
                Toolbar("BackButton", parent);
                Toolbar("ForwardButton", child);
                Keyboard.Focus(Grid());
                DoubleClick(Grid(), parent);
                DoubleClick(FocusRow(), child);

                var breadcrumbs = Descendants<OverflowBreadcrumbBar>(page).Single(bar =>
                    bar.IsVisible && ReferenceEquals(bar.DataContext, model));
                var crumb = breadcrumbs.Children.OfType<Button>().Single(button => Equals(button.CommandParameter, parent));
                if (crumb.IsVisible)
                {
                    Keyboard.Focus(crumb);
                    Assert(ReferenceEquals(Keyboard.FocusedElement, crumb), "The parent breadcrumb initially owns focus");
                    Invoke(crumb, "OnClick");
                }
                else
                {
                    var overflow = breadcrumbs.Children.OfType<Button>().Single(button => button.CommandParameter == null);
                    overflow.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                    var menu = overflow.ContextMenu!;
                    var parentItem = menu.Items.OfType<MenuItem>().Single(item => Equals(item.CommandParameter, parent));
                    Assert(parentItem.CommandTarget == breadcrumbs, "Overflow navigation routes to the owning breadcrumb");
                    menu.IsOpen = false;
                    Invoke(parentItem, "OnClick");
                }
                Complete(parent, "parent breadcrumb");
                Await(model.NavigateToDirectoryAsync(child)); Pump();

                // Hold the completion after publishing the new rows, then move focus to the editor.
                var release = new TaskCompletionSource();
                async Task Navigate()
                {
                    await model.NavigateToDirectoryAsync(parent);
                    await release.Task;
                }
                FocusRow();
                var method = typeof(ExplorerPage).GetMethod("NavigateWithListFocusAsync", BindingFlags.Instance | BindingFlags.NonPublic)!;
                var pending = (Task)method.Invoke(page, [target, (Func<Task>)Navigate, true, false, false])!;
                WaitForTags(() => model.CurrentPath == parent && !(bool)GetField(model, "_isNavigating")!);
                var edit = Descendants<Button>(page).Single(b => b.IsVisible && b.Name.StartsWith("EditPathButton") &&
                    ReferenceEquals(b.DataContext, target));
                edit.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                var editor = Keyboard.FocusedElement as TextBox;
                Assert(editor?.Name.StartsWith("PathTextBox") == true, "Editing takes focus during navigation");
                release.SetResult();
                Await(pending); Pump();
                Assert(ReferenceEquals(Keyboard.FocusedElement, editor), "Older navigation completion cannot take focus from the editor");
            }
            Check(tab);
            if (split) Check(owner.SelectedRightPaneTab!);
            else
            {
                var next = Tab("Next tab", service);
                Await(next.ViewModel.NavigateToDirectoryAsync(child));
                owner.Tabs.Add(next);
                Keyboard.Focus(Descendants<DataGrid>(page).Single(g => g.IsVisible && ReferenceEquals(g.DataContext, tab)));
                owner.SelectedTab = next;
                window.UpdateLayout();
                var home = Descendants<Button>(page).FirstOrDefault(b => b.IsVisible && b.Name.StartsWith("HomeButton") &&
                    ReferenceEquals(b.DataContext, next));
                // WPF can focus the first control of a selected tab before the deferred layout pass.
                if (home != null) Keyboard.Focus(home);
                Pump();
                Assert(Descendants<DataGrid>(page).Any(g => g.IsKeyboardFocusWithin && ReferenceEquals(g.DataContext, next)),
                    "Tab selection returns focus from the first toolbar button to the destination list");
            }
        }
        finally { window.Close(); Pump(); }
    }
}
