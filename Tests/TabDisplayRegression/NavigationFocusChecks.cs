using System.IO;
using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Threading;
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
        Directory.CreateDirectory(Path.Combine(parent, "aaa-sibling"));
        File.WriteAllText(Path.Combine(child, "fixture.txt"), "test");
        File.WriteAllText(Path.Combine(child, "second.txt"), "test");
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
                    grid.SelectedItem ??= grid.Items[0];
                    grid.ScrollIntoView(grid.SelectedItem); grid.UpdateLayout();
                    var row = (DataGridRow)grid.ItemContainerGenerator.ContainerFromItem(grid.SelectedItem);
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
                    if (expected == parent)
                        Assert(Grid().SelectedItems.Count == 1 && Grid().SelectedItem is FileSystemItem folder &&
                            folder.FullPath == child, $"{action} selects the folder just left");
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
                Button ToolbarButton(string name) =>
                    Descendants<Button>(page).Single(b => b.IsVisible && b.Name.StartsWith(name) &&
                        ReferenceEquals(b.DataContext, target));
                void Toolbar(string name, string expected)
                {
                    var button = ToolbarButton(name);
                    Keyboard.Focus(button);
                    button.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                    Complete(expected, name);
                }
                History(MouseButton.XButton1, parent);
                History(MouseButton.XButton2, child);
                Toolbar("BackButton", parent);
                Toolbar("ForwardButton", child);
                Toolbar("UpButton", parent);
                Await(model.NavigateToDirectoryAsync(child)); Pump();
                if (!split && mode == TabDisplayMode.Top)
                {
                    model.ViewMode = ViewMode.List;
                    Pump();
                    Keyboard.Focus(window);
                    ToolbarButton("UpButton").RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                    WaitForTags(() => model.CurrentPath == parent && !(bool)GetField(model, "_isNavigating")!);
                    Pump();
                    var list = Descendants<ListView>(page).Single(v => v.IsVisible && ReferenceEquals(v.DataContext, target));
                    Assert(list.SelectedItems.Count == 1 && list.SelectedItem is FileSystemItem folder &&
                        folder.FullPath == child, "Up selects the previous folder in List view without existing list focus");
                    model.ViewMode = ViewMode.Details;
                    Await(model.NavigateToDirectoryAsync(child)); Pump();
                }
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

                if (!split && mode == TabDisplayMode.Top)
                {
                    var grid = Grid();
                    FocusRow();
                    grid.SelectedItems.Add(grid.Items[1]);
                    var status = model.StatusSelectionText;
                    var observed = new List<string>();
                    void TrackStatus(object? sender, System.ComponentModel.PropertyChangedEventArgs e)
                    {
                        if (e.PropertyName == nameof(model.StatusSelectionText)) observed.Add(model.StatusSelectionText);
                    }
                    // Simulate WPF dropping secondary selection during a view reset.
                    void ResetSelection(object? sender, EventArgs e) => grid.SelectedItems.Remove(grid.Items[1]);
                    model.PropertyChanged += TrackStatus;
                    model.ItemsViewRefreshing += ResetSelection;
                    try { Invoke(model, "RefreshItemsView", model.FilteredItemsView!); Pump(); }
                    finally
                    {
                        model.ItemsViewRefreshing -= ResetSelection;
                        model.PropertyChanged -= TrackStatus;
                    }
                    Assert(grid.SelectedItems.Count == 2 && model.StatusSelectionText == status && observed.Count == 0,
                        "Refreshing a multi-selection never publishes an intermediate single-file path");

                    string pastedPath = Path.Combine(child, "newly-pasted.txt");
                    File.WriteAllText(pastedPath, "published paste");
                    bool revealed = false;
                    model.AfterPasteRowsPublished([pastedPath], () => page.Dispatcher.BeginInvoke(DispatcherPriority.ContextIdle, () =>
                    {
                        typeof(ExplorerPage).GetMethod("SelectPastedRows", BindingFlags.Static | BindingFlags.NonPublic)!
                            .Invoke(null, [grid, model, new[] { pastedPath, Path.Combine(child, "fixture.txt") }]);
                        revealed = true;
                    }));
                    WaitForTags(() => revealed);
                    Pump();
                    var pastedNames = grid.SelectedItems.Cast<FileSystemItem>().Select(item => item.Name).ToHashSet();
                    Assert(revealed && pastedNames.SetEquals(["newly-pasted.txt", "fixture.txt"]) &&
                        grid.IsKeyboardFocusWithin && grid.CurrentItem is FileSystemItem focused && pastedNames.Contains(focused.Name),
                        "Paste reveal waits for published rows and focuses one of the two selected destinations");
                }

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
