using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Pages;

internal static partial class Program
{
    private static void CheckDialogFocus(WindowSettingsService service)
    {
        var flags = BindingFlags.Instance | BindingFlags.NonPublic;
        var type = typeof(ExplorerPage).Assembly.GetType("FastExplorer.Helpers.FileListDialogFocus")!;
        object? Capture(ExplorerViewModel model) => type.GetMethod("Capture", BindingFlags.Static | BindingFlags.NonPublic)!.Invoke(null, [model]);
        void Restore(object bookmark) => Await((Task)type.GetMethod("RestoreAsync", flags)!.Invoke(bookmark, null)!);
        foreach (bool split in new[] { false, true })
        foreach (var placement in new[] { TabDisplayMode.Top, TabDisplayMode.Side })
        foreach (var mode in new[] { ViewMode.Details, ViewMode.List })
        {
            var owner = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service) { TabDisplayMode = placement };
            var first = Tab("dialog-focus", service);
            owner.Tabs.Add(first); owner.SelectedTab = first;
            if (split) owner.ToggleSplitPaneCommand.Execute(null);
            var tabs = split ? new[] { owner.SelectedLeftPaneTab!, owner.SelectedRightPaneTab! } : [first];
            foreach (var tab in tabs)
            {
                tab.ViewModel.IsHomePage = false; tab.ViewModel.ViewMode = mode;
                tab.ViewModel.Items.Add(new FileSystemItem { Name = "fixture", FullPath = "C:\\dialog-focus\\fixture" });
            }
            var page = new ExplorerPage(owner);
            SetField(page, "_cachedWindowSettingsService", service);
            var window = new Window { Content = page, Width = 1200, Height = 600, Left = -10000, Top = -10000, ShowInTaskbar = false };
            try
            {
                window.Show(); window.Activate(); Pump();
                foreach (var tab in tabs)
                {
                    var list = Descendants<ItemsControl>(page).Single(c => c.IsVisible && ReferenceEquals(c.DataContext, tab) && c is DataGrid or ListView);
                    list.Focus(); Keyboard.Focus(list); Pump();
                    Assert(list.IsKeyboardFocusWithin, "Dialog source list owns focus");
                    var bookmark = Capture(tab.ViewModel);
                    Assert(bookmark != null, "Dialog captures the originating list");
                    Assert(Capture(tabs.FirstOrDefault(t => t != tab)?.ViewModel ?? new ExplorerViewModel(new FileSystemService(), windowSettingsService: service)) == null,
                        "Dialog must not capture a different command target");
                    if (list is DataGrid grid)
                    {
                        grid.ScrollIntoView(grid.Items[0]); grid.UpdateLayout();
                        Keyboard.Focus(Descendants<DataGridCell>(grid).First(c => c.IsVisible)); Pump();
                        Assert(grid.IsKeyboardFocusWithin && !ReferenceEquals(Keyboard.FocusedElement, grid), "Dialog returns to a row cell");
                        Restore(bookmark!); Pump();
                        Assert(ReferenceEquals(Keyboard.FocusedElement, grid), "Recovery promotes a soon-to-be-deleted cell to the stable grid");
                    }
                    Keyboard.ClearFocus(); Pump();
                    Assert(Keyboard.FocusedElement == null, "Simulated dialog closure cleared keyboard focus");
                    Restore(bookmark!); Pump();
                    Assert(ReferenceEquals(Keyboard.FocusedElement, list), $"{split}/{placement}/{mode}: dialog close/cancel restores list focus");

                    // A deleted row is irrelevant: recovery targets the stable list control.
                    var saved = tab.ViewModel.Items.ToArray(); tab.ViewModel.Items.Clear();
                    Keyboard.ClearFocus(); Restore(bookmark!); Pump();
                    Assert(ReferenceEquals(Keyboard.FocusedElement, list), "Empty/deleted list still receives shortcuts");
                    foreach (var item in saved) tab.ViewModel.Items.Add(item);
                    foreach (var editor in Descendants<TextBox>(page).Where(t => t.IsVisible && t.Focusable).ToArray())
                    {
                        editor.Focus(); Keyboard.Focus(editor); Pump();
                        Assert(Capture(tab.ViewModel) == null, "Text input must not capture list focus");
                        Restore(bookmark!); Pump();
                        Assert(ReferenceEquals(Keyboard.FocusedElement, editor), "Deferred dialog completion must not steal editor focus");
                    }
                    if (split)
                    {
                        var other = Descendants<ItemsControl>(page).Single(c => c.IsVisible && ReferenceEquals(c.DataContext, tabs.Single(t => t != tab)) && c is DataGrid or ListView);
                        Keyboard.Focus(other); Restore(bookmark!); Pump();
                        Assert(other.IsKeyboardFocusWithin, "Dialog completion must not steal the opposite pane's focus");
                    }
                    list.DataContext = new object(); Keyboard.ClearFocus(); Restore(bookmark!); Pump();
                    Assert(Keyboard.FocusedElement == null, "Changed tab must invalidate recovery");
                    list.ClearValue(FrameworkElement.DataContextProperty);
                }
            }
            finally { window.Close(); Pump(); }
        }
    }
}
