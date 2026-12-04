using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using FastExplorer.Models;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Pages;

internal static partial class Program
{
    private static void CheckNavigationHeaderSynchronization(FastExplorer.Services.WindowSettingsService service, string root)
    {
        var owner = new ExplorerPageViewModel(new FastExplorer.Services.FileSystemService(), windowSettingsService: service);
        string parent = System.IO.Path.Combine(root, "HeaderParent");
        string child = System.IO.Path.Combine(parent, "HeaderChild");
        System.IO.Directory.CreateDirectory(System.IO.Path.Combine(child, "SampleFolder"));
        var tab = (ExplorerTab)owner.GetType().GetMethod("CreateTabInternal", System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic)!.Invoke(owner, new object[] { parent, true })!;
        string homeTitle = tab.Title;
        Models.Add(tab.ViewModel);
        tab.IsItemsLoaded = true;
        owner.Tabs.Add(tab); owner.SelectedTab = tab;
        // Do not pump the dispatcher: header/path must already agree before another click.
        tab.ViewModel.CurrentPath = child;
        Assert(tab.CurrentPath == child && tab.Title == "HeaderChild",
            "A navigated tab must immediately publish its path and matching folder header");
        foreach (var path in new[] { child + "\\", child + "/", @"C:\Users\Example\.aws\", @"C:\Users\Example\.aws/" })
        {
            tab.ViewModel.CurrentPath = path;
            string expected = path.Contains(".aws") ? ".aws" : "HeaderChild";
            Assert(tab.CurrentPath == path && tab.Title == expected,
                "A folder with a trailing separator must keep its folder title: " + path);
        }
        foreach (var path in new[] { @"C:\", "C:/", @"\\server\share\" })
        {
            tab.ViewModel.CurrentPath = path;
            Assert(tab.Title == (path.StartsWith("C:") ? "C:" : @"\\server\share"),
                "Drive roots and UNC share titles must remain correct: " + path);
        }
        tab.ViewModel.CurrentPath = parent;
        Assert(tab.CurrentPath == parent && tab.Title == "HeaderParent",
            "Parent navigation must not require an input event to synchronize the tab header");
        tab.ViewModel.CurrentPath = string.Empty;
        Assert(tab.CurrentPath == "" && tab.Title == homeTitle,
            "Home navigation must immediately synchronize the tab header");
        var fileSystem = new FastExplorer.Services.FileSystemService();
        Assert(fileSystem.GetParentPath(child + "\\") == parent,
            "The parent of a trailing-separator folder must not be that folder itself");
        Assert(fileSystem.GetParentPath(child + "/") == parent,
            "Forward-slash completion must also navigate to the actual parent");
        Assert(fileSystem.GetParentPath(@"C:\") == "",
            "A drive root must retain its empty parent");
        Await(tab.ViewModel.NavigateToDirectoryAsync(parent));
        var commands = new FastExplorer.Services.CommandBarService(fileSystem);
        commands.NavigationRequested += (path, _) => tab.ViewModel.NavigateToDirectoryAsync(path);
        var cd = commands.ParseInput("cd \"" + child + "\\\"", 0, parent, false);
        var execution = commands.ExecuteCommandAsync(cd);
        Await(execution);
        Assert(execution.Result.Success && tab.ViewModel.CurrentPath == child && tab.Title == "HeaderChild",
            "Real cd with a completion separator must finish at the folder with a matching header");
        tab.ViewModel.NavigateToParentDirectoryCommand.Execute(null);
        WaitForNavigation(tab, parent);
        Assert(tab.ViewModel.CurrentPath == parent && tab.Title == "HeaderParent",
            "The first parent-navigation action after cd must actually reach the parent");

    }

    private static void CheckListSelectionCommand(ExplorerPage page, Grid pane, ExplorerViewModel model, int targetPane)
    {
        var previous = model.ViewMode;
        var item = new FileSystemItem { Name = "selection-audit.txt", FullPath = @"C:\selection-audit.txt" };
        model.Items.Add(item);
        try
        {
            model.ViewMode = ViewMode.List; Pump(); pane.UpdateLayout();
            var list = Descendants<ListView>(pane).Single(v => v.DataContext is ExplorerTab tab && ReferenceEquals(tab.ViewModel, model));
            list.SelectedItems.Clear();
            var bar = GetField(page, "_commandBar")!;
            var commands = (FastExplorer.Services.CommandBarService)GetField(bar, "_commandBarService")!;
            var execution = commands.ExecuteCommandAsync(commands.ParseInput("select *", targetPane, model.CurrentPath, page.ViewModel.IsSplitPaneEnabled));
            Await(execution);
            Assert(execution.Result.Success, "select command must execute successfully");
            Assert(list.SelectedItems.Contains(item), "10 select * must select the visible List view, rather than a cached/hidden DataGrid");
        }
        finally { model.Items.Remove(item); model.ViewMode = previous; Pump(); }
    }

    private static void CheckCommandNavigationDoubleClick(ExplorerPage page, Grid pane, ExplorerViewModel model, int targetPane)
    {
        var list = Descendants<ListView>(pane).Single(v => v.DataContext is ExplorerTab tab && ReferenceEquals(tab.ViewModel, model));
        Assert(list.FocusVisualStyle == null, "The file list must not draw an outer keyboard focus frame");
        var fileGrid = Descendants<DataGrid>(pane).Single(v => v.DataContext is ExplorerTab tab && ReferenceEquals(tab.ViewModel, model));
        Assert(fileGrid.FocusVisualStyle == null, "The file grid must not draw an outer keyboard focus frame");
        // Preserve the real commands while observing exactly which navigation is requested.
        _ = model.NavigateToParentDirectoryCommand;
        _ = model.NavigateToItemCommand;
        var parentCommand = GetField(model, "navigateToParentDirectoryCommand");
        var itemCommand = GetField(model, "navigateToItemCommand");
        var previousSelection = model.SelectedItem;
        int parents = 0, items = 0;
        var selected = new FileSystemItem { Name = "Selected folder", FullPath = @"C:\Selected folder", IsDirectory = true };
        model.Items.Add(selected);
        try
        {
            Console.WriteLine("Checking command focus and double-click navigation for pane " + targetPane);
            SetField(model, "navigateToParentDirectoryCommand",
                new CommunityToolkit.Mvvm.Input.AsyncRelayCommand(() => { parents++; return Task.CompletedTask; }));
            SetField(model, "navigateToItemCommand", new CommunityToolkit.Mvvm.Input.AsyncRelayCommand<FileSystemItem?>(_ => { items++; return Task.CompletedTask; }));
            Invoke(page, "CommandBarControl_FocusPaneRequested", page, targetPane);
            Assert(fileGrid.IsKeyboardFocusWithin, "Command completion must focus the visible grid in the selected pane");
            SetField(page, "_isBoxSelecting", true);
            SetField(page, "_boxSelectDataGrid", fileGrid);
            fileGrid.RaiseEvent(new MouseButtonEventArgs(Mouse.PrimaryDevice, 0, MouseButton.Left)
            { RoutedEvent = UIElement.PreviewMouseLeftButtonUpEvent, Source = fileGrid });
            Assert(!(bool)GetField(page, "_isBoxSelecting")! && GetField(page, "_boxSelectDataGrid") == null,
                "Mouse up must end the grid's selection capture on the first click");
            model.SelectedItem = selected;
            var empty = new MouseButtonEventArgs(Mouse.PrimaryDevice, 0, MouseButton.Left)
            { RoutedEvent = Control.MouseDoubleClickEvent, Source = list };
            Invoke(page, "ListView_MouseDoubleClick", list, empty);
            Assert(empty.Handled && parents == 1 && items == 0, "First empty-space double click after command focus must go up despite a retained selection");

            var row = new ListViewItem { DataContext = selected };
            var onItem = new MouseButtonEventArgs(Mouse.PrimaryDevice, 0, MouseButton.Left)
            { RoutedEvent = Control.MouseDoubleClickEvent, Source = row };
            Invoke(page, "ListView_MouseDoubleClick", list, onItem);
            Assert(onItem.Handled && parents == 1 && items == 1, "Double clicking an actual item must still open that item");
        }
        finally
        {
            SetField(model, "navigateToParentDirectoryCommand", parentCommand);
            SetField(model, "navigateToItemCommand", itemCommand);
            model.SelectedItem = previousSelection;
            model.Items.Remove(selected);
        }
    }
}
