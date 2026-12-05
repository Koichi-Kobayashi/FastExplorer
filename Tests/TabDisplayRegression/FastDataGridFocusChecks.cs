#if FASTDATAGRID_DETAILS
using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Pages;
using FastGrid = FastDataGrid.FastDataGrid;

internal static partial class Program
{
    private static void CheckFastGridInitialFocus(WindowSettingsService service, string root)
    {
        var vm = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service);
        var first = AddTab("focus-first");
        var second = AddTab("focus-second");
        vm.SelectedTab = first;

        var page = new ExplorerPage(vm);
        SetField(page, "_cachedWindowSettingsService", service);
        var container = new DockPanel();
        container.Children.Add(page);
        var window = new Window { Content = container, Width = 1000, Height = 620, ShowInTaskbar = false };
        try
        {
            window.Show();
            window.Activate();
            SettleColumns(() => GridFor(first) is { IsKeyboardFocused: true, SelectedIndex: 0 },
                "Startup focuses and selects the first file in the trial.");
            vm.SelectedTab = second;
            SettleColumns(() => GridFor(second)?.IsKeyboardFocused == true, "Switching tabs focuses the newly displayed trial.");

            vm.SelectedTab = first;
            var input = new TextBox();
            DockPanel.SetDock(input, Dock.Top);
            container.Children.Insert(0, input);
            input.UpdateLayout();
            Keyboard.Focus(input);
            Pump();
            Assert(input.IsKeyboardFocused && GridFor(first)?.IsKeyboardFocused == false,
                "An edit field focused while the trial loads keeps keyboard input.");
        }
        finally { window.Close(); }

        FastGrid? GridFor(ExplorerTab tab) => Descendants<FastGrid>(page)
            .SingleOrDefault(grid => grid.IsVisible && ReferenceEquals(grid.DataContext, tab));

        ExplorerTab AddTab(string name)
        {
            var folder = Directory.CreateDirectory(Path.Combine(root, name)).FullName;
            File.WriteAllText(Path.Combine(folder, "first.txt"), "");
            var tab = Tab(name, service);
            vm.Tabs.Add(tab);
            tab.ViewModel.ViewMode = ViewMode.Details;
            Await(tab.ViewModel.TryNavigateToPathAsync(folder));
            return tab;
        }
    }
}
#endif
