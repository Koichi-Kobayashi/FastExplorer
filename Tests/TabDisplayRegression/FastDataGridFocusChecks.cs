#if FASTDATAGRID_DETAILS
using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Interop;
using FastExplorer.Controls;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Pages;
using FastGrid = FastDataGrid.FastDataGrid;

internal static partial class Program
{
    private static void CheckFastGridInitialFocus(WindowSettingsService service, string root)
    {
        var vm = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service)
        {
            TabDisplayMode = TabDisplayMode.Side
        };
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

            var strip = Descendants<SideTabStrip>(page).Single(control => control.IsVisible);
            var tabList = (ListBox)strip.FindName("TabList");
            var tabRow = (ListBoxItem)tabList.ItemContainerGenerator.ContainerFromItem(second);
            Assert(tabRow.Focus(), "The selected side tab can retain focus before typing.");
            var handle = new WindowInteropHelper(window).Handle;
            foreach (char character in "micro")
            {
                Assert(PostSideTabKey(handle, 0x0102, character, 1), "Enqueue filename text input.");
                Pump();
                var expectedName = character == 'm' ? "map.txt" : "micro.txt";
                Assert(GridFor(second)?.IsKeyboardFocused == true && second.ViewModel.SelectedItem?.Name == expectedName,
                    "Typing transfers focus to the list and selects the matching filename prefix.");
            }

            vm.SelectedTab = first;
            var input = new TextBox();
            DockPanel.SetDock(input, Dock.Top);
            container.Children.Insert(0, input);
            input.UpdateLayout();
            Keyboard.Focus(input);
            Pump();
            Assert(PostSideTabKey(handle, 0x0102, 'm', 1), "Enqueue text while editing.");
            Pump();
            Assert(input.IsKeyboardFocused && input.Text == "m" && GridFor(first)?.IsKeyboardFocused == false,
                "An edit field focused while the trial loads keeps keyboard input.");
        }
        finally { window.Close(); }

        FastGrid? GridFor(ExplorerTab tab) => Descendants<FastGrid>(page)
            .SingleOrDefault(grid => grid.IsVisible && ReferenceEquals(grid.DataContext, tab));

        ExplorerTab AddTab(string name)
        {
            var folder = Directory.CreateDirectory(Path.Combine(root, name)).FullName;
            File.WriteAllText(Path.Combine(folder, "first.txt"), "");
            File.WriteAllText(Path.Combine(folder, "map.txt"), "");
            File.WriteAllText(Path.Combine(folder, "micro.txt"), "");
            var tab = Tab(name, service);
            vm.Tabs.Add(tab);
            tab.ViewModel.ViewMode = ViewMode.Details;
            Await(tab.ViewModel.TryNavigateToPathAsync(folder));
            return tab;
        }
    }
}
#endif
