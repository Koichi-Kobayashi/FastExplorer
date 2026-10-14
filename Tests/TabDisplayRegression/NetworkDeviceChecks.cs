using System.IO;
using System.Reflection;
using System.Diagnostics;
using System.Windows.Input;
using System.Runtime.CompilerServices;
using System.Windows;
using System.Windows.Controls;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.ViewModels.Windows;
using FastExplorer.Views.Pages;

internal static partial class Program
{
    private static void CheckNetworkDevices(Application app, string root, string theme)
    {
        const BindingFlags hidden = BindingFlags.Instance | BindingFlags.NonPublic;
        var service = FakeService(Path.Combine(root, "network-devices-" + theme + ".json"));
        var owner = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service);
        var tab = (ExplorerTab)typeof(ExplorerPageViewModel).GetMethod("CreateTabInternal", hidden)!.Invoke(owner, [null, true])!;
        Models.Add(tab.ViewModel); owner.Tabs.Add(tab); tab.IsItemsLoaded = true;
        var rows = Enum.GetValues<NetworkDeviceCategory>().Select((category, index) => new FileSystemItem
        {
            Name = "Device " + category, FullPath = category == NetworkDeviceCategory.Computer ? @"\\MockServer" : "device-test-" + index,
            IsDirectory = category == NetworkDeviceCategory.Computer,
            Kind = category == NetworkDeviceCategory.Computer ? FileSystemItemKind.NetworkComputer : FileSystemItemKind.NetworkDevice,
            NetworkCategory = category
        }).ToArray();
        int loads = 0, invocations = 0;
        void Configure(ExplorerTab value)
        {
            typeof(ExplorerViewModel).GetProperty("NetworkItemsLoader", hidden)!.SetValue(value.ViewModel,
                (Func<string, CancellationToken, Task<IReadOnlyList<FileSystemItem>>>)((_, _) =>
                { loads++; return Task.FromResult<IReadOnlyList<FileSystemItem>>(rows); }));
            typeof(ExplorerViewModel).GetProperty("NetworkDeviceInvokerOverride", hidden)!.SetValue(value.ViewModel,
                (Func<FileSystemItem, Task>)(_ => { invocations++; return Task.CompletedTask; }));
        }
        Configure(tab); tab.ViewModel.NavigateToHome(addToHistory: false); owner.SelectedTab = tab;
        var page = new ExplorerPage(owner); SetField(page, "_cachedWindowSettingsService", service);
        var window = new Window { Content = page, Width = 1200, Height = 600, Left = -10000, Top = -10000, ShowInTaskbar = false };
        var bindingTrace = new StringWriter();
        using var listener = new TextWriterTraceListener(bindingTrace);
        var previousTraceLevel = PresentationTraceSources.DataBindingSource.Switch.Level;
        PresentationTraceSources.DataBindingSource.Switch.Level = SourceLevels.Error;
        PresentationTraceSources.DataBindingSource.Listeners.Add(listener);
        try
        {
            window.Show(); Pump();
            // Exercise the actual NavigationView internal target/await route without menu startup I/O.
            var navigation = (MainWindowViewModel)RuntimeHelpers.GetUninitializedObject(typeof(MainWindowViewModel));
            SetField(navigation, "_menuItems", new System.Collections.ObjectModel.ObservableCollection<object>());
            Invoke(navigation, "InitializeMenuStructure");
            Assert(navigation.MenuItems.OfType<Wpf.Ui.Controls.NavigationViewItem>().Count(item => Equals(item.Tag, NetworkBrowserService.RootPath)) == 1 &&
                !navigation.MenuItems.OfType<Wpf.Ui.Controls.NavigationViewItem>().Any(item => Equals(item.Tag, "NETWORK")),
                "NavigationView network metadata uses the same canonical path as restoration");
            SetField(navigation, "_cachedExplorerPageViewModel", owner);
            var request = (Task)typeof(MainWindowViewModel).GetMethod("NavigateToPathInternal", hidden)!.Invoke(navigation, [NetworkBrowserService.RootPath])!;
            Await(request); Pump();
            Assert(loads == 1 && tab.CurrentPath == NetworkBrowserService.RootPath, "NavigationView awaits exactly one network request");
            void Check(ExplorerTab value)
            {
                Await(value.ViewModel.NavigateToDirectoryAsync(NetworkBrowserService.RootPath)); Pump();
                var list = Descendants<ListView>(page).Single(l => l.IsVisible && ReferenceEquals(l.DataContext, value));
                Assert(list.View == null && list.ItemTemplate == page.Resources["NetworkDeviceTemplate"], theme + ": dedicated grouped device template");
                Assert(value.ViewModel.FilteredItemsView!.Groups!.Count == 5 && list.Items.Count == 5, "Only populated categories are displayed");
                Assert(!Descendants<DataGrid>(page).Any(grid => grid.IsVisible && ReferenceEquals(grid.DataContext, value)), "Network root hides ordinary file details without changing ViewMode");
                Assert(Descendants<Wpf.Ui.Controls.SymbolIcon>(list).Any(icon => icon.Symbol == Wpf.Ui.Controls.SymbolRegular.PlugConnected24), "Network devices use theme-aware modern symbols");
                var preview = Environment.GetEnvironmentVariable("FASTEXPLORER_NETWORK_PREVIEW_DIR");
                if (!string.IsNullOrWhiteSpace(preview))
                {
                    Directory.CreateDirectory(preview);
                    var image = new System.Windows.Media.Imaging.RenderTargetBitmap((int)page.ActualWidth, (int)page.ActualHeight, 96, 96, System.Windows.Media.PixelFormats.Pbgra32);
                    image.Render(page);
                    var encoder = new System.Windows.Media.Imaging.PngBitmapEncoder();
                    encoder.Frames.Add(System.Windows.Media.Imaging.BitmapFrame.Create(image));
                    using var output = File.Create(Path.Combine(preview, "network-" + theme + ".png"));
                    encoder.Save(output);
                }
                Invoke(page, "FocusFileListFirstItem", value); Pump();
                Assert(list.IsKeyboardFocusWithin, "Device navigation focuses the visible grouped list");
                foreach (var device in rows.Where(row => row.Kind == FileSystemItemKind.NetworkDevice))
                {
                    int before = invocations;
                    Await(value.ViewModel.NavigateToItemCommand.ExecuteAsync(device));
                    Assert(invocations == before + 1 && value.CurrentPath == NetworkBrowserService.RootPath, "Device invokes Windows default action without filesystem navigation: " + device.NetworkCategory);
                }
                bool oldDevicesAtSwitch = false;
                System.ComponentModel.PropertyChangedEventHandler observeSwitch = (_, args) =>
                {
                    if (args.PropertyName == nameof(ExplorerViewModel.IsNetworkRoot) && !value.ViewModel.IsNetworkRoot)
                        oldDevicesAtSwitch |= value.ViewModel.Items.Any(item => item.IsNetworkResource);
                };
                value.ViewModel.PropertyChanged += observeSwitch;
                try { Await(value.ViewModel.NavigateToDirectoryAsync(root)); Pump(); }
                finally { value.ViewModel.PropertyChanged -= observeSwitch; }
                Assert(!oldDevicesAtSwitch, "Old network devices must be removed before switching to file details");
                Assert(!value.ViewModel.IsNetworkRoot && Descendants<DataGrid>(page).Any(grid => grid.IsVisible && ReferenceEquals(grid.DataContext, value)), "Ordinary Details layout restores after leaving network");
                Await(value.ViewModel.NavigateToDirectoryAsync(NetworkBrowserService.RootPath)); Pump();
                list = Descendants<ListView>(page).Single(l => l.IsVisible && ReferenceEquals(l.DataContext, value));
                var back = new MouseButtonEventArgs(Mouse.PrimaryDevice, 0, MouseButton.XButton1) { RoutedEvent = Mouse.PreviewMouseDownEvent };
                list.RaiseEvent(back); Pump();
                for (int wait = 0; value.CurrentPath != root && wait < 300; wait++) { Pump(); Thread.Sleep(5); }
                Assert(back.Handled && value.CurrentPath == root, "Mouse Back leaves the network view in its own pane");
                Await(value.ViewModel.NavigateToDirectoryAsync(NetworkBrowserService.RootPath)); Pump();
            }
            Check(tab);
            owner.ToggleSplitPaneCommand.Execute(null); Pump();
            var right = owner.SelectedRightPaneTab!; Configure(right); right.IsItemsLoaded = true; Models.Add(right.ViewModel);
            foreach (var mode in new[] { TabDisplayMode.Top, TabDisplayMode.Side })
            {
                owner.TabDisplayMode = mode; Pump();
                Check(tab); Check(right);
            }
            int beforeCreation = loads;
            var created = (ExplorerTab)typeof(MainWindowViewModel).GetMethod("CreateNewTabForPath", hidden)!
                .Invoke(navigation, [owner, NetworkBrowserService.RootPath])!;
            Models.Add(created.ViewModel);
            Assert(created.ViewModel.CurrentPath == "" && !(bool)typeof(ExplorerViewModel).GetProperty("IsNavigationPending", hidden)!.GetValue(created.ViewModel)! && loads == beforeCreation,
                "NavigationView-created tab does not start an eager duplicate network request");
            Assert(!bindingTrace.ToString().Contains("ListViewItemHeight", StringComparison.Ordinal), "No detached ListViewItem row-height ancestor binding errors");
        }
        finally
        {
            window.Close(); Pump(); PresentationTraceSources.DataBindingSource.Listeners.Remove(listener);
            PresentationTraceSources.DataBindingSource.Switch.Level = previousTraceLevel;
        }
    }
}
