using System.Diagnostics;
using System.IO;
using System.Text.Json;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using FastExplorer.Controls;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Pages;

internal static partial class Program
{
    // Opt-in, reads only three user-approved Shell metadata samples. Real application XAML and
    // view models are hosted with isolated preferences; this is not the normal application EXE.
    private static void CheckNativeUiStatusPage(string root, string theme)
    {
        const string folder = @"C:\Users\kobayashi\OneDrive";
        string[] names = ["図1.png", "aws", "Microsoft File Share"];
        var service = (WindowSettingsService)FastExplorer.App.Services.GetService(typeof(WindowSettingsService))!;
        service.SetDetailsColumns(DetailsColumnSetting.Defaults());
        var vm = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service);
        var tabs = new[] { Tab("OneDrive left", service), Tab("OneDrive right", service) };
        foreach (var tab in tabs)
        {
            var session = new CloudStatusSession(() => Task.FromResult<IReadOnlyList<(string, string)>>([("Personal", folder)]));
            SetField(tab.ViewModel, "_cloudStatus", session);
            tab.ViewModel.CurrentPath = folder; tab.CurrentPath = folder;
            tab.ViewModel.IsHomePage = false; tab.ViewModel.ViewMode = ViewMode.Details;
            foreach (string name in names) tab.ViewModel.Items.Add(new FileSystemItem { Name = name, FullPath = Path.Combine(folder, name), IsDirectory = !name.EndsWith(".png") });
        }
        vm.Tabs.Add(tabs[0]); vm.RightPaneTabs.Add(tabs[1]); vm.SelectedTab = tabs[0]; vm.SelectedRightPaneTab = tabs[1];
        var page = new ExplorerPage(vm); SetField(page, "_cachedWindowSettingsService", service);
        var window = new Window { Content = page, Width = 1200, Height = 600, Left = -10000, Top = -10000, ShowActivated = false, ShowInTaskbar = false };
        void Until(Func<bool> done)
        {
            var watch = Stopwatch.StartNew();
            while (!done()) { if (watch.ElapsedMilliseconds > 30000) throw new TimeoutException("Native application page presentation"); Pump(); Thread.Sleep(1); }
        }
        var cacheBefore = CloudStatusCache.Shared.Statistics;
        var firstWatch = Stopwatch.StartNew();
        double firstLayoutMs = 0, resolvedMs = 0;
        try
        {
            window.Show(); Pump(); firstLayoutMs = firstWatch.Elapsed.TotalMilliseconds;
            foreach (bool split in new[] { false, true })
            {
                if (split) { vm.ToggleSplitPaneCommand.Execute(null); Pump(); }
                foreach (var mode in new[] { TabDisplayMode.Top, TabDisplayMode.Side })
                foreach (var density in Enum.GetValues<DisplayDensity>())
                {
                    vm.ChangeTabDisplayModeCommand.Execute(mode);
                    foreach (var tab in tabs) tab.ViewModel.ApplyDisplayDensity(density);
                    Pump();
                    Until(() => Descendants<CloudStatusImage>(page).Where(v => v.IsVisible).Count(v => v.UsesPresentation) == (split ? 6 : 3));
                    if (resolvedMs == 0) resolvedMs = firstWatch.Elapsed.TotalMilliseconds;
                    var views = Descendants<CloudStatusImage>(page).Where(v => v.IsVisible).ToArray();
                    foreach (var view in views)
                    {
                        Assert(view.DisplayedImages.Count == (view.Item!.Name == "図1.png" ? 2 : 1), "Native production page exact badge count " + view.Item.Name);
                        Assert(view.Height <= tabs[0].ViewModel.ListViewItemHeight, "Production badge strip fits density row");
                    }
                    string output = Path.GetFullPath($"logs/uistatus-application-page-{theme}-{mode}-{(split ? "Split" : "Single")}-{density}.png");
                    var image = new RenderTargetBitmap((int)page.ActualWidth, (int)page.ActualHeight, 96, 96, PixelFormats.Pbgra32); image.Render(page);
                    var encoder = new PngBitmapEncoder(); encoder.Frames.Add(BitmapFrame.Create(image)); using (var stream = File.Create(output)) encoder.Save(stream);
                    Console.WriteLine(JsonSerializer.Serialize(new { theme, mode = mode.ToString(), split, density = density.ToString(), output,
                        rows = views.Select(v => new { v.Item!.Name, count = v.DisplayedImages.Count, v.ToolTip }) }));
                }
            }
            var grids = Descendants<DataGrid>(page).Where(g => g.IsVisible).ToArray();
            var left = grids.Single(g => ReferenceEquals(g.DataContext, tabs[0]));
            var right = grids.Single(g => ReferenceEquals(g.DataContext, tabs[1]));
            DragColumn(left, "CloudStatus", 42); DragColumn(right, "CloudStatus", 87);
            Assert(ColumnWidth(left, "CloudStatus") == 42 && ColumnWidth(right, "CloudStatus") == 87, "Native composition preserves independent pane widths");
            long generation = tabs[0].ViewModel.CloudStatus.Generation;
            tabs[0].ViewModel.CloudStatus.Refresh();
            Until(() => Descendants<CloudStatusImage>(left).Where(v => v.IsVisible).All(v => v.UsesPresentation && v.DisplayedStatus!.Generation > generation));
            var cacheAfter = CloudStatusCache.Shared.Statistics;
            Console.WriteLine(JsonSerializer.Serialize(new { kind = "NativePagePerformance", theme, firstLayoutMs, resolvedMs, queries = cacheAfter.Queries - cacheBefore.Queries, hits = cacheAfter.Hits - cacheBefore.Hits }));
            Assert(Descendants<CloudStatusImage>(left).Single(v => v.Item?.Name == "図1.png").DisplayedImages.Count == 2, "Native F5 metadata refresh retains both images");
        }
        finally { window.Close(); foreach (var tab in tabs) tab.ViewModel.CleanupTabResources(); service.SetDetailsColumns(DetailsColumnSetting.Defaults()); }
    }
}
