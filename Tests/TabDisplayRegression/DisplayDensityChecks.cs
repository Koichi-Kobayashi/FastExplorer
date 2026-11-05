using System.IO;
using System.Text.Json;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Xml.Linq;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;

internal static partial class Program
{
    private static void CheckDisplayDensity(Application app, string root)
    {
        var service = FakeService(Path.Combine(root, "density.json"));
        foreach (var invalid in new[] { "999", "-1", "\"unknown\"", "null", "true", "{}", "[]", "1.25" })
        {
            var settings = JsonSerializer.Deserialize<WindowSettings>("{\"Width\":777,\"DisplayDensity\":" + invalid + "}")!;
            Assert(settings.DisplayDensity == DisplayDensity.Standard && settings.Width == 777, "Invalid density preserves other settings: " + invalid);
        }
        Assert(JsonSerializer.Deserialize<WindowSettings>("{\"Width\":777}")!.DisplayDensity == DisplayDensity.Standard, "Legacy JSON defaults to standard");
        var owner = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service);
        var tab = Tab("Density", service);
        var hidden = Tab("Hidden", service);
        owner.Tabs.Add(tab); owner.Tabs.Add(hidden); owner.SelectedTab = tab;
        tab.ViewModel.IsHomePage = false;
        for (int i = 0; i < 200; i++) tab.ViewModel.Items.Add(new FileSystemItem
        {
            Name = "Density item " + i, FullPath = Path.Combine(root, "item" + i + ".txt"),
            Tags = i == 0 ? Enumerable.Range(0, 8).Select(n => new TagBadge { DisplayName = "Tag " + n }).ToArray() : Array.Empty<TagBadge>()
        });
        var page = new FastExplorer.Views.Pages.ExplorerPage(owner);
        page.Background = (Brush)app.FindResource("ApplicationBackgroundBrush");
        SetField(page, "_cachedWindowSettingsService", service);
        var window = new Window { Content = page, Width = 1200, Height = 600, Left = -10000, Top = -10000, ShowActivated = false, ShowInTaskbar = false };
        try
        {
            window.Show(); Pump();
            Console.WriteLine($"Density WPF layout: DPI scale {VisualTreeHelper.GetDpi(window).DpiScaleY:0.##}; physical DPI variants require manual verification.");
            foreach (var split in new[] { false, true })
            {
                if (owner.IsSplitPaneEnabled != split) owner.ToggleSplitPaneCommand.Execute(null);
                var right = owner.SelectedRightPaneTab;
                if (right != null) right.ViewModel.IsHomePage = false;
                foreach (var mode in new[] { TabDisplayMode.Top, TabDisplayMode.Side })
                {
                    owner.ChangeTabDisplayModeCommand.Execute(mode); Pump();
                    foreach (var density in Enum.GetValues<DisplayDensity>())
                    {
                        // Ensure a change even when repeating the same selected density.
                        service.SetDisplayDensity(density == DisplayDensity.Standard ? DisplayDensity.Compact : DisplayDensity.Standard);
                        service.SetDisplayDensity(density); Pump(); window.UpdateLayout();
                        var sizes = density switch { DisplayDensity.Compact => (20d, 10.5, 16d), DisplayDensity.Standard => (24d, 13d, 18d), _ => (30d, 14d, 20d) };
                        Assert(tab.ViewModel.ListViewItemHeight == sizes.Item1 && tab.ViewModel.ListViewFontSize == sizes.Item2 && tab.ViewModel.DetailsIconSize == sizes.Item3, "Density dimensions " + density);
                        Assert(hidden.ViewModel.DisplayDensity == density && hidden.ViewModel.TemporaryZoom == 1, "Hidden tab updated");
                        var grids = Descendants<DataGrid>(page).Where(g => g.IsVisible && g.DataContext is ExplorerTab).ToArray();
                        Assert(grids.Length == (split ? 2 : 1), "Density grids in " + mode + "/" + split);
                        var grid = grids.Single(g => ReferenceEquals(g.DataContext, tab));
                        var row = (DataGridRow)grid.ItemContainerGenerator.ContainerFromIndex(0);
                        Assert(row != null && double.IsNaN(grid.RowHeight), "Rows use content measurement");
                        Assert(Math.Abs(row!.MinHeight - sizes.Item1) < .001 && row.ActualHeight >= sizes.Item1 - .01, "Bound row minimum");
                        var detachedRow = new DataGridRow { Style = grid.RowStyle };
                        Assert(Math.Abs(detachedRow.MinHeight - sizes.Item1) < .001,
                            "A detached details row can resolve its minimum height without a DataGrid ancestor");
                        var simpleRow = (DataGridRow)grid.ItemContainerGenerator.ContainerFromIndex(1);
                        Assert(simpleRow != null && Math.Abs(simpleRow.ActualHeight - sizes.Item1) < 1, "Simple row matches base density height");
                        var text = Descendants<TextBlock>(row).First(t => t.Text == "Density item 0");
                        Assert(Math.Abs(text.FontSize - sizes.Item2) < .001, "Name font binding");
                        Assert(Descendants<FastExplorer.Controls.ShellIconImage>(row).Any(i => Math.Abs(i.Width - sizes.Item3) < .001), "Name icon binding");
                        var tags = Descendants<TextBlock>(row).Where(t => t.Text.StartsWith("Tag ")).ToArray();
                        Assert(tags.Length == 8 && tags.All(t => Math.Abs(t.FontSize - sizes.Item2) < .001), "All wrapped tags use density font");
                        Assert(row.ActualHeight > row.MinHeight && tags.All(t => t.ActualHeight >= t.DesiredSize.Height - 1), "Wrapped tags grow row without vertical clipping");
                        Assert(tags.All(t => t.TranslatePoint(new Point(0, t.ActualHeight), row).Y <= row.ActualHeight + 1), "Wrapped tags stay inside measured row");
                        if (!split && mode == TabDisplayMode.Top)
                        {
                            Console.WriteLine($"{density}: simple row {simpleRow!.ActualHeight:0.##} DIP; wrapped tags row {row.ActualHeight:0.##} DIP.");
                            var bitmap = new RenderTargetBitmap((int)page.ActualWidth, (int)page.ActualHeight, 96, 96, PixelFormats.Pbgra32);
                            bitmap.Render(page);
                            var encoder = new PngBitmapEncoder(); encoder.Frames.Add(BitmapFrame.Create(bitmap));
                            using var output = File.Create(Path.Combine(AppContext.BaseDirectory, "density-" + density + ".png"));
                            encoder.Save(output);
                        }
                        tab.ViewModel.ZoomFileList(1); Pump(); window.UpdateLayout();
                        Assert(Math.Abs(text.FontSize - sizes.Item2 * 1.1) < .001 && hidden.ViewModel.TemporaryZoom == 1, "Live fractional zoom isolated per tab");
                        if (right != null) Assert(right.ViewModel.TemporaryZoom == 1, "Right zoom independent");
                        grid.ScrollIntoView(tab.ViewModel.Items[199]); Pump(); window.UpdateLayout();
                        var last = (DataGridRow)grid.ItemContainerGenerator.ContainerFromItem(tab.ViewModel.Items[199]);
                        Assert(last != null && Math.Abs(last.MinHeight - tab.ViewModel.ListViewItemHeight) < .001, "Virtualized row uses current zoom");
                        grid.ScrollIntoView(tab.ViewModel.Items[0]); Pump(); window.UpdateLayout();
                        grid.SelectedItem = tab.ViewModel.Items[0]; grid.CurrentCell = new DataGridCellInfo(tab.ViewModel.Items[0], grid.Columns[0]);
                        var firstRow = (DataGridRow)grid.ItemContainerGenerator.ContainerFromIndex(0);
                        var nameCell = Descendants<DataGridCell>(firstRow).Single(cell => cell.Column == grid.Columns[0]);
                        window.Activate();
                        Keyboard.Focus(nameCell); Pump();
                        Assert(grid.BeginEdit(), "Rename begins"); Pump(); window.UpdateLayout();
                        var editor = Descendants<TextBox>(grid).First(t => t.Name == "FileNameTextBox");
                        Assert(Math.Abs(editor.FontSize - tab.ViewModel.ListViewFontSize) < .001 && editor.ActualHeight >= editor.DesiredSize.Height - 1, "Rename editor measured at zoom font");
                        grid.CancelEdit(); Pump();
                        var zoom = tab.ViewModel.TemporaryZoom;
                        owner.ChangeTabDisplayModeCommand.Execute(mode == TabDisplayMode.Top ? TabDisplayMode.Side : TabDisplayMode.Top); Pump();
                        Assert(tab.ViewModel.TemporaryZoom == zoom, "Top/Side preserves zoom");
                        owner.ChangeTabDisplayModeCommand.Execute(mode); Pump();
                        service.SetDisplayDensity(density == DisplayDensity.Standard ? DisplayDensity.Compact : DisplayDensity.Standard); Pump();
                        Assert(owner.Tabs.Concat(owner.LeftPaneTabs).Concat(owner.RightPaneTabs).All(t => t.ViewModel.TemporaryZoom == 1), "Density resets every retained tab");
                    }
                }
            }
            // A dormant right pane also receives density updates.
            owner.ToggleSplitPaneCommand.Execute(null); Pump();
            var dormant = owner.RightPaneTabs.First(); dormant.ViewModel.ZoomFileList(1);
            service.SetDisplayDensity(DisplayDensity.Comfortable); service.SetDisplayDensity(DisplayDensity.Compact);
            Assert(dormant.ViewModel.TemporaryZoom == 1 && dormant.ViewModel.ListViewFontSize == 10.5, "Dormant right pane reset");
            for (int i = 0; i < 150; i++) tab.ViewModel.ZoomFileList(-1);
            Assert(Math.Abs(tab.ViewModel.ListViewFontSize - 8) < 1e-12 && tab.ViewModel.DetailsIconSize >= 12, "Lower limits stable");
            for (int i = 0; i < 150; i++) tab.ViewModel.ZoomFileList(1);
            Assert(Math.Abs(tab.ViewModel.ListViewFontSize - 24) < 1e-12 && tab.ViewModel.DetailsIconSize <= 40, "Upper limits stable");
            var modeIcon = tab.ViewModel.IconSize;
            tab.ViewModel.ZoomFileList(-1);
            Assert(tab.ViewModel.IconSize == modeIcon, "Zoom preserves mode IconSize");
            foreach (var view in new[] { ViewMode.List, ViewMode.Tiles, ViewMode.LargeIcons, ViewMode.MediumIcons, ViewMode.SmallIcons, ViewMode.Content })
            {
                tab.ViewModel.ViewMode = view; Pump(); window.UpdateLayout();
                var icon = tab.ViewModel.IconSize;
                tab.ViewModel.ZoomFileList(-1); Pump(); window.UpdateLayout();
                Assert(tab.ViewModel.IconSize == icon, "Mode icon preserved: " + view);
                var list = Descendants<ListView>(page).Single(l => l.IsVisible && ReferenceEquals(l.DataContext, tab));
                var item = Descendants<ListViewItem>(list).First();
                Assert(Math.Abs(item.MinHeight - tab.ViewModel.ListViewItemHeight) < .001 && item.ActualHeight >= item.MinHeight - 1, "Non-details content measures naturally: " + view);
                Assert(Descendants<TextBlock>(item).Any(t => Math.Abs(t.FontSize - tab.ViewModel.ListViewFontSize) < .001), "Non-details live font: " + view);
            }
            tab.ViewModel.ViewMode = ViewMode.Details;
            service.SaveSettings(service.GetSettings());
            var json = File.ReadAllText(Path.Combine(root, "density.json"));
            Assert(!json.Contains("TemporaryZoom") && !json.Contains("ListViewFontSize"), "Only density persists");
            var restored = FakeService(Path.Combine(root, "density.json")); Invoke(restored, "LoadSettings");
            var restarted = Tab("Restarted", restored);
            Assert(restarted.ViewModel.DisplayDensity == DisplayDensity.Compact && restarted.ViewModel.TemporaryZoom == 1 && restarted.ViewModel.ListViewFontSize == 10.5, "Restart restores base only");
            var settingsVm = new SettingsViewModel(service);
            var fileListSettings = new FastExplorer.Views.Pages.SettingsPage.FileListSettingsPage(settingsVm);
            fileListSettings.Measure(new Size(800, 600)); fileListSettings.Arrange(new Rect(0, 0, 800, 600)); fileListSettings.UpdateLayout();
            var selector = Descendants<ComboBox>(fileListSettings).Single(c => c.Items.OfType<ComboBoxItem>().Any(i => i.Tag is DisplayDensity));
            selector.SelectedValue = DisplayDensity.Comfortable; Pump();
            Assert(tab.ViewModel.ListViewFontSize == 14 && service.GetSettings().DisplayDensity == DisplayDensity.Comfortable, "Appearance changes density immediately");
            foreach (var lang in new[] { "ja-JP", "en-US", "de-DE", "es-ES", "fr-FR", "ko-KR", "zh-Hans", "hi-IN" })
            {
                var strings = XDocument.Load(Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, $"../../../../../FastExplorer/Strings/{lang}/Resources.resw")));
                foreach (var key in new[] { "FileListDisplayDensity", "DensityCompact", "DensityStandard", "DensityComfortable" })
                    Assert(strings.Descendants("data").Count(e => (string?)e.Attribute("name") == key) == 1, "Density translation " + lang + "/" + key);
            }
        }
        finally { window.Close(); Pump(); }
    }
}
