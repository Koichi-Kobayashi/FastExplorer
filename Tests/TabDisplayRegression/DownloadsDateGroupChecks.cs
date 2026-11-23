using System.Diagnostics;
using System.IO;
using System.Windows;
using System.Windows.Automation.Peers;
using System.Windows.Automation.Provider;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Data;
using System.Windows.Input;
using System.Windows.Media;
using FastExplorer.Controls;
using FastExplorer.Helpers;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Pages;
using DateGroup = FastExplorer.Helpers.Converter.DownloadsDateGroupConverter.DateGroup;
using DateGroupConverter = FastExplorer.Helpers.Converter.DownloadsDateGroupConverter;

internal static partial class Program
{
    private static void CheckDownloadsDateGroups(string root, WindowSettingsService service)
    {
        var example = new DateTime(2026, 11, 21);
        var boundaries = new (DateTime Date, DateGroup Group)[]
        {
            (example.AddDays(1), DateGroup.Future),
            (example, DateGroup.Today),
            (example.AddDays(-1), DateGroup.Yesterday),
            (example.AddDays(-6), DateGroup.ThisWeek),
            (example.AddDays(-7), DateGroup.LastWeek),
            (example.AddDays(-13), DateGroup.LastWeek),
            (example.AddDays(-14), DateGroup.ThisMonth),
            (new DateTime(2026, 10, 1), DateGroup.LastMonth),
            (new DateTime(2026, 9, 30), DateGroup.ThisYear),
            (new DateTime(2025, 12, 31), DateGroup.Older)
        };
        foreach (var (date, group) in boundaries)
            Assert(DateGroupConverter.GetDateGroup(date, example, DayOfWeek.Sunday) == group, $"Date boundary: {date:d} is {group}");
        Assert(DateGroupConverter.GetDateGroup(example.AddDays(-6), example, DayOfWeek.Monday) == DateGroup.LastWeek,
            "The display language can use Monday as the first day of the week");
        Assert(DateGroupConverter.GetDateGroup(new DateTime(2025, 12, 31), new DateTime(2026, 1, 2), DayOfWeek.Sunday) == DateGroup.ThisWeek,
            "A calendar week continues across New Year's Day");

        var originalLanguage = LocalizationHelper.CurrentLanguageCode;
        var today = DateTime.Today;
        var lastWeek = today.AddDays(-(int)today.DayOfWeek - 7);
        var lastMonth = new DateTime(today.Year, today.Month, 1).AddMonths(-1);
        var samples = new (DateTime Modified, string Label)[]
        {
            (today.AddYears(-2), "かなり前"),
            (lastMonth, "先月"),
            (lastWeek, "先週"),
            (today.AddDays(-1), "昨日"),
            (today.AddHours(10), "今日")
        };
        var folder = Directory.CreateDirectory(Path.Combine(root, "Downloads")).FullName;
        LocalizationHelper.CurrentLanguageCode = "ja-JP";
        using var bindingMessages = new StringWriter();
        using var bindingListener = new TextWriterTraceListener(bindingMessages);
        PresentationTraceSources.Refresh();
        var bindingTrace = PresentationTraceSources.DataBindingSource;
        var previousTraceLevel = bindingTrace.Switch.Level;
        bindingTrace.Switch.Level = SourceLevels.Error;
        bindingTrace.Listeners.Add(bindingListener);
        try
        {
            foreach (bool split in new[] { false, true })
            {
                var owner = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service);
                var first = Tab("Downloads", service);
                owner.Tabs.Add(first);
                owner.SelectedTab = first;
                if (split) owner.ToggleSplitPaneCommand.Execute(null);
                var tabs = split ? new[] { owner.SelectedLeftPaneTab!, owner.SelectedRightPaneTab! } : [first];
                var home = Tab("Home", service);
                home.ViewModel.IsHomePage = true;
                (split ? owner.LeftPaneTabs : owner.Tabs).Add(home);
                var ordinary = split ? Tab("Ordinary folder", service) : null;
                if (ordinary != null)
                {
                    ordinary.ViewModel.IsHomePage = false;
                    ordinary.ViewModel.ViewMode = ViewMode.Details;
                    ordinary.ViewModel.Items.Add(new FileSystemItem { Name = "ordinary.txt", FullPath = Path.Combine(root, "ordinary.txt") });
                    owner.LeftPaneTabs.Add(ordinary);
                }
                foreach (var tab in tabs)
                {
                    var model = tab.ViewModel;
                    if (tab != first) Models.Add(model);
                    model.IsHomePage = false;
                    model.ViewMode = ViewMode.Details;
                    model.IsDownloadsView = true;
                    model.Items.Clear();
                    foreach (var (modified, label) in samples)
                        model.Items.Add(new FileSystemItem { Name = label, FullPath = Path.Combine(folder, label), LastModified = modified });
                    model.Items.Add(new FileSystemItem { Name = "今日2", FullPath = Path.Combine(folder, "今日2"), LastModified = today.AddHours(11) });
                }

                var page = new ExplorerPage(owner);
                SetField(page, "_cachedWindowSettingsService", service);
                var window = new Window { Content = page, Width = 1200, Height = 650, Left = -10000, Top = -10000, ShowActivated = false, ShowInTaskbar = false };
                try
                {
                    window.Show();
                    Pump();
                    if (ordinary != null)
                    {
                        var leftTabs = (TabControl)page.FindName("LeftPaneTabControl");
                        leftTabs.SetCurrentValue(Selector.SelectedItemProperty, ordinary);
                        Pump();
                        var firstOpenedGrid = Descendants<DataGrid>(page).Single(grid => grid.IsVisible && ReferenceEquals(grid.DataContext, ordinary));
                        CheckDetailsCellSizes(firstOpenedGrid, ordinary.ViewModel);
                        owner.SelectedLeftPaneTab = home;
                        Pump();
                        owner.SelectedLeftPaneTab = ordinary;
                        Pump();
                        Assert(ReferenceEquals(owner.SelectedRightPaneTab, tabs[1]) &&
                            Descendants<DataGrid>(page).Any(grid => grid.IsVisible && ReferenceEquals(grid.DataContext, tabs[1])),
                            "Downloads stays visible in the right pane during left-pane tab switches");
                        owner.SelectedLeftPaneTab = first;
                    }
                    else
                    {
                        owner.SelectedTab = home;
                        Pump();
                        owner.SelectedTab = first;
                    }
                    Pump();
                    var grids = Descendants<DataGrid>(page).Where(grid => grid.IsVisible && tabs.Contains(grid.DataContext as ExplorerTab)).ToArray();
                    Assert(grids.Length == tabs.Length, "Downloads Details shows a grid in each pane");
                    foreach (var grid in grids)
                    {
                        var row = Descendants<DataGridRow>(grid).First();
                        Assert(!Descendants<DataGridDetailsPresenter>(row).Any() && !Descendants<DataGridRowHeader>(row).Any(),
                            "File rows omit the unused details and row header presenters that required a DataGrid ancestor");
                        var debugBorder = Descendants<FrameworkElement>(grid).FirstOrDefault(element => element.Name == "DebugRowBorder");
                        if (debugBorder != null)
                        {
                            page.IsDebugGridLinesVisible = true;
                            Assert(debugBorder.Visibility == Visibility.Visible, "Details rows show the debug border when enabled");
                            page.IsDebugGridLinesVisible = false;
                            Assert(debugBorder.Visibility == Visibility.Collapsed, "Details rows hide the debug border when disabled");
                        }
                        var model = ((ExplorerTab)grid.DataContext).ViewModel;
                        CheckDetailsCellSizes(grid, model);
                        var labels = grid.Items.Groups!.Cast<CollectionViewGroup>().Select(group => group.Name.ToString()).ToArray();
                        Assert(labels.SequenceEqual(samples.Reverse().Select(sample => sample.Label)), "Date groups are ordered newest first even when old rows arrive first");
                        var headers = Descendants<TextBlock>(grid).Where(text => text.DataContext is CollectionViewGroup).Select(text => text.Text).ToArray();
                        Assert(labels.All(headers.Contains), "Details renders localized date group headings");
                        Assert(grid.Items.Count == samples.Length + 1, "Date grouping preserves item count");
                        CheckDateGroupGridLines(service, grid, labels.Length);
                        CheckDateGroupHeaderHitArea(grid);
                        CheckDateGroupExpander(grid, model);
                        model.ViewMode = ViewMode.List;
                        Pump();
                        var list = Descendants<ListView>(page).Single(list => list.IsVisible && ReferenceEquals(list.DataContext, grid.DataContext));
                        CheckDateGroupHeaderHitArea(list);
                        CheckDateGroupExpander(list, model);
                        foreach (var mode in new[] { ViewMode.Tiles, ViewMode.LargeIcons, ViewMode.MediumIcons, ViewMode.SmallIcons, ViewMode.Content })
                        {
                            model.ViewMode = mode;
                            Pump();
                            CheckDateGroupHeaderHitArea(list);
                        }
                        Await(model.NavigateToDirectoryAsync(folder));
                        Assert(!model.IsDownloadsView && !model.IsGroupingEnabled, "An ordinary folder named Downloads does not inherit date grouping");
                    }
                }
                finally { window.Close(); Pump(); }
            }

            bindingListener.Flush();
            var rowBindingErrors = bindingMessages.ToString().Split('\n').Where(line =>
                line.Contains("Cannot find source", StringComparison.Ordinal) &&
                (line.Contains("Path=AreRowDetailsFrozen", StringComparison.Ordinal) ||
                 line.Contains("Path=HeadersVisibility;", StringComparison.Ordinal) && line.Contains("DataGridRowHeader", StringComparison.Ordinal) ||
                 line.Contains("Path=IsDebugGridLinesVisible", StringComparison.Ordinal) ||
                 line.Contains("Path=DataContext.ViewModel.DetailsIconSize", StringComparison.Ordinal) ||
                 line.Contains("Path=DataContext.ViewModel.ListViewFontSize", StringComparison.Ordinal) ||
                 line.Contains("Path=DataContext.ViewModel.CloudStatus", StringComparison.Ordinal)));
            Assert(!rowBindingErrors.Any(), "Downloads detail rows emit no missing-ancestor binding errors:\n" + string.Join('\n', rowBindingErrors));
        }
        finally
        {
            bindingTrace.Listeners.Remove(bindingListener);
            bindingTrace.Switch.Level = previousTraceLevel;
            LocalizationHelper.CurrentLanguageCode = originalLanguage;
        }
    }

    private static void CheckDateGroupGridLines(WindowSettingsService service, DataGrid grid, int groupCount)
    {
        Assert(grid.HorizontalGridLinesBrush is DrawingBrush { Opacity: 0.65, Drawing: GeometryDrawing line } &&
            Equals(line.Brush, grid.VerticalGridLinesBrush),
            "Horizontal lines use a softer version of the live theme stroke without changing vertical lines");
        var settings = service.GetSettings();
        var originalLines = (settings.ShowHorizontalGridLines, settings.ShowVerticalGridLines);
        var groupRows = Descendants<Border>(grid).Where(border => border.Name == "GroupRows").ToArray();
        Assert(groupRows.Length == groupCount && groupRows.All(border => border.IsVisible),
            "Every expanded date group has a border above its file rows");
        try
        {
            foreach (var (horizontal, vertical) in new[] { (false, false), (true, false), (false, true), (true, true) })
            {
                service.SetGridLines(horizontal, vertical);
                Pump();
                var expected = horizontal ? new Thickness(0, 1, 0, 0) : new Thickness(0);
                Assert(groupRows.All(border => border.BorderThickness == expected &&
                    ReferenceEquals(border.BorderBrush, grid.HorizontalGridLinesBrush)),
                    $"Date group rows follow the detail grid's horizontal lines and brush (horizontal={horizontal}, vertical={vertical})");
            }
        }
        finally
        {
            service.SetGridLines(originalLines.ShowHorizontalGridLines, originalLines.ShowVerticalGridLines);
            Pump();
        }
    }

    private static void CheckDetailsCellSizes(DataGrid grid, ExplorerViewModel model)
    {
        var column = grid.Columns.OfType<DataGridTemplateColumn>().Single(column => column.SortMemberPath == "Name");
        var displayCell = (FrameworkElement)column.CellTemplate.LoadContent();
        var editingCell = (FrameworkElement)column.CellEditingTemplate.LoadContent();
        var icons = new[]
        {
            Descendants<ShellIconImage>(grid).First(),
            Descendants<ShellIconImage>(displayCell).Single(),
            Descendants<ShellIconImage>(editingCell).Single()
        };
        var density = model.DisplayDensity;
        try
        {
            model.ZoomFileList(1);
            Pump();
            Assert(icons.All(icon => icon.Width == model.DetailsIconSize && icon.Height == model.DetailsIconSize),
                "Detail cell icons follow their tab's zoom even when the display or edit template is detached");
            Assert(Descendants<TextBlock>(displayCell).Single().FontSize == model.ListViewFontSize &&
                Descendants<TextBox>(editingCell).Single().FontSize == model.ListViewFontSize,
                "Detail cell text follows its tab's zoom even when the display or edit template is detached");
        }
        finally { model.ApplyDisplayDensity(density); Pump(); }
    }

    private static void CheckDateGroupHeaderHitArea(ItemsControl items)
    {
        var viewport = Descendants<ScrollContentPresenter>(items).First();
        var header = Descendants<ToggleButton>(viewport).First(button => button.Name == "HeaderSite");
        var center = header.TranslatePoint(new Point(0, header.ActualHeight / 2), viewport);
        var hit = viewport.InputHitTest(new Point(viewport.ActualWidth - 1, center.Y)) as DependencyObject;
        Assert(HitsControl(hit, header), $"{((ExplorerTab)items.DataContext).ViewModel.ViewMode}: the right edge of the file viewport hits the date group toggle button " +
            $"(viewport {viewport.RenderSize}, header {header.RenderSize} at {center}, hit {hit})");
    }

    private static bool HitsControl(DependencyObject? hit, Control control)
    {
        for (; hit != null && hit != control; hit = VisualTreeHelper.GetParent(hit)) { }
        return hit == control;
    }

    private static void CheckDateGroupExpander(ItemsControl items, ExplorerViewModel model)
    {
        Expander Group(string name) => Descendants<Expander>(items)
            .Single(expander => expander.DataContext is CollectionViewGroup group && group.Name.ToString() == name);
        bool RowVisible(string name) => Descendants<FrameworkElement>(items).Any(row =>
            row is DataGridRow or ListViewItem && row.IsVisible && row.DataContext is FileSystemItem item && item.Name == name);

        var today = Group("今日");
        Assert(today.IsExpanded && RowVisible("今日") && RowVisible("昨日"), "Date groups are expanded initially");
        void Toggle(Expander expander)
        {
            var header = Descendants<ToggleButton>(expander).Single(button => button.Name == "HeaderSite");
            var peer = new ToggleButtonAutomationPeer(header);
            ((IToggleProvider)peer.GetPattern(PatternInterface.Toggle)!).Toggle();
            Pump();
        }

        Toggle(today);
        Assert(!Group("今日").IsExpanded && !RowVisible("今日") && RowVisible("昨日"), "The header hides just its own rows");
        model.FilteredItemsView!.Refresh();
        Pump();
        Assert(!Group("今日").IsExpanded && !RowVisible("今日"), "A list refresh preserves the collapsed group");

        var collapsed = Group("今日");
        var countButton = Descendants<Button>(collapsed).Single(button => button.Name == "GroupCountButton");
        Assert(Descendants<TextBlock>(countButton).Any(text => text.Text == "(2)"), "The date group displays its count in parentheses");
        var surface = (Border)countButton.Template.FindName("ContentBorder", countButton);
        var highlight = countButton.FindResource("SubtleFillColorSecondaryBrush");
        Assert(surface.Background is SolidColorBrush { Color.A: 0 } && surface.BorderBrush is SolidColorBrush { Color.A: 0 } &&
            Equals(countButton.Foreground, countButton.FindResource("TextFillColorSecondaryBrush")),
            "The idle date count shows only secondary text without a background or border");
        SetTabHover(countButton, true);
        Assert(Equals(surface.Background, highlight), "Hover highlights the date count button");
        SetTabHover(countButton, false);
        Keyboard.Focus(countButton);
        Pump();
        Assert(countButton.IsKeyboardFocused && Equals(surface.Background, highlight), "Keyboard focus highlights the date count button");
        Keyboard.ClearFocus();
        Pump();
        var countCenter = countButton.TranslatePoint(new Point(countButton.ActualWidth / 2, countButton.ActualHeight / 2), items);
        Assert(Equals(countButton.Content, 2) && HitsControl(items.InputHitTest(countCenter) as DependencyObject, countButton),
            "The group count is a separate button with its own mouse hit area");
        var selected = items is DataGrid grid ? grid.SelectedItems : ((ListView)items).SelectedItems;
        selected.Add(items.Items.OfType<FileSystemItem>().Single(item => item.Name == "昨日"));
        var countPeer = new ButtonAutomationPeer(countButton);
        ((IInvokeProvider)countPeer.GetPattern(PatternInterface.Invoke)!).Invoke();
        Pump();

        var expected = ((CollectionViewGroup)collapsed.DataContext).Items.Cast<FileSystemItem>().ToHashSet();
        Assert(selected.Count == 2 && expected.SetEquals(selected.OfType<FileSystemItem>()) && expected.SetEquals(model.SelectedItems),
            "The count button replaces the file list and view model selections with every item in the group");
        Assert(!collapsed.IsExpanded, "The count button does not toggle the group");

        Toggle(Group("今日"));
        Assert(Group("今日").IsExpanded && RowVisible("今日"), "Toggling the header again restores the rows");
    }
}
