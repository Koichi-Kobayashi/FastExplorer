using System.Collections.ObjectModel;
using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Media;
using FastExplorer.Controls;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Pages;
using Button = System.Windows.Controls.Button;
using TabView = Wpf.Ui.Controls.TabView;

internal static partial class Program
{
    private static void CheckSideAddButton(Application app, WindowSettingsService service, string theme, bool interactive)
    {
        var vm = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service);
        var first = Tab("Tab 01", service);
        first.ViewModel.IsHomePage = false;
        vm.Tabs.Add(first); vm.SelectedTab = first;
        vm.ChangeTabDisplayModeCommand.Execute(TabDisplayMode.Side);
        var page = new ExplorerPage(vm);
        page.SetResourceReference(Control.BackgroundProperty, "ApplicationBackgroundBrush");
        SetField(page, "_cachedWindowSettingsService", service);
        var host = new DockPanel();
        var tools = new WrapPanel(); DockPanel.SetDock(tools, Dock.Top);
        if (interactive) host.Children.Add(tools);
        host.Children.Add(page);
        var window = new Window { Title = "Side add button GUI regression", Content = host, Width = 1200, Height = 650,
            Left = interactive ? 80 : -10000, Top = interactive ? 60 : -10000,
            ShowActivated = interactive, ShowInTaskbar = interactive };
        SideTabStrip[] Strips() => Descendants<SideTabStrip>(page).Where(s => s.IsVisible).ToArray();
        void Populate(int count)
        {
            foreach (var strip in Strips())
            {
                var tabs = (ObservableCollection<ExplorerTab>)strip.Owner.ItemsSource;
                var owner = (TabView)strip.Owner;
                foreach (var tab in tabs) tab.GroupId = null;
                (owner.TabGroups as ICollection<Wpf.Ui.Controls.TabGroup>)?.Clear();
                while (tabs.Count > 1) tabs.RemoveAt(tabs.Count - 1);
                for (int i = tabs.Count; i < count; i++)
                {
                    var tab = Tab($"Tab {i + 1:00}", service); tab.ViewModel.IsHomePage = false;
                    tabs.Add(tab);
                }
                owner.SelectedItem = tabs[0];
            }
            Pump();
        }
        void Group()
        {
            foreach (var strip in Strips())
            {
                var owner = (TabView)strip.Owner;
                var tabs = (ObservableCollection<ExplorerTab>)owner.ItemsSource;
                if (tabs.Count < 2 || owner.TabGroups?.Any() == true) continue;
                owner.TryCreateTabGroup(tabs[0], out var group);
                foreach (var tab in tabs.Take(tabs.Count - 1).ToArray()) owner.TryAssignTabToGroup(tab, group!.Id);
            }
            Pump();
        }
        void AddTool(string text, Action action)
        {
            var button = new Button { Content = text, Margin = new Thickness(3), Padding = new Thickness(8, 4, 8, 4) };
            button.Click += (_, _) => action(); tools.Children.Add(button);
        }
        void Geometry(SideTabStrip strip, bool? overflow = null)
        {
            var list = (ListBox)strip.FindName("TabList");
            var add = (Button)strip.FindName("AddTabButton");
            var scroll = Child<ScrollViewer>(list)!;
            var origin = add.TranslatePoint(new Point(), strip);
            Assert(add.IsVisible && add.ActualWidth > strip.ActualWidth - 24 && add.ActualHeight >= 32 &&
                origin.Y >= 0 && origin.Y + add.ActualHeight <= strip.ActualHeight + .5,
                theme + ": wide add button is fully visible inside the strip");
            Assert(Descendants<Button>(strip).Count(b => b.Name == add.Name) == 1 && !Descendants<Button>(list).Contains(add),
                "One add control outside the scroll and drop surface");
            double listBottom = list.TranslatePoint(new Point(0, list.ActualHeight), strip).Y;
            Assert(Math.Abs(origin.Y - add.Margin.Top - listBottom) < 1, "Only the add button's top margin separates it from the list");
            if (overflow.HasValue) Assert((scroll.ScrollableHeight > .5) == overflow.Value, "Expected overflow for the tab count and height");
            if (scroll.ScrollableHeight > .5)
            {
                double bottom = strip.ActualHeight - ((ScrollBar)strip.FindName("HorizontalBar")).ActualHeight
                    - ((DockPanel)add.Parent).Margin.Bottom;
                Assert(Math.Abs(origin.Y + add.ActualHeight + add.Margin.Bottom - bottom) < 1,
                    $"Overflow pins the add button to the viewport bottom (button={origin.Y + add.ActualHeight + add.Margin.Bottom}, bottom={bottom}, tabs={list.Items.Count})");
                var before = origin;
                scroll.ScrollToTop(); Pump();
                Assert(add.TranslatePoint(new Point(), strip) == before, "Add button stays fixed at the start of the scroll range");
                scroll.ScrollToBottom(); Pump();
                Assert(add.TranslatePoint(new Point(), strip) == before, "Add button stays fixed at the end of the scroll range");
            }
            else
            {
                var entries = Descendants<FrameworkElement>(list).Where(e => e.IsVisible &&
                    (e is ListBoxItem || e is Button { Name: "GroupHeader" })).ToArray();
                double last = entries.Max(e => e.TranslatePoint(new Point(0, e.ActualHeight), strip).Y);
                Assert(origin.Y - last >= 12 && origin.Y - last <= 24, $"Short list places add immediately after the trailing drop gutter: gap={origin.Y-last}, list={list.ActualHeight}, extent={scroll.ExtentHeight}, viewport={scroll.ViewportHeight}, items={list.Items.Count}");
            }
        }
        try
        {
            window.Show(); Pump();
            if (interactive)
            {
                foreach (int count in new[] { 1, 4, 12, 36 }) { int n = count; AddTool(n + " tabs", () => Populate(n)); }
                AddTool("Group", Group);
                AddTool("Collapse / Expand", () => { foreach (var s in Strips()) foreach (var g in ((TabView)s.Owner).TabGroups!) g.IsExpanded = !g.IsExpanded; });
                AddTool("Single / Split", () => vm.ToggleSplitPaneCommand.Execute(null));
                AddTool("Top / Side", () => vm.ChangeTabDisplayModeCommand.Execute(vm.TabDisplayMode == TabDisplayMode.Side ? TabDisplayMode.Top : TabDisplayMode.Side));
                AddTool("Height", () => window.Height = window.Height > 500 ? 420 : 780);
                AddTool("Light / Dark", () =>
                {
                    var next = Wpf.Ui.Appearance.ApplicationThemeManager.GetAppTheme() == Wpf.Ui.Appearance.ApplicationTheme.Light
                        ? Wpf.Ui.Appearance.ApplicationTheme.Dark : Wpf.Ui.Appearance.ApplicationTheme.Light;
                    app.Resources.MergedDictionaries[0] = (ResourceDictionary)System.Windows.Markup.XamlReader.Parse(
                        $"<ui:ThemesDictionary xmlns:ui=\"clr-namespace:Wpf.Ui.Markup;assembly=Wpf.Ui\" Theme=\"{next}\" />");
                    Wpf.Ui.Appearance.ApplicationThemeManager.Apply(next);
                });
                Pump();
                var frame = new System.Windows.Threading.DispatcherFrame();
                window.Closed += (_, _) => frame.Continue = false;
                System.Windows.Threading.Dispatcher.PushFrame(frame);
                return;
            }
            foreach (bool split in new[] { false, true })
            {
                if (vm.IsSplitPaneEnabled != split) vm.ToggleSplitPaneCommand.Execute(null);
                Pump();
                foreach (int count in new[] { 1, 4, 12, 36 })
                {
                    Populate(count);
                    foreach (double height in new[] { 420d, 780d })
                    {
                        window.Height = height; Pump();
                        foreach (var strip in Strips()) Geometry(strip, count == 36 ? true : count <= 4 ? false : null);
                    }
                }
                Group();
                foreach (var owner in Strips().Select(s => (TabView)s.Owner).ToArray())
                {
                    var strip = Strips().Single(s => ReferenceEquals(s.Owner, owner));
                    var group = owner.TabGroups!.Single();
                    group.IsExpanded = false; Pump(); Geometry(strip, false);
                    group.IsExpanded = true; Pump(); Geometry(strip, true);
                    var list = (ListBox)strip.FindName("TabList");
                    var scroll = Child<ScrollViewer>(list)!;
                    scroll.ScrollToVerticalOffset(150); Pump();
                    vm.ChangeTabDisplayModeCommand.Execute(TabDisplayMode.Top); Pump();
                    Assert(!strip.IsVisible && ((FrameworkElement)owner.Template.FindName("PART_AddButton", owner)).IsVisible, "Top keeps its existing add button");
                    vm.ChangeTabDisplayModeCommand.Execute(TabDisplayMode.Side); Pump();
                    Assert(Math.Abs(scroll.VerticalOffset - 150) < 1, "Mode toggle preserves the side scroll position");
                    owner.SelectedItem = owner.Items[0]; Pump();
                    bool afterSelected = service.GetSettings().SideTabInsertionPosition == SideTabInsertionPosition.AfterSelected;
                    // Insert into a collapsed target too; the shared copy path must reveal it.
                    if (afterSelected) { group.IsExpanded = false; Pump(); }
                    int before = owner.Items.Count;
                    ClickButtonWithDiagnostics((Button)strip.FindName("AddTabButton")); Pump();
                    var added = (ExplorerTab)owner.SelectedItem;
                    Assert(owner.Items.Count == before + 1 &&
                        (afterSelected ? added.GroupId == group.Id && owner.Items[1] == added && group.IsExpanded
                            : added.GroupId == null && owner.Items[^1] == added),
                        "Side plus follows the preference, expands its target and selects in its own pane");
                    var row = (ListBoxItem)list.ItemContainerGenerator.ContainerFromItem(added);
                    var y = row.TranslatePoint(new Point(), scroll).Y;
                    Assert(y >= -.5 && y + row.ActualHeight <= scroll.ViewportHeight + 1,
                        $"New tab is visible after saved-offset restoration ({theme}, afterSelected={afterSelected}, " +
                        $"row={y:F1}..{y + row.ActualHeight:F1}, viewport={scroll.ViewportHeight:F1}, offset={scroll.VerticalOffset:F1})");
                    Geometry(strip, true);
                    // The trailing list gutter remains an ungrouped append target, but plus is not a drop target.
                    group.IsExpanded = false; Pump();
                    var tabs = (ObservableCollection<ExplorerTab>)owner.ItemsSource;
                    tabs.Remove(added); Pump();
                    // Changing the selected content can replace the pane's strip.
                    strip = Strips().Single(s => ReferenceEquals(s.Owner, owner));
                    list = (ListBox)strip.FindName("TabList");
                    var moving = tabs[0];
                    var ctor = typeof(DragEventArgs).GetConstructors(BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic).Single(c => c.GetParameters().Length == 5);
                    var point = new Point(20, list.ActualHeight - 2);
                    var drop = (DragEventArgs)ctor.Invoke(new object[] { new DataObject("FastExplorer.SideTabReorder", moving), DragDropKeyStates.None, DragDropEffects.Move, list, point });
                    drop.RoutedEvent = UIElement.PreviewDropEvent; list.RaiseEvent(drop); Pump();
                    Assert(drop.Handled && drop.Effects == DragDropEffects.Move && moving.GroupId == null && tabs[^1] == moving,
                        "Trailing gutter detaches a grouped tab and appends it without treating plus as a row");
                    var snapshot = tabs.ToArray();
                    var add = (Button)strip.FindName("AddTabButton");
                    Assert(!add.AllowDrop && !Descendants<Button>(list).Contains(add), "Plus cannot accept or route a list drop");
                    var overPlus = (DragEventArgs)ctor.Invoke(new object[] { new DataObject("FastExplorer.SideTabReorder", moving), DragDropKeyStates.None, DragDropEffects.Move, add, new Point(20, 16) });
                    overPlus.RoutedEvent = UIElement.PreviewDropEvent; add.RaiseEvent(overPlus); Pump();
                    Assert(tabs.SequenceEqual(snapshot) && moving.GroupId == null, "Drop on plus never reorders or regroups tabs");
                }
                foreach (var strip in Strips()) CheckSideAddAppearance(strip);
            }
        }
        finally { if (window.IsVisible) window.Close(); }
    }

    private static void CheckSideAddAppearance(SideTabStrip strip)
    {
        var button = (Button)strip.FindName("AddTabButton");
        var surface = (Border)button.Template.FindName("AddButtonSurface", button);
        var glyph = (Wpf.Ui.Controls.SymbolIcon)button.Template.FindName("AddButtonGlyph", button);
        var label = (TextBlock)button.Template.FindName("AddButtonLabel", button);
        var highlight = button.FindResource("SubtleFillColorSecondaryBrush");
        Keyboard.ClearFocus();
        Pump();
        Assert(surface.Background == Brushes.Transparent && surface.BorderThickness == new Thickness(0) &&
            surface.CornerRadius == new CornerRadius(7) && glyph.Symbol == Wpf.Ui.Controls.SymbolRegular.Add16,
            "The idle add row uses the rounded tab shape and a borderless Fluent plus icon");
        Assert(Equals(label.Text, button.ToolTip) && label.Text == System.Windows.Automation.AutomationProperties.GetName(button),
            "The add row shows its localized accessible name");
        var glyphX = glyph.TranslatePoint(new Point(), button).X;
        var labelX = label.TranslatePoint(new Point(), button).X;
        Assert(glyphX < button.ActualWidth / 4 && labelX >= glyphX + glyph.ActualWidth,
            "The plus and label read as a left-aligned action in the tab list");
        var edge = button.TranslatePoint(new Point(2, button.ActualHeight / 2), strip);
        Assert(HitsControl(strip.InputHitTest(edge) as DependencyObject, button), "The transparent area beside the plus remains clickable");
        SetTabHover(button, true);
        Assert(Equals(surface.Background, highlight), "Hover highlights the plus button");
        SetTabHover(button, false);
        Keyboard.Focus(button);
        Pump();
        Assert(button.IsKeyboardFocused && Equals(surface.Background, highlight), "Keyboard focus highlights the plus button");
        Keyboard.ClearFocus();
        Pump();
    }
}
