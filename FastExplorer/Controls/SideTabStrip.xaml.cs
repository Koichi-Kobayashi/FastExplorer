using System.Collections.ObjectModel;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Threading;
using FastExplorer.Helpers;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.Views.Pages;

namespace FastExplorer.Controls;

/// <summary>Only tab presentation and view geometry live here; the owner retains tab content and selection.</summary>
public partial class SideTabStrip : UserControl
{
    public static readonly DependencyProperty OwnerProperty = DependencyProperty.Register(
        nameof(Owner), typeof(TabControl), typeof(SideTabStrip),
        new PropertyMetadata(null, (sender, _) => ((SideTabStrip)sender).PrepareInitialWidth()));
    public TabControl Owner { get => (TabControl)GetValue(OwnerProperty); set => SetValue(OwnerProperty, value); }
    public static readonly DependencyProperty ModeProperty = DependencyProperty.Register(
        nameof(Mode), typeof(TabDisplayMode), typeof(SideTabStrip), new PropertyMetadata(TabDisplayMode.Top, PresentationChanged));
    public TabDisplayMode Mode { get => (TabDisplayMode)GetValue(ModeProperty); set => SetValue(ModeProperty, value); }
    public static readonly DependencyProperty AddCommandProperty = DependencyProperty.Register(
        nameof(AddCommand), typeof(ICommand), typeof(SideTabStrip));
    public ICommand AddCommand { get => (ICommand)GetValue(AddCommandProperty); set => SetValue(AddCommandProperty, value); }
    public static readonly DependencyProperty CloseCommandProperty = DependencyProperty.Register(
        nameof(CloseCommand), typeof(ICommand), typeof(SideTabStrip));
    public ICommand CloseCommand { get => (ICommand)GetValue(CloseCommandProperty); set => SetValue(CloseCommandProperty, value); }
    public static readonly DependencyProperty ItemContextMenuProperty = DependencyProperty.Register(
        nameof(ItemContextMenu), typeof(ContextMenu), typeof(SideTabStrip));
    public ContextMenu ItemContextMenu { get => (ContextMenu)GetValue(ItemContextMenuProperty); set => SetValue(ItemContextMenuProperty, value); }
    public bool IsRightPane { get; set; }

    public WindowSettingsService? SettingsService { get; set; }
    private ScrollViewer? _scroll;
    private bool _restoring;
    private DispatcherOperation? _restoreOperation;
    private Point _dragStart;
    private ExplorerTab? _dragTab;
    private ViewModels.Pages.ExplorerPageViewModel? _pageViewModel;
    private bool _contentInitialized;
    internal const string DragFormat = "FastExplorer.SideTabReorder";

    public SideTabStrip() : this(deferContent: false) { }

    protected SideTabStrip(bool deferContent)
    {
        // Mode の既定値は Top。バインディングが同じ値を設定しても変更通知が来ないため、最初から折りたたむ。
        Visibility = Visibility.Collapsed;
        Width = 180;
        MinWidth = 96;
        MaxWidth = 320;
        if (!deferContent) InitializeStripContent();
        DataContextChanged += (_, _) => PrepareInitialWidth();
        Loaded += (_, _) =>
        {
            if (DataContext is ExplorerPage page)
            {
                _pageViewModel = page.ViewModel;
                _pageViewModel.TabLockChanged += TabLockChanged;
                IsRightPane = Owner.Name == "RightPaneTabControl";
                SettingsService ??= page.ViewModel.TabSettingsService;
                SetCurrentValue(AddCommandProperty, new CommunityToolkit.Mvvm.Input.RelayCommand<ExplorerTab>(
                    source => page.ViewModel.CreateNewSideTab(source, IsRightPane)));
            }
            SettingsService ??= App.Services.GetService(typeof(WindowSettingsService)) as WindowSettingsService;
            RestoreWidth();
            Owner.LayoutUpdated += Owner_LayoutUpdated;
            UpdatePresentation();
            if (_contentInitialized) AttachStripContent();
        };
        Unloaded += (_, _) =>
        {
            ClearDropFeedback();
            DetachGroups();
            if (_pageViewModel != null) _pageViewModel.TabLockChanged -= TabLockChanged;
            _pageViewModel = null;
            if (_scroll != null) _scroll.ScrollChanged -= ScrollChanged;
            _scroll = null;
            if (Owner != null) Owner.LayoutUpdated -= Owner_LayoutUpdated;
            _restoreOperation?.Abort();
        };
        IsVisibleChanged += (_, _) => { ClearDropFeedback(); if (IsVisible) { RestoreWidth(); QueueRestore(); } };
        PreviewMouseDown += (_, e) => { if (e.ChangedButton != MouseButton.Right) ActivatePane(); };
        GotKeyboardFocus += (_, _) => ActivatePane();
    }

    private void InitializeStripContent()
    {
        InitializeComponent();
        _contentInitialized = true;
        ((Helpers.BindingProxy)Resources["StripCommands"]).Data = this;
        TabList.PreviewMouseRightButtonDown += (_, e) =>
        {
            if (FindAncestor<ListBoxItem>(e.OriginalSource as DependencyObject) is { DataContext: ExplorerTab })
            {
                // Suppress ListBoxItem's right-button selection, but leave MouseUp to
                // ContextMenuService. Do not reopen a popup during the MouseDown
                // that dismisses it, before its input/capture cleanup completes.
                e.Handled = true;
            }
        };
        TabList.ContextMenuOpening += (_, e) =>
        {
            if (FindAncestor<ListBoxItem>(e.OriginalSource as DependencyObject) is { DataContext: ExplorerTab tab } row && row.ContextMenu is { } menu)
            {
                // ContextMenuService supplies the current row as PlacementTarget and
                // owns closing/reopening the shared menu. Anchor to that live row,
                // rather than MousePoint (which consults the mouse's input HWND).
                menu.DataContext = tab;
                menu.Tag = tab;
#if DEBUG
                if (_pageViewModel != null)
                    Logging.TabAutomationDiagnostics.Record("Side context opening target=" + tab.Id, _pageViewModel);
#endif
            }
        };
    }

    private void AttachStripContent()
    {
        RefreshScrollViewer();
        AttachGroups();
        QueueRestore();
    }

    private void ActivatePane()
    {
        if (DataContext is ExplorerPage page && page.ViewModel.IsSplitPaneEnabled)
            page.ViewModel.ActivePane = IsRightPane ? 2 : 0;
    }

    protected override Size MeasureOverride(Size constraint)
    {
        if (!_contentInitialized && Mode == TabDisplayMode.Side)
        {
            // 上タブでは使わないリストとリソースを、サイドタブの初回計測まで生成しない。
            InitializeStripContent();
            if (IsLoaded) AttachStripContent();
        }

        // 親 Grid は列幅の計算中に一時的に高さ無制限で測定する。
        // スクロール中の一覧は直前の高さで測定し、仮想化パネルの位置が先頭に戻るのを防ぐ。
        if (double.IsPositiveInfinity(constraint.Height) && _scroll is { VerticalOffset: > 0 } && ActualHeight > 0)
            constraint.Height = ActualHeight;

        return base.MeasureOverride(constraint);
    }

    private void Tabs_SelectionChanged(object sender, SelectionChangedEventArgs e)
    {
        // 所属変更では、選択中の行がいったん削除され、挿入し直されることがある。
        // 一覧の選択が復元されるまで、タブ側の選択内容を維持する。
        if (!_updatingGroupSelection && ReferenceEquals(e.OriginalSource, TabList))
            TabList.GetBindingExpression(Selector.SelectedItemProperty)?.UpdateSource();
    }

    private void Tabs_PreviewKeyDown(object sender, KeyEventArgs e)
    {
        if (Mode != TabDisplayMode.Side || Keyboard.Modifiers != ModifierKeys.None ||
            e.Key is not (Key.Up or Key.Down)) return;

        var source = e.OriginalSource as DependencyObject;
        var current = GetTabRow(source);
        int direction = e.Key == Key.Up ? -1 : 1;
        FrameworkElement? target;
        if (TabList.IsGrouping)
        {
            var header = FindAncestor<Button>(source);
            if (current == null && header is not { Name: "GroupHeader", Tag: Wpf.Ui.Controls.TabGroup }) return;
            target = FindGroupedKeyboardTarget(current, (FrameworkElement?)current ?? header!, direction);
        }
        else
        {
            if (current == null) return;
            // 仮想化された行の生成順に依存せず、項目順にカーソルを移動する。
            int currentIndex = TabList.ItemContainerGenerator.IndexFromContainer(current);
            int nextIndex = currentIndex + direction;
            if (currentIndex < 0 || nextIndex < 0 || nextIndex >= TabList.Items.Count) return;
            target = TabList.Items[nextIndex] is ExplorerTab nextTab ? RevealTabRow(nextTab) : null;
        }

        if (target == null) return;
        e.Handled = true;
        if (!target.Focus()) return;
        if (target is ListBoxItem { IsSelected: false, DataContext: ExplorerTab tab })
            TabList.SetCurrentValue(Selector.SelectedItemProperty, tab);
        target.BringIntoView();
    }

    internal ListBoxItem? GetTabRow(DependencyObject? source)
    {
        var row = FindAncestor<ListBoxItem>(source);
        return row != null && ItemsControl.ItemsControlFromItemContainer(row) == TabList ? row : null;
    }

    private void TabLockChanged(ExplorerTab tab)
    {
        // セッション復元によるスクロール位置の復元後に、明示的に移動した選択タブを表示する。
        Dispatcher.BeginInvoke(DispatcherPriority.ApplicationIdle, new Action(() =>
        {
            RevealTab(tab);
        }));
    }

    internal void RevealTab(ExplorerTab tab, bool focusRow = false)
    {
        if (!IsLoaded || !IsVisible || Mode != TabDisplayMode.Side || TabList.SelectedItem != tab) return;
        if (focusRow)
        {
            RevealTabRow(tab)?.Focus();
            return;
        }
        if (TabList.ItemContainerGenerator.ContainerFromItem(tab) is ListBoxItem { IsVisible: true } row &&
            TabHeaderViewport.Contains(row, Orientation.Vertical)) return;
        TabList.ScrollIntoView(tab);
    }

    private ListBoxItem? RevealTabRow(ExplorerTab tab)
    {
        if (TabList.ItemContainerGenerator.ContainerFromItem(tab) is ListBoxItem { IsVisible: true } row)
        {
            if (!TabHeaderViewport.Contains(row, Orientation.Vertical)) row.BringIntoView();
            return row;
        }

        // キーボードフォーカスを渡す前に、仮想化された行を表示範囲へ取り込む。
        TabList.ScrollIntoView(tab);
        TabList.UpdateLayout();
        return TabList.ItemContainerGenerator.ContainerFromItem(tab) as ListBoxItem;
    }

    private void AddTabButton_Click(object sender, RoutedEventArgs e)
    {
        int previousCount = Owner.Items.Count;
        // Button executes its existing pane command after Click. Wait for both the
        // new row's layout and any saved-offset restoration before revealing it.
        Dispatcher.BeginInvoke(DispatcherPriority.ApplicationIdle, new Action(() =>
        {
            if (!IsLoaded || !IsVisible || Mode != TabDisplayMode.Side ||
                Owner.Items.Count <= previousCount || Owner.SelectedItem is not ExplorerTab tab)
                return;

            // 新しい行を表示するとセクションが実体化し、一覧全体の推定高さが変わることがある。
            // 追加前の位置への復元を抑え、新しい行を表示した位置を保存する。
            bool restoring = _restoring;
            _restoring = true;
            try
            {
                TabList.ScrollIntoView(tab);
                TabList.UpdateLayout();
                StoreOffset();
            }
            finally { _restoring = restoring; }
        }));
    }

    private void PrepareInitialWidth()
    {
        if (IsLoaded || Mode != TabDisplayMode.Side || Owner is not { } owner || DataContext is not ExplorerPage page)
            return;

        // 保存幅は初回の計測前に反映し、Loaded 後の再計測を避ける。
        IsRightPane = owner.Name == "RightPaneTabControl";
        SettingsService ??= page.ViewModel.TabSettingsService;
        RestoreWidth();
    }

    private void RestoreWidth()
    {
        var settings = SettingsService?.GetSettings();
        double savedWidth = (IsRightPane ? settings?.RightSideTabWidth : settings?.LeftSideTabWidth) ?? 180;
        Width = double.IsFinite(savedWidth) ? Math.Clamp(savedWidth, 96, 320) : 180;
    }

    private static void PresentationChanged(DependencyObject d, DependencyPropertyChangedEventArgs e)
    {
        var strip = (SideTabStrip)d;
        strip.ClearDropFeedback();
        strip._dragTab = null;
        strip.PrepareInitialWidth();
        strip.UpdatePresentation();
        if (strip.Mode == TabDisplayMode.Side) strip.QueueRestore();
    }

    private void UpdatePresentation()
    {
        Visibility = Mode == TabDisplayMode.Side ? Visibility.Visible : Visibility.Collapsed;
        if (Owner is not { } owner) return;
        var (row, outerRow) = FindOwnerHeaderRows(owner);
        if (row is not null) Apply(row);
        if (outerRow is not null) Apply(outerRow);

        void Apply(FrameworkElement target)
        {
            if (owner is not ExplorerTabView)
                target.Visibility = Mode == TabDisplayMode.Side ? Visibility.Collapsed : Visibility.Visible;
            target.ContextMenu = ContextMenu;
        }
    }

    internal static (FrameworkElement? Row, FrameworkElement? OuterRow) FindOwnerHeaderRows(TabControl owner)
    {
        var template = owner.Template;
        var header = template?.FindName("HeaderPanel", owner) as FrameworkElement;
        var row = header is null ? null : VisualTreeHelper.GetParent(header) as FrameworkElement;
        // グループ対応テンプレートでは、上部タブがスクローラー内にあり、追加ボタンを含む外側の行もある。
        var add = template?.FindName("PART_AddButton", owner) as FrameworkElement;
        var outer = add is null ? null : VisualTreeHelper.GetParent(add) as FrameworkElement;
        return (row, ReferenceEquals(outer, row) ? null : outer);
    }

    private void Owner_LayoutUpdated(object? sender, EventArgs e)
    {
        UpdatePresentation(); // Also handles a template being reapplied after a theme change.
        if (!IsVisible || !_contentInitialized) return;
        RefreshScrollViewer();
        if (Parent is FrameworkElement parent)
            MaxWidth = Math.Max(MinWidth, Math.Min(320, parent.ActualWidth * .45));
        RefreshHorizontalRange();
    }

    private IEnumerable<ScrollViewer> TitleViewers() => FindChildren<ScrollViewer>(TabList)
        .Where(viewer => viewer.Name == "TitleScrollViewer" && viewer.IsVisible);

    private void RefreshHorizontalRange()
    {
        double maximum = 0;
        double viewport = double.PositiveInfinity;
        // 再利用した行に横スクロール位置を引き継ぎながら、生成済みのタイトルだけで範囲を求める。
        foreach (var viewer in TitleViewers())
        {
            maximum = Math.Max(maximum, viewer.ScrollableWidth);
            viewport = Math.Min(viewport, viewer.ViewportWidth);
            double offset = Math.Min(HorizontalBar.Value, viewer.ScrollableWidth);
            if (Math.Abs(viewer.HorizontalOffset - offset) > .5) viewer.ScrollToHorizontalOffset(offset);
        }
        HorizontalBar.Maximum = maximum;
        HorizontalBar.Visibility = maximum > .5 ? Visibility.Visible : Visibility.Collapsed;
        HorizontalBar.ViewportSize = double.IsFinite(viewport) ? viewport : 0;
        HorizontalBar.LargeChange = Math.Max(16, HorizontalBar.ViewportSize);
    }

    private void HorizontalBar_ValueChanged(object sender, RoutedPropertyChangedEventArgs<double> e)
    {
        foreach (var viewer in TitleViewers()) viewer.ScrollToHorizontalOffset(e.NewValue);
    }

    private void Title_PreviewMouseWheel(object sender, MouseWheelEventArgs e)
    {
        if (_scroll == null) return;
        double amount = SystemParameters.WheelScrollLines < 0 ? _scroll.ViewportHeight : SystemParameters.WheelScrollLines * 16;
        _scroll.ScrollToVerticalOffset(_scroll.VerticalOffset - e.Delta / 120.0 * amount);
        e.Handled = true;
    }

    private void RefreshScrollViewer()
    {
        var current = TabList.Template?.FindName("PART_ContentHost", TabList) as ScrollViewer ?? FindChild<ScrollViewer>(TabList);
        if (ReferenceEquals(current, _scroll)) return;
        if (_scroll != null) _scroll.ScrollChanged -= ScrollChanged;
        _scroll = current;
        if (_scroll != null)
        {
            _scroll.ScrollChanged += ScrollChanged;
            QueueRestore();
        }
    }

    private void QueueRestore()
    {
        if (!_contentInitialized || !IsLoaded || Mode != TabDisplayMode.Side || !IsVisible) return;
        _restoring = true;
        _restoreOperation?.Abort();
        // Wait until restored or recreated tab items have their final layout.
        _restoreOperation = Dispatcher.BeginInvoke(DispatcherPriority.ContextIdle, new Action(() =>
        {
            _groupLayoutOffset = null;
            if (_scroll != null && IsVisible && Owner.Items.Count > 0)
            {
                var settings = SettingsService?.GetSettings();
                var saved = (IsRightPane ? settings?.RightSideTabVerticalOffset : settings?.LeftSideTabVerticalOffset) ?? 0;
                double offset = double.IsFinite(saved) ? Math.Clamp(saved, 0, _scroll.ScrollableHeight) : 0;
                if (_scroll.VerticalOffset != offset)
                {
                    _scroll.ScrollToVerticalOffset(offset);
                    _scroll.UpdateLayout();
                }
                StoreOffset();
            }
            _restoring = false;
        }));
    }

    private void ScrollChanged(object sender, ScrollChangedEventArgs e)
    {
        ClearDropFeedback();
        if (!IsVisible || Mode != TabDisplayMode.Side) return;
        // A detached viewer can report offset zero while its replacement is being constructed.
        if (!ReferenceEquals(e.OriginalSource, _scroll) || _scroll?.IsDescendantOf(TabList) != true) return;
        if (_groupLayoutOffset is double offset && e.VerticalChange != 0)
        {
            _groupLayoutOffset = null;
            double target = Math.Clamp(offset, 0, _scroll.ScrollableHeight);
            // ScrollViewer のスクロール指示を待つと、推定位置が一フレーム描画されることがある。
            // 同じレイアウト処理中にパネルへ位置を適用する。
            if (Math.Abs(target - e.VerticalOffset) > .5 &&
                FindChildren<VirtualizingStackPanel>(TabList).FirstOrDefault(panel => ReferenceEquals(panel.ScrollOwner, _scroll)) is { } panel)
                panel.SetVerticalOffset(target);
        }
        if (_restoring) return;
        if (e.ExtentHeightChange != 0) QueueRestore();
        else StoreOffset();
    }

    private void StoreOffset()
    {
        // The page can be visible before asynchronous session restoration supplies its tabs.
        if (_scroll == null || Owner.Items.Count == 0 || SettingsService?.GetSettings() is not { } settings) return;
        if (IsRightPane) settings.RightSideTabVerticalOffset = _scroll.VerticalOffset;
        else settings.LeftSideTabVerticalOffset = _scroll.VerticalOffset;
        // MainWindow's existing settings save flushes these values on exit.
    }

    private void Width_DragDelta(object sender, DragDeltaEventArgs e) =>
        Width = Math.Clamp(ActualWidth + e.HorizontalChange, MinWidth, MaxWidth);

    private void Width_DragCompleted(object sender, DragCompletedEventArgs e)
    {
        if (SettingsService is not { } service) return;
        var settings = service.GetSettings();
        if (IsRightPane) settings.RightSideTabWidth = Width;
        else settings.LeftSideTabWidth = Width;
        service.SaveSettings(settings);
    }

    private void Tabs_MouseDown(object sender, MouseButtonEventArgs e)
    {
        _dragTab = null;
        if (TabActionArea.IsActionSource(e.OriginalSource as DependencyObject)) return;
        var tab = VirtualTreeUtil.FindAncestor<ListBoxItem>(e.OriginalSource as DependencyObject)?.DataContext as ExplorerTab;
        if (tab != null && e.ClickCount == 2 && _pageViewModel != null)
        {
            _pageViewModel.ToggleTabLockCommand.Execute(tab);
            e.Handled = true;
            return;
        }
        _dragStart = e.GetPosition(TabList);
        _dragTab = tab;
    }

    private void Tabs_MouseMove(object sender, MouseEventArgs e)
    {
        if (e.LeftButton != MouseButtonState.Pressed || _dragTab == null) return;
        var position = e.GetPosition(TabList);
        if (Math.Abs(position.X - _dragStart.X) < SystemParameters.MinimumHorizontalDragDistance &&
            Math.Abs(position.Y - _dragStart.Y) < SystemParameters.MinimumVerticalDragDistance) return;
        var tab = _dragTab;
        _dragTab = null;
        using var drag = new TabDragData(tab, DragFormat, PaneTabDrop.Format);
        try
        {
            DragDrop.DoDragDrop(TabList, drag.Data, DragDropEffects.Move);
            if (drag.WasTransferred) _pageViewModel?.CompleteTabTransfer(tab);
        }
        finally { PaneTabDrop.ClearAll(); }
    }

    private void Tabs_DragOver(object sender, DragEventArgs e)
    {
        bool append = IsAppendDrop(e);
        if (append && RejectAppendData(e)) return;
        if (HandleGroupDrop(e, false) || HandleCrossPaneDrop(e, false))
        {
            if (append) ShowAppendFeedback(e);
            else ScrollDuringDrag(e);
            return;
        }
        ClearDropFeedback();
        if (!e.Data.GetDataPresent(DragFormat)) return;
        e.Effects = TabDragData.GetData(e.Data, DragFormat) is ExplorerTab tab &&
            Owner.ItemsSource is ObservableCollection<ExplorerTab> tabs &&
            TabOrderRules.CanMove(tabs, tab, GetDropIndex(e, tab, tabs))
            ? DragDropEffects.Move : DragDropEffects.None;
        if (append) ShowAppendFeedback(e);
        else ScrollDuringDrag(e);
        e.Handled = true;
    }

    private bool IsAppendDrop(DragEventArgs e) => AppendDropArea.ActualWidth > 0 && AppendDropArea.ActualHeight > 0 &&
        new Rect(AppendDropArea.RenderSize).Contains(e.GetPosition(AppendDropArea)) &&
        e.GetPosition(AppendDropArea).Y >= AddTabButton.TranslatePoint(new Point(0, AddTabButton.ActualHeight), AppendDropArea).Y;

    private bool RejectAppendData(DragEventArgs e)
    {
        if (!e.Data.GetDataPresent(DataFormats.FileDrop) && !e.Data.GetDataPresent("FileSystemItem") &&
            !e.Data.GetDataPresent(GroupDragFormat) && !e.Data.GetDataPresent("FastExplorer.TopTabGroupReorder") &&
            (TabDragData.GetData(e.Data, DragFormat) is ExplorerTab || TabDragData.GetData(e.Data, PaneTabDrop.Format) is ExplorerTab)) return false;
        ClearDropFeedback();
        e.Effects = DragDropEffects.None;
        e.Handled = true;
        return true;
    }

    private void ClearDropFeedback()
    {
        if (!_contentInitialized) return;
        PaneTabDrop.Clear(TabList);
        PaneTabDrop.Clear(AppendDropArea);
    }

    private void ShowAppendFeedback(DragEventArgs e)
    {
        ClearDropFeedback();
        if (e.Effects == DragDropEffects.Move)
        {
            double top = TabList.TranslatePoint(new Point(), AppendDropArea).Y;
            double bottom = PaneTabDrop.Entries(TabList, true)
                .Select(entry => entry.TranslatePoint(new Point(0, entry.ActualHeight), AppendDropArea).Y)
                .DefaultIfEmpty(top).Max();
            // The final row may be outside the scrolled viewport. Keep its append
            // marker visible at the viewport edge, always above the add button.
            var viewport = (FrameworkElement?)_scroll ?? TabList;
            double viewportBottom = viewport.TranslatePoint(new Point(0, viewport.ActualHeight), AppendDropArea).Y;
            PaneTabDrop.ShowAppend(AppendDropArea, Math.Clamp(bottom, top, Math.Max(top, viewportBottom)));
        }
    }

    private bool HandleCrossPaneDrop(DragEventArgs e, bool apply)
    {
        if (e.Data.GetDataPresent(DataFormats.FileDrop) || e.Data.GetDataPresent("FileSystemItem") ||
            e.Data.GetDataPresent(GroupDragFormat) || e.Data.GetDataPresent("FastExplorer.TopTabGroupReorder")) return false;
        var tab = TabDragData.GetData(e.Data, PaneTabDrop.Format) as ExplorerTab ?? TabDragData.GetData(e.Data, DragFormat) as ExplorerTab;
        return DataContext is ExplorerPage page && PaneTabDrop.Handle(page, Owner, TabList, e, tab, true, apply, IsAppendDrop(e));
    }

    private void Tabs_DragLeave(object sender, DragEventArgs e) => ClearDropFeedback();
    private void ScrollDuringDrag(DragEventArgs e)
    {
        if (_scroll != null)
        {
            double y = e.GetPosition(TabList).Y;
            if (y < 24) _scroll.LineUp();
            else if (y > TabList.ActualHeight - 24) _scroll.LineDown();
        }
    }

    private void Tabs_Drop(object sender, DragEventArgs e)
    {
        bool append = IsAppendDrop(e);
        if (append && RejectAppendData(e)) return;
        var appendTab = append ? TabDragData.GetData(e.Data, DragFormat) as ExplorerTab ?? TabDragData.GetData(e.Data, PaneTabDrop.Format) as ExplorerTab : null;
        var before = append ? Owner.Items.OfType<ExplorerTab>().ToArray() : null;
        var groupBefore = appendTab?.GroupId;
        var selected = Owner.SelectedItem;
        bool local = Owner.ItemsSource is ObservableCollection<ExplorerTab> tabs &&
            (TabDragData.GetData(e.Data, DragFormat) is ExplorerTab tab && tabs.Contains(tab) ||
             TabDragData.GetData(e.Data, GroupDragFormat) is Wpf.Ui.Controls.TabGroup group && (Owner as Wpf.Ui.Controls.TabView)?.TabGroups?.Contains(group) == true);
        bool restoring = _restoring;
        if (local) _restoring = true;
        try { ApplyTabDrop(sender, e); }
        finally
        {
            ClearDropFeedback();
            if (local && (selected == null || Owner.Items.Contains(selected)))
            {
                Owner.SetCurrentValue(TabControl.SelectedItemProperty, selected);
                TabList.SetCurrentValue(ListBox.SelectedItemProperty, selected);
            }
            _restoring = restoring;
        }
        if (appendTab != null && e.Effects == DragDropEffects.Move &&
            (groupBefore != appendTab.GroupId || !Owner.Items.OfType<ExplorerTab>().SequenceEqual(before!)))
            Dispatcher.BeginInvoke(DispatcherPriority.ContextIdle, new Action(() =>
            {
                if (!IsLoaded || !Owner.Items.Contains(appendTab)) return;
                _restoreOperation?.Abort();
                _restoring = false;
                TabList.ScrollIntoView(appendTab);
                TabList.UpdateLayout();
                StoreOffset();
            }));
    }

    private void ApplyTabDrop(object sender, DragEventArgs e)
    {
        ClearDropFeedback();
        if (HandleGroupDrop(e, true)) return;
        if (HandleCrossPaneDrop(e, true)) return;
        if (!e.Data.GetDataPresent(DragFormat)) return;
        e.Handled = true;
        if (TabDragData.GetData(e.Data, DragFormat) is not ExplorerTab tab ||
            Owner.ItemsSource is not ObservableCollection<ExplorerTab> tabs || !tabs.Contains(tab)) return;
        int target = GetDropIndex(e, tab, tabs);
        var selected = Owner.SelectedItem;
        if (!TabOrderRules.Move(tabs, tab, target)) { e.Effects = DragDropEffects.None; return; }
        e.Effects = DragDropEffects.Move;
        Owner.SetCurrentValue(TabControl.SelectedItemProperty, selected);
    }

    private int GetDropIndex(DragEventArgs e, ExplorerTab tab, ObservableCollection<ExplorerTab> tabs)
    {
        if (IsAppendDrop(e)) return tabs.Count - 1;
        var item = TabDropHitTest.FindNearestContainer<ListBoxItem>(TabList, e.GetPosition(TabList));
        var targetTab = item?.DataContext as ExplorerTab;
        if (!TabOrderRules.CanTarget(tab, targetTab)) return -1;
        int target = targetTab != null ? tabs.IndexOf(targetTab) : tabs.Count;
        if (item != null && e.GetPosition(item).Y > item.ActualHeight / 2) target++;
        if (tabs.IndexOf(tab) < target) target--;
        return tabs.Count == 0 ? -1 : Math.Clamp(target, 0, tabs.Count - 1);
    }

    private static T? FindAncestor<T>(DependencyObject? element) where T : DependencyObject
    {
        while (element != null)
        {
            if (element is T match) return match;
            element = VisualTreeHelper.GetParent(element);
        }
        return null;
    }

    private static T? FindChild<T>(DependencyObject element) where T : DependencyObject
    {
        for (int i = 0; i < VisualTreeHelper.GetChildrenCount(element); i++)
        {
            var child = VisualTreeHelper.GetChild(element, i);
            if (child is T match) return match;
            if (FindChild<T>(child) is { } nested) return nested;
        }
        return null;
    }

    private static IEnumerable<T> FindChildren<T>(DependencyObject element) where T : DependencyObject
    {
        for (int i = 0; i < VisualTreeHelper.GetChildrenCount(element); i++)
        {
            var child = VisualTreeHelper.GetChild(element, i);
            if (child is T match) yield return match;
            foreach (var nested in FindChildren<T>(child)) yield return nested;
        }
    }
}
