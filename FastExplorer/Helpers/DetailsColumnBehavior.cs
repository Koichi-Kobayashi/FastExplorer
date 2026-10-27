using System.ComponentModel;
using System.Runtime.CompilerServices;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Data;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Threading;
using FastExplorer.Models;
using FastExplorer.Services;

namespace FastExplorer.Helpers;

/// <summary>Shared visibility/order; widths belong to the current tab and folder.</summary>
public static class DetailsColumnBehavior
{
    private sealed class WidthSession
    {
        internal string? Path;
        internal bool Initialized;
        internal Dictionary<string, double> Widths = new();
        internal HashSet<string> Edited = new();
        internal Task<Dictionary<string, double>>? Loading;
    }
    private static readonly ConditionalWeakTable<object, WidthSession> Sessions = new();
    public static readonly DependencyProperty EnabledProperty = DependencyProperty.RegisterAttached(
        "Enabled", typeof(bool), typeof(DetailsColumnBehavior), new PropertyMetadata(false, EnabledChanged));
    public static void SetEnabled(DependencyObject target, bool value) => target.SetValue(EnabledProperty, value);
    public static bool GetEnabled(DependencyObject target) => (bool)target.GetValue(EnabledProperty);
    public static readonly DependencyProperty SettingsServiceProperty = DependencyProperty.RegisterAttached(
        "SettingsService", typeof(WindowSettingsService), typeof(DetailsColumnBehavior));
    public static void SetSettingsService(DependencyObject target, WindowSettingsService value) => target.SetValue(SettingsServiceProperty, value);
    public static WindowSettingsService? GetSettingsService(DependencyObject target) => (WindowSettingsService?)target.GetValue(SettingsServiceProperty);
    private static readonly DependencyProperty StateProperty = DependencyProperty.RegisterAttached(
        "State", typeof(State), typeof(DetailsColumnBehavior));

    private static void EnabledChanged(DependencyObject target, DependencyPropertyChangedEventArgs e)
    {
        if (target is not DataGrid grid) return;
        if ((bool)e.NewValue)
        {
            grid.Loaded += Loaded;
            grid.Unloaded += Unloaded;
            if (grid.IsLoaded) Attach(grid);
        }
        else
        {
            grid.Loaded -= Loaded;
            grid.Unloaded -= Unloaded;
            Detach(grid);
        }
    }
    private static void Loaded(object sender, RoutedEventArgs e) => Attach((DataGrid)sender);
    private static void Unloaded(object sender, RoutedEventArgs e) => Detach((DataGrid)sender);
    private static void Attach(DataGrid grid)
    {
        if (!GetEnabled(grid) || grid.GetValue(StateProperty) is State) return;
        var service = GetSettingsService(grid) ?? (WindowSettingsService)App.Services.GetService(typeof(WindowSettingsService))!;
        grid.SetValue(StateProperty, new State(grid, service));
    }
    private static void Detach(DataGrid grid)
    {
        (grid.GetValue(StateProperty) as State)?.Dispose();
        grid.ClearValue(StateProperty);
    }

    internal static ContextMenu? CurrentMenu(DataGrid grid) => (grid.GetValue(StateProperty) as State)?.Menu;
    internal static void ShowHeaderMenu(DependencyObject? source)
    {
        DataGridColumnHeader? header = null;
        for (var current = source; current != null; current = current is Visual ? VisualTreeHelper.GetParent(current) : LogicalTreeHelper.GetParent(current))
        {
            if (current is DataGridColumnHeader found) header = found;
            if (current is DataGrid grid)
            {
                if (grid.GetValue(StateProperty) is State state) state.OpenMenu(header);
                return;
            }
        }
    }

    private sealed class Eligibility : DependencyObject
    {
        internal static readonly DependencyProperty ValueProperty = DependencyProperty.Register(
            "Value", typeof(Visibility), typeof(Eligibility), new PropertyMetadata(Visibility.Visible, Changed));
        internal Action? Updated;
        internal Visibility Value => (Visibility)GetValue(ValueProperty);
        private static void Changed(DependencyObject source, DependencyPropertyChangedEventArgs e) => ((Eligibility)source).Updated?.Invoke();
    }

    private sealed class State : IDisposable
    {
        private readonly DataGrid _grid;
        private readonly WindowSettingsService _service;
        private readonly Dictionary<DataGridColumn, (Eligibility Probe, BindingBase? Binding, Visibility Default)> _eligibility = new();
        private readonly DispatcherTimer _save;
        private readonly DependencyPropertyDescriptor _width = DependencyPropertyDescriptor.FromProperty(DataGridColumn.WidthProperty, typeof(DataGridColumn));
        private readonly DependencyPropertyDescriptor _itemsSource = DependencyPropertyDescriptor.FromProperty(ItemsControl.ItemsSourceProperty, typeof(DataGrid));
        private bool _applying, _disposed, _fitting, _orderQueued, _orderDirty;
        private ViewModels.Pages.ExplorerViewModel? _model;
        private WidthSession _session = new();
        private DataGridColumn? _resizeColumn;
        private DataGridColumn[] _fitTargets = [];
        private double _resizeStart;
        private int _generation;
        internal ContextMenu? Menu;

        internal State(DataGrid grid, WindowSettingsService service)
        {
            _grid = grid; _service = service;
            _save = new DispatcherTimer(DispatcherPriority.Background, grid.Dispatcher) { Interval = TimeSpan.FromMilliseconds(200) };
            _save.Tick += SaveTick;
            foreach (var column in grid.Columns)
            {
                var binding = BindingOperations.GetBindingBase(column, DataGridColumn.VisibilityProperty);
                var original = column.Visibility;
                var probe = new Eligibility();
                if (binding != null) BindingOperations.SetBinding(probe, Eligibility.ValueProperty, binding);
                else probe.SetValue(Eligibility.ValueProperty, original);
                _eligibility[column] = (probe, binding, original);
                probe.Updated = Apply;
                BindingOperations.ClearBinding(column, DataGridColumn.VisibilityProperty);
            }
            ChangeContext();
            foreach (var column in grid.Columns) _width.AddValueChanged(column, WidthChanged);
            grid.ColumnDisplayIndexChanged += OrderChanged;
            grid.ColumnReordering += Reordering;
            grid.DataContextChanged += ContextChanged;
            _itemsSource.AddValueChanged(grid, ItemsSourceChanged);
            grid.AddHandler(Thumb.DragStartedEvent, new DragStartedEventHandler(ResizeStarted), true);
            grid.AddHandler(Thumb.DragCompletedEvent, new DragCompletedEventHandler(ResizeCompleted), true);
            grid.AddHandler(UIElement.PreviewMouseLeftButtonDownEvent, new MouseButtonEventHandler(HeaderClick), true);
            service.DetailsColumnsChanged += SharedChanged;
        }
        private void ContextChanged(object sender, DependencyPropertyChangedEventArgs e) => ChangeContext();
        // DataGrid clears column directions when ItemsSource is replaced, after
        // DataContextChanged may already have synchronized the new tab's settings.
        private void ItemsSourceChanged(object? sender, EventArgs e) => UpdateSortDirections();
        private void ChangeContext()
        {
            FinishResize();
            FinishFit();
            Capture();
            if (_model != null) _model.PropertyChanged -= ModelChanged;
            _model = (_grid.DataContext as ExplorerTab)?.ViewModel ?? _grid.DataContext as ViewModels.Pages.ExplorerViewModel;
            if (_model != null) _model.PropertyChanged += ModelChanged;
            UpdateSortDirections();
            _session = Sessions.GetValue((object?)_model ?? _grid, _ => new WidthSession());
            RestoreFolder();
        }
        private void ModelChanged(object? sender, PropertyChangedEventArgs e)
        {
            if (string.IsNullOrEmpty(e.PropertyName) || e.PropertyName is "SortColumn" or "SortAscending") UpdateSortDirections();
            if (e.PropertyName == "CurrentPath") { FinishResize(); FinishFit(); Capture(); RestoreFolder(); }
        }
        private void UpdateSortDirections()
        {
            foreach (var column in _grid.Columns)
                column.SortDirection = _model != null && column.CanUserSort && column.SortMemberPath == _model.SortColumn
                    ? (_model.SortAscending ? ListSortDirection.Ascending : ListSortDirection.Descending)
                    : null;
        }
        private async void RestoreFolder()
        {
            var generation = ++_generation;
            _fitting = false;
            var path = FolderColumnWidthStore.FolderKey(_model?.CurrentPath);
            if (!_session.Initialized || _session.Path != path)
            {
                _session.Path = path; _session.Initialized = true;
                _session.Widths = _service.GetDetailsColumns().ToDictionary(c => c.Id, c => c.Width);
                _session.Edited.Clear();
                _session.Loading = path != null ? _service.FolderColumnWidths.ReadAsync(path) : null;
            }
            Apply();
            if (_session.Loading != null)
            {
                var widths = await _session.Loading;
                if (_disposed || generation != _generation) return;
                foreach (var width in widths)
                    if (!_session.Edited.Contains(width.Key)) _session.Widths[width.Key] = width.Value;
                _session.Loading = null;
            }
            Apply();
        }
        private static DataGridColumnHeader? Header(object? source)
        {
            for (var node = source as DependencyObject; node != null; node = node is Visual ? VisualTreeHelper.GetParent(node) : LogicalTreeHelper.GetParent(node))
                if (node is DataGridColumnHeader header) return header;
            return null;
        }
        private void ResizeStarted(object sender, DragStartedEventArgs e)
        {
            if (e.OriginalSource is not Thumb thumb || Header(thumb) is not { } header) return;
            // WPF's left gripper resizes the previous visible column.
            _resizeColumn = thumb.Name == "PART_LeftHeaderGripper"
                ? _grid.Columns.Where(c => c.Visibility == Visibility.Visible && c.DisplayIndex < header.Column.DisplayIndex).MaxBy(c => c.DisplayIndex)
                : header.Column;
            _resizeStart = _resizeColumn?.ActualWidth ?? 0;
        }
        private void ResizeCompleted(object sender, DragCompletedEventArgs e) => FinishResize();
        private void FinishResize()
        {
            if (_resizeColumn is not { } column) return;
            _resizeColumn = null;
            if (Math.Abs(column.ActualWidth - _resizeStart) > .1) RecordWidth(column, true);
        }
        private void HeaderClick(object sender, MouseButtonEventArgs e)
        {
            if (e.ClickCount != 2 || e.OriginalSource is not DependencyObject source) return;
            // Convert WPF gripper double-click into the existing explicit fit action.
            for (var node = source; node != null && node is not DataGridColumnHeader; node = node is Visual ? VisualTreeHelper.GetParent(node) : LogicalTreeHelper.GetParent(node))
                if (node is Thumb thumb && Header(thumb) is { } header)
                {
                    var column = thumb.Name == "PART_LeftHeaderGripper"
                        ? _grid.Columns.Where(c => c.Visibility == Visibility.Visible && c.DisplayIndex < header.Column.DisplayIndex).MaxBy(c => c.DisplayIndex)
                        : header.Column;
                    if (column != null) { e.Handled = true; Fit(new[] { column }); }
                    return;
                }
        }
        private void RecordWidth(DataGridColumn column, bool freeze = false)
        {
            if (_disposed || column.Visibility != Visibility.Visible) return;
            var width = column.Width.IsAbsolute ? column.Width.Value : column.ActualWidth;
            if (!FolderColumnWidthStore.Valid(width)) return;
            width = Clamp(column, width);
            _session.Widths[column.SortMemberPath] = width;
            _session.Edited.Add(column.SortMemberPath);
            if (_session.Path != null) _service.FolderColumnWidths.Set(_session.Path, column.SortMemberPath, width);
            if (freeze)
            {
                _applying = true;
                try { column.Width = new DataGridLength(width); }
                finally { _applying = false; }
            }
        }
        private void SharedChanged(object? sender, EventArgs e)
        {
            _save.Stop();
            Apply();
        }
        private void Apply()
        {
            if (_disposed || _applying) return;
            _applying = true;
            try
            {
                var saved = _service.GetDetailsColumns();
                foreach (var setting in saved.OrderBy(column => column.DisplayIndex))
                {
                    var column = _grid.Columns.FirstOrDefault(column => column.SortMemberPath == setting.Id);
                    if (column == null) continue;
                    var visibility = setting.Id == "Name" || setting.IsVisible && _eligibility[column].Probe.Value == Visibility.Visible
                        ? Visibility.Visible : Visibility.Collapsed;
                    if (column.Visibility != visibility) column.Visibility = visibility;
                    var reorder = setting.Id != "Name";
                    if (column.CanUserReorder != reorder) column.CanUserReorder = reorder;
                    var index = Math.Min(setting.DisplayIndex, _grid.Columns.Count - 1);
                    if (column.DisplayIndex != index) column.DisplayIndex = index;
                    var width = Clamp(column, _session.Widths.GetValueOrDefault(setting.Id, setting.Width));
                    // A pixel length also contains WPF's measured desired/display
                    // widths. Recreating an equivalent length would invalidate them.
                    if (!column.Width.IsAbsolute || Math.Abs(column.Width.Value - width) > .01)
                        column.Width = new DataGridLength(width);
                }
                if (Menu != null)
                {
                    foreach (var entry in Menu.Items.OfType<MenuItem>().Where(entry => entry.IsCheckable))
                    {
                        var column = _grid.Columns.First(column => "DetailsColumn." + column.SortMemberPath == entry.Uid);
                        entry.IsChecked = column.Visibility == Visibility.Visible;
                        entry.IsEnabled = column.SortMemberPath != "Name" && _eligibility[column].Probe.Value == Visibility.Visible;
                    }
                    var fit = Menu.Items.OfType<MenuItem>().FirstOrDefault(entry => entry.Uid == "FitDetailsColumn");
                    if (fit != null) fit.IsEnabled = Menu.Tag is DataGridColumn target && target.Visibility == Visibility.Visible;
                }
            }
            finally { _applying = false; }
        }
        private static double Clamp(DataGridColumn column, double width) => Math.Clamp(width, column.MinWidth, column.MaxWidth);
        private void Reordering(object? sender, DataGridColumnReorderingEventArgs e)
        {
            if (e.Column.SortMemberPath == "Name") e.Cancel = true;
        }
        private void OrderChanged(object? sender, DataGridColumnEventArgs e)
        {
            if (_applying || _disposed || _orderQueued) return;
            _orderQueued = true;
            _grid.Dispatcher.BeginInvoke(DispatcherPriority.DataBind, new Action(() =>
            {
                _orderQueued = false;
                if (_disposed) return;
                _applying = true;
                try
                {
                    var name = _grid.Columns.FirstOrDefault(column => column.SortMemberPath == "Name");
                    if (name != null) name.DisplayIndex = 0;
                }
                finally { _applying = false; }
                _orderDirty = true;
                QueueSave();
            }));
        }
        private void WidthChanged(object? sender, EventArgs e)
        {
            if (_applying || _fitting || _disposed || sender is not DataGridColumn column || column != _resizeColumn) return;
            RecordWidth(column);
        }
        private void QueueSave() { _save.Stop(); _save.Start(); }
        private void SaveTick(object? sender, EventArgs e) { _save.Stop(); Capture(); }
        private void Capture()
        {
            if (_disposed || _applying) return;
            if (!_orderDirty) { _ = _service.FlushFolderColumnWidthsAsync(); return; }
            _orderDirty = false;
            var saved = _service.GetDetailsColumns();
            _service.SetDetailsColumns(saved.Select(setting =>
            {
                var column = _grid.Columns.FirstOrDefault(column => column.SortMemberPath == setting.Id);
                if (column == null) return setting;
                return setting with { DisplayIndex = column.DisplayIndex };
            }));
            _ = _service.FlushFolderColumnWidthsAsync();
        }
        internal void OpenMenu(DataGridColumnHeader? header)
        {
            if (Menu != null) Menu.IsOpen = false;
            var menu = new ContextMenu { PlacementTarget = (UIElement?)header ?? _grid, Tag = header?.Column };
            menu.SetResourceReference(Control.ForegroundProperty, "TextFillColorPrimaryBrush");
            menu.SetResourceReference(Control.BackgroundProperty, "ApplicationBackgroundBrush");
            menu.SetResourceReference(Control.BorderBrushProperty, "ControlStrokeColorDefaultBrush");
            foreach (var column in _grid.Columns.OrderBy(column => column.DisplayIndex))
            {
                var id = column.SortMemberPath;
                var entry = new MenuItem
                {
                    Header = id == "FullPath" ? LocalizationHelper.GetString("FullPath") : column.Header,
                    Uid = "DetailsColumn." + id, IsCheckable = true,
                    IsChecked = column.Visibility == Visibility.Visible,
                    IsEnabled = id != "Name" && _eligibility[column].Probe.Value == Visibility.Visible,
                    StaysOpenOnClick = false
                };
                entry.Click += (_, _) =>
                {
                    // WPF dispatches Click after closing/repainting the popup.
                    // Shared layout updates can refresh IsChecked in between;
                    // toggle the saved preference rather than that transient UI value.
                    var visible = !_service.GetDetailsColumns().Single(setting => setting.Id == id).IsVisible;
                    Capture();
                    _service.SetDetailsColumns(_service.GetDetailsColumns().Select(setting => setting.Id == id ? setting with { IsVisible = visible } : setting));
                };
                menu.Items.Add(entry);
            }
            menu.Items.Add(new Separator());
            void ActionItem(string key, Action action, bool enabled = true)
            {
                var item = new MenuItem { Header = LocalizationHelper.GetString(key), Uid = key, IsEnabled = enabled };
                item.Click += (_, _) => { if (!_disposed) action(); }; menu.Items.Add(item);
            }
            // Capture the header's column now, never infer it from selection/sort later.
            var target = header?.Column;
            ActionItem("FitDetailsColumn", () => Fit(new[] { target! }), target != null && target.Visibility == Visibility.Visible);
            ActionItem("FitAllDetailsColumns", () => Fit(_grid.Columns.Where(column => column.Visibility == Visibility.Visible).ToArray()));
            menu.Items.Add(new Separator());
            ActionItem("ResetDetailsColumns", () =>
            {
                _save.Stop();
                var defaults = DetailsColumnSetting.Defaults().ToDictionary(c => c.Id);
                _service.SetDetailsColumns(_service.GetDetailsColumns().Select(c => c with
                {
                    IsVisible = defaults[c.Id].IsVisible, DisplayIndex = defaults[c.Id].DisplayIndex
                }));
                foreach (var column in _grid.Columns)
                {
                    var width = defaults[column.SortMemberPath].Width;
                    _session.Widths[column.SortMemberPath] = width;
                    _session.Edited.Add(column.SortMemberPath);
                    if (_session.Path != null) _service.FolderColumnWidths.Set(_session.Path, column.SortMemberPath, Clamp(column, width));
                }
                Apply();
            });
            Menu = menu;
            menu.Closed += (_, _) => { if (Menu == menu) Menu = null; };
            menu.IsOpen = true;
        }
        private void Fit(IEnumerable<DataGridColumn> columns)
        {
            var targets = columns.Where(column => column.Visibility == Visibility.Visible).ToArray();
            if (_disposed || targets.Length == 0) return;
            Capture(); _save.Stop(); _fitting = true;
            _fitTargets = targets;
            var generation = _generation;
            foreach (var column in targets) column.Width = DataGridLength.Auto;
            _grid.Dispatcher.BeginInvoke(DispatcherPriority.ContextIdle, new Action(() =>
            {
                if (_disposed || generation != _generation) return;
                FinishFit();
            }));
        }
        private void FinishFit()
        {
            if (!_fitting) return;
            _grid.UpdateLayout();
            _fitting = false;
            foreach (var column in _fitTargets) RecordWidth(column, true);
            _fitTargets = [];
        }
        public void Dispose()
        {
            if (_disposed) return;
            FinishResize();
            FinishFit();
            ++_generation;
            // Flush user changes before a tab unloads; restore the contextual bindings.
            if (_save.IsEnabled || _fitting) { _save.Stop(); Capture(); }
            _disposed = true; _save.Stop();
            if (Menu != null) Menu.IsOpen = false;
            _service.DetailsColumnsChanged -= SharedChanged;
            _grid.ColumnDisplayIndexChanged -= OrderChanged;
            _grid.ColumnReordering -= Reordering;
            _grid.DataContextChanged -= ContextChanged;
            _itemsSource.RemoveValueChanged(_grid, ItemsSourceChanged);
            if (_model != null) _model.PropertyChanged -= ModelChanged;
            _grid.RemoveHandler(Thumb.DragStartedEvent, new DragStartedEventHandler(ResizeStarted));
            _grid.RemoveHandler(Thumb.DragCompletedEvent, new DragCompletedEventHandler(ResizeCompleted));
            _grid.RemoveHandler(UIElement.PreviewMouseLeftButtonDownEvent, new MouseButtonEventHandler(HeaderClick));
            _ = _service.FlushFolderColumnWidthsAsync();
            foreach (var column in _grid.Columns)
            {
                _width.RemoveValueChanged(column, WidthChanged);
                var original = _eligibility[column]; original.Probe.Updated = null;
                BindingOperations.ClearBinding(original.Probe, Eligibility.ValueProperty);
                if (original.Binding != null) BindingOperations.SetBinding(column, DataGridColumn.VisibilityProperty, original.Binding);
                else column.Visibility = original.Default;
            }
        }
    }
}
