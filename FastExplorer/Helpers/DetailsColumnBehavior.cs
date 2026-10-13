using System.ComponentModel;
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

/// <summary>Shared detail-column presentation; sorting remains owned by each tab.</summary>
public static class DetailsColumnBehavior
{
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
        private bool _applying, _disposed, _fitting, _orderQueued;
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
            Apply();
            foreach (var column in grid.Columns) _width.AddValueChanged(column, WidthChanged);
            grid.ColumnDisplayIndexChanged += OrderChanged;
            grid.ColumnReordering += Reordering;
            grid.DataContextChanged += ContextChanged;
            service.DetailsColumnsChanged += SharedChanged;
        }
        private void ContextChanged(object sender, DependencyPropertyChangedEventArgs e) => Apply();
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
                    var width = Clamp(column, setting.Width);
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
                QueueSave();
            }));
        }
        private void WidthChanged(object? sender, EventArgs e)
        {
            if (_applying || _fitting || _disposed || sender is not DataGridColumn column) return;
            var saved = _service.GetDetailsColumns().FirstOrDefault(setting => setting.Id == column.SortMemberPath);
            if (saved != null && column.Width.IsAbsolute && Math.Abs(column.Width.Value - Clamp(column, saved.Width)) < .1) return;
            QueueSave();
        }
        private void QueueSave() { _save.Stop(); _save.Start(); }
        private void SaveTick(object? sender, EventArgs e) { _save.Stop(); Capture(); }
        private void Capture()
        {
            if (_disposed || _applying) return;
            var saved = _service.GetDetailsColumns();
            _service.SetDetailsColumns(saved.Select(setting =>
            {
                var column = _grid.Columns.FirstOrDefault(column => column.SortMemberPath == setting.Id);
                if (column == null) return setting;
                var width = column.Width.IsAbsolute ? column.Width.Value : column.ActualWidth;
                return setting with { Width = double.IsFinite(width) && width > 0 ? Clamp(column, width) : setting.Width, DisplayIndex = column.DisplayIndex };
            }));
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
            ActionItem("ResetDetailsColumns", () => { _save.Stop(); _service.SetDetailsColumns(DetailsColumnSetting.Defaults()); Apply(); });
            Menu = menu;
            menu.Closed += (_, _) => { if (Menu == menu) Menu = null; };
            menu.IsOpen = true;
        }
        private void Fit(IEnumerable<DataGridColumn> columns)
        {
            var targets = columns.Where(column => column.Visibility == Visibility.Visible).ToArray();
            if (_disposed || targets.Length == 0) return;
            Capture(); _save.Stop(); _fitting = true;
            foreach (var column in targets) column.Width = DataGridLength.Auto;
            _grid.Dispatcher.BeginInvoke(DispatcherPriority.ContextIdle, new Action(() =>
            {
                _fitting = false;
                if (!_disposed) Capture();
            }));
        }
        public void Dispose()
        {
            if (_disposed) return;
            // Flush user changes before a tab unloads; restore the contextual bindings.
            if (_save.IsEnabled || _fitting) { _save.Stop(); Capture(); }
            _disposed = true; _save.Stop();
            if (Menu != null) Menu.IsOpen = false;
            _service.DetailsColumnsChanged -= SharedChanged;
            _grid.ColumnDisplayIndexChanged -= OrderChanged;
            _grid.ColumnReordering -= Reordering;
            _grid.DataContextChanged -= ContextChanged;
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
