#if FASTDATAGRID_DETAILS
using System.Collections.Specialized;
using System.ComponentModel;
using System.Runtime.CompilerServices;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Threading;
using FastDataGrid;
using FastExplorer.Helpers;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastGrid = FastDataGrid.FastDataGrid;

namespace FastExplorer.Views.Pages;

public partial class ExplorerPage
{
    private sealed class FastDetailsColumnSettings : IDisposable
    {
        private const string CloudId = "CloudStatus";
        private sealed record WidthState(string? Folder, Task<Dictionary<string, double>>? Loading)
        {
            internal Dictionary<string, double> Widths { get; } = new();
        }

        private static readonly ConditionalWeakTable<ExplorerViewModel, WidthState> TabWidths = new();
        private readonly FastGrid grid;
        private readonly ExplorerViewModel model;
        private readonly WindowSettingsService settings;
        private readonly Dictionary<string, FastDataGridColumn> catalog;
        private List<DetailsColumnSetting> saved;
        private WidthState? widths;
        private bool cloudEligible, applying, disposed;
        private DispatcherOperation? pendingOrder;
        private string[]? movedOrder;

        internal FastDataGridImageColumn? CloudColumn { get; }
        internal bool WantsCloudColumn => CloudColumn != null && saved.Any(column => column.Id == CloudId && column.IsVisible);
        internal event EventHandler? SettingsApplied;
        internal ContextMenu? Menu { get; private set; }

        internal FastDetailsColumnSettings(FastGrid grid, ExplorerViewModel model, WindowSettingsService settings, bool supportsCloud)
        {
            this.grid = grid;
            this.model = model;
            this.settings = settings;
            catalog = grid.Columns.ToDictionary(column => FastDetailsView.SortMember(column)!);
            if (supportsCloud)
            {
                CloudColumn = new FastDataGridImageColumn
                {
                    AutomationId = CloudId, Header = LocalizationHelper.GetString(CloudId, "状態"),
                    Width = 56, CanUserSort = false, CanStartMarqueeSelection = true, ValueSelector = _ => null
                };
                catalog.Add(CloudId, CloudColumn);
            }
            saved = settings.GetDetailsColumns();
            ChangeFolder();
            grid.Columns.CollectionChanged += ColumnsChanged;
            foreach (var column in catalog.Values) column.PropertyChanged += ColumnChanged;
            settings.DetailsColumnsChanged += SettingsChanged;
        }

        internal async void ChangeFolder()
        {
            var folder = FolderColumnWidthStore.FolderKey(model.CurrentPath);
            if (widths != null && widths.Folder == folder) return;
            if (TabWidths.TryGetValue(model, out var existing) && existing.Folder != folder) TabWidths.Remove(model);
            var state = TabWidths.GetValue(model, _ => new WidthState(folder,
                folder == null ? null : settings.FolderColumnWidths.ReadAsync(folder)));
            widths = state;
            Apply();
            if (state.Loading == null) return;

            var stored = await state.Loading;
            if (disposed || !ReferenceEquals(widths, state)) return;
            // 読み込み中に変更した列は、遅れて届いた保存値で上書きしない。
            foreach (var width in stored) state.Widths.TryAdd(width.Key, width.Value);
            Apply();
        }

        internal void SetCloudEligibility(bool eligible)
        {
            if (cloudEligible == eligible) return;
            cloudEligible = eligible;
            Apply();
        }

        private void SettingsChanged(object? sender, EventArgs e)
        {
            saved = settings.GetDetailsColumns();
            Apply();
            SettingsApplied?.Invoke(this, EventArgs.Empty);
        }

        private void Apply()
        {
            applying = true;
            try
            {
                int position = 0;
                foreach (var setting in saved)
                {
                    if (!catalog.TryGetValue(setting.Id, out var column)) continue;
                    var current = grid.Columns.IndexOf(column);
                    if (!setting.IsVisible || !IsEligible(setting.Id))
                    {
                        if (current >= 0) grid.Columns.RemoveAt(current);
                        continue;
                    }

                    column.Width = widths?.Widths.GetValueOrDefault(setting.Id, setting.Width) ?? setting.Width;
                    if (current < 0) grid.Columns.Insert(position, column);
                    else if (current != position) grid.Columns.Move(current, position);
                    position++;
                }
                FastDetailsView.UpdateDetailsSortIndicator(grid, model);
            }
            finally { applying = false; }
        }

        private bool IsEligible(string id) => id != CloudId || cloudEligible;

        private string Id(FastDataGridColumn column) => column == CloudColumn ? CloudId : FastDetailsView.SortMember(column)!;

        private void ColumnChanged(object? sender, PropertyChangedEventArgs e)
        {
            if (applying || e.PropertyName != nameof(FastDataGridColumn.Width) ||
                sender is not FastDataGridColumn column || widths is not { } state) return;
            var id = Id(column);
            var width = Math.Min(column.Width, 10000);
            state.Widths[id] = width;
            if (state.Folder is { } folder) settings.FolderColumnWidths.Set(folder, id, width);
        }

        private void ColumnsChanged(object? sender, NotifyCollectionChangedEventArgs e)
        {
            if (applying || e.Action != NotifyCollectionChangedAction.Move) return;
            movedOrder = grid.Columns.Select(Id).Where(id => id != "Name").ToArray();
            // CollectionChanged の通知中は列を動かし直さず、ドロップ完了後に名前列と保存順を揃える。
            pendingOrder ??= grid.Dispatcher.InvokeAsync(SaveOrder, DispatcherPriority.DataBind);
        }

        private void SaveOrder()
        {
            pendingOrder = null;
            if (movedOrder is not { } order) return;
            movedOrder = null;
            int next = 0;
            // 非表示列や他の表示モード専用列は、元の位置を維持する。
            var latest = settings.GetDetailsColumns();
            var moved = order.Select(id => latest.Single(setting => setting.Id == id)).ToArray();
            settings.SetDetailsColumns(latest.Select(setting => order.Contains(setting.Id)
                ? moved[next++] with { DisplayIndex = setting.DisplayIndex } : setting));
            if (!disposed) Apply();
        }

        internal void OpenMenu()
        {
            if (Menu != null) Menu.IsOpen = false;
            var menu = new ContextMenu { PlacementTarget = grid, Placement = PlacementMode.MousePoint };
            menu.SetResourceReference(Control.ForegroundProperty, "TextFillColorPrimaryBrush");
            menu.SetResourceReference(Control.BackgroundProperty, "ApplicationBackgroundBrush");
            menu.SetResourceReference(Control.BorderBrushProperty, "ControlStrokeColorDefaultBrush");
            foreach (var setting in saved)
            {
                if (!catalog.TryGetValue(setting.Id, out var column)) continue;
                var item = new MenuItem
                {
                    Uid = "DetailsColumn." + setting.Id, Header = column.Header, IsCheckable = true,
                    IsChecked = grid.Columns.Contains(column), IsEnabled = setting.Id != "Name" && IsEligible(setting.Id)
                };
                // メニューを閉じてから Click が届くので、チェック表示ではなく保存済みの設定を切り替える。
                item.Click += (_, _) => settings.SetDetailsColumns(settings.GetDetailsColumns().Select(value =>
                    value.Id == setting.Id ? value with { IsVisible = !value.IsVisible } : value));
                menu.Items.Add(item);
            }
            Menu = menu;
            menu.IsOpen = true;
        }

        public void Dispose()
        {
            disposed = true;
            settings.DetailsColumnsChanged -= SettingsChanged;
            grid.Columns.CollectionChanged -= ColumnsChanged;
            foreach (var column in catalog.Values) column.PropertyChanged -= ColumnChanged;
            if (Menu != null) Menu.IsOpen = false;
            pendingOrder?.Abort();
            SaveOrder();
            _ = settings.FlushFolderColumnWidthsAsync();
        }
    }
}
#endif
