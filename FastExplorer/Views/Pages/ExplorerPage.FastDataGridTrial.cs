#if FASTDATAGRID_TRIAL
using System.Collections;
using System.Collections.Specialized;
using System.ComponentModel;
using System.Globalization;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Input;
using System.Windows.Media;
using FastDataGrid;
using FastExplorer.Helpers;
using FastExplorer.Helpers.Converter;
using FastExplorer.Models;
using FastExplorer.ViewModels.Pages;
using TrialGrid = FastDataGrid.FastDataGrid;

namespace FastExplorer.Views.Pages;

public partial class ExplorerPage
{
    private void AttachFastDataGridTrial(DataGrid standard)
    {
        if (standard.Name == "FileDataGrid" &&
            Environment.GetEnvironmentVariable("FASTEXPLORER_FASTDATAGRID") == "1" &&
            standard.Parent is Grid host &&
            BindingOperations.GetBindingBase(standard, ItemsControl.ItemsSourceProperty) is { } itemsBinding)
            new DetailsGridTrial(this, host, standard, itemsBinding).Attach();
    }

    private Task? OpenTrialHitAsync(TrialGrid trial, ExplorerTab targetTab, IReadOnlyList<FileSystemItem> source, Point point)
    {
        if (!trial.IsBodyPoint(point)) return null;
        var hit = trial.HitTestCell(point);
        // 右側や末尾の余白では選択中の項目を開かず、親フォルダーへ移動する。
        if (hit is null)
            return NavigateWithListFocusAsync(targetTab,
                () => targetTab.ViewModel.NavigateToParentDirectoryCommand.ExecuteAsync(null));
        return hit.Value.Row >= 0 && trial.Columns[hit.Value.Column].AutomationId is "name" or "icon"
            ? OpenFileListItemAsync(targetTab, source[hit.Value.Row]) : null;
    }

    private bool ShowTrialContextMenu(TrialGrid trial, ExplorerTab targetTab, IReadOnlyList<FileSystemItem> source,
        Point point, Action<FileSystemItem> renameItem)
    {
        if (_isShowingContextMenu || !trial.IsBodyPoint(point) || Window.GetWindow(trial) is not { } window)
            return false;

        var screenPoint = trial.PointToScreen(point);
        if (trial.HitTestCell(point) is not { Row: >= 0 } hit)
        {
            var folderPath = targetTab.ViewModel.CurrentPath;
            if (string.IsNullOrWhiteSpace(folderPath)) return false;
            ShowFolderContextMenuCore(folderPath, window, screenPoint, targetTab, null, null, trial);
            return true;
        }

        var item = source[hit.Row];
        if (string.IsNullOrWhiteSpace(item.FullPath)) return false;
        // 選択済みの行への右クリックでは複数選択を維持し、未選択の行だけを押した場合は選択を置き換える。
        if (!trial.IsRowSelected(hit.Row)) trial.SelectedIndex = hit.Row;
        ShowFileContextMenuCore(item.FullPath, window, screenPoint, trial, targetTab, item, () => renameItem(item));
        return true;
    }

    private sealed partial class DetailsGridTrial(ExplorerPage page, Grid host, DataGrid standard, BindingBase itemsBinding)
    {
        private ExplorerTab? tab;
        private TrialGrid? grid;
        private IndexedFileView? rows;
        private bool publishingSelection;

        internal void Attach()
        {
            standard.DataContextChanged += DataContextChanged;
            standard.Unloaded += Unloaded;
            PropertyChangedEventManager.AddHandler(page.ViewModel, ViewChanged, nameof(ExplorerPageViewModel.IsSplitPaneEnabled));
            SetTab(standard.DataContext as ExplorerTab);
            Refresh();
        }

        private void SetTab(ExplorerTab? next)
        {
            if (ReferenceEquals(tab, next)) return;
            if (tab is not null) PropertyChangedEventManager.RemoveHandler(tab.ViewModel, ViewChanged, "");
            tab = next;
            if (tab is not null) PropertyChangedEventManager.AddHandler(tab.ViewModel, ViewChanged, "");
        }

        private void DataContextChanged(object sender, DependencyPropertyChangedEventArgs e)
        {
            RemoveGrid();
            SetTab(e.NewValue as ExplorerTab);
            Refresh();
        }

        private void ViewChanged(object? sender, PropertyChangedEventArgs e)
        {
            switch (e.PropertyName)
            {
                case nameof(ExplorerViewModel.SelectedItem):
                    if (grid is not null && !publishingSelection && tab is not null)
                        grid.SelectedItem = tab.ViewModel.SelectedItem;
                    break;
                case nameof(ExplorerViewModel.ListViewItemHeight):
                    if (grid is not null && tab is not null) grid.RowHeight = tab.ViewModel.ListViewItemHeight;
                    break;
                case nameof(ExplorerViewModel.CurrentPath):
                    CloseRename(restoreFocus: false);
                    grid?.ScrollToOffsets(0, 0);
                    Refresh();
                    break;
                case nameof(ExplorerPageViewModel.IsSplitPaneEnabled):
                case nameof(ExplorerViewModel.ViewMode):
                case nameof(ExplorerViewModel.IsHomePage):
                case nameof(ExplorerViewModel.IsNetworkContainer):
                case nameof(ExplorerViewModel.IsTagView):
                case nameof(ExplorerViewModel.IsRecycleBinView):
                case nameof(ExplorerViewModel.IsGroupingEnabled):
                case nameof(ExplorerViewModel.FilteredItemsView):
                case "":
                case null:
                    Refresh();
                    break;
            }
        }

        private void Refresh()
        {
            if (page.ViewModel.IsSplitPaneEnabled || tab?.ViewModel is not
                {
                    ViewMode: ViewMode.Details, IsHomePage: false, IsNetworkContainer: false, IsTagView: false,
                    IsRecycleBinView: false, IsGroupingEnabled: false, FilteredItemsView: ListCollectionView view
                } model || view.GroupDescriptions.Count != 0)
            {
                RemoveGrid();
                return;
            }
            if (ReferenceEquals(rows?.View, view)) return;
            RemoveGrid();

            var trial = CreateGrid(model);
            var indexed = new IndexedFileView(view);
            trial.ItemsSource = indexed;
            trial.SelectedItem = model.SelectedItem;
            Grid.SetRow(trial, Grid.GetRow(standard));
            Grid.SetColumn(trial, Grid.GetColumn(standard));
            Grid.SetRowSpan(trial, Grid.GetRowSpan(standard));
            Grid.SetColumnSpan(trial, Grid.GetColumnSpan(standard));
            grid = trial;
            rows = indexed;
            // 非表示の標準グリッドへの通知を止め、同じ一覧の更新を二重に処理しないようにする。
            standard.Visibility = Visibility.Collapsed;
            standard.SetValue(ItemsControl.ItemsSourceProperty, null);
            trial.SelectionChanged += SelectionChanged;
            trial.PreviewMouseLeftButtonDown += OpenByMouse;
            trial.MouseRightButtonUp += OpenContextMenu;
            trial.PreviewKeyDown += OpenByKeyboard;
            host.Children.Add(trial);
        }

        private static TrialGrid CreateGrid(ExplorerViewModel model)
        {
            var result = new TrialGrid
            {
                RowHeight = model.ListViewItemHeight,
                CanUserMarqueeSelect = true,
                HighlightSelectionByColumn = true,
                // 表示順は既存のフィルターと自然順ソートを適用したビューから受け取る。
                CanUserSortColumns = false,
                RowAutomationIdSelector = item => (item as FileSystemItem)?.FullPath
            };
            // リソースを直接参照し、設定画面がブラシを差し替えたときも表示中の一覧に反映する。
            result.SetResourceReference(TrialGrid.BackgroundProperty, "ApplicationBackgroundBrush");
            result.SetResourceReference(TrialGrid.HeaderBackgroundProperty, "ControlFillColorDefaultBrush");
            result.SetResourceReference(TrialGrid.SeparatorBrushProperty, "ControlStrokeColorDefaultBrush");
            result.SetResourceReference(TrialGrid.SelectionBackgroundProperty, "AccentFillColorSecondaryBrush");
            result.SetResourceReference(TrialGrid.FocusBorderBrushProperty, "TextFillColorSecondaryBrush");
            result.SetResourceReference(Control.ForegroundProperty, "TextFillColorPrimaryBrush");
            BindingOperations.SetBinding(result, TrialGrid.MarqueeBackgroundProperty,
                new Binding(nameof(TrialGrid.SelectionBackground))
                {
                    Source = result,
                    Converter = TrialMarqueeBrushConverter.Instance
                });
            BindingOperations.SetBinding(result, Control.FontSizeProperty,
                new Binding(nameof(ExplorerViewModel.ListViewFontSize)) { Source = model });
            AutomationProperties.SetAutomationId(result, "FastDataGridTrial");
            AutomationProperties.SetName(result, "FastDataGrid (Experimental)");
            var icons = new FileIconConverter();
            result.Columns.Add(new FastDataGridImageColumn
            {
                Width = 36, AutomationId = "icon", ShowSelectionHighlight = true,
                ValueSelector = item => item is FileSystemItem file
                    ? icons.Convert(file, typeof(ImageSource), null!, CultureInfo.CurrentCulture) : null
            });
            AddText("name", "Name", "名前", nameof(FileSystemItem.VisibleName), 320, true);
            AddText("modified", "DateModified", "更新日時", nameof(FileSystemItem.FormattedDate), 165);
            AddText("size", "Size", "サイズ", nameof(FileSystemItem.FormattedSize), 100);
            return result;

            void AddText(string id, string key, string fallback, string path, double width, bool isName = false) =>
                result.Columns.Add(new FastDataGridTextColumn
                {
                    AutomationId = id, Header = LocalizationHelper.GetString(key, fallback), Width = width,
                    Binding = new Binding(path), ShowSelectionHighlight = isName, CanStartMarqueeSelection = !isName
                });
        }

        private void SelectionChanged(object sender, FastDataGridSelectionChangedEventArgs e)
        {
            if (publishingSelection || grid is null || tab is null) return;
            publishingSelection = true;
            try
            {
                tab.ViewModel.SelectedItem = grid.SelectedItem as FileSystemItem;
                page.UpdateViewModelSelectedItems(tab, grid.SelectedItems);
            }
            finally { publishingSelection = false; }
        }

        private void OpenContextMenu(object sender, MouseButtonEventArgs e)
        {
            if (grid is not { } trial || rows is not { } source || tab is not { } targetTab) return;
            if (renamePending) renameInputRevision++;
            if (page.ShowTrialContextMenu(trial, targetTab, source, e.GetPosition(trial), RenameSelection))
                e.Handled = true;

            void RenameSelection(FileSystemItem item)
            {
                // メニューを開いたタブと項目がまだ有効なときだけ、同じ項目の編集を始める。
                if (ReferenceEquals(grid, trial) && ReferenceEquals(tab, targetTab) && trial.IsVisible &&
                    ReferenceEquals(trial.SelectedItem, item)) BeginRename(trial);
            }
        }

        private async void OpenByMouse(object sender, MouseButtonEventArgs e)
        {
            if (renamePending) renameInputRevision++;
            if (e.ClickCount != 2 || grid is null || rows is null || tab is null ||
                page.OpenTrialHitAsync(grid, tab, rows, e.GetPosition(grid)) is not { } action) return;
            e.Handled = true;
            await action;
        }

        private async void OpenByKeyboard(object sender, KeyEventArgs e)
        {
            if (grid is not { } trial || tab is not { } targetTab) return;
            if (renamePending && e.Key is not (Key.F2 or Key.Enter)) renameInputRevision++;
            if (Keyboard.Modifiers != ModifierKeys.None) return;
            if (e.Key == Key.F2)
            {
                e.Handled = true;
                if (!e.IsRepeat) BeginRename(trial);
                return;
            }
            if (e.Key != Key.Enter || trial.SelectedItem is not FileSystemItem item) return;
            e.Handled = true;
            if (!e.IsRepeat && !renamePending) await page.OpenFileListItemAsync(targetTab, item);
        }

        private void RemoveGrid()
        {
            if (grid is not { } trial) return;
            CloseRename(restoreFocus: false);
            grid = null;
            trial.SelectionChanged -= SelectionChanged;
            trial.PreviewMouseLeftButtonDown -= OpenByMouse;
            trial.MouseRightButtonUp -= OpenContextMenu;
            trial.PreviewKeyDown -= OpenByKeyboard;
            host.Children.Remove(trial);
            trial.ItemsSource = null;
            rows?.Dispose();
            rows = null;
            BindingOperations.SetBinding(standard, ItemsControl.ItemsSourceProperty, itemsBinding);
            standard.ClearValue(UIElement.VisibilityProperty);
        }

        private void Unloaded(object sender, RoutedEventArgs e)
        {
            standard.Unloaded -= Unloaded;
            standard.DataContextChanged -= DataContextChanged;
            PropertyChangedEventManager.RemoveHandler(page.ViewModel, ViewChanged, nameof(ExplorerPageViewModel.IsSplitPaneEnabled));
            SetTab(null);
            RemoveGrid();
        }
    }

    private sealed class TrialMarqueeBrushConverter : IValueConverter
    {
        internal static readonly TrialMarqueeBrushConverter Instance = new();

        public object? Convert(object value, Type targetType, object parameter, CultureInfo culture)
        {
            if (value is not Brush source) return null;
            // 矩形はセルの上に描くため、文字が読める濃さにして元のテーマブラシはそのまま共有する。
            var translucent = source.CloneCurrentValue();
            translucent.Opacity *= 0.3;
            if (translucent.CanFreeze) translucent.Freeze();
            return translucent;
        }

        public object ConvertBack(object value, Type targetType, object parameter, CultureInfo culture) => Binding.DoNothing;
    }

    private sealed class IndexedFileView : IReadOnlyList<FileSystemItem>, INotifyCollectionChanged, IDisposable
    {
        internal IndexedFileView(ListCollectionView view)
        {
            View = view;
            CollectionChangedEventManager.AddHandler(view, ForwardChanges);
        }

        internal ListCollectionView View { get; }
        // 表示済みの順序に直接アクセスし、一覧のコピーやフィルターの二重適用を避ける。
        public int Count => View.Count;
        public FileSystemItem this[int index] => (FileSystemItem)View.GetItemAt(index);
        public event NotifyCollectionChangedEventHandler? CollectionChanged;
        public IEnumerator<FileSystemItem> GetEnumerator() => View.Cast<FileSystemItem>().GetEnumerator();
        IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
        private void ForwardChanges(object? sender, NotifyCollectionChangedEventArgs e) => CollectionChanged?.Invoke(this, e);
        public void Dispose() => CollectionChangedEventManager.RemoveHandler(View, ForwardChanges);
    }
}
#endif
