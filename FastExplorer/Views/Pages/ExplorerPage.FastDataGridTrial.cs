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
using System.Windows.Threading;
using FastDataGrid;
using FastExplorer.Helpers;

using FastExplorer.Models;
using FastExplorer.ViewModels.Pages;
using TrialGrid = FastDataGrid.FastDataGrid;

namespace FastExplorer.Views.Pages;

public partial class ExplorerPage
{
    private void AttachFastDataGridTrial(DataGrid standard)
    {
        if (!InitialTrialLayoutBinding.IsEnabled) return;

        if (standard.Name is ("FileDataGrid" or "SplitFileDataGrid") &&
            standard.Parent is Grid host)
            new DetailsGridTrial(this, host, standard).Attach();
        else
            InitialTrialLayoutBinding.Complete(standard);
    }

    private Task? OpenTrialHitAsync(TrialGrid trial, ExplorerTab targetTab, IReadOnlyList<FileSystemItem> source, Point point)
    {
        if (!trial.IsBodyPoint(point)) return null;
        if (trial.HitTestCell(point) is { Row: >= 0 } hit)
        {
            if (trial.Columns[hit.Column].AutomationId == "name")
                return OpenFileListItemAsync(targetTab, source[hit.Row]);
            // 列を入れ替えた場合も、現在の名前列より右にあるセルを余白として扱う。
            if (!trial.Columns.Take(hit.Column).Any(column => column.AutomationId == "name")) return null;
        }
        return NavigateWithListFocusAsync(targetTab,
            () => targetTab.ViewModel.NavigateToParentDirectoryCommand.ExecuteAsync(null));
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

    private sealed partial class DetailsGridTrial(ExplorerPage page, Grid host, DataGrid standard)
    {
        private ExplorerTab? tab;
        private TrialGrid? grid;
        private IndexedFileView? rows;
        private TrialCloudStatus? cloudStatus;
        private TrialFileIcons? fileIcons;
        private bool publishingSelection;
        private DispatcherOperation? pendingRefresh;
        private bool resetScrollOnRefresh;

        internal void Attach()
        {
            standard.DataContextChanged += DataContextChanged;
            standard.Unloaded += Unloaded;
            PropertyChangedEventManager.AddHandler(page.ViewModel, ViewChanged, nameof(ExplorerPageViewModel.IsSplitPaneEnabled));
            // 初回の Loaded では DataContext の継承通知が済んでいるため、試作グリッドの接続を次の Dispatcher 処理に持ち越さない。
            ApplyPendingRefresh();
        }

        private void SetTab(ExplorerTab? next)
        {
            if (ReferenceEquals(tab, next)) return;
            if (tab is not null)
            {
                PropertyChangedEventManager.RemoveHandler(tab.ViewModel, ViewChanged, "");
                tab.ViewModel.ItemsViewRefreshing -= ItemsViewRefreshing;
                tab.ViewModel.ItemsViewRefreshed -= ItemsViewRefreshed;
            }
            refreshDepth = 0;
            tab = next;
            if (tab is not null)
            {
                PropertyChangedEventManager.AddHandler(tab.ViewModel, ViewChanged, "");
                tab.ViewModel.ItemsViewRefreshing += ItemsViewRefreshing;
                tab.ViewModel.ItemsViewRefreshed += ItemsViewRefreshed;
            }
        }

        private void DataContextChanged(object sender, DependencyPropertyChangedEventArgs e) => QueueRefresh();

        private void QueueRefresh()
        {
            if (pendingRefresh is not null) return;
            // DataContext の継承中は WPF が論理ツリーを走査しているため、一覧の付け替えは通知の終了後に行う。
            pendingRefresh = standard.Dispatcher.InvokeAsync(ApplyPendingRefresh, DispatcherPriority.Loaded);
        }

        private void ApplyPendingRefresh()
        {
            pendingRefresh = null;
            var next = standard.DataContext as ExplorerTab;
            // 続けて切り替えられた場合は、最後に選ばれたタブの表示だけを構成する。
            if (!ReferenceEquals(tab, next))
            {
                RemoveGrid();
                SetTab(next);
            }
            if (resetScrollOnRefresh)
            {
                resetScrollOnRefresh = false;
                CloseRename(restoreFocus: false);
                grid?.ScrollToOffsets(0, 0);
            }
            Refresh();
            InitialTrialLayoutBinding.Complete(standard);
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
                case nameof(ExplorerViewModel.DetailsIconSize):
                    if (grid?.Columns.OfType<FastDataGridTextColumn>().FirstOrDefault(column => column.AutomationId == "name") is { } name &&
                        tab is not null) name.LeadingImageSize = tab.ViewModel.DetailsIconSize;
                    break;
                case nameof(ExplorerViewModel.DetailsGridLinesVisibility):
                    if (grid is not null && tab is not null) SetTrialGridLines(grid, tab.ViewModel);
                    break;
                case nameof(ExplorerViewModel.SortColumn):
                case nameof(ExplorerViewModel.SortAscending):
                    if (grid is not null && tab is not null) UpdateTrialSortIndicator(grid, tab.ViewModel);
                    break;
                case nameof(ExplorerViewModel.CurrentPath):
                    resetScrollOnRefresh = true;
                    QueueRefresh();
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
                    QueueRefresh();
                    break;
            }
        }

        private void Refresh()
        {
            // 分割状態に対応するテンプレートだけを置き換え、左右それぞれのタブに一覧を持たせる。
            if (page.ViewModel.IsSplitPaneEnabled != (standard.Name == "SplitFileDataGrid") ||
                tab is not { } target || InitialTrialLayoutBinding.GetView(target.ViewModel) is not { } view)
            {
                RemoveGrid();
                RestoreStandardGrid();
                return;
            }
            if (ReferenceEquals(rows?.View, view)) return;
            RemoveGrid();

            var model = target.ViewModel;
            var trial = CreateGrid(model, out var name);
            var indexed = new IndexedFileView(view);
            trial.DataContext = target;
            trial.ItemsSource = indexed;
            trial.SelectedItem = model.SelectedItem;
            Grid.SetRow(trial, Grid.GetRow(standard));
            Grid.SetColumn(trial, Grid.GetColumn(standard));
            Grid.SetRowSpan(trial, Grid.GetRowSpan(standard));
            Grid.SetColumnSpan(trial, Grid.GetColumnSpan(standard));
            grid = trial;
            rows = indexed;
            // 非表示の標準グリッドでは、一覧の通知と列設定の復元を行わない。
            standard.Visibility = Visibility.Collapsed;
            standard.SetValue(ItemsControl.ItemsSourceProperty, null);
            FolderSortStateBehavior.SetEnabled(standard, false);
            DetailsColumnBehavior.SetEnabled(standard, false);
            trial.SelectionChanged += SelectionChanged;
            trial.Sorting += SortTrialColumn;
            trial.IsKeyboardFocusWithinChanged += page.FileList_KeyboardFocusWithinChanged;
            trial.PreviewMouseDown += ActivatePaneOnMouseDown;
            trial.PreviewMouseWheel += ZoomTrialByWheel;
            trial.PreviewMouseLeftButtonDown += OpenByMouse;
            AttachFileDrag(trial);
            trial.MouseRightButtonUp += OpenContextMenu;
            trial.PreviewKeyDown += OpenByKeyboard;
            cloudStatus = new TrialCloudStatus(trial, host, indexed, model, page.ViewModel.TabSettingsService);
            host.Children.Add(trial);
            fileIcons = new TrialFileIcons(trial, host, indexed, name, page.TrialShellOverlayCache);
        }

        private static TrialGrid CreateGrid(ExplorerViewModel model, out FastDataGridTextColumn name)
        {
            var result = new TrialGrid
            {
                RowHeight = model.ListViewItemHeight,
                CanUserMarqueeSelect = true,
                HighlightSelectionByColumn = true,
                CanUserSortColumns = true,
                CanUserReorderColumns = true,
                RowAutomationIdSelector = item => (item as FileSystemItem)?.FullPath
            };
            // リソースを直接参照し、設定画面がブラシを差し替えたときも表示中の一覧に反映する。
            result.SetResourceReference(TrialGrid.BackgroundProperty, "FileDetailsBackgroundBrush");
            result.SetResourceReference(TrialGrid.HeaderBackgroundProperty, "FileDetailsHeaderBackgroundBrush");
            result.SetResourceReference(TrialGrid.SeparatorBrushProperty, "ControlStrokeColorDefaultBrush");

            result.SetResourceReference(TrialGrid.SelectionBackgroundProperty, "FileDetailsSelectionBackgroundBrush");
            result.SetResourceReference(TrialGrid.RowHoverBackgroundProperty, "SubtleFillColorTertiaryBrush");
            result.SetResourceReference(TrialGrid.FocusBorderBrushProperty, "TextFillColorSecondaryBrush");
            // 罫線は背景との濃淡が分かるよう、テーマの補助文字色から半透明のブラシを作って共有する。
            BindingOperations.SetBinding(result, TrialGrid.HorizontalGridLinesBrushProperty,
                new Binding(nameof(TrialGrid.FocusBorderBrush))
                {
                    Source = result,
                    Converter = TrialOpacityBrushConverter.GridLine
                });
            BindingOperations.SetBinding(result, TrialGrid.VerticalGridLinesBrushProperty,
                new Binding(nameof(TrialGrid.HorizontalGridLinesBrush)) { Source = result });
            result.SetResourceReference(Control.ForegroundProperty, "TextFillColorPrimaryBrush");
            BindingOperations.SetBinding(result, TrialGrid.MarqueeBackgroundProperty,
                new Binding(nameof(TrialGrid.SelectionBackground))
                {
                    Source = result,
                    Converter = TrialOpacityBrushConverter.Marquee
                });
            BindingOperations.SetBinding(result, Control.FontSizeProperty,
                new Binding(nameof(ExplorerViewModel.ListViewFontSize)) { Source = model });
            AutomationProperties.SetAutomationId(result, "FastDataGridTrial");
            AutomationProperties.SetName(result, "FastDataGrid (Experimental)");
            name = AddText("name", "Name", "名前", nameof(FileSystemItem.VisibleName), 356);
            name.ShowSelectionHighlight = true;
            name.CanStartMarqueeSelection = false;
            name.LeadingImageSize = model.DetailsIconSize;
            // 名前の前に画像の幅を確保し、見えている行に ShellIconImage を配置する。
            name.LeadingImageSelector = _ => null;
            AddText("size", "Size", "サイズ", nameof(FileSystemItem.FormattedSize), 100);
            AddText("type", "Type", "種類", nameof(FileSystemItem.Extension), 90);
            AddText("modified", "LastModified", "更新日時", nameof(FileSystemItem.FormattedDate), 200);
            // タグ名は一覧が持つ表示用文字列を再利用し、セルごとのコントロール生成を避ける。
            AddText("tags", "Tags", "タグ", nameof(FileSystemItem.TagsText), 150);
            SetTrialGridLines(result, model);
            UpdateTrialSortIndicator(result, model);
            return result;

            FastDataGridTextColumn AddText(string id, string key, string fallback, string path, double width)
            {
                var column = new FastDataGridTextColumn
                {
                    AutomationId = id, Header = LocalizationHelper.GetString(key, fallback), Width = width,
                    Binding = new Binding(path), CanStartMarqueeSelection = true
                };
                result.Columns.Add(column);
                return column;
            }
        }

        private void SelectionChanged(object sender, FastDataGridSelectionChangedEventArgs e)
        {
            if (refreshDepth == 0) SyncTrialSelection();
            else selectionChangedDuringRefresh = true;
        }

        private void SyncTrialSelection()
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

        private void ActivatePaneOnMouseDown(object sender, MouseButtonEventArgs e)
        {
            // 右クリックや見出し操作でフォーカスが移る前にも、操作対象のペインを確定する。
            int pane = page.GetPaneForElement(grid);
            if (pane is 0 or 2) page.ViewModel.ActivePane = pane;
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
            if (e.ClickCount == 1)
            {
                BeginFileDragPress(e);
                return;
            }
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
            trial.Sorting -= SortTrialColumn;
            trial.IsKeyboardFocusWithinChanged -= page.FileList_KeyboardFocusWithinChanged;
            trial.PreviewMouseDown -= ActivatePaneOnMouseDown;
            page._paneCache.Remove(trial);
            trial.PreviewMouseWheel -= ZoomTrialByWheel;
            trial.PreviewMouseLeftButtonDown -= OpenByMouse;
            DetachFileDrag(trial);
            fileIcons?.Dispose();
            fileIcons = null;
            cloudStatus?.Dispose();
            cloudStatus = null;
            trial.MouseRightButtonUp -= OpenContextMenu;
            trial.PreviewKeyDown -= OpenByKeyboard;
            host.Children.Remove(trial);
            trial.ItemsSource = null;
            rows?.Dispose();
            rows = null;
        }

        private void RestoreStandardGrid()
        {
            standard.ClearValue(ItemsControl.ItemsSourceProperty);
            standard.ClearValue(UIElement.VisibilityProperty);
            standard.ClearValue(FolderSortStateBehavior.EnabledProperty);
            standard.ClearValue(DetailsColumnBehavior.EnabledProperty);
        }

        private void Unloaded(object sender, RoutedEventArgs e)
        {
            pendingRefresh?.Abort();
            pendingRefresh = null;
            resetScrollOnRefresh = false;
            standard.Unloaded -= Unloaded;
            standard.DataContextChanged -= DataContextChanged;
            PropertyChangedEventManager.RemoveHandler(page.ViewModel, ViewChanged, nameof(ExplorerPageViewModel.IsSplitPaneEnabled));
            SetTab(null);
            RemoveGrid();
            InitialTrialLayoutBinding.Reset(standard);
            RestoreStandardGrid();
        }
    }

    private sealed class TrialOpacityBrushConverter(double opacity) : IValueConverter
    {
        internal static readonly TrialOpacityBrushConverter Marquee = new(0.65);
        internal static readonly TrialOpacityBrushConverter GridLine = new(0.25);

        public object? Convert(object value, Type targetType, object parameter, CultureInfo culture)
        {
            if (value is not Brush source) return null;
            // 色の変化を追従しながら、他のコントロールが参照するテーマブラシの不透明度は維持する。
            var translucent = source.CloneCurrentValue();
            translucent.Opacity *= opacity;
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
