#if FASTDATAGRID_DETAILS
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
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastGrid = FastDataGrid.FastDataGrid;

namespace FastExplorer.Views.Pages;

public partial class ExplorerPage
{
    private readonly Dictionary<FastGrid, FastDetailsView> _fastDetailsViews = new();

    private bool TryStartFastDetailsNewItemRename(ExplorerTab tab, string path)
    {
        if (FindNavigationList(tab) is not FastGrid fastGrid || !_fastDetailsViews.TryGetValue(fastGrid, out var connection))
            return false;

        connection.StartNewItemRename(path);
        return true;
    }

    private void AttachFastDetailsView(FrameworkElement detailsHost)
    {
        if (FastDetailsLayoutBinding.IsEnabled && detailsHost.Parent is Grid host)
            new FastDetailsView(this, host, detailsHost).Attach();
    }

    private enum DetailsViewKind { Files, RecycleBin, Tags, Network }

    private static DetailsViewKind GetDetailsViewKind(ExplorerViewModel model)
    {
        if (model.IsRecycleBinView) return DetailsViewKind.RecycleBin;
        if (model.IsTagView) return DetailsViewKind.Tags;
        if (model.IsNetworkContainer) return DetailsViewKind.Network;
        return DetailsViewKind.Files;
    }

    private Task? OpenDetailsHitAsync(FastGrid fastGrid, ExplorerTab targetTab, IReadOnlyList<FileSystemItem> source, Point point)
    {
        if (targetTab.ViewModel.IsRecycleBinView || !fastGrid.IsBodyPoint(point) ||
            fastGrid.HitTestGroupHeader(point) >= 0) return null;
        if (fastGrid.HitTestCell(point) is { Row: >= 0 } hit)
        {
            if (fastGrid.Columns[hit.Column].AutomationId == "name")
                return OpenFileListItemAsync(targetTab, source[hit.Row]);
            // 列を入れ替えた場合も、現在の名前列より右にあるセルを余白として扱う。
            if (!IsRightOfDetailsNameColumn(fastGrid, hit.Column)) return null;
        }
        if (targetTab.ViewModel.IsTagView) return null;
        return NavigateWithListFocusAsync(targetTab,
            () => targetTab.ViewModel.NavigateToParentDirectoryCommand.ExecuteAsync(null));
    }

    private static bool IsRightOfDetailsNameColumn(FastGrid fastGrid, int columnIndex) =>
        fastGrid.Columns.Take(columnIndex).Any(column => column.AutomationId == "name");

    private bool ShowFastDetailsContextMenu(FastGrid fastGrid, ExplorerTab targetTab, IReadOnlyList<FileSystemItem> source,
        Point point, Action<FileSystemItem> renameItem)
    {
        if (_isShowingContextMenu || !fastGrid.IsBodyPoint(point) || fastGrid.HitTestGroupHeader(point) >= 0 || Window.GetWindow(fastGrid) is not { } window)
            return false;

        var screenPoint = fastGrid.PointToScreen(point);
        if (fastGrid.HitTestCell(point) is not { Row: >= 0 } hit || IsRightOfDetailsNameColumn(fastGrid, hit.Column))
        {
            var model = targetTab.ViewModel;
            if (model.IsNetworkContainer || model.IsRecycleBinView)
            {
                ShowNetworkContextMenu(model, null, fastGrid);
                return true;
            }
            if (model.IsTagView) return false;
            var folderPath = model.CurrentPath;
            if (string.IsNullOrWhiteSpace(folderPath)) return false;
            ShowFolderContextMenuCore(folderPath, window, screenPoint, targetTab, null, null, fastGrid);
            return true;
        }

        var item = source[hit.Row];
        if (string.IsNullOrWhiteSpace(item.FullPath)) return false;
        // 選択済みの行への右クリックでは複数選択を維持し、未選択の行だけを押した場合は選択を置き換える。
        if (!fastGrid.IsRowSelected(hit.Row)) fastGrid.SelectedIndex = hit.Row;
        ShowFileContextMenuCore(item.FullPath, window, screenPoint, fastGrid, targetTab, item, () => renameItem(item));
        return true;
    }

    private sealed partial class FastDetailsView(ExplorerPage page, Grid host, FrameworkElement detailsHost)
    {
        private ExplorerTab? tab;
        private FastGrid? grid;
        private IndexedFileView? rows;
        private DetailsViewKind viewKind;
        private FastDetailsCloudStatus? cloudStatus;
        private FastDetailsColumnSettings? columnSettings;
        private FastDetailsFileIcons? fileIcons;
        private bool publishingSelection;
        private DispatcherOperation? pendingRefresh;
        private bool resetScrollOnRefresh;
        private int refreshInputRevision;
        private Task? refreshWithViewport;

        internal void Attach()
        {
            detailsHost.DataContextChanged += DataContextChanged;
            detailsHost.Unloaded += Unloaded;
            PropertyChangedEventManager.AddHandler(page.ViewModel, ViewChanged, nameof(ExplorerPageViewModel.IsSplitPaneEnabled));
            // 初回の Loaded では DataContext の継承通知が済んでいるため、FastDataGridの接続を次の Dispatcher 処理に持ち越さない。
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
            pendingRefresh = detailsHost.Dispatcher.InvokeAsync(ApplyPendingRefresh, DispatcherPriority.Loaded);
        }

        private void ApplyPendingRefresh()
        {
            pendingRefresh = null;
            var next = detailsHost.DataContext as ExplorerTab;
            // 続けて切り替えられた場合は、最後に選ばれたタブの表示だけを構成する。
            if (!ReferenceEquals(tab, next))
            {
                RemoveGrid();
                SetTab(next);
            }
            if (resetScrollOnRefresh)
            {
                resetScrollOnRefresh = false;
                ResetTypeAhead();
                CancelNewItemRename();
                CloseRename(restoreFocus: false);
                grid?.ScrollToOffsets(0, 0);
            }
            Refresh();
            columnSettings?.ChangeFolder();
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
                    if (grid is not null && tab is not null) SetDetailsGridLines(grid, tab.ViewModel);
                    break;
                case nameof(ExplorerViewModel.SortColumn):
                case nameof(ExplorerViewModel.SortAscending):
                    if (grid is not null && tab is not null) UpdateDetailsSortIndicator(grid, tab.ViewModel);
                    break;
                case nameof(ExplorerViewModel.CurrentPath):
                    resetScrollOnRefresh = true;
                    QueueRefresh();
                    break;
                case nameof(ExplorerPageViewModel.IsSplitPaneEnabled):
                case nameof(ExplorerViewModel.ViewMode):
                case nameof(ExplorerViewModel.IsHomePage):
                case nameof(ExplorerViewModel.IsNetworkContainer):
                case nameof(ExplorerViewModel.IsNetworkRoot):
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
            if (page.ViewModel.IsSplitPaneEnabled != (detailsHost.Name == "SplitDetailsHost") ||
                tab is not { } target || FastDetailsLayoutBinding.GetView(target.ViewModel) is not { } view)
            {
                RemoveGrid();
                return;
            }
            var model = target.ViewModel;
            var kind = GetDetailsViewKind(model);
            if (ReferenceEquals(rows?.View, view) && viewKind == kind) return;
            RemoveGrid();

            viewKind = kind;
            var fastGrid = CreateGrid(model, kind, out var name);
            ((ScrollViewer)fastGrid.Child).SetResourceReference(Control.TemplateProperty, "FastDetailsScrollViewerTemplate");
            var indexed = new IndexedFileView(view);
            fastGrid.DataContext = target;
            fastGrid.ItemsSource = indexed;
            fastGrid.SelectedItem = model.SelectedItem;
            Grid.SetRow(fastGrid, Grid.GetRow(detailsHost));
            Grid.SetColumn(fastGrid, Grid.GetColumn(detailsHost));
            Grid.SetRowSpan(fastGrid, Grid.GetRowSpan(detailsHost));
            Grid.SetColumnSpan(fastGrid, Grid.GetColumnSpan(detailsHost));
            grid = fastGrid;
            rows = indexed;
            page._fastDetailsViews.Add(fastGrid, this);
            fastGrid.SelectionChanged += SelectionChanged;
            fastGrid.Sorting += SortDetailsColumn;
            fastGrid.IsKeyboardFocusWithinChanged += page.FileList_KeyboardFocusWithinChanged;
            fastGrid.PreviewMouseDown += ActivatePaneOnMouseDown;
            fastGrid.PreviewMouseWheel += ZoomDetailsByWheel;
            fastGrid.PreviewMouseLeftButtonDown += OpenByMouse;
            AttachFileDrag(fastGrid);
            fastGrid.MouseRightButtonUp += OpenContextMenu;
            fastGrid.PreviewKeyDown += OpenByKeyboard;
            fastGrid.PreviewTextInput += SearchByTyping;
            fastGrid.LostKeyboardFocus += ResetTypeAheadOnFocusLoss;
            var settings = page.ViewModel.TabSettingsService ?? (WindowSettingsService)App.Services.GetService(typeof(WindowSettingsService))!;
            columnSettings = new FastDetailsColumnSettings(fastGrid, model, settings, kind == DetailsViewKind.Files);
            if (kind == DetailsViewKind.Files)
                cloudStatus = new FastDetailsCloudStatus(fastGrid, host, indexed, model, columnSettings);
            host.Children.Add(fastGrid);
            fileIcons = new FastDetailsFileIcons(fastGrid, host, indexed, name, page.FastDetailsShellOverlayCache);
        }

        private static FastGrid CreateGrid(ExplorerViewModel model, DetailsViewKind kind, out FastDataGridTextColumn name)
        {
            var result = new FastGrid
            {
                // 詳細一覧のフォーカスは行で示し、削除確認から戻ったときの既定の外枠を抑える。
                FocusVisualStyle = null,
                RowHeight = model.ListViewItemHeight,
                CanUserMarqueeSelect = true,
                HighlightSelectionByColumn = true,
                CanUserSortColumns = true,
                CanUserReorderColumns = true,
                RowAutomationIdSelector = item => item is FileSystemItem file
                    ? kind == DetailsViewKind.RecycleBin ? $"{file.FullPath}|{file.DeletedDate.Ticks}" : file.FullPath
                    : null
            };
            // リソースを直接参照し、設定画面がブラシを差し替えたときも表示中の一覧に反映する。
            result.SetResourceReference(FastGrid.BackgroundProperty, "FileDetailsBackgroundBrush");
            result.SetResourceReference(FastGrid.HeaderBackgroundProperty, "FileDetailsHeaderBackgroundBrush");
            result.SetResourceReference(FastGrid.SeparatorBrushProperty, "ControlStrokeColorDefaultBrush");

            result.SetResourceReference(FastGrid.SelectionBackgroundProperty, "FileDetailsSelectionBackgroundBrush");
            result.SetResourceReference(FastGrid.RowHoverBackgroundProperty, "SubtleFillColorTertiaryBrush");
            result.SetResourceReference(FastGrid.FocusBorderBrushProperty, "TextFillColorSecondaryBrush");
            // 罫線は背景との濃淡が分かるよう、テーマの補助文字色から半透明のブラシを作って共有する。
            BindingOperations.SetBinding(result, FastGrid.HorizontalGridLinesBrushProperty,
                new Binding(nameof(FastGrid.FocusBorderBrush))
                {
                    Source = result,
                    Converter = FastDetailsOpacityBrushConverter.GridLine
                });
            BindingOperations.SetBinding(result, FastGrid.VerticalGridLinesBrushProperty,
                new Binding(nameof(FastGrid.HorizontalGridLinesBrush)) { Source = result });
            result.SetResourceReference(Control.ForegroundProperty, "TextFillColorPrimaryBrush");
            BindingOperations.SetBinding(result, FastGrid.MarqueeBackgroundProperty,
                new Binding(nameof(FastGrid.SelectionBackground))
                {
                    Source = result,
                    Converter = FastDetailsOpacityBrushConverter.Marquee
                });
            BindingOperations.SetBinding(result, Control.FontSizeProperty,
                new Binding(nameof(ExplorerViewModel.ListViewFontSize)) { Source = model });
            // 既存の UI Automation クライアントが参照する ID を維持する。
            AutomationProperties.SetAutomationId(result, "FastDataGridTrial");
            AutomationProperties.SetName(result, LocalizationHelper.GetString("Details", "Details"));
            name = AddText("name", "Name", "名前", nameof(FileSystemItem.VisibleName), 356);
            name.ShowSelectionHighlight = true;
            name.CanStartMarqueeSelection = false;
            name.LeadingImageSize = model.DetailsIconSize;
            // 名前の前に画像の幅を確保し、見えている行に ShellIconImage を配置する。
            name.LeadingImageSelector = _ => null;
            if (kind == DetailsViewKind.RecycleBin)
            {
                AddText("original", "Location", "元の場所", nameof(FileSystemItem.OriginalPath), 420);
                AddText("deleted", "DeletedDate", "削除日時", nameof(FileSystemItem.DeletedDateText), 160);
            }
            if (kind == DetailsViewKind.Tags)
                AddText("path", "FullPath", "フルパス", nameof(FileSystemItem.FullPath), 420);
            if (kind != DetailsViewKind.Network)
            {
                AddText("size", "Size", "サイズ", nameof(FileSystemItem.FormattedSize), 100);
                AddText("type", "Type", "種類", nameof(FileSystemItem.Extension), 90);
                AddText("modified", "LastModified", "更新日時", nameof(FileSystemItem.FormattedDate), 200);
                // タグ名は一覧が持つ表示用文字列を再利用し、セルごとのコントロール生成を避ける。
                if (kind != DetailsViewKind.RecycleBin)
                    AddText("tags", "Tags", "タグ", nameof(FileSystemItem.TagsText), 150);
            }
            SetDetailsGridLines(result, model);
            UpdateDetailsSortIndicator(result, model);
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
            if (refreshDepth == 0) SyncFastDetailsSelection();
            else selectionChangedDuringRefresh = true;
        }

        private void SyncFastDetailsSelection()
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
            ++refreshInputRevision;
            CancelNewItemRename();
            ResetTypeAhead();
            // 右クリックや見出し操作でフォーカスが移る前にも、操作対象のペインを確定する。
            int pane = page.GetPaneForElement(grid);
            if (pane is 0 or 2) page.ViewModel.ActivePane = pane;
        }

        private void OpenContextMenu(object sender, MouseButtonEventArgs e)
        {
            if (grid is not { } fastGrid || rows is not { } source || tab is not { } targetTab) return;
            if (renamePending) renameInputRevision++;
            var point = e.GetPosition(fastGrid);
            if (fastGrid.HitTestCell(point) is { Row: -1 })
            {
                columnSettings?.OpenMenu();
                e.Handled = true;
                return;
            }
            if (page.ShowFastDetailsContextMenu(fastGrid, targetTab, source, point, RenameSelection))
                e.Handled = true;

            void RenameSelection(FileSystemItem item)
            {
                // メニューを開いたタブと項目がまだ有効なときだけ、同じ項目の編集を始める。
                if (ReferenceEquals(grid, fastGrid) && ReferenceEquals(tab, targetTab) && fastGrid.IsVisible &&
                    ReferenceEquals(fastGrid.SelectedItem, item)) BeginRename(fastGrid);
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
                page.OpenDetailsHitAsync(grid, tab, rows, e.GetPosition(grid)) is not { } action) return;
            e.Handled = true;
            await action;
        }

        private async void OpenByKeyboard(object sender, KeyEventArgs e)
        {
            if (grid is not { } fastGrid || tab is not { } targetTab) return;
            ++refreshInputRevision;
            if (renamePending && e.Key is not (Key.F2 or Key.Enter)) renameInputRevision++;
            CancelNewItemRename();
            if (e.Key is Key.Back or Key.Delete or Key.Escape) UpdateTypeAheadAfterKey(e.Key);
            if (Keyboard.Modifiers != ModifierKeys.None) return;
            if (e.Key == Key.F2)
            {
                e.Handled = true;
                if (!e.IsRepeat && !targetTab.ViewModel.IsRecycleBinView && !targetTab.ViewModel.IsNetworkContainer)
                    BeginRename(fastGrid);
                return;
            }
            if (e.Key == Key.Delete)
            {
                e.Handled = true;
                // クリックや確認中の選択変更に備え、操作元のペインの行を既存の削除処理に渡す。
                var command = targetTab.ViewModel.DeleteItemsCommand;
                if (!e.IsRepeat && fastGrid.SelectedItems.Count > 0 && command.CanExecute(null))
                    await command.ExecuteAsync(fastGrid.SelectedItems.OfType<FileSystemItem>().ToList());
                return;
            }
            if (e.Key != Key.Enter || fastGrid.SelectedItem is not FileSystemItem item) return;
            e.Handled = true;
            if (!e.IsRepeat && !renamePending && !targetTab.ViewModel.IsRecycleBinView)
                await page.OpenFileListItemAsync(targetTab, item);
        }

        private void RemoveGrid()
        {
            if (grid is not { } fastGrid) return;
            CancelNewItemRename();
            ResetTypeAhead();
            CloseRename(restoreFocus: false);
            page._fastDetailsViews.Remove(fastGrid);
            refreshWithViewport = null;
            grid = null;
            fastGrid.SelectionChanged -= SelectionChanged;
            fastGrid.Sorting -= SortDetailsColumn;
            fastGrid.IsKeyboardFocusWithinChanged -= page.FileList_KeyboardFocusWithinChanged;
            fastGrid.PreviewMouseDown -= ActivatePaneOnMouseDown;
            page._paneCache.Remove(fastGrid);
            fastGrid.PreviewMouseWheel -= ZoomDetailsByWheel;
            fastGrid.PreviewMouseLeftButtonDown -= OpenByMouse;
            DetachFileDrag(fastGrid);
            fileIcons?.Dispose();
            fileIcons = null;
            cloudStatus?.Dispose();
            cloudStatus = null;
            columnSettings?.Dispose();
            columnSettings = null;
            fastGrid.MouseRightButtonUp -= OpenContextMenu;
            fastGrid.PreviewKeyDown -= OpenByKeyboard;
            fastGrid.PreviewTextInput -= SearchByTyping;
            fastGrid.LostKeyboardFocus -= ResetTypeAheadOnFocusLoss;
            host.Children.Remove(fastGrid);
            fastGrid.ItemsSource = null;
            rows?.Dispose();
            rows = null;
        }

        private void Unloaded(object sender, RoutedEventArgs e)
        {
            pendingRefresh?.Abort();
            pendingRefresh = null;
            resetScrollOnRefresh = false;
            detailsHost.Unloaded -= Unloaded;
            detailsHost.DataContextChanged -= DataContextChanged;
            PropertyChangedEventManager.RemoveHandler(page.ViewModel, ViewChanged, nameof(ExplorerPageViewModel.IsSplitPaneEnabled));
            SetTab(null);
            RemoveGrid();
        }
    }

    private sealed class FastDetailsOpacityBrushConverter(double opacity) : IValueConverter
    {
        internal static readonly FastDetailsOpacityBrushConverter Marquee = new(0.65);
        internal static readonly FastDetailsOpacityBrushConverter GridLine = new(0.25);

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

}
#endif
