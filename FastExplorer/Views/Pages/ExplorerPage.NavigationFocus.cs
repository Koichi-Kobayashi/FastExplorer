using Chappy.Wpf.Controls.Util;
using System.Runtime.CompilerServices;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Threading;
using FastExplorer.Controls;
using FastExplorer.Helpers;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
#if FASTDATAGRID_DETAILS
using FastGrid = FastDataGrid.FastDataGrid;
#endif

namespace FastExplorer.Views.Pages;

public partial class ExplorerPage
{
    public static RoutedCommand NavigateBreadcrumbCommand { get; } = new();

    private int _navigationFocusRevision;
    private int _listFocusRequest;
    private Windows.MainWindow? _tabHistoryWindow;
    private readonly ConditionalWeakTable<ExplorerTab, TabFileListScroll> _tabFileListScroll = new();
    private sealed class TabFileListScroll
    {
        internal int FolderRevision;
        internal ViewMode ViewMode;
        internal double VerticalOffset;
        internal double HorizontalOffset;
    }
    private int _pasteInputRevision;
    private sealed record ListNavigation(string Origin, int Version, Task Completion);
    private readonly Dictionary<ExplorerTab, ListNavigation> _listNavigations = new();

    private ExplorerTab? SelectedNavigationTab => ViewModel.IsSplitPaneEnabled
        ? (ViewModel.ActivePane == 2 ? ViewModel.SelectedRightPaneTab : ViewModel.SelectedLeftPaneTab)
        : ViewModel.SelectedTab;

    internal bool TryNavigateBackFromWindow()
    {
        if (SelectedNavigationTab is not { } tab) return false;
        _ = NavigateWithListFocusAsync(tab, () => tab.ViewModel.NavigateToParentCommand.ExecuteAsync(null));
        return true;
    }

    private FrameworkElement? FindNavigationList(ExplorerTab tab)
    {
        var owner = !ViewModel.IsSplitPaneEnabled ? SinglePaneTabControl
            : tab == ViewModel.SelectedRightPaneTab ? RightPaneTabControl : LeftPaneTabControl;
        if (!ReferenceEquals(owner.SelectedItem, tab)) return null;
        return FindChild<FrameworkElement>(owner, list =>
            IsNavigationList(list) && list.IsVisible && list.IsLoaded && ReferenceEquals(list.DataContext, tab));
    }

    private static bool IsNavigationList(FrameworkElement element) =>
        element is DataGrid or ListView
#if FASTDATAGRID_DETAILS
            or FastGrid
#endif
            ;

    private static FrameworkElement? GetFileList(DependencyObject? element)
    {
        for (; element != null; element = GetParentDependencyObject(element))
        {
            if (element is TextBoxBase or PasswordBox or ComboBox) return null;
            if (element is FrameworkElement { DataContext: ExplorerTab } list && IsNavigationList(list))
                return list;
        }
        return null;
    }

    private static bool IsTextInput(DependencyObject? element)
    {
        for (; element != null; element = GetParentDependencyObject(element))
            if (element is TextBoxBase or PasswordBox or ComboBox) return true;
        return false;
    }

    private void HostWindow_GotNavigationFocus(object sender, KeyboardFocusChangedEventArgs e)
    {
        // WPF can fall back to the Window when a navigation removes the focused element.
        if (e.NewFocus is not Window) ++_navigationFocusRevision;
    }

    private bool CanFinishNavigationFocus(int revision, IInputElement? origin) =>
        revision == _navigationFocusRevision && IsLoaded && Window.GetWindow(this)?.IsActive == true &&
        (ReferenceEquals(Keyboard.FocusedElement, origin) || Keyboard.FocusedElement is Window);

    private async Task NavigateWithListFocusAsync(ExplorerTab tab, Func<Task> navigate,
        bool selectFirst = false, bool scrollToTop = false, bool requestListFocus = false)
    {
        var focus = Keyboard.FocusedElement;
        bool keepListFocus = requestListFocus || GetFileList(focus as DependencyObject) != null;
        if (keepListFocus && FindNavigationList(tab) is { } list && !list.IsKeyboardFocused)
        {
            // Focus the durable list before the asynchronous update removes its current row.
            Keyboard.Focus(list);
            focus = Keyboard.FocusedElement;
        }
        int revision = ++_navigationFocusRevision;
        var model = tab.ViewModel;
        string origin = model.CurrentPath;
        var task = navigate();
        var request = new ListNavigation(origin, model.NavigationRequestVersion, task);
        _listNavigations[tab] = request;
        try
        {
            await task;
            if (NavigationPathIdentity.Equals(origin, model.CurrentPath)) return;
            string parent = model.GetParentNavigationPath(origin);
            bool returnedToParent = parent.Length > 0 && NavigationPathIdentity.Equals(parent, model.CurrentPath);
            if (!keepListFocus && !returnedToParent) return;
            await Dispatcher.InvokeAsync(() =>
            {
                if (request.Version != model.NavigationRequestVersion || SelectedNavigationTab != tab ||
                    !CanFinishNavigationFocus(revision, focus)) return;
                var destination = FindNavigationList(tab);
#if FASTDATAGRID_DETAILS
                if (destination is FastGrid fastGrid && fastGrid.ItemsSource is IndexedFileView source)
                {
                    if (scrollToTop) fastGrid.ScrollToOffsets(0, 0);
                    var previousFolder = returnedToParent ? source.FirstOrDefault(item =>
                        item.IsDirectory && NavigationPathIdentity.Equals(item.FullPath, origin)) : null;
                    if (previousFolder is not null)
                    {
                        if (keepListFocus) Keyboard.Focus(fastGrid);
                        fastGrid.SelectedItem = previousFolder;
                        fastGrid.ScrollIntoView(fastGrid.SelectedIndex);
                    }
                    else if (keepListFocus)
                    {
                        if (selectFirst) FocusFileListFirstItem(fastGrid);
                        else if (!fastGrid.IsKeyboardFocusWithin) Keyboard.Focus(fastGrid);
                    }
                    return;
                }
#endif
                if (destination is not ItemsControl standardList) return;
                if (scrollToTop) GetScrollViewer(standardList)?.ScrollToTop();
                if (returnedToParent && standardList.Items.OfType<FileSystemItem>().FirstOrDefault(item =>
                    item.IsDirectory && NavigationPathIdentity.Equals(item.FullPath, origin)) is { } folder)
                {
                    if (keepListFocus) FileListDirectionalNavigation.FocusItem(standardList, folder);
                    destination.SetCurrentValue(Selector.SelectedItemProperty, folder);
                    if (destination is DataGrid grid) grid.ScrollIntoView(folder);
                    else if (destination is ListView view) view.ScrollIntoView(folder);
                }
                else if (keepListFocus)
                {
                    if (selectFirst) FocusFileListFirstItem(destination);
                    else if (!destination.IsKeyboardFocusWithin) Keyboard.Focus(destination);
                }
            }, DispatcherPriority.Loaded);
        }
        finally
        {
            if (_listNavigations.TryGetValue(tab, out var latest) && ReferenceEquals(latest, request))
                _listNavigations.Remove(tab);
        }
    }

    private void RememberTabFileListScroll(object sender, ScrollChangedEventArgs e)
    {
        // Layout also raises ScrollChanged when the shared view switches its items source.
        if ((e.VerticalChange == 0 && e.HorizontalChange == 0) ||
            e.ExtentHeightChange != 0 || e.ExtentWidthChange != 0 ||
            e.ViewportHeightChange != 0 || e.ViewportWidthChange != 0 ||
            e.OriginalSource is not ScrollViewer scroll ||
            GetFileList(scroll) is not { IsVisible: true, DataContext: ExplorerTab tab }) return;
        var saved = _tabFileListScroll.GetOrCreateValue(tab);
        saved.FolderRevision = tab.ViewModel.FolderPathRevision;
        saved.ViewMode = tab.ViewModel.ViewMode;
        saved.VerticalOffset = e.VerticalOffset;
        saved.HorizontalOffset = e.HorizontalOffset;
    }

    internal void NavigateTabHistory(int direction)
    {
        var owner = !ViewModel.IsSplitPaneEnabled ? SinglePaneTabControl :
            ViewModel.ActivePane == 2 ? RightPaneTabControl : LeftPaneTabControl;
        bool keepSideRowFocus = ViewModel.TabDisplayMode == TabDisplayMode.Side && Keyboard.FocusedElement is DependencyObject element &&
            VirtualTreeUtil.FindAncestor<SideTabStrip>(element) is { } side && side.Owner == owner && side.GetTabRow(element) != null;
        if (ViewModel.NavigateTabHistory(direction) is not { } tab) return;
        // Selection can synchronously move WPF focus while updating the tab content.
        var focusAfterSelection = Keyboard.FocusedElement;
        int focusRevision = _navigationFocusRevision;
        bool restoreScroll = _tabFileListScroll.TryGetValue(tab, out var saved) &&
            saved.FolderRevision == tab.ViewModel.FolderPathRevision && saved.ViewMode == tab.ViewModel.ViewMode;
        double vertical = saved?.VerticalOffset ?? 0;
        double horizontal = saved?.HorizontalOffset ?? 0;
        int folderRevision = tab.ViewModel.FolderPathRevision;
        var mode = tab.ViewModel.ViewMode;

        Dispatcher.BeginInvoke(DispatcherPriority.Loaded, () =>
        {
            if (!owner.IsVisible || owner.SelectedItem != tab) return;
            if (ViewModel.TabDisplayMode == TabDisplayMode.Side)
                FindVisualChild<SideTabStrip>(owner)?.RevealTab(tab,
                    focusRow: keepSideRowFocus && CanFinishNavigationFocus(focusRevision, focusAfterSelection));
            else if (owner.ItemContainerGenerator.ContainerFromItem(tab) is FrameworkElement header &&
                !TabHeaderViewport.Contains(header, Orientation.Horizontal))
                header.BringIntoView();
            if (restoreScroll && folderRevision == tab.ViewModel.FolderPathRevision && mode == tab.ViewModel.ViewMode &&
                FindNavigationList(tab) is { } list && VirtualTreeUtil.FindDescendant<ScrollViewer>(list) is { } scroll)
            {
                if (scroll.VerticalOffset != vertical) scroll.ScrollToVerticalOffset(vertical);
                if (scroll.HorizontalOffset != horizontal) scroll.ScrollToHorizontalOffset(horizontal);
            }
        });
    }

    private void FocusSelectedTabList(bool selectFirst = false)
    {
        int request = ++_listFocusRequest;
        if (_isInitializing || SelectedNavigationTab is not { } tab || tab.ViewModel.IsHomePage) return;
        var focus = Keyboard.FocusedElement;
        if (IsTextInput(focus as DependencyObject)) return;
        // WPF can focus the first button in the newly selected tab's content.
        bool autoFocusedHomeButton = focus is FrameworkElement { Name: "HomeButton" or "HomeButtonNormal" } home &&
            ReferenceEquals(home.DataContext, tab);
        if (focus is not (null or Window) && GetFileList(focus as DependencyObject) == null &&
            !autoFocusedHomeButton &&
            (focus is not DependencyObject element || VirtualTreeUtil.FindAncestor<TabItem>(element) == null))
            return;
        int revision = _navigationFocusRevision;
        Dispatcher.BeginInvoke(DispatcherPriority.Loaded, () => TryFocus(0));

        void TryFocus(int retry)
        {
            // 一覧の実体化を待つ途中でタブが変わったり入力欄に移ったりしたら、古い要求を破棄する。
            if (request != _listFocusRequest || revision != _navigationFocusRevision ||
                !IsLoaded || SelectedNavigationTab != tab || tab.ViewModel.IsHomePage ||
                Keyboard.FocusedElement is { } current && current is not Window && !ReferenceEquals(current, focus))
                return;

            if (Window.GetWindow(this)?.IsActive == true && FindNavigationList(tab) is { } list &&
                (!selectFirst || HasRows(list) || retry == InitialFocusMaxRetries))
            {
                if (selectFirst && HasRows(list)) FocusFileListFirstItem(list);
                else if (!list.IsKeyboardFocusWithin) Keyboard.Focus(list);
                return;
            }

            if (retry >= InitialFocusMaxRetries) return;
            var timer = new DispatcherTimer(DispatcherPriority.Input) { Interval = TimeSpan.FromMilliseconds(InitialFocusRetryDelayMs) };
            timer.Tick += (_, _) =>
            {
                timer.Stop();
                TryFocus(retry + 1);
            };
            timer.Start();
        }

        static bool HasRows(FrameworkElement list) => list is ItemsControl { HasItems: true }
#if FASTDATAGRID_DETAILS
            or FastGrid { RowCount: > 0 }
#endif
            ;
    }

    private static void FocusFileListFirstItem(FrameworkElement element)
    {
        Keyboard.Focus(element);
        if (!element.IsKeyboardFocusWithin) return;
#if FASTDATAGRID_DETAILS
        if (element is FastGrid { RowCount: > 0 } fastGrid)
        {
            fastGrid.SelectedIndex = 0;
            fastGrid.ScrollIntoView(0);
            return;
        }
#endif
        if (element is not ItemsControl list || list.Items.Count == 0) return;
        var item = list.Items[0];
        if (list is DataGrid grid && grid.Columns.Count > 0)
        {
            grid.SelectedItem = item;
            grid.ScrollIntoView(item);
            grid.CurrentCell = new DataGridCellInfo(item, grid.Columns[0]);
            (grid.ItemContainerGenerator.ContainerFromItem(item) as DataGridRow)
                ?.MoveFocus(new TraversalRequest(FocusNavigationDirection.First));
        }
        else if (list is ListView view)
        {
            view.SelectedIndex = 0;
            view.ScrollIntoView(item);
        }
    }

    private void NavigationButton_Click(object sender, RoutedEventArgs e)
    {
        if (sender is not FrameworkElement { DataContext: ExplorerTab tab } button) return;
        if (ViewModel.IsSplitPaneEnabled) ViewModel.ActivePane = GetPaneForElement(button);
        var model = tab.ViewModel;
        var command = button.Name switch
        {
            "BackButton" or "BackButtonNormal" => model.NavigateToParentCommand,
            "ForwardButton" or "ForwardButtonNormal" => model.NavigateForwardCommand,
            _ => model.NavigateToParentDirectoryCommand
        };
        _ = NavigateWithListFocusAsync(tab, () => command.ExecuteAsync(null), requestListFocus: button.IsKeyboardFocused);
    }

    private static ExplorerTab? GetBreadcrumbTab(object source) =>
        source is OverflowBreadcrumbBar { Parent: FrameworkElement { DataContext: ExplorerTab tab } } ? tab : null;

    private void BreadcrumbNavigate_CanExecute(object sender, CanExecuteRoutedEventArgs e)
    {
        e.CanExecute = e.Parameter is string path &&
            GetBreadcrumbTab(e.OriginalSource)?.ViewModel.NavigateToPathCommand.CanExecute(path) == true;
        e.Handled = true;
    }

    private async void BreadcrumbNavigate_Executed(object sender, ExecutedRoutedEventArgs e)
    {
        if (e.Parameter is not string path || e.OriginalSource is not OverflowBreadcrumbBar bar ||
            GetBreadcrumbTab(bar) is not { } tab) return;
        e.Handled = true;
        if (ViewModel.IsSplitPaneEnabled) ViewModel.ActivePane = GetPaneForElement(bar);
        try
        {
            await NavigateWithListFocusAsync(tab, () => tab.ViewModel.NavigateToPathCommand.ExecuteAsync(path),
                requestListFocus: !IsTextInput(Keyboard.FocusedElement as DependencyObject));
        }
        finally { CommandManager.InvalidateRequerySuggested(); }
    }

    private async Task PasteFromKeyboardAsync(ExplorerTab tab)
    {
        int inputRevision = _pasteInputRevision;
        var model = tab.ViewModel;
        if (_listNavigations.TryGetValue(tab, out var request) && !request.Completion.IsCompleted &&
            NavigationPathIdentity.Equals(request.Origin, model.CurrentPath))
        {
            // The old path is still displayed during validation. Wait for the requested target.
            var sequence = CutClipboardState.GetSequence();
            await request.Completion;
            if (SelectedNavigationTab != tab || model.NavigationRequestVersion != request.Version ||
                NavigationPathIdentity.Equals(request.Origin, model.CurrentPath) ||
                CutClipboardState.GetSequence() != sequence) return;
        }
        if (inputRevision == _pasteInputRevision) await PasteAndRevealAsync(tab);
    }

    private async Task PasteAndRevealAsync(ExplorerTab tab)
    {
        var model = tab.ViewModel;
        if (!model.PasteItemsCommand.CanExecute(null)) return;
        var origin = Keyboard.FocusedElement;
        int inputRevision = ++_pasteInputRevision;
        int pathRevision = model.FolderPathRevision;
        var previous = model.LastTransferOperation;
        await model.PasteItemsCommand.ExecuteAsync(null);
        bool IsCurrent() => inputRevision == _pasteInputRevision &&
            pathRevision == model.FolderPathRevision && SelectedNavigationTab == tab;
        if (!IsCurrent() || model.IsTagView || model.IsRecycleBinView ||
            model.LastTransferOperation is not { } operation || ReferenceEquals(operation, previous)) return;
        var paths = operation.Items
            .Where(item => item.Status is TransferStatus.Success or TransferStatus.PartialSuccess)
            .Select(item => item.DestinationPath).ToArray();
        if (paths.Length == 0) return;

        model.AfterPasteRowsPublished(paths, () => Dispatcher.BeginInvoke(DispatcherPriority.ContextIdle, () =>
        {
            var focus = Keyboard.FocusedElement;
            if (!IsCurrent() || Window.GetWindow(this)?.IsActive != true ||
                FindNavigationList(tab) is not { } list || IsTextInput(focus as DependencyObject) ||
                !(list.IsKeyboardFocusWithin || ReferenceEquals(focus, origin) || focus is null or Window)) return;
            SelectPastedRows(list, model, paths);
        }));
    }

    private static void SelectPastedRows(FrameworkElement element, ExplorerViewModel model, string[] paths)
    {
        var destinations = paths.ToHashSet(StringComparer.OrdinalIgnoreCase);
#if FASTDATAGRID_DETAILS
        if (element is FastGrid fastGrid && fastGrid.ItemsSource is IndexedFileView source)
        {
            var indices = new List<int>();
            for (int row = 0; row < source.Count; row++)
                if (destinations.Contains(source[row].FullPath)) indices.Add(row);
            if (indices.Count == 0) return;

            Keyboard.Focus(fastGrid);
            fastGrid.SetSelectedRows(indices, indices[0]);
            fastGrid.ScrollIntoView(indices[0]);
            return;
        }
#endif
        if (element is not ItemsControl list) return;
        var items = list.Items.OfType<FileSystemItem>().Where(item => destinations.Contains(item.FullPath)).ToArray();
        if (items.Length == 0) return;
        var selected = list is DataGrid grid ? grid.SelectedItems : ((ListView)list).SelectedItems;
        model.BeginSelectionStatusUpdate();
        try
        {
            Keyboard.Focus(list);
            FileListDirectionalNavigation.FocusItem(list, items[0]);
            // Focusing a cell may change WPF selection. Apply the complete set last.
            selected.Clear();
            foreach (var item in items) selected.Add(item);
        }
        finally { model.EndSelectionStatusUpdate(); }
    }
}
