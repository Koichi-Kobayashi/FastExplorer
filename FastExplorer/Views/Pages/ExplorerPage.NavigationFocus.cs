using Chappy.Wpf.Controls.Util;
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

namespace FastExplorer.Views.Pages;

public partial class ExplorerPage
{
    public static RoutedCommand NavigateBreadcrumbCommand { get; } = new();

    private int _navigationFocusRevision;
    private sealed record ListNavigation(string Origin, int Version, Task Completion);
    private readonly Dictionary<ExplorerTab, ListNavigation> _listNavigations = new();

    private ExplorerTab? SelectedNavigationTab => ViewModel.IsSplitPaneEnabled
        ? (ViewModel.ActivePane == 2 ? ViewModel.SelectedRightPaneTab : ViewModel.SelectedLeftPaneTab)
        : ViewModel.SelectedTab;

    private ItemsControl? FindNavigationList(ExplorerTab tab)
    {
        var owner = !ViewModel.IsSplitPaneEnabled ? SinglePaneTabControl
            : tab == ViewModel.SelectedRightPaneTab ? RightPaneTabControl : LeftPaneTabControl;
        if (!ReferenceEquals(owner.SelectedItem, tab)) return null;
        return FindChild<ItemsControl>(owner, list =>
            list is DataGrid or ListView && list.IsVisible && list.IsLoaded &&
            ReferenceEquals(list.DataContext, tab));
    }

    private static ItemsControl? GetFileList(DependencyObject? element)
    {
        for (; element != null; element = GetParentDependencyObject(element))
        {
            if (element is TextBoxBase or PasswordBox or ComboBox) return null;
            if (element is ItemsControl list && list is DataGrid or ListView && list.DataContext is ExplorerTab)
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
            if (!keepListFocus || NavigationPathIdentity.Equals(origin, model.CurrentPath)) return;
            await Dispatcher.InvokeAsync(() =>
            {
                if (request.Version != model.NavigationRequestVersion || SelectedNavigationTab != tab ||
                    !CanFinishNavigationFocus(revision, focus)) return;
                if (FindNavigationList(tab) is not { } destination) return;
                if (scrollToTop) GetScrollViewer(destination)?.ScrollToTop();
                if (selectFirst) FocusFileListFirstItem(destination);
                else if (!destination.IsKeyboardFocusWithin) Keyboard.Focus(destination);
            }, DispatcherPriority.Loaded);
        }
        finally
        {
            if (_listNavigations.TryGetValue(tab, out var latest) && ReferenceEquals(latest, request))
                _listNavigations.Remove(tab);
        }
    }

    private void FocusSelectedTabList()
    {
        if (_isInitializing || SelectedNavigationTab is not { } tab) return;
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
        Dispatcher.BeginInvoke(DispatcherPriority.Loaded, () =>
        {
            if (SelectedNavigationTab == tab && CanFinishNavigationFocus(revision, focus) &&
                FindNavigationList(tab) is { IsKeyboardFocusWithin: false } list)
                Keyboard.Focus(list);
        });
    }

    private static void FocusFileListFirstItem(ItemsControl list)
    {
        Keyboard.Focus(list);
        if (!list.IsKeyboardFocusWithin || list.Items.Count == 0) return;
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
        if (model.PasteItemsCommand.CanExecute(null)) await model.PasteItemsCommand.ExecuteAsync(null);
    }
}
