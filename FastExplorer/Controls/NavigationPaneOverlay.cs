using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Media;
using FastExplorer.Views.Pages;
using Wpf.Ui.Controls;

namespace FastExplorer.Controls;

internal sealed class NavigationPaneOverlay
{
    internal bool IsTemporary => _temporaryNavigationPane;
    internal bool IsChanging { get; private set; }
    private readonly Window _window;
    private readonly NavigationView _navigation;
    private bool _temporaryNavigationPane;
    private Grid? _overlayPane;
    private ColumnDefinition? _overlayColumn;
    private NavigationViewItem? _overlayItem;
    private bool _overlayItemWasExpanded;
    private IInputElement? _overlayPreviousFocus;
    private double _compactColumnWidth;
    private GridLength _originalColumnWidth;

    internal NavigationPaneOverlay(Window window, NavigationView navigation)
    {
        _window = window; _navigation = navigation;
        navigation.Navigated += (_, _) => EndNavigationOverlay();
        navigation.PaneClosed += (_, _) => { if (!IsChanging) EndNavigationOverlay(); };
        window.PreviewMouseDown += (_, e) =>
        {
            var source = e.OriginalSource as DependencyObject;
            if (_temporaryNavigationPane && !IsInPane(source)) EndNavigationOverlay();
            if (e.ChangedButton != MouseButton.Left) return;
            var item = Ancestor<NavigationViewItem>(source);
            if (!_navigation.IsPaneOpen && item?.MenuItems.Count > 0)
            {
                BeginNavigationOverlay(item);
                e.Handled = true;
            }
        };
        _navigation.AddHandler(ButtonBase.ClickEvent, new RoutedEventHandler((_, e) =>
        {
            if (_temporaryNavigationPane && e.OriginalSource is NavigationViewItem item && item.MenuItems.Count == 0)
                EndNavigationOverlay();
        }), true);
        bool renameEscapeHeld = false;
        window.PreviewKeyDown += (_, e) =>
        {
            if (e.Key != Key.Escape) return;

            // Window preview runs before the inline editor. Keep ownership of an
            // Escape that cancels a rename until the user releases the key.
            if (renameEscapeHeld)
            {
                e.Handled = true;
                return;
            }
            if (_navigation is StartupNavigationView { CurrentContent: ExplorerPage page } && page.TryHandleInlineRenameEscape(e))
            {
                renameEscapeHeld = e.Handled;
                return;
            }

            if (!_navigation.IsPaneOpen) return;

            e.Handled = true;
            if (_temporaryNavigationPane)
            {
                EndNavigationOverlay();
                _overlayPreviousFocus?.Focus();
            }
            else
            {
                _navigation.IsPaneOpen = false;
            }
        };
        window.AddHandler(Keyboard.PreviewKeyUpEvent, new KeyEventHandler((_, e) =>
        {
            if (e.Key == Key.Escape) renameEscapeHeld = false;
        }), handledEventsToo: true);
        window.Deactivated += (_, _) => renameEscapeHeld = false;
        _navigation.PreviewKeyDown += (_, e) =>
        {
            if (!_navigation.IsPaneOpen && e.Key == Key.Enter &&
                Ancestor<NavigationViewItem>(e.OriginalSource as DependencyObject) is { MenuItems.Count: > 0 } item)
            {
                BeginNavigationOverlay(item);
                e.Handled = true;
            }
        };
    }

    private static T? Ancestor<T>(DependencyObject? source) where T : DependencyObject
    {
        while (source != null)
        {
            if (source is T match) return match;
            source = source is Visual ? VisualTreeHelper.GetParent(source) : LogicalTreeHelper.GetParent(source);
        }
        return null;
    }

    private bool IsInPane(DependencyObject? source)
    {
        while (source != null)
        {
            if (source == _overlayPane) return true;
            source = source is Visual ? VisualTreeHelper.GetParent(source) : LogicalTreeHelper.GetParent(source);
        }
        return false;
    }

    internal void BeginNavigationOverlay(NavigationViewItem item)
    {
        _navigation.ApplyTemplate();
        _overlayPane = _navigation.Template.FindName("PaneGrid", _navigation) as Grid;
        _overlayColumn = _navigation.Template.FindName("PART_PaneColumn", _navigation) as ColumnDefinition;
        if (_overlayPane == null || _overlayColumn == null) return;
        // This WPF-UI version has no overlay mode. Keep its existing template and
        // reserve the collapsed column while its original pane spans the content.
        _compactColumnWidth = Math.Max(_overlayColumn.MinWidth,
            _navigation.CompactPaneLength + _overlayPane.Margin.Left + _overlayPane.Margin.Right);
        _originalColumnWidth = _overlayColumn.Width;
        _overlayPreviousFocus = Keyboard.FocusedElement;
        _overlayItem = item;
        _overlayItemWasExpanded = item.IsExpanded;
        _temporaryNavigationPane = true;
        _overlayColumn.SetCurrentValue(ColumnDefinition.WidthProperty, new GridLength(_compactColumnWidth));
        Grid.SetColumnSpan(_overlayPane, 3);
        Panel.SetZIndex(_overlayPane, 10);
        _overlayPane.HorizontalAlignment = HorizontalAlignment.Left;
        _overlayPane.SetResourceReference(Panel.BackgroundProperty, "ApplicationBackgroundBrush");
        IsChanging = true;
        try
        {
            _navigation.IsPaneOpen = true;
            // WPF-UI resets its column to Auto when opening the pane.
            _overlayColumn.SetCurrentValue(ColumnDefinition.WidthProperty, new GridLength(_compactColumnWidth));
            item.IsExpanded = true;
        }
        finally { IsChanging = false; }
        item.Focus();
    }

    internal void EndNavigationOverlay(bool keepOpen = false)
    {
        if (!_temporaryNavigationPane) return;
        IsChanging = true;
        try
        {
            _navigation.IsPaneOpen = keepOpen;
            // Remove the width transition before restoring normal column layout;
            // otherwise the closing animation briefly reserves the expanded width.
            _overlayPane?.BeginAnimation(FrameworkElement.WidthProperty, null);
            _overlayColumn?.SetCurrentValue(ColumnDefinition.WidthProperty, _originalColumnWidth);
            _overlayPane?.ClearValue(Grid.ColumnSpanProperty);
            _overlayPane?.ClearValue(Panel.ZIndexProperty);
            _overlayPane?.ClearValue(FrameworkElement.HorizontalAlignmentProperty);
            _overlayPane?.ClearValue(Panel.BackgroundProperty);
            if (_overlayItem != null && !keepOpen) _overlayItem.IsExpanded = _overlayItemWasExpanded;
            _temporaryNavigationPane = false;
            if (!keepOpen)
                _navigation.Dispatcher.BeginInvoke(new Action(() =>
                {
                    if (!_temporaryNavigationPane && !_navigation.IsPaneOpen)
                        _overlayPane?.BeginAnimation(FrameworkElement.WidthProperty, null);
                }));
        }
        finally { IsChanging = false; }
    }
}
