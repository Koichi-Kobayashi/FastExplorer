using System.Windows;
using System.Windows.Controls;
using FastExplorer.Helpers;
using FastExplorer.Models;
using Wpf.Ui.Controls;

namespace FastExplorer.Views.Pages;

public partial class ExplorerPage
{
    internal sealed record TouchpadHistoryTarget(ExplorerTab Tab, int Pane, int FolderRevision, FrameworkElement Surface);

    private bool _historySwipeReady;

    internal TouchpadHistoryTarget? GetTouchpadHistoryTarget(Point screenPoint)
    {
        if (!IsLoaded || !IsVisible || _isRenaming ||
            InputHitTest(PointFromScreen(screenPoint)) is not DependencyObject source || IsTextInput(source))
            return null;

        var element = source as FrameworkElement ?? VirtualTreeUtil.FindAncestor<FrameworkElement>(source);
        int pane = GetPaneForElement(element);
        var tab = GetTouchpadHistoryTab(pane);
        if (tab == null || (!tab.ViewModel.CanGoBack && !tab.ViewModel.CanGoForward))
            return null;

        var owner = pane switch
        {
            0 => LeftPaneTabControl,
            2 => RightPaneTabControl,
            _ => SinglePaneTabControl
        };
        var surface = GetFileList(source) ?? FindNavigationList(tab) ?? (owner == null ? null : FindChild<ScrollViewer>(owner, viewer =>
            viewer.Name == "HomePageScrollViewer" && viewer.IsLoaded && viewer.IsVisible && ReferenceEquals(viewer.DataContext, tab)));
        return surface == null ? null : new(tab, pane, tab.ViewModel.FolderPathRevision, surface);
    }

    private ExplorerTab? GetTouchpadHistoryTab(int pane) => ViewModel.IsSplitPaneEnabled
        ? pane == 2 ? ViewModel.SelectedRightPaneTab : pane == 0 ? ViewModel.SelectedLeftPaneTab : null
        : pane == -1 ? ViewModel.SelectedTab : null;

    internal bool IsTouchpadHistoryTargetCurrent(TouchpadHistoryTarget target) =>
        IsLoaded && IsVisible && !_isRenaming && ReferenceEquals(GetTouchpadHistoryTab(target.Pane), target.Tab) &&
        target.FolderRevision == target.Tab.ViewModel.FolderPathRevision &&
        target.Surface.IsVisible && target.Surface.IsDescendantOf(RootGrid);

    internal bool CanNavigateTouchpadHistory(TouchpadHistoryTarget target, bool back) =>
        HasHistory(target.Tab, back);

    internal void CompleteTouchpadHistorySwipe(TouchpadHistoryTarget target, bool back)
    {
        if (IsTouchpadHistoryTargetCurrent(target) && CanNavigateTouchpadHistory(target, back))
            NavigateFromHistoryInput(target.Tab, target.Pane, back);
    }

    internal void HideTouchpadHistorySwipe() => HistorySwipeIndicator.Visibility = Visibility.Collapsed;

    internal void ShowTouchpadHistorySwipe(TouchpadHistoryTarget target, bool back, double progress)
    {
        if (progress <= 0)
        {
            HideTouchpadHistorySwipe();
            return;
        }

        var surface = target.Surface;
        var bounds = surface.TransformToAncestor(RootGrid).TransformBounds(new Rect(surface.RenderSize));
        Canvas.SetLeft(HistorySwipeViewport, bounds.X);
        Canvas.SetTop(HistorySwipeViewport, bounds.Y);
        HistorySwipeViewport.Width = bounds.Width;
        HistorySwipeViewport.Height = bounds.Height;

        bool ready = progress >= 1;
        if (_historySwipeReady != ready)
        {
            _historySwipeReady = ready;
            HistorySwipeIndicator.SetResourceReference(Border.BackgroundProperty,
                ready ? SystemColors.HighlightBrushKey : "ControlFillColorDefaultBrush");
            HistorySwipeArrow.SetResourceReference(SymbolIcon.ForegroundProperty,
                ready ? SystemColors.HighlightTextBrushKey : "TextFillColorPrimaryBrush");
        }

        HistorySwipeIndicator.HorizontalAlignment = back ? HorizontalAlignment.Left : HorizontalAlignment.Right;
        HistorySwipeArrow.Symbol = back ? SymbolRegular.ArrowLeft24 : SymbolRegular.ArrowRight24;
        const double preferredCenterInset = 166;
        double indicatorWidth = HistorySwipeIndicator.Width;
        double centerInset = Math.Min(preferredCenterInset, bounds.Width / 2);
        double travel = centerInset + indicatorWidth / 2;
        HistorySwipeOffset.X = (back ? 1 : -1) * (travel * progress - indicatorWidth);
        HistorySwipeIndicator.Opacity = 0.55 + 0.45 * progress;
        HistorySwipeIndicator.Visibility = Visibility.Visible;
    }

    private static bool HasHistory(ExplorerTab tab, bool back) =>
        back ? tab.ViewModel.CanGoBack : tab.ViewModel.CanGoForward;
}
