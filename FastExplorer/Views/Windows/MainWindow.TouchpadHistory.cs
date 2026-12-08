using System.Windows;
using FastExplorer.Helpers;
using FastExplorer.Views.Pages;
using static Vanara.PInvoke.User32;
using static Vanara.PInvoke.User32.POINTER_FLAGS;

namespace FastExplorer.Views.Windows;

public partial class MainWindow
{
    private sealed record ActiveTouchpadSwipe(
        ExplorerPage Page,
        ExplorerPage.TouchpadHistoryTarget Target,
        TouchpadHistorySwipe Motion,
        uint FirstId,
        uint SecondId)
    {
        public uint LastFrameId { get; set; }
        public bool Contains(uint pointerId) => pointerId == FirstId || pointerId == SecondId;
    }

    private bool _touchpadHistoryRegistered;
    private ActiveTouchpadSwipe? _touchpadSwipe;

    private void OnTouchpadHistorySwipeChanged(object? sender, EventArgs e) => UpdateTouchpadHistoryRegistration();

    private void UpdateTouchpadHistoryRegistration()
    {
        bool enabled = _windowSettingsService.GetSettings().IsTouchpadHistorySwipeEnabled;
        if (!enabled)
            CancelTouchpadHistorySwipe();

        if (_touchpadHistoryRegistered != enabled && _hwndSource is { IsDisposed: false } source &&
            PrecisionTouchpad.TrySetEnabled(source.Handle, enabled))
        {
            _touchpadHistoryRegistered = enabled;
        }
    }

    private void ObserveTouchpadHistoryMessage(int message, nint wParam)
    {
        const int pointerUpdate = 0x0245;
        const int pointerDown = 0x0246;
        const int pointerUp = 0x0247;
        const int pointerLeave = 0x024A;
        const int pointerCaptureChanged = 0x024C;

        if (!_touchpadHistoryRegistered ||
            message is not (pointerDown or pointerUpdate or pointerUp or pointerLeave or pointerCaptureChanged) ||
            !_windowSettingsService.GetSettings().IsTouchpadHistorySwipeEnabled)
            return;

        uint id = (uint)(wParam.ToInt64() & 0xffff);
        var swipe = _touchpadSwipe;
        if (message is pointerLeave or pointerCaptureChanged)
        {
            if (swipe?.Contains(id) == true) CancelTouchpadHistorySwipe();
            return;
        }

        if (swipe == null && message != pointerDown)
            return;
        if (!GetPointerInfo(id, out var pointer))
        {
            if (swipe?.Contains(id) == true) CancelTouchpadHistorySwipe();
            return;
        }
        if (pointer.pointerType != POINTER_INPUT_TYPE.PT_TOUCHPAD)
            return;
        if ((pointer.pointerFlags & POINTER_FLAG_CANCELED) != 0 ||
            (swipe != null && !swipe.Contains(id)))
        {
            CancelTouchpadHistorySwipe();
            return;
        }

        bool hasPair = PrecisionTouchpad.TryReadTwoContacts(id, out var first, out var second);
        if (swipe == null)
        {
            if (!hasPair || (first.pointerFlags & second.pointerFlags & POINTER_FLAG_INCONTACT) == 0 ||
                !IsActive || !PrecisionTouchpad.IsPanningEnabled() ||
                FindVisualChild<ExplorerPage>(this) is not { IsVisible: true } page ||
                page.GetTouchpadHistoryTarget(new Point(pointer.ptPixelLocation.X, pointer.ptPixelLocation.Y)) is not { } target)
                return;

            _touchpadSwipe = new(page, target, new(GetTouchpadPoint(first), GetTouchpadPoint(second)),
                first.pointerId, second.pointerId) { LastFrameId = pointer.frameId };
            return;
        }

        if (!IsActive || !swipe.Page.IsTouchpadHistoryTargetCurrent(swipe.Target) ||
            (hasPair && (first.pointerId != swipe.FirstId || second.pointerId != swipe.SecondId ||
                ((first.pointerFlags | second.pointerFlags) & POINTER_FLAG_CANCELED) != 0)))
        {
            CancelTouchpadHistorySwipe();
            return;
        }

        if (hasPair && swipe.LastFrameId != pointer.frameId)
        {
            swipe.LastFrameId = pointer.frameId;
            swipe.Motion.Update(GetTouchpadPoint(first), GetTouchpadPoint(second));
        }
        else if (!hasPair && message != pointerUp)
        {
            CancelTouchpadHistorySwipe();
            return;
        }

        bool back = swipe.Motion.Back;
        bool canNavigate = swipe.Motion.Progress > 0 && swipe.Page.CanNavigateTouchpadHistory(swipe.Target, back);
        if (message == pointerUp)
        {
            CancelTouchpadHistorySwipe();
            if (canNavigate && swipe.Motion.IsReady)
            {
                // Run the command after the native release has finished dispatching.
                Dispatcher.InvokeAsync(() =>
                {
                    if (IsActive && _windowSettingsService.GetSettings().IsTouchpadHistorySwipeEnabled)
                        swipe.Page.CompleteTouchpadHistorySwipe(swipe.Target, back);
                }, System.Windows.Threading.DispatcherPriority.Input);
            }
            return;
        }

        swipe.Page.ShowTouchpadHistorySwipe(swipe.Target, back, canNavigate ? swipe.Motion.Progress : 0);
    }

    private static Point GetTouchpadPoint(POINTER_INFO pointer) =>
        new(pointer.ptHimetricLocation.X, pointer.ptHimetricLocation.Y);

    private void CancelTouchpadHistorySwipe()
    {
        _touchpadSwipe?.Page.HideTouchpadHistorySwipe();
        _touchpadSwipe = null;
    }

    protected override void OnDeactivated(EventArgs e)
    {
        CancelTouchpadHistorySwipe();
        base.OnDeactivated(e);
    }
}
