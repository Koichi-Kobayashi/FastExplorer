using System.Diagnostics;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;

namespace FastExplorer.DevTools;

internal static class DebugKeyEventTracer
{
    /// <summary>
    /// デバッグ目的で、指定されたルート要素に主要なイベントハンドラーをアタッチします。
    /// </summary>
    /// <example>
    /// public MainWindow()
    /// {
    ///     InitializeComponent();
    ///     DebugKeyEventTracer.Attach(this);    // ←IF DEBUGで囲む必要なし
    /// }
    /// </example>
    [Conditional("DEBUG")]
    public static void Attach(FrameworkElement root)
    {
        // PreviewKeyDown（トンネリング）
        root.AddHandler(
            UIElement.PreviewKeyDownEvent,
            new KeyEventHandler(OnPreviewKeyDown),
            handledEventsToo: true);

        // KeyDown（バブリング）
        root.AddHandler(
            UIElement.KeyDownEvent,
            new KeyEventHandler(OnKeyDown),
            handledEventsToo: true);
    }

    private static void OnPreviewKeyDown(object sender, KeyEventArgs e)
        => Dump("Preview", sender, e);

    private static void OnKeyDown(object sender, KeyEventArgs e)
        => Dump("KeyDown", sender, e);

    private static void Dump(string phase, object sender, KeyEventArgs e)
    {
        if (sender is not DependencyObject d)
            return;

        var fe = d as FrameworkElement;

        var src = e.OriginalSource as FrameworkElement;

        Debug.WriteLine(
            $"[{phase}] Key={e.Key,-8} " +
            $"Handled={e.Handled,-5} " +
            $"Focus={Keyboard.FocusedElement?.GetType().Name,-20} " +
            $"Sender={fe?.GetType().Name,-20} " +
            $"Name={fe?.Name,-12} " +
            $"Src={src?.GetType().Name,-20} " +
            $"SrcName={src?.Name}"
    );
    }
}
