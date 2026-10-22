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
        if (root is Window && Environment.GetEnvironmentVariable("FASTEXPLORER_FOCUS_TRACE") is { Length: > 0 } path)
        {
            void Record(string phase)
            {
                string Describe(object? value) => value is FastExplorer.Models.FileSystemItem file ? file.FullPath : value is FrameworkElement f
                    ? $"{f.GetType().Name}#{f.Name}({(f.DataContext is FastExplorer.Models.FileSystemItem item ? item.FullPath : "")})" : value?.ToString() ?? "null";
                var page = Find<FastExplorer.Views.Pages.ExplorerPage>(root).FirstOrDefault();
                var grids = Find<DataGrid>(root).Where(g => g.IsVisible).Select(g => new {
                    g.Name, Focus = g.IsKeyboardFocusWithin, Current = Describe(g.CurrentItem),
                    ViewCurrent = Describe(g.Items.CurrentItem), SelectedItem = Describe(g.SelectedItem),
                    Cell = (g.CurrentCell.Item as FastExplorer.Models.FileSystemItem)?.FullPath,
                    Selected = g.SelectedItems.OfType<FastExplorer.Models.FileSystemItem>().Select(i => i.FullPath).ToArray(),
                    Rows = g.Items.OfType<FastExplorer.Models.FileSystemItem>().Select(i => i.Name).ToArray()
                });
                System.IO.File.AppendAllText(path, System.Text.Json.JsonSerializer.Serialize(new {
                    Time = DateTime.Now, Phase = phase, Keyboard = Describe(Keyboard.FocusedElement),
                    Logical = Describe(FocusManager.GetFocusedElement(FocusManager.GetFocusScope(root))),
                    ActivePane = page?.ViewModel.ActivePane, Grids = grids
                }) + Environment.NewLine);
            }
            root.AddHandler(UIElement.GotKeyboardFocusEvent, new KeyboardFocusChangedEventHandler((_, e) => Record($"Focus {e.OldFocus} -> {e.NewFocus}")), true);
            root.AddHandler(UIElement.PreviewKeyDownEvent, new KeyEventHandler((_, e) => {
                Record($"Before {e.Key}");
                root.Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.ContextIdle, new Action(() => Record($"After {e.Key}")));
            }), true);
            root.AddHandler(UIElement.PreviewMouseDownEvent, new MouseButtonEventHandler((_, e) => {
                Record($"Mouse {e.OriginalSource}");
                root.Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.ContextIdle, new Action(() => Record("After mouse")));
            }), true);
            root.AddHandler(UIElement.PreviewMouseUpEvent, new MouseButtonEventHandler((_, _) =>
                root.Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.ContextIdle, new Action(() => Record("After mouse up")))), true);
        }
    }

    private static IEnumerable<T> Find<T>(DependencyObject root) where T : DependencyObject
    {
        if (root is T item) yield return item;
        for (int i = 0; i < System.Windows.Media.VisualTreeHelper.GetChildrenCount(root); i++)
            foreach (var child in Find<T>(System.Windows.Media.VisualTreeHelper.GetChild(root, i))) yield return child;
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
