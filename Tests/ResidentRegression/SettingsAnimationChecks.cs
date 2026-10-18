using System.Diagnostics;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Media;
using System.Windows.Shapes;
using System.Windows.Threading;

internal static class SettingsAnimationChecks
{
    internal static int Run(Application app)
    {
        PresentationTraceSources.Refresh();
        var source = PresentationTraceSources.AnimationSource;
        var previous = source.Switch.Level;
        using var listener = new AnimationListener();
        source.Listeners.Add(listener);
        source.Switch.Level = SourceLevels.Warning;
        int checks = 0;
        try
        {
            foreach (bool? initial in new bool?[] { false, true, null })
            {
                var toggle = (ToggleButton)System.Windows.Markup.XamlReader.Parse("<ui:ToggleSwitch xmlns:ui=\"clr-namespace:Wpf.Ui.Controls;assembly=Wpf.Ui\" />");
                toggle.IsChecked = initial; toggle.IsThreeState = true; toggle.Content = "設定";
                var root = new StackPanel(); root.Children.Add(toggle);
                var window = new Window { Content = root, Width = 300, Height = 100, Left = -15000, Top = -15000, ShowActivated = false, ShowInTaskbar = false };
                try
                {
                    window.Show(); Settle(1);
                    CheckPosition(toggle, initial == true, "The first frame must show the saved state without an entrance animation.");
                    Settle();
                    Check(listener.Warnings.Count == 0, "Initial " + initial + ": " + string.Join("; ", listener.Warnings));
                    Check(toggle.IsChecked == initial, "Loading must not change the bound setting.");
                    foreach (bool state in new[] { true, false, true, false })
                    {
                        toggle.IsChecked = state; Settle();
                        var knob = (Shape)toggle.Template.FindName(state ? "ActiveToggleEllipse" : "ToggleEllipse", toggle);
                        Check(knob.Opacity == 1 && Math.Abs(((TranslateTransform)knob.RenderTransform).X - (state ? 9 : -9)) < 0.01,
                            "The switch must finish its animation in the requested position.");
                    }
                    foreach (bool state in new[] { false, true })
                    {
                        toggle.IsChecked = state; Settle();
                        root.Children.Clear(); Settle(); root.Children.Add(toggle); Settle(1);
                        CheckPosition(toggle, state, "Reloading must immediately restore the current switch position.");
                        Settle();
                        Check(listener.Warnings.Count == 0, "Reloading must not control unstarted storyboards.");
                    }
                }
                finally { window.Close(); }
            }
            foreach (ToggleButton toggle in new ToggleButton[] { new CheckBox { IsChecked = false }, new CheckBox { IsChecked = true }, new CheckBox { IsChecked = null, IsThreeState = true }, new RadioButton { IsChecked = true } })
            {
                var window = new Window { Content = toggle, Width = 300, Height = 100, Left = -15000, Top = -15000, ShowActivated = false, ShowInTaskbar = false };
                try
                {
                    window.Show(); Settle();
                    Check(listener.Warnings.Count == 0, "CheckBox and RadioButton must also load without warnings.");
                    toggle.IsChecked = true; Settle();
                    if (toggle is RadioButton)
                    {
                        SetReadOnlyState(toggle, typeof(UIElement), "IsMouseOverPropertyKey", true); Settle();
                        var glyph = (Shape)toggle.Template.FindName("CheckGlyph", toggle);
                        Check(Math.Abs(((ScaleTransform)glyph.LayoutTransform).ScaleX - 1.2) < 0.01, "Selected radio buttons must retain their hover animation.");
                        SetReadOnlyState(toggle, typeof(ButtonBase), "IsPressedPropertyKey", true); Settle();
                        SetReadOnlyState(toggle, typeof(ButtonBase), "IsPressedPropertyKey", false); Settle();
                        SetReadOnlyState(toggle, typeof(UIElement), "IsMouseOverPropertyKey", false); Settle();
                        Check(Math.Abs(((ScaleTransform)glyph.LayoutTransform).ScaleX - 1) < 0.01, "Radio buttons must return to their normal size.");
                    }
                    toggle.IsChecked = false; Settle();
                    toggle.Visibility = Visibility.Collapsed; Settle(); toggle.Visibility = Visibility.Visible; Settle();
                    Check(listener.Warnings.Count == 0, "Control interactions and visibility changes must not control unstarted storyboards.");
                }
                finally { window.Close(); }
            }
            return checks;
        }
        finally { source.Listeners.Remove(listener); source.Switch.Level = previous; }

        void CheckPosition(ToggleButton toggle, bool state, string message)
        {
            foreach (string name in new[] { "ToggleRectangle", "ActiveToggleRectangle", "ToggleEllipse", "ActiveToggleEllipse" })
            {
                var shape = (Shape)toggle.Template.FindName(name, toggle);
                Check(Math.Abs(shape.Opacity - (name.StartsWith("Active") == state ? 1 : 0)) < 0.01, message + " " + name);
                if (name.EndsWith("Ellipse"))
                    Check(Math.Abs(((TranslateTransform)shape.RenderTransform).X - (state ? 9 : -9)) < 0.01, message + " Knob position.");
            }
        }

        void Check(bool valid, string message) { checks++; if (!valid) throw new InvalidOperationException(message); }
    }

    private static void SetReadOnlyState(DependencyObject control, Type owner, string field, bool value)
    {
        var key = (DependencyPropertyKey)owner.GetField(field, System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Static)!.GetValue(null)!;
        control.SetValue(key, value);
        // 物理カーソルを動かさず、WPF ButtonBaseが選ぶCommonStatesを直接再現する。
        // IsMouseOverのCLR値は入力管理側のキャッシュを使うため、DPだけの変更ではVSMへ通知されない。
        string state = owner == typeof(UIElement) ? (value ? "MouseOver" : "Normal") : (value ? "Pressed" : "MouseOver");
        if (!VisualStateManager.GoToState((Control)control, state, true)) throw new InvalidOperationException("Missing radio button state " + state);
    }

    private static void Settle(int milliseconds = 300)
    {
        var frame = new DispatcherFrame();
        var timer = new DispatcherTimer(DispatcherPriority.Background) { Interval = TimeSpan.FromMilliseconds(milliseconds) };
        timer.Tick += (_, _) => { timer.Stop(); frame.Continue = false; };
        timer.Start(); Dispatcher.PushFrame(frame);
    }

    private sealed class AnimationListener : TraceListener
    {
        internal List<string> Warnings { get; } = new();
        public override void Write(string? message) { }
        public override void WriteLine(string? message) { }
        public override void TraceEvent(TraceEventCache? eventCache, string source, TraceEventType eventType, int id, string? message)
        { if (eventType is TraceEventType.Warning or TraceEventType.Error or TraceEventType.Critical) Warnings.Add(id + ": " + message); }
        public override void TraceEvent(TraceEventCache? eventCache, string source, TraceEventType eventType, int id, string? format, params object?[]? args)
            => TraceEvent(eventCache, source, eventType, id, args is { Length: > 0 } ? string.Format(format ?? "", args) : format);
    }
}
