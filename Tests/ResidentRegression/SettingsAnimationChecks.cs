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
                    window.Show(); Settle();
                    Check(listener.Warnings.Count == 0, "Initial " + initial + ": " + string.Join("; ", listener.Warnings));
                    Check(toggle.IsChecked == initial, "Loading must not change the bound setting.");
                    foreach (bool state in new[] { true, false, true, false })
                    {
                        toggle.IsChecked = state; Settle();
                        var knob = (Shape)toggle.Template.FindName(state ? "ActiveToggleEllipse" : "ToggleEllipse", toggle);
                        Check(knob.Opacity == 1 && Math.Abs(((TranslateTransform)knob.RenderTransform).X - (state ? 9 : -9)) < 0.01,
                            "The switch must finish its animation in the requested position.");
                    }
                    root.Children.Clear(); Settle(); root.Children.Add(toggle); Settle();
                    Check(listener.Warnings.Count == 0, "Reloading an off switch must not seek an unstarted storyboard.");
                }
                finally { window.Close(); }
            }
            return checks;
        }
        finally { source.Listeners.Remove(listener); source.Switch.Level = previous; }

        void Check(bool valid, string message) { checks++; if (!valid) throw new InvalidOperationException(message); }
    }

    private static void Settle()
    {
        var frame = new DispatcherFrame();
        var timer = new DispatcherTimer(DispatcherPriority.Background) { Interval = TimeSpan.FromMilliseconds(230) };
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
