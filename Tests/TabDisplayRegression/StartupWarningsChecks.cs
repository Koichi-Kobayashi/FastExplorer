using System.Diagnostics;
using System.IO;
using System.Windows;
using System.Windows.Controls;

internal static partial class Program
{
    private static void CheckProgressRingWarnings(Application app, string root, bool requireQuiet)
    {
        var animation = new StringWriter(); using var listener = new TextWriterTraceListener(animation);
        PresentationTraceSources.Refresh();
        var old = PresentationTraceSources.AnimationSource.Switch.Level;
        PresentationTraceSources.AnimationSource.Switch.Level = SourceLevels.Warning;
        PresentationTraceSources.AnimationSource.Listeners.Add(listener);
        try
        {
            new System.Windows.Media.Animation.Storyboard().Stop(new Border());
            listener.Flush();
            Assert(animation.ToString().Contains("never applied"), "Animation warning capture is active" );
            animation.GetStringBuilder().Clear();
            foreach (string theme in new[] { "Light", "Dark" })
            {
                Wpf.Ui.Appearance.ApplicationThemeManager.Apply(theme == "Dark" ? Wpf.Ui.Appearance.ApplicationTheme.Dark : Wpf.Ui.Appearance.ApplicationTheme.Light);
                ConfigurePageResources(app);
                var ring = new Wpf.Ui.Controls.ProgressRing { Width = 50, Height = 50, IsIndeterminate = true };
                var panel = new Grid { Visibility = Visibility.Collapsed }; panel.Children.Add(ring);
                var window = new Window { Content = panel, Width = 160, Height = 160, Left = -10000, Top = -10000, ShowActivated = false, ShowInTaskbar = false };
                void CheckStopped(string description)
                {
                    if (!requireQuiet) return;
                    var arc = ring.Template?.FindName("Arc", ring) as Wpf.Ui.Controls.Arc;
                    var wait = Stopwatch.StartNew();
                    while (arc?.RenderTransform.HasAnimatedProperties == true && wait.ElapsedMilliseconds < 1500) { Pump(); Thread.Sleep(1); }
                    Assert(arc?.RenderTransform.HasAnimatedProperties != true, description);
                }
                try
                {
                    ring.ApplyTemplate(); window.Show(); Pump();
                    Console.WriteLine("ProgressRing: template=" + (ring.Template != null) + "; indeterminate=" + ring.IsIndeterminate);
                    for (int i = 0; i < 5; i++)
                    {
                        panel.Visibility = Visibility.Visible; Pump();
                        if (requireQuiet)
                        {
                            var arc = ring.Template?.FindName("Arc", ring) as Wpf.Ui.Controls.Arc;
                            Assert(arc?.RenderTransform.HasAnimatedProperties == true, "Visible ring animates" );
                        }
                        ring.IsEnabled = false; Pump(); CheckStopped("Disabled ring releases its animation"); ring.IsEnabled = true; Pump();
                        panel.Visibility = Visibility.Collapsed; Pump(); CheckStopped("Hidden ring releases its animation");
                    }
                    panel.Visibility = Visibility.Visible; Pump();
                    window.Content = null; Pump(); window.Content = panel; Pump();
                    ring.IsIndeterminate = false; Pump(); ring.IsIndeterminate = true; Pump();
                }
                finally { window.Close(); Pump(); }
            }
            listener.Flush();
            string path = Path.GetFullPath("logs/progress-ring-animation-" + (requireQuiet ? "after" : "before") + ".txt");
            File.WriteAllText(path, animation.ToString());
            Console.WriteLine("ProgressRing animation diagnostics: " + path + "; warning lines=" + animation.ToString().Split('\n').Count(s => s.Contains("Warning:")));
            if (requireQuiet) Assert(string.IsNullOrWhiteSpace(animation.ToString()), "ProgressRing lifecycle emits no animation diagnostics: " + animation);
            using var connection = new Microsoft.Data.Sqlite.SqliteConnection("Data Source=:memory:");
            connection.Open();
            using var command = connection.CreateCommand(); command.CommandText = "SELECT 1";
            Assert(Convert.ToInt64(command.ExecuteScalar()) == 1, "SQLite remains functional after its internal package probe" );
        }
        finally { PresentationTraceSources.AnimationSource.Listeners.Remove(listener); PresentationTraceSources.AnimationSource.Switch.Level = old; }
    }
}
