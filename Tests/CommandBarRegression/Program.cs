using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Markup;
using System.Windows.Threading;
using FastExplorer.Controls;
using FastExplorer.Services;

internal static class Program
{
    private static int checks;
    private static string root = null!;
    [STAThread]
    private static void Main()
    {
        var app = new Application { ShutdownMode = ShutdownMode.OnExplicitShutdown };
        SynchronizationContext.SetSynchronizationContext(new DispatcherSynchronizationContext());
        root = Path.Combine(Path.GetTempPath(), "FastExplorer-command-regression-" + Guid.NewGuid());
        Directory.CreateDirectory(root);
        try
        {
            File.WriteAllBytes(Path.Combine(root, "source.bin"), new byte[16 * 1024 * 1024]);
            foreach (var theme in new[] { "Light", "Dark" })
            {
                app.Resources.MergedDictionaries.Clear();
                app.Resources.MergedDictionaries.Add((ResourceDictionary)XamlReader.Parse("<ui:ThemesDictionary xmlns:ui=\"clr-namespace:Wpf.Ui.Markup;assembly=Wpf.Ui\" Theme=\"" + theme + "\" />"));
                app.Resources.MergedDictionaries.Add((ResourceDictionary)XamlReader.Parse("<ui:ControlsDictionary xmlns:ui=\"clr-namespace:Wpf.Ui.Markup;assembly=Wpf.Ui\" />"));
                CheckCopy(theme, "changed", (input, _) => input.Text = "cd next-folder", "cd next-folder");
                CheckCopy(theme, "unchanged", null, "");
                CheckCopy(theme, "retyped", (input, command) => { input.Clear(); input.Text = command; }, null);
                CheckCopy(theme, "cleared", (input, _) => input.Clear(), "");
                CheckFailure();
                CheckCompletionCallback();
            }
            Console.WriteLine($"PASS: {checks} command-bar checks (Light/Dark, pending copy, edited/retyped/cleared input, success/failure and completion callbacks).");
        }
        finally
        {
            if (Path.GetDirectoryName(root) != Path.TrimEndingDirectorySeparator(Path.GetTempPath())) throw new InvalidOperationException("Unexpected test directory.");
            Directory.Delete(root, true);
        }
    }
    private static void Assert(bool value, string message) { checks++; if (!value) throw new InvalidOperationException(message); }
    private static CommandBar Bar()
    {
        var bar = new CommandBar { CurrentPath = root };
        bar.SetCommandBarService(new CommandBarService(new FileSystemService((_, _) => { })));
        return bar;
    }
    private static void CheckCopy(string theme, string name, Action<TextBox, string>? edit, string? expected)
    {
        var bar = Bar(); var input = (TextBox)bar.FindName("CommandInput");
        string target = theme + "-" + name + ".bin", command = "copy source.bin " + target;
        bool completed = false, success = false;
        bar.CommandExecuted += (_, e) => { completed = true; success = e.Result.Success; };
        bar.SetAndExecuteCommand(command);
        Assert(!completed, "Copy must still be pending when editing starts.");
        edit?.Invoke(input, command);
        Wait(() => completed);
        Assert(success && new FileInfo(Path.Combine(root, target)).Length == 16 * 1024 * 1024, "Actual copy failed.");
        Assert(input.Text == (expected ?? command), theme + ": " + name + " lost the next input.");
        StopSuggestions(bar);
    }
    private static void CheckFailure()
    {
        var bar = Bar(); var input = (TextBox)bar.FindName("CommandInput");
        bool completed = false, success = true;
        bar.CommandExecuted += (_, e) => { completed = true; success = e.Result.Success; };
        bar.SetAndExecuteCommand("copy missing.bin missing-target.bin");
        input.Text = "cd correction";
        Wait(() => completed);
        Assert(!success && input.Text == "cd correction" && !File.Exists(Path.Combine(root, "missing-target.bin")), "Failure erased the correction input.");
        StopSuggestions(bar);
    }
    private static void CheckCompletionCallback()
    {
        var bar = Bar(); var input = (TextBox)bar.FindName("CommandInput");
        bar.CommandExecuted += (_, _) => input.Text = "refresh";
        bar.SetAndExecuteCommand("help");
        Assert(input.Text == "refresh", "Completion callback input was erased.");
        StopSuggestions(bar);
        var plain = Bar(); var plainInput = (TextBox)plain.FindName("CommandInput");
        plain.SetAndExecuteCommand("help");
        Assert(plainInput.Text == "", "Unedited synchronous success was not cleared.");
        StopSuggestions(plain);
    }
    private static void StopSuggestions(CommandBar bar)
    {
        ((CancellationTokenSource?)typeof(CommandBar).GetField("_suggestionCancellationToken", BindingFlags.Instance | BindingFlags.NonPublic)!.GetValue(bar))?.Cancel();
        ((System.Windows.Controls.Primitives.Popup)bar.FindName("SuggestionsPopup")).IsOpen = false;
    }
    private static void Wait(Func<bool> done)
    {
        var watch = Stopwatch.StartNew(); while (!done() && watch.ElapsedMilliseconds < 10000) Pump();
        Assert(done(), "Command did not finish."); Pump();
    }
    private static void Pump()
    {
        var frame = new DispatcherFrame(); Dispatcher.CurrentDispatcher.BeginInvoke(DispatcherPriority.ApplicationIdle, new Action(() => frame.Continue = false)); Dispatcher.PushFrame(frame);
    }
}
