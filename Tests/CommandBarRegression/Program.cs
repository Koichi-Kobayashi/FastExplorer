using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Markup;
using System.Windows.Threading;
using FastExplorer.Controls;
using FastExplorer.Services;

internal static partial class Program
{
    private static int checks;
    private static string root = null!;
    [STAThread]
    private static void Main(string[] args)
    {
        var app = new Application { ShutdownMode = ShutdownMode.OnExplicitShutdown };
        SynchronizationContext.SetSynchronizationContext(new DispatcherSynchronizationContext());
        root = Path.Combine(Path.GetTempPath(), "FastExplorer-command-regression-" + Guid.NewGuid());
        Directory.CreateDirectory(root);
        try
        {
            CheckExternalLaunchResponsiveness();
            if (args.Contains("--external-launch-only"))
            {
                Console.WriteLine($"PASS: {checks} external launch checks.");
                return;
            }
            File.WriteAllBytes(Path.Combine(root, "source.bin"), new byte[16 * 1024 * 1024]);
            foreach (var theme in new[] { "Light", "Dark" })
            {
                app.Resources.MergedDictionaries.Clear();
                app.Resources.MergedDictionaries.Add((ResourceDictionary)XamlReader.Parse("<ui:ThemesDictionary xmlns:ui=\"clr-namespace:Wpf.Ui.Markup;assembly=Wpf.Ui\" Theme=\"" + theme + "\" />"));
                app.Resources.MergedDictionaries.Add((ResourceDictionary)XamlReader.Parse("<ui:ControlsDictionary xmlns:ui=\"clr-namespace:Wpf.Ui.Markup;assembly=Wpf.Ui\" />"));
                if (args.Contains("--placeholder-only"))
                {
                    CheckPlaceholder();
                    continue;
                }
                if (args.Contains("--direct-path-audit"))
                {
                    CheckDirectPathAudit(theme, true);
                    continue;
                }
                if (args.Contains("--ten-issue-audit"))
                {
                    CheckTenIssues(theme, true);
                    continue;
                }
                if (args.Contains("--audit-only"))
                {
                    CheckAuditCases(theme, collectFailures: true);
                    continue;
                }
                CheckAuditCases(theme, collectFailures: false);
                CheckTitleBarLayout(theme);
                CheckPlaceholder();
                CheckPanePrefixes();
                CheckEnterWithChildSuggestion(theme);
                CheckSuccessfulNavigationCancellation(theme);
                CheckNavigationCompletion(theme);
                CheckCopy(theme, "changed", (input, _) => input.Text = "cd next-folder", "cd next-folder");
                CheckCopy(theme, "unchanged", null, "");
                CheckCopy(theme, "retyped", (input, command) => { input.Clear(); input.Text = command; }, null);
                CheckCopy(theme, "cleared", (input, _) => input.Clear(), "");
                CheckFailure();
                CheckCompletionCallback();
                CheckPaneCompletion(theme, "unchanged", null, 2);
                CheckPaneCompletion(theme, "pane-changed", bar => { bar.TargetPane = 2; bar.TargetPane = 0; }, 0);
                CheckPaneCompletion(theme, "pane-roundtrip", bar => { bar.TargetPane = 2; bar.TargetPane = 0; }, 0);
                CheckPaneCompletion(theme, "edited", bar => ((TextBox)bar.FindName("CommandInput")).Text = "cd next-left-folder", 0);
                CheckPaneCompletion(theme, "single-pane", bar => bar.IsSplitPaneEnabled = false, 0);
                CheckFollowupAudit(theme);
                CheckTenIssues(theme, false);
                CheckExecutionSequence();
                CheckDirectPathAudit(theme, false);
            }
            if (auditFailures.Count > 0)
                throw new InvalidOperationException(string.Join(Environment.NewLine, auditFailures));
            Console.WriteLine($"PASS: {checks} command-bar checks (Light/Dark, pending copy, edited/retyped/cleared input, success/failure and completion callbacks).");
        }
        finally
        {
            if (Path.GetDirectoryName(root) != Path.TrimEndingDirectorySeparator(Path.GetTempPath())) throw new InvalidOperationException("Unexpected test directory.");
            Directory.Delete(root, true);
        }
    }
    private static void Assert(bool value, string message) { checks++; if (!value) throw new InvalidOperationException(message); }
    private static void CheckPlaceholder()
    {
        var bar = Bar();
        var input = (TextBox)bar.FindName("CommandInput");
        var placeholder = (TextBlock)bar.FindName("PlaceholderText");
        var window = new Window { Content = bar, Width = 620, Height = 100, Left = -10000, Top = -10000, ShowInTaskbar = false };
        try
        {
            window.Show();
            Keyboard.ClearFocus();
            Pump();
            var shortText = FastExplorer.Helpers.LocalizationHelper.GetString("CommandBarInputHint");
            var helpText = FastExplorer.Helpers.LocalizationHelper.GetString("CommandBarPlaceholder");
            Assert(placeholder.IsVisible && placeholder.Text == shortText && shortText != helpText,
                "Unfocused command input uses the short placeholder");
            Keyboard.Focus(input);
            Pump();
            Assert(input.IsKeyboardFocused && placeholder.IsVisible && placeholder.Text == helpText,
                "Focused empty command input shows the help shortcut");
            input.Text = "help";
            Assert(placeholder.Visibility == Visibility.Collapsed, "A command hides the placeholder");
            input.Clear();
            Assert(placeholder.Visibility == Visibility.Visible && placeholder.Text == helpText, "Clearing the command restores focused help");
        }
        finally
        {
            StopSuggestions(bar);
            window.Close();
            Pump();
        }
    }

    private static CommandBar Bar()
    {
        var bar = new CommandBar { CurrentPath = root };
        bar.SetCommandBarService(new CommandBarService(new FileSystemService((_, _) => { })));
        return bar;
    }

    private static void CheckTitleBarLayout(string theme)
    {
        var bar = Bar();
        bar.UseLayoutRounding = true;
        var border = (Border)bar.FindName("CommandInputBorder");
        Assert(bar.FindName("LeftPaneButton") == null && bar.FindName("RightPaneButton") == null, "L/R buttons must be removed.");
        // Reproduce the original row's dimensions with the same themed TextBox.
        border.Height = double.NaN;
        border.Margin = new Thickness(4, 6, 4, 6);
        border.Padding = new Thickness(8, 4, 8, 4);
        bar.Measure(new Size(1100, double.PositiveInfinity));
        double oldHeight = bar.DesiredSize.Height;
        border.Height = 32;
        border.Margin = new Thickness(0);
        border.Padding = new Thickness(8, 2, 8, 2);
        bar.Height = 48;
        var layout = typeof(CommandBar).GetMethod("SetTitleBarBounds", BindingFlags.Instance | BindingFlags.NonPublic)!;
        foreach (double width in new[] { 800.0, 900.0, 1100.0 })
        foreach (bool split in new[] { false, true, false, true })
        {
            bar.Width = width;
            bar.IsSplitPaneEnabled = split;
            bar.TargetPane = 2;
            layout.Invoke(bar, new object[] { 140.0, 132.0 });
            bar.Measure(new Size(width, 48));
            bar.Arrange(new Rect(0, 0, width, 48));
            bar.UpdateLayout();
            Point origin = border.TransformToAncestor(bar).Transform(new Point());
            Assert(Math.Abs(origin.X + border.ActualWidth / 2 - width / 2) <= 1, theme + ": input moved off window center.");
            Assert(border.ActualWidth > 200 && border.ActualWidth <= 450, theme + ": input width does not adapt at minimum window width.");
            Assert(origin.X >= 140 + 11 && origin.X + border.ActualWidth <= width - 132 - 11,
                theme + ": input overlaps title, pane selectors or caption buttons.");
            Assert(bar.ActualHeight == 48 && border.ActualHeight == 32, theme + ": title bar gained height.");
            Assert(System.Windows.Shell.WindowChrome.GetIsHitTestVisibleInChrome(border), theme + ": chrome interaction flags missing.");
            var popup = (System.Windows.Controls.Primitives.Popup)bar.FindName("SuggestionsPopup");
            Assert(ReferenceEquals(popup.PlacementTarget, bar.FindName("CommandInput")), theme + ": popup targets a stale input.");
        }
        Console.WriteLine($"{theme}: removed command row {oldHeight:0.##} DIP; title bar remains 48 DIP; input 450 DIP maximum, centered at widths 800/900/1100.");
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
    private static void CheckPaneCompletion(string theme, string name, Action<CommandBar>? change, int expected)
    {
        var bar = Bar(); bar.IsSplitPaneEnabled = true; bar.LeftPanePath = root; bar.RightPanePath = root;
        string target = theme + "-pane-" + name + ".bin";
        bool completed = false, success = false; int executedPane = -1, completionPaneEvents = 0, focusEvents = 0;
        bar.FocusPaneRequested += (_, pane) => { Assert(pane == 2, "Completed command must focus its target pane."); focusEvents++; };
        bar.CommandExecuted += (_, e) => { completed = true; success = e.Result.Success; executedPane = e.Context.TargetPane; };
        bar.SetAndExecuteCommand("r copy source.bin " + target);
        Assert(!completed, "Pane override command must still be pending when the user changes pane.");
        Assert(bar.TargetPane == 0 && focusEvents == 0, "Typing/executing a pending prefix command must not focus or activate its pane early.");
        change?.Invoke(bar);
        bar.TargetPaneChanged += (_, _) => completionPaneEvents++;
        Wait(() => completed);
        Assert(success && executedPane == 2 && new FileInfo(Path.Combine(root, target)).Length == 16 * 1024 * 1024, "Original command lost its explicit right-pane target.");
        Assert(bar.TargetPane == expected, name + ": stale completion changed the user's pane.");
        Assert(completionPaneEvents == (name == "unchanged" ? 1 : 0), "Stale completion emitted a pane-change request.");
        Assert(focusEvents == (name == "unchanged" ? 1 : 0), "Pending completion stole focus from newer input or pane selection.");
        StopSuggestions(bar);
    }
    private static void CheckPanePrefixes()
    {
        var service = new CommandBarService(new FileSystemService((_, _) => { }));
        foreach (string prefix in new[] { "l", "L", "r", "R" })
        {
            int pane = prefix.Equals("r", StringComparison.OrdinalIgnoreCase) ? 2 : 0;
            var parsed = service.ParseInput(prefix + " copy \"a b.txt\" target.txt", 2 - pane, root, true);
            Assert(parsed.TargetPane == pane && parsed.CommandName == "copy" && parsed.Arguments.SequenceEqual(new[] { "a b.txt", "target.txt" }), "Pane prefix did not preserve quoted arguments.");
            Assert(parsed.RawInput.StartsWith(prefix + " "), "History lost original prefix.");
            var single = service.ParseInput(prefix + " refresh", 0, root, false);
            Assert(single.TargetPane == 0 && single.CommandName == "refresh", "Single mode must target its sole pane.");
            var suggestions = service.GetSuggestions(prefix + " co", root);
            Assert(suggestions.Count > 0 && suggestions.All(s => s.CompletionText.StartsWith(prefix + " ")), "Completion dropped the prefix.");
            Assert(service.ParseInput(prefix + " ", 0, root, true).CommandName == "", "A pane prefix followed by whitespace must await a command.");
            var bar = Bar(); bar.IsSplitPaneEnabled = true;
            int changes = 0, focus = 0;
            bar.TargetPaneChanged += (_, _) => changes++;
            bar.FocusPaneRequested += (_, _) => focus++;
            ((TextBox)bar.FindName("CommandInput")).Text = prefix + " ";
            Assert(bar.TargetPane == 0 && changes == 0 && focus == 0, "Prefix input must not activate or focus a pane.");
            StopSuggestions(bar);
        }
        Assert(service.ParseInput("ren old.txt new.txt", 0, root, true).CommandName == "ren", "R-prefixed command name was consumed as a pane token.");
        Assert(service.ParseInput("cd l", 2, root, true).Arguments.Single() == "l", "An argument named l was consumed as a pane token.");
        Assert(service.ParseInput("/R refresh", 0, root, true).TargetPane == 2, "Existing /R syntax regressed.");
    }

    private static void CheckEnterWithChildSuggestion(string theme)
    {
        string folder = Path.Combine(root, "folder with spaces");
        string child = Path.Combine(folder, "child");
        Directory.CreateDirectory(child);
        var bar = Bar(); bar.IsSplitPaneEnabled = true; bar.LeftPanePath = root; bar.RightPanePath = root;
        var service = new CommandBarService(new FileSystemService((_, _) => { }));
        string? navigated = null; int focusedPane = -1;
        service.NavigationRequested += (path, pane) => { navigated = path; Assert(pane == 2, "Enter lost right pane prefix."); return Task.CompletedTask; };
        bar.SetCommandBarService(service);
        bar.FocusPaneRequested += (_, pane) => { Assert(navigated != null, "Focus was requested before execution."); focusedPane = pane; };
        using var source = new System.Windows.Interop.HwndSource(new System.Windows.Interop.HwndSourceParameters("Command Enter regression")
        { Width = 1100, Height = 48, PositionX = -10000, PositionY = -10000, WindowStyle = unchecked((int)0x80000000) });
        source.RootVisual = bar;
        bar.Measure(new Size(1100, 48)); bar.Arrange(new Rect(0, 0, 1100, 48)); bar.UpdateLayout();
        var input = (TextBox)bar.FindName("CommandInput");
        var popup = (System.Windows.Controls.Primitives.Popup)bar.FindName("SuggestionsPopup");
        var list = (ListBox)bar.FindName("SuggestionsList");
        input.Text = "r cd \"" + folder + Path.DirectorySeparatorChar + "\"";
        StopSuggestions(bar);
        list.ItemsSource = service.GetSuggestions(input.Text, root);
        Assert(list.Items.Count > 0, "The existing folder must provide a child candidate.");
        list.SelectedIndex = 0; popup.IsOpen = true; Pump();
        Assert(list.SelectedItem is FastExplorer.Models.CommandSuggestion, "The existing folder must have a child-folder candidate.");
        var enter = new System.Windows.Input.KeyEventArgs(System.Windows.Input.Keyboard.PrimaryDevice, source, 0, System.Windows.Input.Key.Enter)
        { RoutedEvent = UIElement.KeyDownEvent };
        typeof(CommandBar).GetMethod("CommandInput_KeyDown", BindingFlags.Instance | BindingFlags.NonPublic)!.Invoke(bar, new object[] { input, enter });
        Assert(navigated != null && Path.TrimEndingDirectorySeparator(navigated) == folder && focusedPane == 2, theme + ": Enter completed the child path instead of navigating to the entered folder.");
        Assert(input.Text == "" && !popup.IsOpen && enter.Handled, "Enter must finish execution and close candidates.");
        input.Text = "r cd \"" + folder + Path.DirectorySeparatorChar + "\"";
        StopSuggestions(bar);
        list.ItemsSource = service.GetSuggestions(input.Text, root);
        list.SelectedIndex = 0; popup.IsOpen = true; Pump();
        var container = (ListBoxItem)list.ItemContainerGenerator.ContainerFromIndex(0);
        container.ApplyTemplate(); container.UpdateLayout();
        var presenter = FindVisual<System.Windows.Controls.ContentPresenter>(container)!;
        presenter.ApplyTemplate();
        var text = (TextBlock)presenter.ContentTemplate.FindName("DisplayTextBlock", presenter);
        Assert(((System.Windows.Media.SolidColorBrush)text.Foreground).Color == System.Windows.Media.Colors.Black, theme + ": selected candidate must have black text.");
        var tab = new System.Windows.Input.KeyEventArgs(System.Windows.Input.Keyboard.PrimaryDevice, source, 0, System.Windows.Input.Key.Tab)
        { RoutedEvent = UIElement.PreviewKeyDownEvent };
        typeof(CommandBar).GetMethod("CommandInput_PreviewKeyDown", BindingFlags.Instance | BindingFlags.NonPublic)!.Invoke(bar, new object[] { input, tab });
        Assert(input.Text.StartsWith("r cd ") && input.Text.Contains("child") && !popup.IsOpen && tab.Handled, "Tab must still accept the child candidate and preserve pane prefix.");
        StopSuggestions(bar);
        foreach (bool chooseWithArrow in new[] { false, true })
        {
            navigated = null; focusedPane = -1;
            input.Text = "r cd "; StopSuggestions(bar);
            list.ItemsSource = service.GetSuggestions(input.Text, root);
            var chosenFolder = list.Items.Cast<FastExplorer.Models.CommandSuggestion>().First(s => s.CompletionText.Contains("folder with spaces"));
            popup.IsOpen = true; Pump();
            // Popup realization may reset selection when there are multiple folders.
            list.SelectedItem = chosenFolder;
            Assert(popup.IsOpen && ReferenceEquals(list.SelectedItem, chosenFolder), "Candidate selection must be visible before Enter");
            if (chooseWithArrow)
            {
                // Select the same folder explicitly using arrows, with one candidate.
                list.ItemsSource = new[] { list.SelectedItem }; list.SelectedIndex = 0;
                var down = new System.Windows.Input.KeyEventArgs(System.Windows.Input.Keyboard.PrimaryDevice, source, 0, System.Windows.Input.Key.Down)
                { RoutedEvent = UIElement.PreviewKeyDownEvent };
                typeof(CommandBar).GetMethod("CommandInput_PreviewKeyDown", BindingFlags.Instance | BindingFlags.NonPublic)!.Invoke(bar, new object[] { input, down });
            }
            var execute = new System.Windows.Input.KeyEventArgs(System.Windows.Input.Keyboard.PrimaryDevice, source, 0, System.Windows.Input.Key.Enter)
            { RoutedEvent = UIElement.KeyDownEvent };
            typeof(CommandBar).GetMethod("CommandInput_KeyDown", BindingFlags.Instance | BindingFlags.NonPublic)!.Invoke(bar, new object[] { input, execute });
            Assert(navigated != null && Path.TrimEndingDirectorySeparator(navigated) == folder && focusedPane == 2, $"{theme}: Selected folder must be applied before cd executes (arrow={chooseWithArrow}, navigated={navigated}, focusedPane={focusedPane}, input={input.Text}).");
            Assert(input.Text == "" && !popup.IsOpen, "Successful selected-folder navigation must clear the command.");
            StopSuggestions(bar);
        }
    }

    private static void CheckNavigationCompletion(string theme)
    {
        var bar = Bar();
        bar.IsSplitPaneEnabled = true; bar.LeftPanePath = root; bar.RightPanePath = root;
        var service = new CommandBarService(new FileSystemService((_, _) => { }));
        var navigation = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        string? destination = null;
        service.NavigationRequested += (path, pane) =>
        {
            Assert(pane == 2, "Navigation must target the explicitly requested right pane");
            destination = path;
            return navigation.Task;
        };
        bar.SetCommandBarService(service);
        bool completed = false, success = false;
        int focusEvents = 0;
        bar.CommandExecuted += (_, e) => { completed = true; success = e.Result.Success; };
        bar.FocusPaneRequested += (_, pane) => { Assert(pane == 2, "Focus must follow completed right-pane navigation"); focusEvents++; };
        string command = "r cd \"" + root + "\"";
        bar.SetAndExecuteCommand(command);
        var input = (TextBox)bar.FindName("CommandInput");
        Assert(destination == root && !completed, theme + ": cd must await folder navigation");
        Assert(input.Text == command && focusEvents == 0 && bar.TargetPane == 0,
            "Pending cd must retain the command and not focus its pane before loading completes");
        navigation.SetResult();
        Wait(() => completed);
        Assert(success && input.Text == "" && focusEvents == 1 && bar.TargetPane == 2,
            "Completed cd must clear the input and restore target-pane focus exactly once");
        StopSuggestions(bar);
    }

    private static void CheckSuccessfulNavigationCancellation(string theme)
    {
        var cancellations = new System.Collections.Concurrent.ConcurrentQueue<Exception>();
        EventHandler<System.Runtime.ExceptionServices.FirstChanceExceptionEventArgs> listener = (_, e) =>
        {
            if (e.Exception is TaskCanceledException) cancellations.Enqueue(e.Exception);
        };
        AppDomain.CurrentDomain.FirstChanceException += listener;
        try
        {
            var bar = Bar();
            var input = (TextBox)bar.FindName("CommandInput");
            bool succeeded = false;
            bar.CommandExecuted += (_, e) => succeeded = e.Result.Success;
            input.Text = "c"; input.Text = "cd ";
            bar.SetAndExecuteCommand("cd \"" + root + "\"");
            Assert(succeeded && input.Text == "", theme + ": cd must succeed and clear its input.");
            StopSuggestions(bar);
            var elapsed = Stopwatch.StartNew();
            while (elapsed.ElapsedMilliseconds < 250) Pump();
            Assert(cancellations.IsEmpty, theme + ": normal suggestion cancellation after cd must not throw TaskCanceledException.");
            Assert(!((System.Windows.Controls.Primitives.Popup)bar.FindName("SuggestionsPopup")).IsOpen,
                "Cancelled candidate requests must not reopen the popup after successful cd.");
        }
        finally { AppDomain.CurrentDomain.FirstChanceException -= listener; }
    }

    private static T? FindVisual<T>(DependencyObject root) where T : DependencyObject
    {
        for (int i = 0; i < System.Windows.Media.VisualTreeHelper.GetChildrenCount(root); i++)
        {
            var child = System.Windows.Media.VisualTreeHelper.GetChild(root, i);
            if (child is T match) return match;
            if (FindVisual<T>(child) is T nested) return nested;
        }
        return null;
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
