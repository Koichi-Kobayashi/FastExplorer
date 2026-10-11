using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using FastExplorer.Controls;
using FastExplorer.Models;
using FastExplorer.Services;

internal static partial class Program
{
    private static readonly List<string> auditFailures = new();
    private static void CheckAuditCases(string theme, bool collectFailures)
    {
        foreach (var test in new Action[] { CheckEscapeCancelsCandidates, CheckScrollbarDoesNotComplete, CheckRepeatedEnter, CheckDifferentPendingCommands })
        {
            try { test(); Console.WriteLine("PASS audit: " + theme + " " + test.Method.Name); }
            catch (Exception ex) when (collectFailures)
            {
                string failure = theme + " " + test.Method.Name + ": " + ex.Message;
                auditFailures.Add(failure); Console.WriteLine("FAIL audit: " + failure);
            }
        }
    }
    private static void InvokeBar(CommandBar bar, string method, object sender, EventArgs args) =>
        typeof(CommandBar).GetMethod(method, BindingFlags.Instance | BindingFlags.NonPublic)!.Invoke(bar, new[] { sender, args });
    private static void CheckEscapeCancelsCandidates()
    {
        var bar = Bar(); var input = (TextBox)bar.FindName("CommandInput");
        try
        {
            input.Text = "cd ";
            var popup = (Popup)bar.FindName("SuggestionsPopup");
            using var source = new System.Windows.Interop.HwndSource(new System.Windows.Interop.HwndSourceParameters("Escape candidates") { Width = 1100, Height = 48, PositionX = -10000, PositionY = -10000 });
            source.RootVisual = bar;
            popup.IsOpen = true;
            bool wasOpen = popup.IsOpen;
            var escape = new KeyEventArgs(Keyboard.PrimaryDevice, source, 0, Key.Escape) { RoutedEvent = UIElement.PreviewKeyDownEvent };
            InvokeBar(bar, "CommandInput_PreviewKeyDown", input, escape);
            Assert(escape.Handled && !popup.IsOpen && input.Text == (wasOpen ? "cd " : ""), "Escape must dismiss candidates or clear the command");
            var pending = (CancellationTokenSource?)typeof(CommandBar).GetField("_suggestionCancellationToken", BindingFlags.Instance | BindingFlags.NonPublic)!.GetValue(bar);
            Assert(pending == null || pending.IsCancellationRequested, "Escape leaves the pending request able to reopen the dismissed candidates");
        }
        finally { StopSuggestions(bar); }
    }
    private static void CheckScrollbarDoesNotComplete()
    {
        var bar = Bar(); var input = (TextBox)bar.FindName("CommandInput");
        try
        {
            input.Text = "cd part"; StopSuggestions(bar);
            var list = (ListBox)bar.FindName("SuggestionsList");
            list.ItemsSource = new[] { new CommandSuggestion { DisplayText = "Folder", CompletionText = "cd unexpected-folder" } }; list.SelectedIndex = 0;
            var scrollbar = new ScrollBar();
            var click = new MouseButtonEventArgs(Mouse.PrimaryDevice, 0, MouseButton.Left) { RoutedEvent = UIElement.PreviewMouseLeftButtonUpEvent, Source = scrollbar };
            InvokeBar(bar, "SuggestionsList_PreviewMouseLeftButtonUp", list, click);
            Assert(input.Text == "cd part", "Releasing a candidate scrollbar incorrectly applies the selected folder");
            list.Measure(new Size(450, 300)); list.Arrange(new Rect(0, 0, 450, 300)); list.UpdateLayout();
            var item = (ListBoxItem)list.ItemContainerGenerator.ContainerFromIndex(0);
            var actualItemClick = new MouseButtonEventArgs(Mouse.PrimaryDevice, 1, MouseButton.Left)
            { RoutedEvent = UIElement.PreviewMouseLeftButtonUpEvent, Source = item };
            InvokeBar(bar, "SuggestionsList_PreviewMouseLeftButtonUp", list, actualItemClick);
            Assert(actualItemClick.Handled && input.Text == "cd unexpected-folder", "Clicking a real candidate must still accept its completion");
            var pending = (CancellationTokenSource)typeof(CommandBar).GetField("_suggestionCancellationToken", BindingFlags.Instance | BindingFlags.NonPublic)!.GetValue(bar)!;
            Assert(pending.IsCancellationRequested, "Mouse completion must not reopen candidates after accepting the chosen item");
        }
        finally { StopSuggestions(bar); }
    }
    private static void CheckDifferentPendingCommands()
    {
        var bar = Bar(); var service = new CommandBarService(new FileSystemService((_, _) => { }));
        var gates = new[] { new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously), new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously) };
        int requests = 0, completions = 0;
        service.NavigationRequested += (_, _) => gates[requests++].Task;
        bar.SetCommandBarService(service); bar.CommandExecuted += (_, _) => completions++;
        try
        {
            bar.SetAndExecuteCommand("cd \"" + root + "\"");
            bar.IsSplitPaneEnabled = true; bar.LeftPanePath = root; bar.RightPanePath = root;
            bar.TargetPane = 2;
            bar.SetAndExecuteCommand("cd \"" + root + "\"");
            Assert(requests == 2, "The same command in another pane must remain usable while an older command is pending");
        }
        finally
        {
            foreach (var gate in gates) gate.SetResult();
            Wait(() => completions == requests); StopSuggestions(bar);
        }
    }

    private static void CheckRepeatedEnter()
    {
        var bar = Bar();
        var service = new CommandBarService(new FileSystemService((_, _) => { }));
        var gate = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        int requests = 0, completions = 0;
        service.NavigationRequested += (_, _) => { requests++; return gate.Task; };
        bar.SetCommandBarService(service);
        bar.CommandExecuted += (_, _) => completions++;
        using var source = new System.Windows.Interop.HwndSource(new System.Windows.Interop.HwndSourceParameters("Enter repetition") { Width = 1100, Height = 48, PositionX = -10000, PositionY = -10000 });
        source.RootVisual = bar;
        var input = (TextBox)bar.FindName("CommandInput");
        input.Text = "cd \"" + root + "\"";
        try
        {
            for (int i = 0; i < 2; i++)
                InvokeBar(bar, "CommandInput_KeyDown", input, new KeyEventArgs(Keyboard.PrimaryDevice, source, i, Key.Enter) { RoutedEvent = UIElement.KeyDownEvent });
            Assert(requests == 1, "Repeated Enter starts the same pending command more than once");
        }
        finally
        {
            gate.SetResult(); Wait(() => completions == requests); StopSuggestions(bar);
        }
        bar.SetAndExecuteCommand("cd \"" + root + "\"");
        Assert(requests == 2 && completions == 2, "The same command must be usable again after its previous execution completes");
        StopSuggestions(bar);
    }
}
