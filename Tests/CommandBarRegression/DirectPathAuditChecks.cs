using System.IO;
using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Interop;
using FastExplorer.Controls;

internal static partial class Program
{
    private static void CheckDirectPathAudit(string theme, bool collect)
    {
        string parent = Path.Combine(root, "direct path audit");
        string destination = Path.Combine(parent, "target folder"); Directory.CreateDirectory(destination);
        foreach (bool quoted in new[] { false, true })
        {
            try { CheckDirectPathInput(theme, parent, destination, quoted); Console.WriteLine($"PASS direct-path audit: {theme} quoted={quoted}"); }
            catch (Exception ex) when (collect)
            { string failure = $"{theme} quoted={quoted}: {ex.Message}"; auditFailures.Add(failure); Console.WriteLine("FAIL direct-path audit: " + failure); }
        }
        CheckDirectPathLiteralApostrophes(theme);
    }

    private static void CheckDirectPathLiteralApostrophes(string theme)
    {
        string destination = Path.Combine(root, "literal 'folder");
        Directory.CreateDirectory(destination);
        var service = Service(); string? navigated = null; int target = -1;
        service.NavigationRequested += (path, pane) => { navigated = path; target = pane; return Task.CompletedTask; };
        var bar = Bar(); bar.IsSplitPaneEnabled = true; bar.LeftPanePath = root; bar.RightPanePath = root;
        bar.SetCommandBarService(service);
        var input = (TextBox)bar.FindName("CommandInput");
        foreach (string path in new[] { destination, ".\\literal 'folder", "\"" + destination + "\"", "'" + destination + "'" })
        foreach (string prefix in new[] { "", "r ", "/R " })
        {
            bar.TargetPane = 0;
            navigated = null; target = -1;
            bar.SetAndExecuteCommand(prefix + path);
            Assert(navigated == destination && target == (prefix == "" ? 0 : 2) && input.Text == "",
                $"{theme}: A literal apostrophe inside a direct path must navigate ({prefix + path})");
            StopSuggestions(bar);
        }
        foreach (string quote in new[] { "\"", "'" })
        {
            navigated = null;
            bar.SetAndExecuteCommand(quote + destination);
            Assert(navigated == null && input.Text != "", "An unfinished outer quote must still block direct navigation");
            StopSuggestions(bar);
        }
        navigated = null;
        bar.SetAndExecuteCommand("cd \"" + destination);
        Assert(navigated == null && input.Text != "", "Command arguments must continue to reject unfinished quotes");
        StopSuggestions(bar);
        Console.WriteLine("PASS direct-path literal apostrophes: " + theme);
    }

    private static void CheckDirectPathInput(string theme, string parent, string destination, bool quoted)
    {
        var service = Service(); string? navigated = null; int target = -1;
        service.NavigationRequested += (path, pane) => { navigated = path; target = pane; return Task.CompletedTask; };
        var bar = Bar(); bar.IsSplitPaneEnabled = true; bar.LeftPanePath = root; bar.RightPanePath = root; bar.SetCommandBarService(service);
        using var source = new HwndSource(new HwndSourceParameters("Direct path command regression")
        { Width = 1100, Height = 48, PositionX = -10000, PositionY = -10000, WindowStyle = unchecked((int)0x80000000) });
        source.RootVisual = bar; bar.Measure(new Size(1100, 48)); bar.Arrange(new Rect(0, 0, 1100, 48)); bar.UpdateLayout(); Pump();
        var input = (TextBox)bar.FindName("CommandInput"); var list = (ListBox)bar.FindName("SuggestionsList"); var popup = (Popup)bar.FindName("SuggestionsPopup");
        foreach (string path in new[] { parent + "\\tar", ".\\direct path audit\\tar" })
        foreach (string prefix in new[] { "", "r " })
        {
            bar.TargetPane = 0; navigated = null; target = -1;
            input.Text = prefix + (quoted ? "\"" : "") + path; StopSuggestions(bar);
            var suggestions = service.GetSuggestions(input.Text, root);
            var candidate = suggestions.SingleOrDefault(s => s.DisplayText == "target folder");
            Assert(candidate != null, $"A direct path containing spaces must suggest the child folder ({input.Text})");
            Assert(service.ParseInput(candidate!.CompletionText, 0, root, true).Arguments.Single() == destination + "\\", "Direct path completion must retain the complete directory name");
            list.ItemsSource = new[] { candidate }; popup.IsOpen = true; Pump(); list.SelectedIndex = 0;
            Assert(popup.IsOpen, "The direct path candidate popup must be open before Enter");
            var enter = new KeyEventArgs(Keyboard.PrimaryDevice, source, 0, Key.Enter) { RoutedEvent = UIElement.KeyDownEvent };
            typeof(CommandBar).GetMethod("CommandInput_KeyDown", BindingFlags.Instance | BindingFlags.NonPublic)!.Invoke(bar, new object[] { input, enter });
            Assert(navigated == destination && target == (prefix == "" ? 0 : 2) && input.Text == "" && !popup.IsOpen,
                $"{theme}: Enter must complete a direct path before navigation (quoted={quoted}, navigated={navigated}, input={input.Text})");
            StopSuggestions(bar);
        }
        // A complete quoted direct path must execute itself, not its child suggestion.
        navigated = null;
        input.Text = "\"" + parent + "\""; StopSuggestions(bar);
        list.ItemsSource = service.GetSuggestions(input.Text.Substring(0, input.Text.Length - 1) + "\\", root);
        popup.IsOpen = true; Pump(); list.SelectedIndex = 0;
        var complete = new KeyEventArgs(Keyboard.PrimaryDevice, source, 0, Key.Enter) { RoutedEvent = UIElement.KeyDownEvent };
        typeof(CommandBar).GetMethod("CommandInput_KeyDown", BindingFlags.Instance | BindingFlags.NonPublic)!.Invoke(bar, new object[] { input, complete });
        Assert(navigated == parent, "A valid complete direct path must not be replaced by a child candidate");
        // Without a candidate an unclosed quoted direct path must still fail.
        navigated = null;
        bar.SetAndExecuteCommand("\"" + parent + "\\missing");
        Assert(navigated == null && input.Text != "", "Invalid direct paths must not navigate or discard the input"); StopSuggestions(bar);
    }
}
