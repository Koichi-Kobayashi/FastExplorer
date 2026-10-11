using System.IO;
using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Interop;
using FastExplorer.Controls;
using FastExplorer.Services;

internal static partial class Program
{
    private static void CheckFollowupAudit(string theme)
    {
        var service = Service();
        int refreshes = 0;
        service.RefreshRequested += _ => refreshes++;
        foreach (bool split in new[] { false, true })
        {
            foreach (string alias in new[] { "r", "R" })
            {
                var execution = service.ExecuteCommandAsync(service.ParseInput(alias, 0, root, split));
                Wait(() => execution.IsCompleted);
                Assert(execution.Result.Success, "Standalone r must execute the registered refresh alias");
                Assert(service.ParseInput(alias + " ", 0, root, split).CommandName == "", "A whitespace-terminated pane prefix must await a command");
            }
            foreach (string command in new[] { "/R refresh", "/L refresh", "refresh /R", "refresh /L" })
            {
                var context = service.ParseInput(command, 0, root, split);
                var execution = service.ExecuteCommandAsync(context); Wait(() => execution.IsCompleted);
                Assert(execution.Result.Success && context.TargetPane == (split && command.Contains("/R") ? 2 : 0), "Legacy pane options must work in both Single and Split");
            }
        }
        Assert(refreshes == 12, "All refresh commands must execute once");
        Assert(service.GetSuggestions("r", root).Any(s => s.CompletionText.Trim() == "refresh"), "Standalone r must offer refresh completion");
        Assert(service.ParseInput("r cd .", 0, root, true).TargetPane == 2, "The leading right-pane command prefix must remain supported");

        char unused = Enumerable.Range('D', 23).Select(c => (char)c).First(c => !DriveInfo.GetDrives().Any(d => char.ToUpperInvariant(d.Name[0]) == c));
        string osDirectory = Path.GetFileName(Environment.GetFolderPath(Environment.SpecialFolder.Windows));
        Assert(service.GetSuggestions("cd \\" + osDirectory + "\\", unused + @":\Base").Count == 0,
            "Root-relative completion must not suggest folders on another drive");
        var osRoot = Path.GetPathRoot(Environment.GetFolderPath(Environment.SpecialFolder.Windows))!;
        var osCandidates = service.GetSuggestions("cd \\" + osDirectory + "\\", osRoot);
        Assert(osCandidates.Count > 0 && osCandidates.All(s => service.ParseInput(s.CompletionText, 0, osRoot, false).Arguments.Single().StartsWith(osRoot, StringComparison.OrdinalIgnoreCase)),
            "Root-relative completion must still work on the target drive");

        string folder = Path.Combine(root, "followup folder"); Directory.CreateDirectory(folder);
        File.WriteAllText(Path.Combine(root, "followup file.txt"), "fixture");
        foreach (string command in new[] { "newtab", "nt", "r newtab" })
        {
            var suggestions = service.GetSuggestions(command + " followup", root);
            Assert(suggestions.Any(s => s.DisplayText == "followup folder") && !suggestions.Any(s => s.DisplayText == "followup file.txt"), "newtab must suggest directories only, including aliases and pane prefixes");
            string? opened = null; int pane = -1;
            void Open(string path, int target) { opened = path; pane = target; }
            service.NewTabRequested += Open;
            try
            {
                var context = service.ParseInput(suggestions.First(s => s.DisplayText == "followup folder").CompletionText, 0, root, true);
                var execution = service.ExecuteCommandAsync(context); Wait(() => execution.IsCompleted);
                Assert(execution.Result.Success && opened == folder && pane == (command.StartsWith("r ") ? 2 : 0), "A completed newtab command must open the selected directory and pane");
            }
            finally { service.NewTabRequested -= Open; }
        }
        foreach (string mode in new[] { "large", "medium", "small" })
        {
            var candidate = service.GetSuggestions("r view " + mode[0], root).Single(s => s.CompletionText == "r view " + mode);
            string? requested = null; int pane = -1;
            void View(string value, int target) { requested = value; pane = target; }
            service.ViewModeChangeRequested += View;
            try { Assert(Run(service, candidate.CompletionText).Success && requested == mode && pane == 2, "Additional view candidates must execute and preserve the pane prefix"); }
            finally { service.ViewModeChangeRequested -= View; }
        }
        CheckIncompleteQuotedNavigation(theme, folder);
        Console.WriteLine("PASS followup audit: " + theme + " quoted cd, drive completion, refresh alias, Single legacy options, newtab and view completion");
    }

    private static void CheckIncompleteQuotedNavigation(string theme, string folder)
    {
        var service = Service(); string? navigated = null; int target = -1;
        service.NavigationRequested += (path, pane) => { navigated = path; target = pane; return Task.CompletedTask; };
        var bar = Bar(); bar.IsSplitPaneEnabled = true; bar.LeftPanePath = root; bar.RightPanePath = root;
        bar.SetCommandBarService(service);
        using var source = new HwndSource(new HwndSourceParameters("Quoted navigation regression")
        { Width = 1100, Height = 48, PositionX = -10000, PositionY = -10000, WindowStyle = unchecked((int)0x80000000) });
        source.RootVisual = bar;
        bar.Measure(new Size(1100, 48)); bar.Arrange(new Rect(0, 0, 1100, 48)); bar.UpdateLayout(); Pump();
        var input = (TextBox)bar.FindName("CommandInput");
        var list = (ListBox)bar.FindName("SuggestionsList");
        var popup = (Popup)bar.FindName("SuggestionsPopup");
        foreach (string command in new[] { "cd", "r cd", "chdir", "r goto" })
        {
            navigated = null; target = -1;
            bar.TargetPane = 0;
            input.Text = command + " \"" + root + "\\followup fo"; StopSuggestions(bar);
            list.ItemsSource = service.GetSuggestions(input.Text, root);
            popup.IsOpen = true; Pump(); list.SelectedIndex = 0;
            Assert(popup.IsOpen && list.SelectedItem != null, "Quoted cd regression requires an open candidate popup");
            var enter = new KeyEventArgs(Keyboard.PrimaryDevice, source, 0, Key.Enter) { RoutedEvent = UIElement.KeyDownEvent };
            typeof(CommandBar).GetMethod("CommandInput_KeyDown", BindingFlags.Instance | BindingFlags.NonPublic)!.Invoke(bar, new object[] { input, enter });
            Assert(navigated == folder && target == (command.StartsWith("r ") ? 2 : 0) && input.Text == "" && !popup.IsOpen,
                $"{theme}: Enter must complete a quoted cd folder (command={command}, navigated={navigated}, target={target}, input={input.Text}, popup={popup.IsOpen})");
            StopSuggestions(bar);
        }
        navigated = null;
        input.Text = "cd \"" + root + "\\missing-folder"; StopSuggestions(bar); popup.IsOpen = false;
        bar.SetAndExecuteCommand(input.Text);
        Assert(navigated == null && input.Text != "", "Unclosed quotes without a candidate must still fail and preserve the input");
        StopSuggestions(bar);
    }
}
