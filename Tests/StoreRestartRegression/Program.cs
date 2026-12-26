using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.Json;
using System.Windows;
using FastExplorer.Models;
using FastExplorer.Services;

internal static class Program
{
    [DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
    private static extern int GetApplicationRestartSettings(IntPtr process, StringBuilder command, ref uint size, out uint flags);

    [STAThread]
    private static int Main(string[] args)
    {
        if (args is ["--lease", var directory, var token])
        {
            try { using var lease = new StoreRestartSession(directory, token); return 9; }
            catch (IOException) { return 0; }
        }
        string testBase = args is ["--test-root", var location] ? Path.GetFullPath(location) : Path.GetTempPath();
        string root = Path.Combine(testBase, "FastExplorer-restart-tests-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        try
        {
            using var first = new StoreRestartSession(root);
            using var second = new StoreRestartSession(root);
            Assert(first.Token != second.Token, "Each process/window has an independent restart ticket.");
            Assert(first.Register() == 0, "RegisterApplicationRestart succeeds (unpackaged test process).");
            uint size = 1024;
            var command = new StringBuilder((int)size);
            Assert(GetApplicationRestartSettings(Process.GetCurrentProcess().Handle, command, ref size, out uint flags) == 0 &&
                command.ToString() == first.CommandLine && flags == 0x0B, "Native registration preserves command line and patch-only flags.");
            Assert(StoreRestartSession.Unregister() == 0, "Registration can be removed without starting a process.");
            Console.WriteLine("PASS: native restart registration/readback, flags 0x0B, unregister (no MSIX identity).");

            using (var pending = new StoreRestartSession(root))
            {
                pending.Save(new("{}", true, Prewarmed: true));
                Assert(pending.Read().Prewarmed, "Restart preserves the never-shown state.");
            }
            var jsonOptions = new JsonSerializerOptions(WindowSettingsService.ReadOptions);
            foreach (var mode in new[] { TabDisplayMode.Top, TabDisplayMode.Side })
            foreach (bool split in new[] { false, true })
            {
                var settings = new WindowSettings
                {
                    TabDisplayMode = mode, IsSplitPaneEnabled = split, KeepRunningInBackground = true,
                    TabPaths = [@"C:\日本語 と space", @"C:\日本語 と space"], TabLocks = [true, false],
                    TabGroupIds = ["g", "g"], TabGroups = [new() { Id = "g", Header = "作業", IsExpanded = false }],
                    LeftPaneTabPaths = ["shell:MyComputerFolder", "shell:RecycleBinFolder"], LeftPaneTabLocks = [false, true],
                    LeftPaneTabGroupIds = ["left", null], LeftPaneTabGroups = [new() { Id = "left", Header = "Left" }],
                    RightPaneTabPaths = ["tag:test"], RightPaneTabLocks = [true],
                    RightPaneTabGroupIds = ["right"], RightPaneTabGroups = [new() { Id = "right", Header = "Right" }],
                    SelectedTabIndex = 1, SelectedLeftPaneTabIndex = 1, SelectedRightPaneTabIndex = 0,
                    Left = -1400, Top = 100, Width = 1100, Height = 720, State = WindowState.Maximized,
                    IsNavigationPaneOpen = false
                };
                var snapshot = new StoreRestartSession.Snapshot(JsonSerializer.Serialize(settings, jsonOptions), true, 2);
                first.Save(snapshot);
                second.Save(new("{}", false));
                Assert(first.Read() == snapshot && second.Read().SettingsJson == "{}", "Multiple windows do not overwrite each other.");
                var restored = JsonSerializer.Deserialize<WindowSettings>(first.Read().SettingsJson, jsonOptions)!;
                Assert(restored.TabDisplayMode == mode && restored.IsSplitPaneEnabled == split &&
                    restored.TabPaths.SequenceEqual(settings.TabPaths) && restored.TabLocks.SequenceEqual(settings.TabLocks) &&
                    restored.TabGroupIds.SequenceEqual(settings.TabGroupIds) && !restored.TabGroups[0].IsExpanded &&
                    restored.LeftPaneTabLocks.SequenceEqual(settings.LeftPaneTabLocks) && restored.LeftPaneTabGroupIds[0] == "left" &&
                    restored.RightPaneTabLocks[0] && restored.RightPaneTabGroupIds[0] == "right" &&
                    restored.LeftPaneTabGroups[0].Id == "left" && restored.RightPaneTabGroups[0].Id == "right" &&
                    restored.LeftPaneTabPaths.SequenceEqual(settings.LeftPaneTabPaths) && restored.RightPaneTabPaths.SequenceEqual(settings.RightPaneTabPaths) &&
                    restored.SelectedTabIndex == 1 && restored.SelectedLeftPaneTabIndex == 1 && restored.SelectedRightPaneTabIndex == 0 &&
                    restored.Left == -1400 && restored.Width == 1100 && restored.Height == 720 && restored.State == WindowState.Maximized &&
                    !restored.IsNavigationPaneOpen && restored.KeepRunningInBackground && first.Read().WasResident && first.Read().ActivePane == 2,
                    "Restart data preserves display, groups, locks, panes, selection, placement and residency.");
                Console.WriteLine($"PASS: {mode}, split={split}, complete settings snapshot round trip and per-window isolation.");
            }

            var start = new ProcessStartInfo(Environment.ProcessPath!) { UseShellExecute = false };
            start.ArgumentList.Add("--lease"); start.ArgumentList.Add(root); start.ArgumentList.Add(first.Token);
            using (var duplicate = Process.Start(start)!)
            {
                Assert(duplicate.WaitForExit(10000) && duplicate.ExitCode == 0, "A second process cannot acquire a live restart ticket.");
            }
            first.Consume();
            try { first.Read(); throw new Exception("Consumed ticket was replayed."); } catch (FileNotFoundException) { }
            try { using var invalid = new StoreRestartSession(root, "../other"); throw new Exception("Invalid ticket accepted."); }
            catch (ArgumentException) { }
            var before = second.Read();
            string temporary = Path.Combine(root, second.Token + ".json.tmp");
            Directory.CreateDirectory(temporary);
            try { second.Save(new("broken", false)); throw new Exception("Write failure not observed."); }
            catch (UnauthorizedAccessException) { }
            Assert(second.Read() == before, "A failed checkpoint leaves the last good session intact.");
            Console.WriteLine("PASS: cross-process duplicate rejection, consumed/invalid ticket rejection, failed-write recovery.");
            return 0;
        }
        finally
        {
            StoreRestartSession.Unregister();
            // Validate the absolute test target before recursive cleanup.
            if (!Path.GetFullPath(root).StartsWith(Path.TrimEndingDirectorySeparator(Path.GetFullPath(testBase)) + Path.DirectorySeparatorChar,
                StringComparison.OrdinalIgnoreCase)) throw new InvalidOperationException("Invalid test cleanup path.");
            Directory.Delete(root, true);
        }
    }

    private static void Assert(bool value, string message) { if (!value) throw new Exception(message); }
}
