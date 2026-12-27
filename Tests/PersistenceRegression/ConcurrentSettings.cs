using System.Diagnostics;
using System.IO;
using System.Text.Json;
using FastExplorer.Services;

internal static partial class Program
{
    private static int RunWriter(string id, int lane)
    {
        var dir = Path.Combine(Path.GetTempPath(), "FastExplorer-persistence-" + Guid.Parse(id));
        if (!File.Exists(Path.Combine(dir, "barrier"))) throw new InvalidOperationException("Missing fixture");
        var service = Service(Path.Combine(dir, "concurrent.json"));
        var state = service.GetSettings();
        File.WriteAllText(Path.Combine(dir, $"ready{lane}"), "");
        if (!SpinWait.SpinUntil(() => File.Exists(Path.Combine(dir, "start")), 30000)) return 2;
        for (int i = 1; i <= 20; i++)
        {
            switch (lane)
            {
                case 0: state.Width = 1100 + i; break;
                case 1: state.SelectedTabIndex = 1; state.TabPaths = ["home", $"folder{i}"]; state.TabLocks = [true, false]; break;
                case 2: state.Theme = i % 2 == 0 ? "Dark" : "Light"; break;
                case 3: state.BackgroundImageOpacity = i / 50d; break;
            }
            service.SaveSettings(state);
        }
        return 0;
    }

    private static void ConcurrentSettings()
    {
        string file = Path.Combine(Root, "concurrent.json");
        File.WriteAllText(file, """{"FutureSetting":42}""");
        File.WriteAllText(Path.Combine(Root, "barrier"), "");
        string id = Root[^36..];
        var writers = Enumerable.Range(0, 4).Select(i => Process.Start(new ProcessStartInfo(
            Path.ChangeExtension(typeof(Program).Assembly.Location, ".exe")) {
            UseShellExecute = false, CreateNoWindow = true, ArgumentList = { "--writer", id, i.ToString() }
        })!).ToArray();
        try
        {
            bool ready = SpinWait.SpinUntil(() => Directory.GetFiles(Root, "ready*").Length == writers.Length, 30000);
            File.WriteAllText(Path.Combine(Root, "start"), "");
            Assert(ready, "Writers must start with the same snapshot.");
            var timer = Stopwatch.StartNew();
            var read = typeof(WindowSettingsService).GetMethod("ReadSettingsText",
                System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Static)
                ?.CreateDelegate<Func<string, string>>() ?? File.ReadAllText;
            int reads = 0;
            while (writers.Any(w => !w.HasExited) && timer.ElapsedMilliseconds < 45000)
            {
                using (JsonDocument.Parse(read(file))) { }
                reads++;
                Thread.Sleep(1);
            }
            Assert(writers.All(w => w.HasExited && w.ExitCode == 0), "Writer failed or timed out.");
            var saved = Service(file).GetSettings();
            Console.WriteLine($"80 saves, {reads} complete reads, {timer.ElapsedMilliseconds} ms, width={saved.Width} tabs={saved.TabPaths.Count} theme={saved.Theme} opacity={saved.BackgroundImageOpacity}");
            Assert(saved.Width == 1120 && saved.TabPaths.SequenceEqual(["home", "folder20"]) &&
                saved.SelectedTabIndex == 1 && saved.TabLocks.SequenceEqual([true,false]) &&
                saved.Theme == "Dark" && saved.BackgroundImageOpacity == 0.4, "A stale process replaced unrelated fields.");
            using var updated = JsonDocument.Parse(File.ReadAllText(file));
            Assert(updated.RootElement.GetProperty("FutureSetting").GetInt32() == 42, "Keep unknown settings.");
        }
        finally
        {
            foreach (var process in writers) { process.WaitForExit(35000); process.Dispose(); }
        }
    }

    private static void ReaderContention()
    {
        var file = Path.Combine(Root, "busy.json");
        var service = Service(file);
        var state = service.GetSettings();
        service.SaveSettings(state);
        var saved = File.ReadAllText(file);
        state.Theme = "Light";
        using (var locked = File.Open(file, FileMode.Open, FileAccess.Read, FileShare.Read))
        {
            var timer = Stopwatch.StartNew();
            try { service.SaveSettings(state); throw new Exception("Expected a sharing conflict."); }
            catch (Exception error) when (error is IOException or UnauthorizedAccessException)
            {
                Console.WriteLine($"Save blocked by reader: {error.GetType().Name} 0x{error.HResult:X8}, {timer.ElapsedMilliseconds} ms");
            }
            Assert(File.ReadAllText(file) == saved && !Directory.GetFiles(Root,"busy.json.tmp.*").Any(), "Failed save corrupted settings.");
        }
        service.SaveSettings(state);
        Assert(Service(file).GetSettings().Theme == "Light", "A later save must still publish the pending change.");
        using var old = File.Open(file, FileMode.Open, FileAccess.Read, FileShare.Read | FileShare.Delete);
        state.Theme = "Dark";
        service.SaveSettings(state);
        using var previous = JsonDocument.Parse(old);
        Assert(previous.RootElement.GetProperty("Theme").GetString() == "Light" && Service(file).GetSettings().Theme == "Dark", "A reader must retain a complete previous snapshot.");
    }

    private static void StaleSplitSession()
    {
        string file = Path.Combine(Root, "split.json");
        File.WriteAllText(file, """{"TabPaths":["original"],"Future":{"Nested":true}}""");
        var first = Service(file);
        var stale = Service(file);
        var split = first.GetSettings();
        split.IsSplitPaneEnabled = true;
        split.LeftPaneTabPaths = ["left", "selected"];
        split.SelectedLeftPaneTabIndex = 1;
        split.LeftPaneTabLocks = [true, false];
        split.RightPaneTabPaths = ["right"];
        first.SaveSettings(split);

        var old = stale.GetSettings();
        old.TabPaths = ["stale"];
        old.Width = 1234;
        old.Theme = "Dark";
        stale.SaveSettings(old);
        var latest = Service(file).GetSettings();
        Assert(latest.IsSplitPaneEnabled && latest.TabPaths.SequenceEqual(["original"]) &&
            latest.LeftPaneTabPaths.SequenceEqual(["left", "selected"]) && latest.SelectedLeftPaneTabIndex == 1 &&
            latest.LeftPaneTabLocks.SequenceEqual([true, false]) && latest.RightPaneTabPaths.SequenceEqual(["right"]),
            "A stale session must not replace a newer split or any of its tab arrays.");
        Assert(latest.Width == 1234 && latest.Theme == "Dark", "Placement and preferences remain independent of the tabs.");
        using var saved = JsonDocument.Parse(File.ReadAllText(file));
        Assert(saved.RootElement.GetProperty("Future").GetProperty("Nested").GetBoolean(), "Keep nested unknown fields.");
    }

    private static void SessionSettings()
    {
        string file = Path.Combine(Root,"session.json");
        var a = Service(file); var b = Service(file);
        var first = a.GetSettings(); var second = b.GetSettings();
        first.TabPaths = ["one","two"]; first.TabLocks = [true,true]; first.SelectedTabIndex = 1;
        first.LanguageCode = "en-US";
        first.IsSplitPaneEnabled = true;
        a.SaveSettings(first);
        second.TabPaths = ["new"];
        b.SaveSettings(second);
        first.ShowWindowBorder = false;
        a.SaveSettings(first);
        var latest = Service(file).GetSettings();
        Assert(latest.TabPaths.SequenceEqual(["new"]) && latest.TabLocks.Count == 0 && latest.SelectedTabIndex == 0 &&
            latest.LanguageCode == "en-US" && !latest.ShowWindowBorder && !latest.IsSplitPaneEnabled,
            "Stale session, split mode or mismatched tab vectors.");
        first.IsSplitPaneEnabled = false;
        a.SaveSettings(first);
        first.IsSplitPaneEnabled = true;
        a.SaveSettings(first);
        Assert(Service(file).GetSettings().TabPaths.SequenceEqual(["new"]), "A split toggle may not replace newer tabs.");
        var services = Enumerable.Range(0, 4).Select(_ => Service(file)).ToArray();
        Parallel.For(0, services.Length, i =>
        {
            var s = services[i].GetSettings();
            s.QuickAccessFolderUsages = [new() { Path = "shared", AccessCount = 1 }, new() { Path = "unique" + i, AccessCount = 1 }];
            s.QuickAccessRecentFolderPaths = ["shared", "unique" + i];
            services[i].SaveSettings(s);
        });
        latest = Service(file).GetSettings();
        Assert(latest.QuickAccessFolderUsages.Count == 5 && latest.QuickAccessFolderUsages[0].AccessCount == 4 &&
            latest.QuickAccessRecentFolderPaths.SequenceEqual(latest.QuickAccessFolderUsages.Select(u => u.Path)),
            "In-process writers must retain paths and merge visit increments exactly once.");
    }
}
