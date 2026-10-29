using FastExplorer.Services;
using Microsoft.Win32;
using System.Diagnostics;
using System.IO;
using System.IO.Pipes;
using System.Text;
using System.Text.Json;
using System.Windows.Media;
using System.Windows.Media.Imaging;

internal static class RegisteredOverlayChecks
{
    private sealed class Handler : RegisteredShellOverlays.IHandler
    {
        internal int Info, PriorityResult, Priority, Member = 1, Calls, Releases, Index = -7;
        internal uint Flags = 3;
        internal string File = @"C:\overlay.dll";
        internal bool Throw;
        public int GetOverlayInfo(StringBuilder path, int capacity, out int index, out uint flags)
        { path.Append(File); index = Index; flags = Flags; return Info; }
        public int GetPriority(out int priority) { priority = Priority; return PriorityResult; }
        public int IsMemberOf(string path, uint attributes) { Calls++; if (Throw) throw new InvalidOperationException(); return Member; }
        public void Dispose() => Releases++;
    }
    internal static void Providers(Action<bool, string> check)
    {
        var entries = Enumerable.Range(0, 24).Select(i => new RegisteredShellOverlays.Registration(i.ToString("D2"), Guid.NewGuid(), RegistryView.Registry64)).ToArray();
        var handlers = entries.ToDictionary(e => e.Clsid, _ => new Handler());
        handlers[entries[19].Clsid].Member = 0;
        int loads = 0;
        using (var overlays = new RegisteredShellOverlays(entries.Concat(new[] { entries[19] }), new HashSet<string>(), _ => { },
            id => handlers[id], (_, index) => { check(index == -7, "negative resource IDs must be preserved"); loads++; return "png"; }))
        {
            check(loads == 24, "enumeration must not stop at 15; duplicate CLSIDs must load once");
            check(overlays.Find(@"C:\file", 32)?.Key.StartsWith(entries[19].Clsid.ToString("D")) == true, "the 20th handler must be selectable");
            check(overlays.Find(@"C:\file2", 32) != null && loads == 24, "provider images load once, not for each file");
        }
        check(handlers.Values.All(h => h.Releases == 1), "every successful COM adapter must be released once");
        foreach (int count in new[] { 0, 1, 15, 16 })
        {
            int created = 0;
            using var overlays = new RegisteredShellOverlays(entries.Take(count), new HashSet<string>(), _ => { },
                _ => { created++; return new Handler(); }, (_, _) => "png");
            check(created == count && overlays.Find(@"C:\x", 0) == null, "small and boundary inventories must preserve negative results");
        }
        var first = new Handler { Member = 0, Priority = 80 };
        var second = new Handler { Member = 0, Priority = 10 };
        using (var overlays = new RegisteredShellOverlays(entries.Take(2), new HashSet<string>(), _ => { },
            id => id == entries[0].Clsid ? first : second, (_, _) => "png"))
            check(overlays.Find(@"C:\x", 0)?.Key.StartsWith(entries[1].Clsid.ToString("D")) == true && first.Calls == 0, "lower numeric priority must win and avoid lower-priority calls");
        first = new Handler { Member = 0 }; second = new Handler { Member = 0 };
        using (var overlays = new RegisteredShellOverlays(entries.Take(2).Reverse(), new HashSet<string>(), _ => { },
            id => id == entries[0].Clsid ? first : second, (_, _) => "png"))
            check(overlays.Find(@"C:\x", 0)?.Key.StartsWith(entries[0].Clsid.ToString("D")) == true, "ties must use stable registration name order");
        var invalid = new[] { new Handler { Info = 1 }, new Handler { Flags = 0 }, new Handler { PriorityResult = -1 },
            new Handler { Priority = 101 }, new Handler { File = "relative.ico" }, new Handler { File = @"C:\missing.ico" },
            new Handler { Member = -1 }, new Handler { Throw = true }, new Handler { Flags = 1, Member = 0 } };
        int activationFailures = 0;
        using (var overlays = new RegisteredShellOverlays(entries.Take(11), new HashSet<string> { entries[10].Clsid.ToString("D") }, _ => { },
            id => { int i = Array.FindIndex(entries, e => e.Clsid == id); if (i == 9) { activationFailures++; throw new System.Runtime.InteropServices.COMException(); } return invalid[i]; },
            (file, index) => { if (file.Contains("missing")) return null; if (file == invalid[8].File && index == 0) check(index == 0, "absent ICONINDEX flag defaults to zero"); return "png"; }))
        {
            check(overlays.Find(@"C:\x", 0) != null, "invalid providers and COM activation failure must not hide a later valid match");
            overlays.Find(@"C:\x", 0);
            check(invalid[6].Calls == 1 && invalid[7].Calls == 1, "failed membership providers are quarantined within the worker");
        }
        check(activationFailures == 1 && invalid.All(h => h.Releases == 1), "failed metadata and missing images must release adapters; exclusions skip activation");
        var inventory = RegisteredShellOverlays.Enumerate().ToArray();
        check(inventory.Select(r => r.Clsid).Distinct().Count() == inventory.Length, "real registry views must merge duplicate CLSIDs");
        Console.WriteLine($"REGISTERED unique={inventory.Length}; process={System.Runtime.InteropServices.RuntimeInformation.ProcessArchitecture}");
        foreach (var registration in inventory) Console.WriteLine($"HANDLER {registration.View} {registration.Name} {registration.Clsid}");
    }

    private static BitmapSource Solid(byte red, byte blue)
    {
        var image = BitmapSource.Create(1, 1, 96, 96, PixelFormats.Pbgra32, null, new byte[] { blue, 0, red, 255 }, 4);
        image.Freeze(); return image;
    }
    internal static void Drawing(Action<bool, string> check, Func<Task<ShellOverlayCache.Result>, ShellOverlayCache.Result> run)
    {
        var cache = new ShellOverlayCache(path => new(true, -1, 1, Solid(0, 255), path, Solid(path == "a" ? (byte)255 : (byte)80, 0)));
        foreach (int size in new[] { 16, 24, 32, 48, 64, 128, 256 })
        {
            var a = run(cache.GetAsync("a", size, 144, default)).Image!;
            var b = run(cache.GetAsync("b", size, 144, default)).Image!;
            var pixels = new byte[size * size * 4]; a.CopyPixels(pixels, size * 4, 0);
            check(a.PixelWidth == size && a.IsFrozen, "custom image must use physical pixels and cross-thread-safe frozen bitmap");
            check(pixels[((size - 1) * size) * 4 + 2] == 255, "custom overlay must touch the lower left");
            if (size > 32) check(pixels[(size - 1) * 4] == 255, "large icon's upper right must retain its base image");
            b.CopyPixels(pixels, size * 4, 0);
            check(pixels[((size - 1) * size) * 4 + 2] == 80, "same base and presence flag must not alias different providers");
        }
    }

    private const string FailedId = "12345678-1234-1234-1234-123456789abc";
    internal static int FakeWorker(string[] args)
    {
        using var pipe = new NamedPipeClientStream(".", args[1], PipeDirection.InOut); pipe.Connect(3000);
        using var reader = new StreamReader(pipe); using var writer = new StreamWriter(pipe, new UTF8Encoding(false)) { AutoFlush = true };
        while (reader.ReadLine() is { } line)
        {
            using var json = JsonDocument.Parse(line);
            if (json.RootElement.GetProperty("Shutdown").GetBoolean()) return 0;
            bool excluded = json.RootElement.GetProperty("Excluded").EnumerateArray().Any(v => v.GetString() == FailedId);
            writer.WriteLine(JsonSerializer.Serialize(new { Kind = "active", Active = FailedId }));
            if (args[3].StartsWith("hang:", StringComparison.Ordinal))
            {
                using var ready = EventWaitHandle.OpenExisting(args[3][5..]);
                ready.Set();
                Thread.Sleep(Timeout.Infinite);
            }
            if (args[3] == "hang") Thread.Sleep(Timeout.Infinite);
            if (args[3] == "crash" || (args[3] == "recover" && !excluded)) return 17;
            writer.WriteLine(JsonSerializer.Serialize(new { Kind = "result", Success = true, BaseIndex = 17, Slot = 0 }));
        }
        return 0;
    }
    internal static void Isolation(Action<bool, string> check)
    {
        foreach (string mode in new[] { "hang", "crash", "recover" })
        {
            long now = 0; int starts = 0, pid = 0;
            using var client = new IsolatedShellOverlay.Client(start =>
            {
                start.FileName = Path.ChangeExtension(typeof(RegisteredOverlayChecks).Assembly.Location, ".exe");
                string pipe = start.ArgumentList[1], parent = start.ArgumentList[2];
                start.ArgumentList.Clear(); start.ArgumentList.Add("--fake-overlay-worker"); start.ArgumentList.Add(pipe); start.ArgumentList.Add(parent); start.ArgumentList.Add(mode);
                starts++; var process = Process.Start(start); pid = process!.Id; return process;
            }, TimeSpan.FromMilliseconds(300), () => now);
            var clock = Stopwatch.StartNew();
            check(!client.Query(@"C:\space and 日本語\file.txt").Success, "blocked or crashed worker must return a fallback result");
            check(clock.ElapsedMilliseconds < 5000, "native hang must have a bounded wall-clock impact");
            bool exited;
            try { using var process = Process.GetProcessById(pid); exited = process.WaitForExit(3000); } catch (ArgumentException) { exited = true; }
            check(exited, "the failed dedicated child must be terminated");
            client.Query("cooldown"); check(starts == 1, "cooldown must prevent rapid child creation");
            now = 2001;
            var recovered = client.Query("retry");
            if (mode == "recover") check(recovered.Success && recovered.BaseIndex == 17, "the failed CLSID must be sent as an exclusion to the replacement child");
            else
            {
                now += 2001; client.Query("third"); now += 2001; client.Query("fourth");
                check(starts == 3, "repeated failures must stop creating processes for the session");
            }
        }
    }
}
