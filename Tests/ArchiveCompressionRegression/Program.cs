using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Security.Cryptography;
using System.Windows;
using System.Windows.Threading;
using FastExplorer.Services;
using FastExplorer.Views.Windows;

CultureInfo.CurrentCulture = CultureInfo.InvariantCulture;
if (args.Length is < 1 or > 3 || (args.Length == 3 && args[1] != "--benchmark"))
    throw new ArgumentException("Usage: ArchiveCompressionRegression <new-work-directory> [--ui|--ui-7z|--benchmark [existing-fixtures]]");

string root = Path.GetFullPath(args[0]);
if (Path.Exists(root)) throw new IOException("Choose a new fixture directory.");
Directory.CreateDirectory(root);
string? cli = new[] { Environment.SpecialFolder.ProgramFiles, Environment.SpecialFolder.ProgramFilesX86 }
    .Select(Environment.GetFolderPath).Where(path => path.Length > 0)
    .Select(path => Path.Combine(path, "7-Zip", "7z.exe")).FirstOrDefault(File.Exists);
const string fixturePassword = "archive-regression-fixture";
Require(SevenZipWriterNative.IsAvailable(), "Bundled DLL is unavailable.");
Console.WriteLine($"Processors={Environment.ProcessorCount}; 7z.exe={(cli == null ? "unavailable" : FileVersionInfo.GetVersionInfo(cli).FileVersion)}");

if (args.ElementAtOrDefault(1) is "--ui" or "--ui-7z")
    CheckUi(args[1] == "--ui" ? ArchiveCreation.Format.Zip : ArchiveCreation.Format.SevenZip);
else if (args.ElementAtOrDefault(1) == "--benchmark")
{
    if (cli == null) throw new InvalidOperationException("Benchmark requires a local 7z.exe baseline.");
    await Benchmark(args.ElementAtOrDefault(2));
}
else
{
    await CheckRoundTrip();
    await CheckCancellationAndRecovery();
    CheckZip64();
}

async Task CheckRoundTrip()
{
    string source = Directory.CreateDirectory(Path.Combine(root, "日本語😀")).FullName;
    Directory.CreateDirectory(Path.Combine(source, "空"));
    string folder = source;
    for (int i = 0; i < 5; i++) folder = Directory.CreateDirectory(Path.Combine(folder, new string('字', 55))).FullName;
    string unicode = Path.Combine(folder, "素材😀.txt");
    File.WriteAllText(unicode, new string('字', 256 * 1024));
    string extra = Path.Combine(root, "empty.bin");
    File.Create(extra).Dispose();
    string tree = Directory.CreateDirectory(Path.Combine(root, "other")).FullName;
    string binary = Path.Combine(tree, "random.bin");
    File.WriteAllBytes(binary, RandomNumberGenerator.GetBytes(1024 * 1024));
    var existing = Path.Combine(root, "mixed.zip");
    File.WriteAllText(existing, "existing");
    var progress = new ArchiveCompressionProgress();
    var options = new ArchiveCreation.Options("mixed", ArchiveCreation.Format.Zip, Threads: 4);
    string link = Path.Combine(source, "loop");
    var junction = await Run("cmd.exe", ["/d", "/c", "mklink", "/J", link, root]);
    Require(junction.ExitCode == 0, $"Could not create the junction fixture. {junction.Output} {junction.Error}");
    string archive;
    try
    {
        archive = ArchiveCreation.Create([source, extra, tree], options, progress, default).Single();
        CheckSevenZipJunction(source, extra, unicode, options);
    }
    finally
    {
        Directory.Delete(link, recursive: false);
    }
    Require(Path.GetFileName(archive) == "mixed (1).zip" && File.ReadAllText(existing) == "existing", "Collision handling.");
    using (var zip = ZipFile.OpenRead(archive))
    {
        var relative = Path.GetRelativePath(root, unicode).Replace('\\', '/');
        Require(zip.GetEntry(relative)!.Length == new FileInfo(unicode).Length, "Long Unicode entry.");
        using var original = File.OpenRead(unicode);
        using var restored = zip.GetEntry(relative)!.Open();
        Require(SHA256.HashData(original).SequenceEqual(SHA256.HashData(restored)), "Unicode content changed.");
        using var originalBinary = File.OpenRead(binary);
        using var restoredBinary = zip.GetEntry("other/random.bin")!.Open();
        Require(SHA256.HashData(originalBinary).SequenceEqual(SHA256.HashData(restoredBinary)), "Binary content changed.");
        Require(zip.GetEntry("empty.bin")?.Length == 0 && zip.GetEntry("日本語😀/空/") != null, "Empty entries.");
        Require(zip.Entries.All(entry => !entry.FullName.Contains("/loop", StringComparison.Ordinal)), "Junction traversal.");
    }
    var stats = progress.GetSnapshot();
    Require(stats.InputBytes == stats.TotalBytes && stats.FilesRead == 3 && stats.TotalFiles == 3, "Final native input counters.");

    var foldersProgress = new ArchiveCompressionProgress();
    string foldersZip = ArchiveCreation.Create([Path.Combine(source, "空")], options with { Name = "folders" },
        foldersProgress, default).Single();
    using (var zip = ZipFile.OpenRead(foldersZip))
        Require(zip.Entries.Single().FullName == "空/" && foldersProgress.GetSnapshot().DirectoryProgress > 0,
            "Folder-only ZIP or native work estimate.");

    string[] parts = ArchiveCreation.Create([binary],
        options with { Name = "split", Level = ArchiveCreation.Level.None, SplitMiB = 1 }, null, default);
    Require(parts.Length == 2 && parts[0].EndsWith(".001", StringComparison.Ordinal), "Split volume naming or size.");
    using (var combined = new MemoryStream())
    {
        foreach (string part in parts)
        {
            using var input = File.OpenRead(part);
            input.CopyTo(combined);
        }
        combined.Position = 0;
        using var zip = new ZipArchive(combined, ZipArchiveMode.Read);
        using var original = File.OpenRead(binary);
        using var restored = zip.Entries.Single().Open();
        Require(SHA256.HashData(original).SequenceEqual(SHA256.HashData(restored)), "Split volume content changed.");
    }

    const string sevenZipPassword = "日本語の鍵";
    var sevenZipProgress = new ArchiveCompressionProgress();
    string[] encryptedParts = ArchiveCreation.Create([binary], options with
    {
        Name = "encrypted-split", Format = ArchiveCreation.Format.SevenZip, Password = sevenZipPassword,
        Level = ArchiveCreation.Level.Fast, SplitMiB = 1, DictionaryMiB = 2, WordSize = 32, Threads = 2
    }, sevenZipProgress);
    Require(encryptedParts.Length == 2 && encryptedParts[0].EndsWith(".7z.001", StringComparison.Ordinal),
        "Encrypted 7z split volume naming or size.");
    using (var combined = new MemoryStream())
    {
        foreach (string part in encryptedParts)
        {
            using var input = File.OpenRead(part);
            input.CopyTo(combined);
        }
        combined.Position = 0;
        using var archive7z = new SevenZipWriterNative.Reader(combined, ArchiveCreation.Format.SevenZip, sevenZipPassword);
        using var original = File.OpenRead(binary);
        using var restored = new MemoryStream();
        archive7z.Extract(_ => restored);
        Require(SHA256.HashData(original).SequenceEqual(SHA256.HashData(restored.ToArray())), "Encrypted 7z content changed.");
    }
    var sevenZipStats = sevenZipProgress.GetSnapshot();
    Require(sevenZipStats.InputBytes == sevenZipStats.TotalBytes && sevenZipStats.FilesRead == 1,
        "Encrypted 7z native input counters.");

    if (cli != null)
    {
        string aes = ArchiveCreation.Create([binary, extra], options with
        {
            Name = "encrypted", Password = fixturePassword
        }, null, default).Single();
        var details = await Run(cli, ["l", "-slt", aes]);
        Require(details.Output.Contains("AES-256", StringComparison.Ordinal), "AES-256 ZIP method.");
        Require((await Run(cli, ["t", aes], input: fixturePassword)).ExitCode == 0, "Correct password rejected.");
        Require((await Run(cli, ["t", aes], input: "wrong fixture password")).ExitCode != 0, "Wrong password accepted.");
        string extracted = Directory.CreateDirectory(Path.Combine(root, "aes-restored")).FullName;
        Require((await Run(cli, ["x", "-y", "-o" + extracted, aes], input: fixturePassword)).ExitCode == 0, "AES extraction failed.");
        Require(File.ReadAllBytes(binary).SequenceEqual(File.ReadAllBytes(Path.Combine(extracted, "random.bin"))),
            "AES restored contents changed.");
        Require(new FileInfo(Path.Combine(extracted, "empty.bin")).Length == 0, "Encrypted empty file.");
    }
    Console.WriteLine("PASS: mixed paths, long Unicode names, empty entries, folder-only progress, split, junction, conflict, and round trips.");
}

void CheckSevenZipJunction(string source, string extra, string unicode, ArchiveCreation.Options zipOptions)
{
    var options = zipOptions with { Name = "junction-safe", Format = ArchiveCreation.Format.SevenZip, Threads = 0 };
    var progress = new ArchiveCompressionProgress();
    string archive = ArchiveCreation.Create([source, extra], options, progress).Single();
    CheckContents(archive);
    CheckContents(ArchiveCreation.Create([source, extra], options with { Name = "junction-safe-mt", Threads = 2 }).Single());
    var stats = progress.GetSnapshot();
    Require(stats.InputBytes == stats.TotalBytes && stats.FilesRead == 2 &&
        stats.Stage == ArchiveCompressionProgress.Phase.Finalizing, $"7z native input counters: {stats}");
    Console.WriteLine("PASS: .7z creation reports progress and skips the junction in single-threaded and parallel mode.");

    void CheckContents(string path)
    {
        using var input = File.OpenRead(path);
        using var archive = new SevenZipWriterNative.Reader(input, ArchiveCreation.Format.SevenZip);
        var keys = archive.Entries.Select(entry => entry.Key.Replace('\\', '/')).ToArray();
        Require(keys.Contains(Path.GetRelativePath(root, unicode).Replace('\\', '/')) &&
            keys.Contains(Path.GetFileName(extra)) &&
            keys.All(name => !name.Contains("/loop", StringComparison.Ordinal)), "7z input or junction handling.");
    }
}

async Task CheckCancellationAndRecovery()
{
    string large = Path.Combine(root, "cancel-source.bin");
    using (var file = File.Create(large))
    {
        var block = RandomNumberGenerator.GetBytes(1 << 20);
        for (int i = 0; i < 128; i++) file.Write(block);
    }
    var options = new ArchiveCreation.Options("cancelled", ArchiveCreation.Format.Zip, Threads: 1);
    foreach (var format in Enum.GetValues<ArchiveCreation.Format>())
    {
        var progress = new ArchiveCompressionProgress();
        using var cancellation = new CancellationTokenSource();
        var job = Task.Run(() => ArchiveCreation.Create([large], options with { Format = format }, progress, cancellation.Token));
        while (progress.GetSnapshot().InputBytes == 0 && !job.IsCompleted) await Task.Delay(2);
        Require(!job.IsCompleted, "The cancellation fixture finished before cancellation.");
        var timer = Stopwatch.StartNew();
        cancellation.Cancel();
        try
        {
            await job;
            throw new Exception("Compression did not cancel.");
        }
        catch (OperationCanceledException) { }
        Console.WriteLine($"{format} cancellation after native reads: {timer.Elapsed.TotalMilliseconds:F1} ms");
        Require(!Directory.EnumerateFiles(root, ".fastexplorer-archive-*").Any(), "Temporary archive remains.");
        Require(!File.Exists(Path.Combine(root, "cancelled" + ArchiveCreation.Extension(format))), "Cancelled final archive exists.");
    }
    using (File.Open(large, FileMode.Open, FileAccess.ReadWrite, FileShare.None)) { }
    using (File.Open(large, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
    {
        try
        {
            ArchiveCreation.Create([large], options, null, default);
            throw new Exception("Archive unexpectedly accepted a locked source.");
        }
        catch (IOException) { }
    }
    Require(!Directory.EnumerateFiles(root, ".fastexplorer-archive-*").Any(), "Error left a temporary archive.");
    for (int i = 0; i < 10; i++)
    {
        var result = ArchiveCreation.Create([Path.Combine(root, "empty.bin")], options, null, default).Single();
        File.Delete(result);
    }
    Console.WriteLine("PASS: cancellation, source handles, recovery after a read error, and repeated jobs.");
}

void CheckZip64()
{
    string big = Path.Combine(root, "zip64.bin");
    const long size = (1L << 32) + 1234;
    using (var source = File.Create(big)) source.SetLength(size);
    var options = new ArchiveCreation.Options("zip64", ArchiveCreation.Format.Zip, ArchiveCreation.Level.Fast, Threads: 1);
    var timer = Stopwatch.StartNew();
    string output = ArchiveCreation.Create([big], options, null, default).Single();
    using var zip = ZipFile.OpenRead(output);
    var entry = zip.Entries.Single();
    Require(entry.Length == size, "ZIP64 uncompressed size.");
    using var restored = entry.Open();
    byte[] bytes = new byte[1 << 20];
    long total = 0;
    while (true)
    {
        int count = restored.Read(bytes);
        if (count == 0) break;
        Require(bytes.AsSpan(0, count).IndexOfAnyExcept((byte)0) < 0, "ZIP64 content changed.");
        total += count;
    }
    Require(total == size, "ZIP64 restored size.");
    File.Delete(big);
    Console.WriteLine($"PASS: byte-for-byte round trip above 4 GiB ({timer.Elapsed.TotalSeconds:F1} s).");
}

void CheckUi(ArchiveCreation.Format format)
{
    string source = Path.Combine(root, "ui-input.bin");
    using (var file = File.Create(source))
    {
        var random = new Random(456);
        var block = new byte[1 << 20];
        for (int i = 0; i < 64; i++)
        {
            random.NextBytes(block);
            file.Write(block);
        }
    }

    Exception? failure = null;
    var thread = new Thread(() =>
    {
        try
        {
            var app = new Application { ShutdownMode = ShutdownMode.OnExplicitShutdown };
            app.Resources.MergedDictionaries.Add(new Wpf.Ui.Markup.ThemesDictionary());
            app.Resources.MergedDictionaries.Add(new Wpf.Ui.Markup.ControlsDictionary());
            app.Resources.MergedDictionaries.Add(new ResourceDictionary
            {
                Source = new Uri("pack://application:,,,/FastExplorer;component/Resources/DialogStyles.xaml")
            });
            app.Startup += async (_, _) =>
            {
                try
                {
                    var owner = new Window
                    {
                        Title = "Archive regression", Width = 300, Height = 150, ShowInTaskbar = false,
                        Style = new Style(typeof(Window))
                    };
                    owner.Show();
                    var options = new ArchiveCreation.Options("ui-test", format, ArchiveCreation.Level.Fast, Threads: 1);
                    string warmup = Path.Combine(root, "warmup.txt");
                    File.WriteAllText(warmup, "Warm up the progress window and ZIP handler.");
                    var warmupOutput = await new ArchiveProgressDialog(owner, options).RunAsync([warmup], options);
                    File.Delete(warmupOutput.Single());
                    foreach (bool showProgress in new[] { false, true, true, false })
                    {
                        var stopwatch = Stopwatch.StartNew();
                        var interval = TimeSpan.FromMilliseconds(25);
                        var heartbeat = new DispatcherTimer(DispatcherPriority.Input) { Interval = interval };
                        double maxDelay = 0;
                        var previous = stopwatch.Elapsed;
                        int ticks = 0;
                        heartbeat.Tick += (_, _) =>
                        {
                            var now = stopwatch.Elapsed;
                            maxDelay = Math.Max(maxDelay, (now - previous - interval).TotalMilliseconds);
                            previous = now;
                            ticks++;
                        };
                        heartbeat.Start();
                        string[] output;
                        try
                        {
                            output = showProgress ? await new ArchiveProgressDialog(owner, options).RunAsync([source], options) :
                                await Task.Run(() => ArchiveCreation.Create([source], options, null, default));
                        }
                        finally { heartbeat.Stop(); }
                        Console.WriteLine($"UI progress={showProgress}; time={stopwatch.Elapsed.TotalMilliseconds:F1} ms; " +
                            $"max dispatcher timer delay={maxDelay:F1} ms; ticks={ticks}");
                        Require(ticks > 1 && !owner.OwnedWindows.OfType<ArchiveProgressDialog>().Any(), "UI did not respond or close.");
                        File.Delete(output.Single());
                    }

                    var cancel = new ArchiveProgressDialog(owner, options);
                    var job = cancel.RunAsync([source], options);
                    await Task.Delay(350);
                    string formatName = format == ArchiveCreation.Format.Zip ? "ZIP" : "7z";
                    Require(cancel.IsVisible && cancel.Title.Contains(formatName, StringComparison.Ordinal) && owner.IsEnabled,
                        "The format-specific progress window is visible and modeless.");
                    cancel.Close();
                    try { await job; throw new Exception("Window close did not cancel compression."); }
                    catch (OperationCanceledException) { }
                    Require(!File.Exists(Path.Combine(root, "ui-test" + ArchiveCreation.Extension(format))),
                        "UI cancellation published an archive.");
                    owner.Close();
                    Console.WriteLine("PASS: modeless progress on the WPF dispatcher, automatic close and window cancellation.");
                }
                catch (Exception error) { failure = error; }
                finally { app.Shutdown(); }
            };
            app.Run();
        }
        catch (Exception error) { failure = error; }
    });
    thread.SetApartmentState(ApartmentState.STA);
    thread.Start();
    thread.Join();
    if (failure != null) throw new InvalidOperationException("UI regression failed.", failure);
}

async Task Benchmark(string? existingFixtures)
{
    string fixtures = existingFixtures == null
        ? Directory.CreateDirectory(Path.Combine(root, "fixtures")).FullName
        : Path.GetFullPath(existingFixtures);
    string results = Directory.CreateDirectory(Path.Combine(root, "archives")).FullName;
    string small1 = Path.Combine(fixtures, "small-1000");
    string small10 = Path.Combine(fixtures, "small-10000");
    string small100 = Path.Combine(fixtures, "small-100000");
    string text = Path.Combine(fixtures, "large-text.txt");
    string compressed = Path.Combine(fixtures, "already-compressed.zip");
    if (existingFixtures == null)
    {
        CreateTree(small1, 1_000);
        CreateTree(small10, 10_000);
        CreateTree(small100, 100_000);
        var textBlock = System.Text.Encoding.UTF8.GetBytes(string.Concat(Enumerable.Range(0, 20_000)
            .Select(i => $"{i}: Fast Explorer archive performance and Unicode 日本語.\n")));
        using (var file = File.Create(text))
            for (int i = 0; i < 100; i++) file.Write(textBlock);
        using var archive = ZipFile.Open(compressed, ZipArchiveMode.Create);
        using var entry = archive.CreateEntry("random.bin", CompressionLevel.Optimal).Open();
        byte[] block = new byte[1 << 20];
        var random = new Random(42);
        for (int i = 0; i < 64; i++)
        {
            random.NextBytes(block);
            entry.Write(block);
        }
    }

    Console.WriteLine("fixture,engine,aes,threads,time_ms,input_bytes,output_bytes,mib_s,cpu_pct,peak_working_set,managed_allocated");
    foreach (string path in new[] { small1, small10, small100, text, compressed })
    {
        var entries = MakeItems(path);
        long bytes = entries.Sum(item => item.Length);
        string name = Path.GetFileName(path);
        var output = Path.Combine(results, "probe.zip");
        await Measure(name, "ZipArchive", false, 1, bytes, output, () =>
        {
            using var target = ZipFile.Open(output, ZipArchiveMode.Create);
            foreach (var item in entries)
            {
                var entry = target.CreateEntry(item.IsDirectory ? item.Name + "/" : item.Name, CompressionLevel.Optimal);
                if (item.IsDirectory) continue;
                using var input = File.OpenRead(item.Path);
                using var destination = entry.Open();
                input.CopyTo(destination);
            }
            return null;
        });
        uint level = ArchiveCreation.ZipLevel(ArchiveCreation.Level.Normal);
        uint defaultThreads = ArchiveCreation.ZipDefaultThreads;
        uint[] threadCounts = (path == small1 || path == small10) && defaultThreads > 1 ? [1, defaultThreads] : [defaultThreads];
        foreach (bool aes in new[] { false, true })
        foreach (uint threads in threadCounts)
        {
            var password = aes ? fixturePassword : null;
            await Measure(name, "7z.dll", aes, threads, bytes, output, () =>
            {
                using var file = new FileStream(output, FileMode.CreateNew, FileAccess.Write, FileShare.None, 64 * 1024);
                var progress = new ArchiveCompressionProgress();
                progress.Begin(bytes, entries.Count(item => !item.IsDirectory));
                SevenZipWriterNative.WriteZip(entries, file, level, threads, password, progress, default);
                return null;
            });
            await Measure(name, "7z.exe", aes, threads, bytes, output, () =>
            {
                List<string> switches = ["a", "-tzip", $"-mx={level}", "-mm=Deflate", "-mcu=on", $"-mmt={threads}", "-bso0", "-bsp0"];
                if (aes) switches.AddRange(["-p", "-mem=AES256"]);
                switches.AddRange(["--", output, name]);
                return Run(cli!, switches, fixtures, password).GetAwaiter().GetResult();
            });
        }
        if (path == small10 || path == text)
        {
            await Measure(name, "7z.dll-no-progress", false, defaultThreads, bytes, output, () =>
            {
                using var file = new FileStream(output, FileMode.CreateNew, FileAccess.Write, FileShare.None, 64 * 1024);
                SevenZipWriterNative.WriteZip(entries, file, level, defaultThreads, null, null, default);
                return null;
            });
            await Measure(name, "7z.dll-level5", false, defaultThreads, bytes, output, () =>
            {
                using var file = new FileStream(output, FileMode.CreateNew, FileAccess.Write, FileShare.None, 64 * 1024);
                var progress = new ArchiveCompressionProgress();
                progress.Begin(bytes, entries.Count(item => !item.IsDirectory));
                SevenZipWriterNative.WriteZip(entries, file, 5, defaultThreads, null, progress, default);
                return null;
            });
        }
    }

    static void CreateTree(string path, int count)
    {
        byte[] content = new byte[2048];
        new Random(123).NextBytes(content.AsSpan(0, 512));
        for (int start = 0; start < count; start += 500)
        {
            string directory = Directory.CreateDirectory(Path.Combine(path, $"level-{start / 10000}", $"group-{start / 500}")).FullName;
            for (int i = start; i < Math.Min(start + 500, count); i++)
                File.WriteAllBytes(Path.Combine(directory, $"file-{i:D6}.txt"), content);
        }
    }
}

static SevenZipWriterNative.Item[] MakeItems(string root)
{
    var parent = Path.GetDirectoryName(root)!;
    var paths = new[] { root }.Concat(Directory.Exists(root)
        ? Directory.EnumerateFileSystemEntries(root, "*", SearchOption.AllDirectories) : []);
    return paths.Select(path =>
    {
        FileSystemInfo item = Directory.Exists(path) ? new DirectoryInfo(path) : new FileInfo(path);
        return new SevenZipWriterNative.Item(path, Path.GetRelativePath(parent, path).Replace('\\', '/'),
            item.Attributes, item is FileInfo file ? file.Length : 0, item.LastWriteTimeUtc);
    }).ToArray();
}

static async Task Measure(string fixture, string engine, bool aes, uint threads, long bytes, string output,
    Func<ProcessResult?> action)
{
    using var current = Process.GetCurrentProcess();
    var baseline = current.TotalProcessorTime;
    long allocated = GC.GetTotalAllocatedBytes(true);
    long peak = 0;
    using var sampling = new CancellationTokenSource();
    var sampler = Task.Run(async () =>
    {
        using var monitor = Process.GetCurrentProcess();
        while (!sampling.IsCancellationRequested)
        {
            monitor.Refresh();
            peak = Math.Max(peak, monitor.WorkingSet64);
            await Task.Delay(20);
        }
    });
    var stopwatch = Stopwatch.StartNew();
    ProcessResult? child;
    try { child = action(); }
    finally
    {
        stopwatch.Stop();
        sampling.Cancel();
        await sampler;
    }
    long after = GC.GetTotalAllocatedBytes(true);
    current.Refresh();
    TimeSpan cpu = child?.Cpu ?? (current.TotalProcessorTime - baseline);
    long archiveBytes = new FileInfo(output).Length;
    Require(child == null || child.ExitCode == 0, child?.Error ?? "Compression failed.");
    Console.WriteLine($"{fixture},{engine},{aes},{threads},{stopwatch.Elapsed.TotalMilliseconds:F1},{bytes},{archiveBytes}," +
        $"{bytes / 1048576.0 / stopwatch.Elapsed.TotalSeconds:F1},{cpu / stopwatch.Elapsed * 100:F1},{child?.Peak ?? peak}," +
        (child == null ? (after - allocated).ToString() : "n/a"));
    File.Delete(output);
}

static async Task<ProcessResult> Run(string file, IEnumerable<string> args, string? directory = null, string? input = null)
{
    var info = new ProcessStartInfo(file)
    {
        UseShellExecute = false, RedirectStandardOutput = true, RedirectStandardError = true,
        RedirectStandardInput = true, CreateNoWindow = true
    };
    if (directory != null) info.WorkingDirectory = directory;
    foreach (string argument in args) info.ArgumentList.Add(argument);
    using var process = Process.Start(info)!;
    // Keep a handle open so elapsed CPU time remains queryable after exit.
    _ = process.Handle;
    var output = process.StandardOutput.ReadToEndAsync();
    var error = process.StandardError.ReadToEndAsync();
    if (input != null)
    {
        await process.StandardInput.WriteLineAsync(input);
        await process.StandardInput.WriteLineAsync(input);
    }
    process.StandardInput.Close();
    long peak = 0;
    while (!process.HasExited)
    {
        process.Refresh();
        try { peak = Math.Max(peak, process.WorkingSet64); }
        catch (InvalidOperationException) when (process.HasExited) { break; }
        await Task.Delay(15);
    }
    return new(process.ExitCode, await output, await error, process.TotalProcessorTime, peak);
}

static void Require(bool condition, string message)
{
    if (!condition) throw new Exception(message);
}

internal sealed record ProcessResult(int ExitCode, string Output, string Error, TimeSpan Cpu, long Peak);
