using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Text;
using SharpCompress.Common;
using SharpCompress.Compressors.LZMA;
using SharpCompress.Writers.SevenZip;

namespace FastExplorer.Services;

internal static class ArchiveCreation
{
    internal enum Format { Zip, SevenZip }
    internal enum Level { None, Fast, Low, Normal, High, Ultra }

    internal sealed record Options(string Name, Format Format, Level Level = Level.Normal,
        int SplitMiB = 0, int DictionaryMiB = 0, int WordSize = 0, int Threads = 0, string? Password = null);

    private static readonly object PublishLock = new();
    private static readonly int[] ManagedDictionaryMiB = [1, 1, 2, 8, 16, 32];
    private static readonly int[] NativeLevels = [0, 1, 3, 5, 7, 9];
    private const string NoArchiveEntries = "There are no files or folders to archive. Links and junctions are skipped.";
    internal static string Extension(Format format) => format == Format.Zip ? ".zip" : ".7z";
    internal static uint ZipLevel(Level level) => level == Level.Normal ? 3u : (uint)NativeLevels[(int)level];
    internal static uint ZipDefaultThreads => (uint)Math.Min(Environment.ProcessorCount, 4);
    private static string Parent(string path) => Path.GetDirectoryName(Path.TrimEndingDirectorySeparator(path))!;

    internal static long EstimateSevenZipMemory(Level level, int dictionaryMiB, int threads, bool encrypted)
    {
        const long MiB = 1024 * 1024;
        if (level == Level.None) return MiB;
        if (threads == 0 && !encrypted)
        {
            // SharpCompress's single LZMA encoder allocates a match tree, hash table, and input window.
            long dictionary = dictionaryMiB > 0 ? dictionaryMiB : ManagedDictionaryMiB[(int)level];
            return (12 * dictionary + 2) * MiB;
        }

        // Approximate 7-Zip's LZMA2 encoder and its input/output buffers for the requested parallelism.
        int nativeLevel = NativeLevels[(int)level];
        int dictionaryBits = nativeLevel < 5 ? 16 + 2 * nativeLevel :
            Math.Min(nativeLevel + 20, Environment.Is64BitOperatingSystem ? 28 : 26);
        long nativeDictionary = dictionaryMiB > 0 ? dictionaryMiB * MiB : 1L << dictionaryBits;
        int totalThreads = threads > 0 ? threads : Environment.ProcessorCount;
        bool useMatchFinderThread = nativeLevel >= 5 && totalThreads > 1;
        int workers = useMatchFinderThread ? totalThreads / 2 : totalThreads;
        long perEncoder = (nativeLevel >= 5 ? 10 : 6) * nativeDictionary + (useMatchFinderThread ? 8 : 2) * MiB;
        if (workers == 1) return perEncoder + nativeDictionary * 3 / 2 + 2 * MiB;
        long blockSize = Math.Max(nativeDictionary, Math.Clamp(4 * nativeDictionary, MiB, 256 * MiB));
        return workers * perEncoder + (2L * workers + workers / 8 + 1) * blockSize;
    }

    internal static string DefaultName(string[] sources)
    {
        var path = sources.Length == 1 ? sources[0] : Parent(sources[0]);
        var name = Path.GetFileName(Path.TrimEndingDirectorySeparator(path));
        return string.IsNullOrEmpty(name) ? "Archive" : name;
    }

    internal static string? FindNativeCompressor(string[] sources)
    {
        // 7-Zip stores paths relative to its working directory. Mixed-parent
        // selections use the managed writer, which can name each entry explicitly.
        if (!sources.All(path => string.Equals(Parent(path), Parent(sources[0]), StringComparison.OrdinalIgnoreCase)))
            return null;
        return new[] { Environment.SpecialFolder.ProgramFiles, Environment.SpecialFolder.ProgramFilesX86 }
            .Select(Environment.GetFolderPath).Where(path => path.Length != 0)
            .Select(path => Path.Combine(path, "7-Zip", "7z.exe")).FirstOrDefault(File.Exists);
    }

    internal static async Task<string[]> CreateAsync(string[] sources, Options options, string? nativeCompressor)
    {
        if (options.Format == Format.Zip)
            return CreateZip(sources, options, null, CancellationToken.None);

        var directory = Parent(Path.GetFullPath(sources[0]));
        var staging = Path.Combine(directory, ".fastexplorer-archive-" + Guid.NewGuid().ToString("N"));
        var archive = Path.Combine(staging, "archive" + Extension(options.Format));
        bool needsNative = options.Threads > 0 || options.Password != null || options.Level == Level.None;
        if (needsNative && nativeCompressor == null) throw new InvalidOperationException("7-Zip is required for these settings.");
        var excluded = needsNative ? new List<string>() : null;
        var candidates = GetEntries(sources, onSkip: excluded == null ? null : excluded.Add);
        var entries = (needsNative ? candidates.Where(entry => !entry.Name.Contains('/')) : candidates).ToArray();
        if (entries.Length == 0) throw new IOException(NoArchiveEntries);
        Directory.CreateDirectory(staging);
        try
        {
            File.SetAttributes(staging, File.GetAttributes(staging) | FileAttributes.Hidden);
            if (needsNative)
                await WriteSevenZipWithCliAsync(nativeCompressor!, entries, excluded!, directory, options, archive)
                    .ConfigureAwait(false);
            else
                WriteSevenZip(entries, archive, options);

            var volumes = options.SplitMiB == 0 ? [archive] : SplitArchive(archive, options.SplitMiB);
            return Publish(volumes, directory, options);
        }
        finally
        {
            foreach (var file in Directory.EnumerateFiles(staging)) File.Delete(file);
            Directory.Delete(staging);
        }
    }

    internal static string[] CreateZip(string[] sources, Options options, ArchiveCompressionProgress? progress,
        CancellationToken token)
    {
        var directory = Parent(Path.GetFullPath(sources[0]));
        var entries = GetEntries(sources, token)
            .Select(entry =>
            {
                FileSystemInfo info = entry.Info;
                var attributes = info.Attributes;
                if ((attributes & FileAttributes.ReparsePoint) != 0 ||
                    attributes.HasFlag(FileAttributes.Directory) != entry.IsDirectory)
                    throw new IOException($"The source item changed during archive creation: {entry.Path}");
                return new SevenZipWriterNative.Item(entry.Path, entry.Name, attributes,
                    info is FileInfo file ? file.Length : 0, info.LastWriteTimeUtc);
            }).ToArray();
        if (entries.Length == 0)
            throw new IOException(NoArchiveEntries);
        progress?.Begin(entries.Sum(item => item.Length), entries.Count(item => !item.IsDirectory));

        token.ThrowIfCancellationRequested();
        string temporary = Path.Combine(directory, ".fastexplorer-archive-" + Guid.NewGuid().ToString("N") + ".tmp");
        bool created = false;
        List<string>? parts = options.SplitMiB > 0 ? [] : null;
        try
        {
            using (var output = new FileStream(temporary, FileMode.CreateNew, FileAccess.Write, FileShare.None, 64 * 1024))
            {
                created = true;
                uint threads = options.Threads > 0 ? (uint)options.Threads : ZipDefaultThreads;
                SevenZipWriterNative.WriteZip(entries, output, ZipLevel(options.Level),
                    threads, options.Password, progress, token);
                progress?.Finalizing();
                output.Flush(flushToDisk: true);
            }

            var volumes = parts == null ? [temporary] : SplitArchive(temporary, options.SplitMiB, token, parts);
            var published = Publish(volumes, directory, options, token);
            if (parts == null) created = false;
            else parts.Clear();
            return published;
        }
        finally
        {
            if (created) File.Delete(temporary);
            if (parts != null)
                foreach (var part in parts) File.Delete(part);
        }
    }

    private sealed record Entry(FileSystemInfo Info, string Name, bool IsDirectory)
    {
        internal string Path => Info.FullName;
    }

    private static IEnumerable<Entry> GetEntries(string[] paths, CancellationToken token = default, Action<string>? onSkip = null)
    {
        paths = paths.Select(path => Path.TrimEndingDirectorySeparator(Path.GetFullPath(path))).ToArray();
        var reserved = paths.Select(Path.GetFileName).ToHashSet(StringComparer.OrdinalIgnoreCase);
        var used = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var path in paths)
        {
            token.ThrowIfCancellationRequested();
            var attributes = File.GetAttributes(path);
            if (SkipArchiveItem(path, attributes))
            {
                onSkip?.Invoke(path);
                continue;
            }
            bool isDirectory = attributes.HasFlag(FileAttributes.Directory);
            var name = Path.GetFileName(path);
            if (name.Length == 0) throw new IOException("The archive entry has no name.");
            if (!used.Add(name))
            {
                var extension = isDirectory ? string.Empty : Path.GetExtension(name);
                var stem = name[..^extension.Length];
                for (int index = 1; ; index++)
                {
                    var candidate = $"{stem} ({index}){extension}";
                    if (reserved.Contains(candidate) || !used.Add(candidate)) continue;
                    name = candidate;
                    break;
                }
            }
            FileSystemInfo info = isDirectory ? new DirectoryInfo(path) : new FileInfo(path);
            foreach (var entry in Walk(info, name, isDirectory, token, onSkip)) yield return entry;
        }
    }

    private static IEnumerable<Entry> Walk(FileSystemInfo info, string name, bool isDirectory, CancellationToken token,
        Action<string>? onSkip)
    {
        if (isDirectory)
        {
            const FileAttributes mask = FileAttributes.Directory | FileAttributes.ReparsePoint;
            if ((File.GetAttributes(info.FullName) & mask) != FileAttributes.Directory)
                throw new IOException($"The source directory changed during archive creation: {info.FullName}");
        }
        yield return new(info, name, isDirectory);
        if (!isDirectory) yield break;
        foreach (var child in ((DirectoryInfo)info).EnumerateFileSystemInfos())
        {
            token.ThrowIfCancellationRequested();
            if (SkipArchiveItem(child.Name, child.Attributes))
            {
                onSkip?.Invoke(child.FullName);
                continue;
            }
            var childName = name + "/" + child.Name;
            foreach (var entry in Walk(child, childName, child is DirectoryInfo, token, onSkip))
                yield return entry;
        }
    }

    private static bool SkipArchiveItem(string path, FileAttributes attributes)
    {
        if ((attributes & FileAttributes.ReparsePoint) != 0) return true;
        var name = Path.GetFileName(path);
        const string prefix = ".fastexplorer-archive-";
        const int guidLength = 32;
        if (!name.StartsWith(prefix, StringComparison.OrdinalIgnoreCase) ||
            name.Length < prefix.Length + guidLength ||
            !Guid.TryParseExact(name.AsSpan(prefix.Length, guidLength), "N", out _)) return false;
        var suffix = name.AsSpan(prefix.Length + guidLength);
        return suffix.IsEmpty || suffix.Equals(".tmp", StringComparison.OrdinalIgnoreCase) ||
            suffix.StartsWith(".tmp.", StringComparison.OrdinalIgnoreCase);
    }

    private static void WriteSevenZip(Entry[] entries, string output, Options options)
    {
        int[] words = [16, 16, 24, 32, 48, 64];
        int dictionary = options.DictionaryMiB == 0 ? ManagedDictionaryMiB[(int)options.Level] : options.DictionaryMiB;
        int word = options.WordSize == 0 ? words[(int)options.Level] : options.WordSize;
        using var file = new FileStream(output, FileMode.CreateNew, FileAccess.Write);
        using var archive = new SevenZipWriter(file, new SevenZipWriterOptions(CompressionType.LZMA)
        {
            LzmaProperties = new LzmaEncoderProperties(false, dictionary * 1024 * 1024, word)
        });
        foreach (var entry in entries)
        {
            if (entry.IsDirectory)
            {
                archive.WriteDirectory(entry.Name, Directory.GetLastWriteTimeUtc(entry.Path));
                continue;
            }
            using var source = File.OpenRead(entry.Path);
            archive.Write(entry.Name, source, File.GetLastWriteTimeUtc(entry.Path));
        }
    }

    private static async Task WriteSevenZipWithCliAsync(string executable, Entry[] entries, List<string> excluded,
        string directory, Options options, string output)
    {
        var list = Path.Combine(Parent(output), "sources.txt");
        File.WriteAllLines(list, entries.Select(entry => @".\" + Path.GetRelativePath(directory, entry.Path)), Encoding.UTF8);
        var start = new ProcessStartInfo(executable)
        {
            WorkingDirectory = directory,
            UseShellExecute = false,
            CreateNoWindow = true,
            RedirectStandardInput = true,
            RedirectStandardOutput = true,
            RedirectStandardError = true,
            StandardInputEncoding = new UTF8Encoding(false),
            StandardOutputEncoding = Encoding.UTF8,
            StandardErrorEncoding = Encoding.UTF8
        };
        foreach (var argument in new[] { "a", "-t7z", "-mx=" + NativeLevels[(int)options.Level],
            "-scsUTF-8", "-sccUTF-8", "-spd", "-snl", "-bso0", "-bsp0", "-i@" + list })
            start.ArgumentList.Add(argument);
        if (excluded.Count > 0)
        {
            // 7-Zip scans selected directories itself, so exclude skipped descendants explicitly.
            var excludeList = Path.Combine(Parent(output), "excluded.txt");
            File.WriteAllLines(excludeList, excluded.Select(path => Path.GetRelativePath(directory, path)), Encoding.UTF8);
            start.ArgumentList.Add("-x@" + excludeList);
        }
        if (options.Threads > 0) start.ArgumentList.Add(Invariant($"-mmt={options.Threads}"));
        if (options.DictionaryMiB > 0) start.ArgumentList.Add(Invariant($"-md={options.DictionaryMiB}m"));
        if (options.WordSize > 0) start.ArgumentList.Add(Invariant($"-mfb={options.WordSize}"));
        if (options.Password != null)
        {
            start.ArgumentList.Add("-p");
            start.ArgumentList.Add("-mhe=on");
        }
        start.ArgumentList.Add("--");
        start.ArgumentList.Add(output);
        using var process = Process.Start(start) ?? throw new IOException("7-Zip could not be started.");
        var stdout = process.StandardOutput.ReadToEndAsync();
        var stderr = process.StandardError.ReadToEndAsync();
        try
        {
            if (options.Password != null)
            {
                // 7-Zip reads the password and its confirmation from the pipe.
                await process.StandardInput.WriteLineAsync(options.Password).ConfigureAwait(false);
                await process.StandardInput.WriteLineAsync(options.Password).ConfigureAwait(false);
            }
        }
        catch (IOException) { /* 7-Zip may exit before prompting. Report its error below. */ }
        finally { process.StandardInput.Close(); }
        await process.WaitForExitAsync().ConfigureAwait(false);
        await stdout.ConfigureAwait(false);
        var error = await stderr.ConfigureAwait(false);
        if (process.ExitCode != 0 || !File.Exists(output))
            throw new IOException(string.IsNullOrWhiteSpace(error) ? $"7-Zip ({process.ExitCode})" : error.Trim());
    }

    private static string Invariant(FormattableString value) => value.ToString(CultureInfo.InvariantCulture);

    private static string[] SplitArchive(string archive, int sizeMiB, CancellationToken token = default,
        List<string>? createdParts = null)
    {
        var parts = createdParts ?? [];
        using var source = File.OpenRead(archive);
        var buffer = new byte[128 * 1024];
        while (source.Position < source.Length)
        {
            token.ThrowIfCancellationRequested();
            string path = archive + Invariant($".{parts.Count + 1:D3}");
            using var part = new FileStream(path, FileMode.CreateNew, FileAccess.Write);
            parts.Add(path);
            long remaining = sizeMiB * 1024L * 1024;
            while (remaining > 0)
            {
                token.ThrowIfCancellationRequested();
                int count = source.Read(buffer, 0, (int)Math.Min(remaining, buffer.Length));
                if (count == 0) break;
                part.Write(buffer, 0, count);
                remaining -= count;
            }
        }
        return parts.ToArray();
    }

    private static string[] Publish(string[] volumes, string directory, Options options, CancellationToken token = default)
    {
        lock (PublishLock)
        {
            for (int index = 0; ; index++)
            {
                token.ThrowIfCancellationRequested();
                string stem = index == 0 ? options.Name : $"{options.Name} ({index})";
                string archive = Path.Combine(directory, stem + Extension(options.Format));
                string[] paths = options.SplitMiB == 0 ? [archive] :
                    volumes.Select((_, part) => archive + Invariant($".{part + 1:D3}")).ToArray();
                if (Path.Exists(archive) || Path.Exists(archive + ".001") || paths.Any(Path.Exists)) continue;
                int publishedFrom = volumes.Length;
                try
                {
                    // Publish the entry point (.001) last, after the remaining parts.
                    while (publishedFrom > 0)
                    {
                        token.ThrowIfCancellationRequested();
                        int part = publishedFrom - 1;
                        File.Move(volumes[part], paths[part], overwrite: false);
                        publishedFrom = part;
                    }
                    return paths;
                }
                catch
                {
                    for (int part = publishedFrom; part < volumes.Length; part++) File.Delete(paths[part]);
                    throw;
                }
            }
        }
    }
}
