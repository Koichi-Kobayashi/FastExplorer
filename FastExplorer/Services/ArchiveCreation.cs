using System.Globalization;
using System.IO;

namespace FastExplorer.Services;

internal static class ArchiveCreation
{
    internal enum Format { Zip, SevenZip }
    internal enum Level { None, Fast, Low, Normal, High, Ultra }

    internal sealed record Options(string Name, Format Format, Level Level = Level.Normal,
        int SplitMiB = 0, int DictionaryMiB = 0, int WordSize = 0, int Threads = 0, string? Password = null);

    private static readonly object PublishLock = new();
    private static readonly int[] SevenZipDictionaryMiB = [1, 1, 2, 8, 16, 32];
    private static readonly int[] SevenZipWordSizes = [16, 16, 24, 32, 48, 64];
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
            // Estimate the single LZMA encoder match finder and input window.
            long dictionary = dictionaryMiB > 0 ? dictionaryMiB : SevenZipDictionaryMiB[(int)level];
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

    internal static string[] Create(string[] sources, Options options, ArchiveCompressionProgress? progress = null,
        CancellationToken token = default)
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
                if (options.Format == Format.Zip)
                {
                    uint threads = options.Threads > 0 ? (uint)options.Threads : ZipDefaultThreads;
                    SevenZipWriterNative.WriteZip(entries, output, ZipLevel(options.Level),
                        threads, options.Password, progress, token);
                }
                else
                {
                    WriteSevenZip(entries, output, options, progress, token);
                }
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

    private static IEnumerable<Entry> GetEntries(string[] paths, CancellationToken token)
    {
        paths = paths.Select(path => Path.TrimEndingDirectorySeparator(Path.GetFullPath(path))).ToArray();
        var reserved = paths.Select(Path.GetFileName).ToHashSet(StringComparer.OrdinalIgnoreCase);
        var used = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var path in paths)
        {
            token.ThrowIfCancellationRequested();
            var attributes = File.GetAttributes(path);
            if (SkipArchiveItem(path, attributes)) continue;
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
            foreach (var entry in Walk(info, name, isDirectory, token)) yield return entry;
        }
    }

    private static IEnumerable<Entry> Walk(FileSystemInfo info, string name, bool isDirectory, CancellationToken token)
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
            if (SkipArchiveItem(child.Name, child.Attributes)) continue;
            var childName = name + "/" + child.Name;
            foreach (var entry in Walk(child, childName, child is DirectoryInfo, token))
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

    private static void WriteSevenZip(SevenZipWriterNative.Item[] entries, Stream output, Options options,
        ArchiveCompressionProgress? progress, CancellationToken token)
    {
        // Keep the existing non-solid LZMA settings for the standard single-threaded mode.
        bool singleThreaded = options.Threads == 0 && options.Password == null;
        uint threads = singleThreaded ? 1u : (uint)(options.Threads > 0 ? options.Threads : Environment.ProcessorCount);
        int dictionary = options.DictionaryMiB;
        int word = options.WordSize;
        string method = singleThreaded ? "LZMA" : "LZMA2";
        if (singleThreaded)
        {
            if (dictionary == 0) dictionary = SevenZipDictionaryMiB[(int)options.Level];
            if (word == 0) word = SevenZipWordSizes[(int)options.Level];
        }
        if (dictionary > 0) method += Invariant($":d={dictionary}m");
        if (word > 0) method += Invariant($":fb={word}");
        if (options.Level == Level.None) method = "Copy";

        SevenZipWriterNative.WriteSevenZip(entries, output, (uint)NativeLevels[(int)options.Level], threads,
            method, solid: !singleThreaded, options.Password, progress, token);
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
