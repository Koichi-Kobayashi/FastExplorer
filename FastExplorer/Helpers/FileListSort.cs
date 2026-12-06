using System.IO;
using FastExplorer.Models;

namespace FastExplorer.Helpers;

internal sealed class FileListSort
{
    private readonly FileSystemItem[] items;
    private readonly Metadata[] metadata;
    private readonly string column;
    private readonly bool ascending;
    private readonly FolderSortMode folderMode;

    internal FileListSort(FileSystemItem[] items, string column, bool ascending, FolderSortMode folderMode,
        CancellationToken token)
    {
        this.items = items;
        this.column = column;
        this.ascending = ascending;
        this.folderMode = folderMode;
        metadata = new Metadata[items.Length];
        for (int i = 0; i < items.Length; i++)
        {
            if ((i & 4095) == 0) token.ThrowIfCancellationRequested();
            var item = items[i];
            bool hasCachedSize = column == "Size" && item.HasCachedSize;
            metadata[i] = new(item.Name, item.FullPath, item.Extension, item.OriginalPath, item.TagsText,
                item.LastModified, item.DateCreated, item.DeletedDate, item.IsDirectory,
                column == "Size" && !hasCachedSize && !item.IsDirectory && !item.IsNetworkResource,
                hasCachedSize, hasCachedSize ? item.Size : 0);
        }
    }

    internal bool IsCurrent()
    {
        for (int i = 0; i < items.Length; i++)
        {
            var item = items[i];
            ref readonly var saved = ref metadata[i];
            if (item.Name != saved.Name || item.FullPath != saved.Path || item.Extension != saved.Extension ||
                item.OriginalPath != saved.OriginalPath || item.TagsText != saved.Tags ||
                item.LastModified != saved.Modified || item.DateCreated != saved.Created ||
                item.DeletedDate != saved.Deleted || item.IsDirectory != saved.IsDirectory ||
                (saved.HasCachedSize && (!item.HasCachedSize || item.Size != saved.CachedSize))) return false;
        }
        return true;
    }

    internal FileSystemItem[] Sort(CancellationToken token) => column switch
    {
        "Size" => SortKeys(static row => row.Size, new ValueKeyComparer<long>(), token),
        "LastModified" => SortKeys(static row => row.Modified, new ValueKeyComparer<DateTime>(), token),
        "DateCreated" => SortKeys(static row => row.Created, new ValueKeyComparer<DateTime>(), token),
        "DeletedDate" => SortKeys(static row => row.Deleted, new ValueKeyComparer<DateTime>(), token),
        "Extension" => SortKeys(static row => row.Extension, new StringKeyComparer(false), token),
        "FullPath" => SortKeys(static row => row.Path, new StringKeyComparer(false), token),
        "OriginalPath" => SortKeys(static row => row.OriginalPath, new StringKeyComparer(false), token),
        "TagsText" => SortKeys(static row => row.Tags, new StringKeyComparer(false), token),
        _ => SortKeys(static row => row.Name, new StringKeyComparer(true), token, nameIsPrimary: true)
    };

    private FileSystemItem[] SortKeys<TKey, TComparer>(Func<Metadata, TKey> select, TComparer keyComparer,
        CancellationToken token, bool nameIsPrimary = false) where TComparer : struct, IComparer<TKey>
    {
        if (items.Length < 2)
        {
            token.ThrowIfCancellationRequested();
            return items;
        }

        var indices = GC.AllocateUninitializedArray<int>(items.Length);
        var keys = GC.AllocateUninitializedArray<TKey>(items.Length);
        for (int i = 0; i < indices.Length; i++)
        {
            if ((i & 4095) == 0 || metadata[i].ReadSizeFromDisk) token.ThrowIfCancellationRequested();
            indices[i] = i;
            keys[i] = select(metadata[i]);
        }

        var comparer = new IndexComparer<TKey, TComparer>(keys, keyComparer, metadata, ascending, folderMode,
            nameIsPrimary, token);
        var order = SortIndices(indices, comparer, token);
        var sorted = new FileSystemItem[order.Length];
        for (int i = 0; i < order.Length; i++)
        {
            if ((i & 4095) == 0) token.ThrowIfCancellationRequested();
            sorted[i] = items[order[i]];
        }
        token.ThrowIfCancellationRequested();
        return sorted;
    }

    private static int[] SortIndices<TComparer>(int[] order, TComparer comparer, CancellationToken token)
        where TComparer : struct, IComparer<int>
    {
        int length = order.Length;
        int workers = length >= 65_536 && Environment.ProcessorCount > 1
            ? (Environment.ProcessorCount >= 4 ? 4 : 2) : 1;
        if (workers == 1)
        {
            SortRange(order, 0, length, comparer, token);
            return order;
        }

        int Boundary(int part) => (int)((long)part * length / workers);
        var options = new ParallelOptions { CancellationToken = token, MaxDegreeOfParallelism = workers };
        Parallel.For(0, workers, options, part =>
            SortRange(order, Boundary(part), Boundary(part + 1), comparer, token));
        var buffer = GC.AllocateUninitializedArray<int>(length);
        for (int run = 1; run < workers; run *= 2)
        {
            int size = run;
            Parallel.For(0, workers / (size * 2), options, pair =>
            {
                int first = pair * size * 2;
                Merge(order, buffer, Boundary(first), Boundary(first + size), Boundary(first + size * 2), comparer);
            });
            (order, buffer) = (buffer, order);
        }
        return order;
    }

    private static void SortRange<TComparer>(int[] order, int start, int end, TComparer comparer, CancellationToken token)
        where TComparer : struct, IComparer<int>
    {
        try { order.AsSpan(start, end - start).Sort(comparer); }
        catch (InvalidOperationException error) when (error.InnerException is OperationCanceledException canceled)
        {
            throw new OperationCanceledException(null, canceled, token);
        }
    }

    private static void Merge<TComparer>(int[] source, int[] target, int start, int middle, int end, TComparer comparer)
        where TComparer : struct, IComparer<int>
    {
        int left = start, right = middle, output = start;
        while (left < middle && right < end)
            target[output++] = comparer.Compare(source[left], source[right]) <= 0 ? source[left++] : source[right++];
        if (left < middle) source.AsSpan(left, middle - left).CopyTo(target.AsSpan(output));
        else source.AsSpan(right, end - right).CopyTo(target.AsSpan(output));
    }

    private readonly record struct Metadata(string Name, string Path, string Extension, string OriginalPath, string Tags,
        DateTime Modified, DateTime Created, DateTime Deleted, bool IsDirectory, bool ReadSizeFromDisk,
        bool HasCachedSize, long CachedSize)
    {
        internal long Size
        {
            get
            {
                if (!ReadSizeFromDisk) return CachedSize;
                try { return new FileInfo(Path).Length; }
                catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or ArgumentException) { return 0; }
            }
        }
    }

    private readonly struct IndexComparer<TKey, TComparer>(TKey[] keys, TComparer keyComparer, Metadata[] metadata,
        bool ascending, FolderSortMode folderMode, bool nameIsPrimary, CancellationToken token) : IComparer<int>
        where TComparer : struct, IComparer<TKey>
    {
        public int Compare(int left, int right)
        {
            token.ThrowIfCancellationRequested();
            int group = DisplayItemGrouping.Compare(metadata[left].IsDirectory, metadata[right].IsDirectory,
                ascending, folderMode);
            if (group != 0) return group;
            int first = ascending ? left : right;
            int second = ascending ? right : left;
            int result = keyComparer.Compare(keys[first], keys[second]);
            if (result != 0) return result;
            ref readonly var x = ref metadata[first];
            ref readonly var y = ref metadata[second];
            if (!nameIsPrimary) result = DisplayFileNameComparer.Compare(x.Name, y.Name);
            if (result == 0) result = string.Compare(x.Path, y.Path, StringComparison.OrdinalIgnoreCase);
            if (result == 0) result = x.Deleted.CompareTo(y.Deleted);
            return result != 0 ? result : left.CompareTo(right);
        }
    }

    private readonly struct ValueKeyComparer<T> : IComparer<T> where T : struct, IComparable<T>
    {
        public int Compare(T x, T y) => x.CompareTo(y);
    }

    private readonly struct StringKeyComparer(bool natural) : IComparer<string>
    {
        public int Compare(string? x, string? y) => natural ? DisplayFileNameComparer.Compare(x, y)
            : string.Compare(x, y, StringComparison.OrdinalIgnoreCase);
    }
}
