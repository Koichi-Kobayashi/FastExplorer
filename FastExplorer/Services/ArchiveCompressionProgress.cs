namespace FastExplorer.Services;

internal sealed class ArchiveCompressionProgress
{
    internal enum Phase { Enumerating, Compressing, Finalizing }

    internal readonly record struct Snapshot(Phase Stage, long InputBytes, long TotalBytes,
        int FilesRead, int TotalFiles, string? CurrentFile, int ActiveFiles, double DirectoryProgress);

    private readonly object _gate = new();
    private readonly Dictionary<uint, string> _active = [];
    private long _inputBytes;
    private long _totalBytes;
    private int _filesRead;
    private int _totalFiles;
    private Phase _stage;
    private long _workTotal;
    private long _workCompleted;

    internal void Begin(long bytes, int files)
    {
        lock (_gate)
        {
            _totalBytes = bytes;
            _totalFiles = files;
            _stage = Phase.Compressing;
        }
    }

    internal void Opened(uint index, string name)
    {
        lock (_gate) _active.Add(index, name);
    }

    internal void Read(long count) => Interlocked.Add(ref _inputBytes, count);

    internal void SetDirectoryWorkTotal(ulong total) => Interlocked.Exchange(ref _workTotal, (long)total);

    internal void SetDirectoryWorkCompleted(ulong completed) => Interlocked.Exchange(ref _workCompleted, (long)completed);

    internal void Closed(uint index, bool fullyRead)
    {
        lock (_gate)
        {
            _active.Remove(index);
            if (fullyRead) _filesRead++;
        }
    }

    internal void Finalizing()
    {
        lock (_gate)
        {
            // 7z can write empty files from metadata without requesting an input stream.
            _filesRead = _totalFiles;
            _stage = Phase.Finalizing;
        }
    }

    internal Snapshot GetSnapshot()
    {
        lock (_gate)
        {
            long workTotal = Interlocked.Read(ref _workTotal);
            return new(_stage, Interlocked.Read(ref _inputBytes), _totalBytes,
                _filesRead, _totalFiles, _active.Count == 1 ? _active.Values.First() : null, _active.Count,
                workTotal > 0 ? (double)Interlocked.Read(ref _workCompleted) / workTotal : 0);
        }
    }
}
