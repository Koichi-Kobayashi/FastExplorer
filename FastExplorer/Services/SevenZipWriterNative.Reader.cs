using System.IO;
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;

namespace FastExplorer.Services;

internal static unsafe partial class SevenZipWriterNative
{
    private static readonly Guid OpenId = Interface(6, 0x10);
    private static readonly Guid ExtractId = Interface(6, 0x20);
    private static readonly Guid ReadPasswordId = Interface(5, 0x10);

    internal sealed record Entry(string Key, bool IsDirectory, long Size, bool IsEncrypted);

    internal sealed class Reader : IDisposable
    {
        private readonly Job _job;
        private readonly CancellationToken _token;
        private nint _archive;
        internal Entry[] Entries { get; }

        internal Reader(Stream input, ArchiveCreation.Format format, string? password = null,
            CancellationToken token = default)
        {
            _job = new Job([], password, null, token);
            _token = token;
            token.ThrowIfCancellationRequested();
            Guid cls = format == ArchiveCreation.Format.Zip ? Zip : SevenZip;
            Guid iid = Interface(6, 0x60);
            var create = (delegate* unmanaged[Stdcall]<Guid*, Guid*, nint*, int>)Factory.Value;
            nint archive = 0;
            Check(create(&cls, &iid, &archive));
            _archive = archive;
            nint stream = 0, callback = 0;
            try
            {
                stream = Create(new ArchiveStream(_job, input, null, 0), InputTable);
                callback = Create(_job, OpenTable, ReadPasswordTable);
                var open = (delegate* unmanaged[Stdcall]<nint, nint, ulong*, nint, int>)Table(archive)[3];
                CheckRead(open(archive, stream, null, callback));
                if (format == ArchiveCreation.Format.Zip)
                {
                    // The ZIP handler may open a damaged archive in recovery mode.
                    Variant errors = default;
                    var getArchiveProperty = (delegate* unmanaged[Stdcall]<nint, uint, Variant*, int>)Table(archive)[8];
                    CheckRead(getArchiveProperty(archive, 71, &errors)); // kpidErrorFlags
                    const ulong dataAfterEnd = 1 << 6;
                    if ((errors.Integer & ~dataAfterEnd) != 0)
                        throw new InvalidDataException("7-Zip detected damaged or unsupported ZIP headers.");

                    Variant characteristics = default;
                    int result = getArchiveProperty(archive, 47, &characteristics); // kpidCharacts
                    try
                    {
                        CheckRead(result);
                        // A local-header scan can replace central directory CRCs before extraction.
                        if (characteristics.Type == 8 &&
                            Marshal.PtrToStringBSTR(characteristics.Text).Split(' ').Contains("Local"))
                            throw new InvalidDataException("7-Zip had to recover the ZIP from its local headers.");
                    }
                    finally { if (characteristics.Type == 8) Marshal.FreeBSTR(characteristics.Text); }
                }

                uint count = 0;
                var getCount = (delegate* unmanaged[Stdcall]<nint, uint*, int>)Table(archive)[5];
                CheckRead(getCount(archive, &count));
                Entries = new Entry[count];
                for (uint index = 0; index < count; index++)
                {
                    var path = GetProperty(index, 3); // kpidPath
                    string key;
                    try { key = path.Type == 8 ? Marshal.PtrToStringBSTR(path.Text) : ""; }
                    finally { if (path.Type == 8) Marshal.FreeBSTR(path.Text); }
                    bool directory = GetProperty(index, 6).Integer != 0; // kpidIsDir
                    var size = GetProperty(index, 7); // kpidSize
                    if ((format == ArchiveCreation.Format.Zip && key.Length == 0) ||
                        (!directory && size.Type is not (19 or 21)))
                        throw new InvalidDataException("Archive entry has no path or size.");
                    Entries[index] = new(key, directory, checked((long)size.Integer),
                        GetProperty(index, 15).Integer != 0); // kpidEncrypted
                }
            }
            catch
            {
                Dispose();
                throw;
            }
            finally
            {
                if (callback != 0) ReleaseNative(callback);
                if (stream != 0) ReleaseNative(stream);
            }
        }

        private Variant GetProperty(uint index, uint property)
        {
            Variant value = default;
            var get = (delegate* unmanaged[Stdcall]<nint, uint, uint, Variant*, int>)Table(_archive)[6];
            try
            {
                CheckRead(get(_archive, index, property, &value));
                return value;
            }
            catch
            {
                if (value.Type == 8) Marshal.FreeBSTR(value.Text);
                throw;
            }
        }

        // The reader owns the output streams returned by openOutput, and the caller owns the archive input.
        internal void Extract(Func<Entry, Stream> openOutput, Action<long, long>? progress = null)
        {
            ObjectDisposedException.ThrowIf(_archive == 0, this);
            _token.ThrowIfCancellationRequested();
            if (Entries.Length == 0) return;
            var extraction = new ExtractionJob(_job, Entries, openOutput, progress);
            nint callback = Create(extraction, ExtractTable, ReadPasswordTable);
            try
            {
                var extract = (delegate* unmanaged[Stdcall]<nint, uint*, uint, int, nint, int>)Table(_archive)[7];
                CheckRead(extract(_archive, null, uint.MaxValue, 0, callback));
                if (extraction.FilesCompleted != extraction.FileCount)
                    throw new InvalidDataException("7-Zip did not extract all files.");
            }
            finally
            {
                ReleaseNative(callback);
                extraction.Output?.Dispose();
            }
        }

        private void CheckRead(int result)
        {
            _token.ThrowIfCancellationRequested();
            _job.Error?.Throw();
            if (result != 0)
                throw new InvalidDataException($"7-Zip could not read the archive (0x{result:X8}).");
        }

        public void Dispose()
        {
            if (_archive == 0) return;
            ReleaseNative(_archive);
            _archive = 0;
        }
    }

    private sealed class ExtractionJob(Job job, Entry[] entries, Func<Entry, Stream> openOutput, Action<long, long>? progress)
    {
        internal readonly Job Job = job;
        internal readonly int FileCount = entries.Count(entry => !entry.IsDirectory);
        internal int FilesCompleted;
        internal Stream? Output;
        private readonly long _total = entries.Where(entry => !entry.IsDirectory).Sum(entry => entry.Size);
        private long _processed;
        private long _remaining;

        internal nint Open(uint index)
        {
            var entry = entries[index];
            if (entry.IsDirectory) return 0;
            _remaining = entry.Size;
            Output = openOutput(entry);
            return Create(new ArchiveStream(Job, Output, null, index, OnWrite), OutputTable);
        }

        private void OnWrite(int count)
        {
            _remaining -= count;
            if (_remaining < 0) throw new InvalidDataException("Archive entry exceeds its declared size.");
            _processed += count;
            progress?.Invoke(_processed, _total);
        }

        internal int Complete(int result)
        {
            if (result != 0)
                throw new InvalidDataException($"7-Zip could not extract an archive entry (result {result}).");
            if (Output != null)
            {
                if (_remaining != 0) throw new InvalidDataException("Archive entry did not expand to its declared size.");
                var output = Output;
                Output = null;
                output.Dispose();
                FilesCompleted++;
            }
            return Job.Status;
        }
    }

    private static readonly nint OpenTable = MakeTable(
        (nint)(delegate* unmanaged[Stdcall]<View*, ulong*, ulong*, int>)&OpenProgress,
        (nint)(delegate* unmanaged[Stdcall]<View*, ulong*, ulong*, int>)&OpenProgress);
    private static readonly nint ExtractTable = MakeTable(
        (nint)(delegate* unmanaged[Stdcall]<View*, ulong, int>)&ExtractTotal,
        (nint)(delegate* unmanaged[Stdcall]<View*, ulong*, int>)&ExtractCompleted,
        (nint)(delegate* unmanaged[Stdcall]<View*, uint, nint*, int, int>)&GetExtractStream,
        (nint)(delegate* unmanaged[Stdcall]<View*, int, int>)&PrepareExtraction,
        (nint)(delegate* unmanaged[Stdcall]<View*, int, int>)&CompleteExtraction);
    private static readonly nint ReadPasswordTable = MakeTable(
        (nint)(delegate* unmanaged[Stdcall]<View*, nint*, int>)&GetReadPassword);

    [UnmanagedCallersOnly(CallConvs = [typeof(CallConvStdcall)])]
    private static int OpenProgress(View* self, ulong* files, ulong* bytes) => Target<Job>(self).Status;

    [UnmanagedCallersOnly(CallConvs = [typeof(CallConvStdcall)])]
    private static int ExtractTotal(View* self, ulong total) => Target<ExtractionJob>(self).Job.Status;

    [UnmanagedCallersOnly(CallConvs = [typeof(CallConvStdcall)])]
    private static int ExtractCompleted(View* self, ulong* completed) => Target<ExtractionJob>(self).Job.Status;

    [UnmanagedCallersOnly(CallConvs = [typeof(CallConvStdcall)])]
    private static int PrepareExtraction(View* self, int mode) => Target<ExtractionJob>(self).Job.Status;

    [UnmanagedCallersOnly(CallConvs = [typeof(CallConvStdcall)])]
    private static int GetExtractStream(View* self, uint index, nint* output, int mode)
    {
        *output = 0;
        var extraction = Target<ExtractionJob>(self);
        int status = extraction.Job.Status;
        if (status != 0 || mode != 0) return status;
        try { *output = extraction.Open(index); return 0; }
        catch (Exception error) { return extraction.Job.SaveError(error); }
    }

    [UnmanagedCallersOnly(CallConvs = [typeof(CallConvStdcall)])]
    private static int CompleteExtraction(View* self, int result)
    {
        var extraction = Target<ExtractionJob>(self);
        try { return extraction.Complete(result); }
        catch (Exception error) { return extraction.Job.SaveError(error); }
    }

    [UnmanagedCallersOnly(CallConvs = [typeof(CallConvStdcall)])]
    private static int GetReadPassword(View* self, nint* password)
    {
        *password = 0;
        var job = self->Identity->Vtable == OpenTable ? Target<Job>(self) : Target<ExtractionJob>(self).Job;
        if (job.Status is int status && status != 0) return status;
        try
        {
            if (job.Password == null) throw new InvalidDataException("The archive requires a password.");
            *password = Marshal.StringToBSTR(job.Password);
            return 0;
        }
        catch (Exception error) { return job.SaveError(error); }
    }
}
