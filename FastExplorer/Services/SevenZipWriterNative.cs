using System.IO;
using System.Runtime.ExceptionServices;
using System.Runtime.InteropServices;
using Microsoft.Win32.SafeHandles;

namespace FastExplorer.Services;

// Windows ABI from 7-Zip 26.06: IArchive.h, IProgress.h, IPassword.h and IStream.h.
internal static unsafe partial class SevenZipWriterNative
{
    internal sealed record Item(string Path, string Name, FileAttributes Attributes, long Length, DateTime LastWrite)
    {
        internal bool IsDirectory => (Attributes & FileAttributes.Directory) != 0;
    }

    private const int Abort = unchecked((int)0x80004004);
    private const int NoInterface = unchecked((int)0x80004002);
    private const int Fail = unchecked((int)0x80004005);
    private static readonly Guid Unknown = new("00000000-0000-0000-C000-000000000046");
    private static readonly Guid Zip = new("23170F69-40C1-278A-1000-000110010000");
    private static readonly Guid SevenZip = new("23170F69-40C1-278A-1000-000110070000");

    private static Guid Interface(byte group, byte id) => new(0x23170F69, 0x40C1, 0x278A, 0, 0, 0, group, 0, id, 0, 0);

    // Keep the module loaded for the process lifetime, including between concurrent jobs.
    private static readonly Lazy<nint> Factory = new(() =>
    {
        var path = Path.Combine(AppContext.BaseDirectory, "7-Zip",
            RuntimeInformation.ProcessArchitecture.ToString().ToLowerInvariant(), "7z.dll");
        const uint searchDllDirectoryAndSystem32 = 0x100 | 0x800;
        nint module = LoadLibraryEx(Path.GetFullPath(path), 0, searchDllDirectoryAndSystem32);
        if (module == 0)
            throw new IOException("The bundled 7-Zip library could not be loaded.",
                new System.ComponentModel.Win32Exception(Marshal.GetLastPInvokeError()));
        return NativeLibrary.GetExport(module, "CreateObject");
    });

    [DllImport("kernel32.dll", EntryPoint = "LoadLibraryExW", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern nint LoadLibraryEx(string path, nint reserved, uint flags);

    [DllImport("kernel32.dll", EntryPoint = "CreateFileW", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern SafeFileHandle CreateFile(string path, uint access, uint share, nint securityAttributes,
        uint disposition, uint flags, nint template);

    [DllImport("kernel32.dll", SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool GetFileInformationByHandle(SafeFileHandle handle, out FileInformation information);

    [StructLayout(LayoutKind.Sequential)]
    private struct FileInformation
    {
        internal FileAttributes Attributes;
        internal System.Runtime.InteropServices.ComTypes.FILETIME Creation, Access, Write;
        internal uint Volume, SizeHigh, SizeLow, LinkCount, IndexHigh, IndexLow;
        internal long Size => ((long)SizeHigh << 32) | SizeLow;
        internal long LastWrite => ((long)Write.dwHighDateTime << 32) | (uint)Write.dwLowDateTime;
    }

    private static FileStream OpenInput(Item item)
    {
        const uint openReparsePoint = 0x00200000;
        const uint sequentialScan = 0x08000000;
        const uint genericRead = 0x80000000;
        const uint openExisting = 3;
        string path = item.Path;
        if (path.Length >= 260 && !path.StartsWith(@"\\?\", StringComparison.Ordinal))
            path = path.StartsWith(@"\\", StringComparison.Ordinal) ? @"\\?\UNC\" + path[2..] : @"\\?\" + path;
        var handle = CreateFile(path, genericRead, (uint)FileShare.Read, 0, openExisting,
            openReparsePoint | sequentialScan, 0);
        try
        {
            if (handle.IsInvalid || !GetFileInformationByHandle(handle, out var info))
            {
                var cause = new System.ComponentModel.Win32Exception(Marshal.GetLastPInvokeError());
                throw new IOException($"{item.Path}: {cause.Message}", cause);
            }
            if ((info.Attributes & (FileAttributes.ReparsePoint | FileAttributes.Directory)) != 0 ||
                info.Size != item.Length || info.LastWrite != item.LastWrite.ToFileTimeUtc())
                throw new IOException($"The source file changed during archive creation: {item.Path}");
            return new FileStream(handle, FileAccess.Read);
        }
        catch
        {
            handle.Dispose();
            throw;
        }
    }

    internal static bool IsAvailable()
    {
        try { _ = Factory.Value; return true; }
        catch (IOException) { return false; }
        catch (EntryPointNotFoundException) { return false; }
    }

    internal static void WriteZip(Item[] items, Stream output, uint level, uint threads, string? password,
        ArchiveCompressionProgress? progress, CancellationToken token) =>
        Write(items, output, Zip, level, threads, level == 0 ? "Copy" : "Deflate", false, password, progress, token);

    internal static void WriteSevenZip(Item[] items, Stream output, uint level, uint threads, string method, bool solid,
        string? password, ArchiveCompressionProgress? progress, CancellationToken token) =>
        Write(items, output, SevenZip, level, threads, method, solid, password, progress, token);

    private static void Write(Item[] items, Stream output, Guid cls, uint level, uint threads, string method, bool solid,
        string? password, ArchiveCompressionProgress? progress, CancellationToken token)
    {
        var state = new Job(items, password, progress, token);
        Guid iid = Interface(6, 0xA0);
        nint archive = 0;
        var create = (delegate* unmanaged[Stdcall]<Guid*, Guid*, nint*, int>)Factory.Value;
        Check(create(&cls, &iid, &archive));
        nint callback = 0, stream = 0;
        try
        {
            SetProperties(archive, cls == SevenZip, level, threads, method, solid, password != null);
            callback = Create(state, UpdateTable, PasswordTable);
            stream = Create(new ArchiveStream(state, output, null, 0), OutputTable);
            var update = (delegate* unmanaged[Stdcall]<nint, nint, uint, nint, int>)Table(archive)[3];
            int result = update(archive, stream, (uint)items.Length, callback);
            token.ThrowIfCancellationRequested();
            state.Error?.Throw();
            Check(result);
        }
        finally
        {
            ReleaseNative(archive);
            if (callback != 0) ReleaseNative(callback);
            if (stream != 0) ReleaseNative(stream);
        }
        state.Error?.Throw();
    }

    // The largest union member is a pointer and a count (16 bytes on Win64, 8 on Win32).
    [StructLayout(LayoutKind.Sequential)]
    private struct CountedPointer { public uint Count; public nint Pointer; }

    [StructLayout(LayoutKind.Explicit)]
    private struct Variant
    {
        [FieldOffset(0)] internal ushort Type;
        [FieldOffset(8)] internal ulong Integer;
        [FieldOffset(8)] internal nint Text;
        [FieldOffset(8)] private CountedPointer _array;
        internal static Variant String(string value) => new() { Type = 8, Text = Marshal.StringToBSTR(value) };
        internal static Variant UInt32(uint value) => new() { Type = 19, Integer = value };
        internal static Variant Boolean(bool value) => new() { Type = 11, Integer = value ? ushort.MaxValue : 0UL };
    }

    private static void SetProperties(nint archive, bool sevenZip, uint level, uint threads, string method,
        bool solid, bool encrypted)
    {
        Guid iid = Interface(6, 3);
        nint properties = 0;
        var query = (delegate* unmanaged[Stdcall]<nint, Guid*, nint*, int>)Table(archive)[0];
        Check(query(archive, &iid, &properties));
        Variant* values = stackalloc Variant[5];
        new Span<Variant>(values, 5).Clear();
        try
        {
            values[0] = Variant.UInt32(level);
            values[1] = Variant.String(method);
            values[2] = Variant.UInt32(threads);
            values[3] = Variant.Boolean(!sevenZip || solid);
            if (encrypted) values[4] = sevenZip ? Variant.Boolean(true) : Variant.String("AES256");
            fixed (char* x = "x", methodName = sevenZip ? "0" : "m", mt = "mt",
                formatOption = sevenZip ? "s" : "cu", encryption = sevenZip ? "he" : "em")
            {
                char** names = stackalloc char*[] { x, methodName, mt, formatOption, encryption };
                var set = (delegate* unmanaged[Stdcall]<nint, char**, Variant*, uint, int>)Table(properties)[3];
                Check(set(properties, names, values, encrypted ? 5u : 4u));
            }
        }
        finally
        {
            Marshal.FreeBSTR(values[1].Text);
            if (values[4].Type == 8) Marshal.FreeBSTR(values[4].Text);
            ReleaseNative(properties);
        }
    }

    private static void Check(int hr)
    {
        if (hr == 0) return;
        if (hr < 0)
        {
            // Native failures have no reliable COM error info. Avoid any stale thread-local IErrorInfo.
            var cause = Marshal.GetExceptionForHR(hr, new nint(-1));
            throw new IOException($"7-Zip failed (0x{hr:X8}). {cause?.Message}", cause);
        }
        throw new IOException($"7-Zip returned an unexpected result (0x{hr:X8}).");
    }

    private sealed class Job(Item[] items, string? password, ArchiveCompressionProgress? progress, CancellationToken token)
    {
        internal readonly Item[] Items = items;
        internal readonly string? Password = password;
        internal readonly ArchiveCompressionProgress? Progress = progress;
        internal readonly ArchiveCompressionProgress? DirectoryProgress = progress != null && items.All(item => item.IsDirectory)
            ? progress : null;
        internal ExceptionDispatchInfo? Error;

        internal int Status => token.IsCancellationRequested ? Abort : Volatile.Read(ref Error) == null ? 0 : Fail;

        internal int SaveError(Exception error)
        {
            Interlocked.CompareExchange(ref Error, ExceptionDispatchInfo.Capture(error), null);
            return error.HResult < 0 ? error.HResult : Fail;
        }
    }

    private sealed class ArchiveStream(Job job, Stream stream, Item? item, uint index, Action<int>? writing = null)
    {
        internal readonly Job Job = job;
        internal readonly Stream Stream = stream;
        internal readonly Action<int>? Writing = writing;
        internal long Position;
        internal long ReadThrough;

        internal void CloseInput()
        {
            if (item == null) return; // The caller owns the output stream.
            bool fullyRead = ReadThrough == item.Length;
            try
            {
                if (Job.Status == 0 && !fullyRead)
                    Job.SaveError(new IOException($"The source file was not read completely: {item.Path}"));
                Stream.Dispose();
            }
            catch (Exception error) { Job.SaveError(error); }
            finally { Job.Progress?.Closed(index, fullyRead); }
        }
    }

    // All interfaces on an object share a canonical IUnknown and a single refcount.
    [StructLayout(LayoutKind.Sequential)]
    private struct View
    {
        internal nint Vtable;
        internal View* Identity;
        internal nint Handle;
        internal int References;
    }

    private static nint Create(object target, nint primary, nint secondary = 0)
    {
        var handle = GCHandle.Alloc(target);
        var views = (View*)NativeMemory.AllocZeroed(secondary == 0 ? 1u : 2u, (nuint)sizeof(View));
        if (views == null)
        {
            handle.Free();
            throw new OutOfMemoryException();
        }
        views[0] = new() { Vtable = primary, Identity = views, Handle = GCHandle.ToIntPtr(handle), References = 1 };
        if (secondary != 0) views[1] = new() { Vtable = secondary, Identity = views };
        return (nint)views;
    }

    private static T Target<T>(View* self) where T : class => (T)GCHandle.FromIntPtr(self->Identity->Handle).Target!;
    private static nint* Table(nint obj) => *(nint**)obj;
    private static void ReleaseNative(nint obj) => ((delegate* unmanaged[Stdcall]<nint, uint>)Table(obj)[2])(obj);

    private static readonly Guid ProgressId = Interface(0, 5);
    private static readonly Guid UpdateId = Interface(6, 0x80);
    private static readonly Guid PasswordId = Interface(5, 0x11);
    private static readonly Guid SequentialInId = Interface(3, 1);
    private static readonly Guid SequentialOutId = Interface(3, 2);
    private static readonly Guid InId = Interface(3, 3);
    private static readonly Guid OutId = Interface(3, 4);

    [UnmanagedCallersOnly(CallConvs = [typeof(System.Runtime.CompilerServices.CallConvStdcall)])]
    private static int Query(View* self, Guid* iid, View** value)
    {
        var owner = self->Identity;
        View* result = null;
        if (*iid == Unknown) result = owner;
        else if (owner->Vtable == UpdateTable)
        {
            if (*iid == ProgressId || *iid == UpdateId) result = owner;
            else if (*iid == PasswordId) result = owner + 1;
        }
        else if (owner->Vtable == OpenTable)
        {
            if (*iid == OpenId) result = owner;
            else if (*iid == ReadPasswordId) result = owner + 1;
        }
        else if (owner->Vtable == ExtractTable)
        {
            if (*iid == ProgressId || *iid == ExtractId) result = owner;
            else if (*iid == ReadPasswordId) result = owner + 1;
        }
        else if (owner->Vtable == InputTable && (*iid == SequentialInId || *iid == InId)) result = owner;
        else if (owner->Vtable == OutputTable && (*iid == SequentialOutId || *iid == OutId)) result = owner;
        *value = result;
        if (result == null) return NoInterface;
        Interlocked.Increment(ref owner->References);
        return 0;
    }

    [UnmanagedCallersOnly(CallConvs = [typeof(System.Runtime.CompilerServices.CallConvStdcall)])]
    private static uint AddRef(View* self) => (uint)Interlocked.Increment(ref self->Identity->References);

    [UnmanagedCallersOnly(CallConvs = [typeof(System.Runtime.CompilerServices.CallConvStdcall)])]
    private static uint Release(View* self)
    {
        var owner = self->Identity;
        int remaining = Interlocked.Decrement(ref owner->References);
        if (remaining != 0) return (uint)remaining;
        var handle = GCHandle.FromIntPtr(owner->Handle);
        try { if (handle.Target is ArchiveStream stream) stream.CloseInput(); }
        finally
        {
            handle.Free();
            NativeMemory.Free(owner);
        }
        return 0;
    }

    private static nint MakeTable(params nint[] methods)
    {
        nint* table = (nint*)NativeMemory.Alloc((nuint)(methods.Length + 3), (nuint)sizeof(nint));
        if (table == null) throw new OutOfMemoryException();
        table[0] = (nint)(delegate* unmanaged[Stdcall]<View*, Guid*, View**, int>)&Query;
        table[1] = (nint)(delegate* unmanaged[Stdcall]<View*, uint>)&AddRef;
        table[2] = (nint)(delegate* unmanaged[Stdcall]<View*, uint>)&Release;
        methods.AsSpan().CopyTo(new Span<nint>(table + 3, methods.Length));
        return (nint)table;
    }

    private static readonly nint UpdateTable = MakeTable(
        (nint)(delegate* unmanaged[Stdcall]<View*, ulong, int>)&SetTotal,
        (nint)(delegate* unmanaged[Stdcall]<View*, ulong*, int>)&SetCompleted,
        (nint)(delegate* unmanaged[Stdcall]<View*, uint, int*, int*, uint*, int>)&GetUpdateItemInfo,
        (nint)(delegate* unmanaged[Stdcall]<View*, uint, uint, Variant*, int>)&GetProperty,
        (nint)(delegate* unmanaged[Stdcall]<View*, uint, nint*, int>)&GetStream,
        (nint)(delegate* unmanaged[Stdcall]<View*, int, int>)&SetOperationResult);
    private static readonly nint PasswordTable = MakeTable(
        (nint)(delegate* unmanaged[Stdcall]<View*, int*, nint*, int>)&GetPassword);
    private static readonly nint InputTable = MakeTable(
        (nint)(delegate* unmanaged[Stdcall]<View*, void*, uint, uint*, int>)&Read,
        (nint)(delegate* unmanaged[Stdcall]<View*, long, uint, ulong*, int>)&Seek);
    private static readonly nint OutputTable = MakeTable(
        (nint)(delegate* unmanaged[Stdcall]<View*, void*, uint, uint*, int>)&Write,
        (nint)(delegate* unmanaged[Stdcall]<View*, long, uint, ulong*, int>)&Seek,
        (nint)(delegate* unmanaged[Stdcall]<View*, ulong, int>)&SetSize);

    // ZIP work includes header costs. Use these counters for folder-only jobs.
    [UnmanagedCallersOnly(CallConvs = [typeof(System.Runtime.CompilerServices.CallConvStdcall)])]
    private static int SetTotal(View* self, ulong total)
    {
        var job = Target<Job>(self);
        job.DirectoryProgress?.SetDirectoryWorkTotal(total);
        return job.Status;
    }

    [UnmanagedCallersOnly(CallConvs = [typeof(System.Runtime.CompilerServices.CallConvStdcall)])]
    private static int SetCompleted(View* self, ulong* completed)
    {
        var job = Target<Job>(self);
        if (completed != null) job.DirectoryProgress?.SetDirectoryWorkCompleted(*completed);
        return job.Status;
    }

    [UnmanagedCallersOnly(CallConvs = [typeof(System.Runtime.CompilerServices.CallConvStdcall)])]
    private static int GetUpdateItemInfo(View* self, uint index, int* data, int* properties, uint* archiveIndex)
    {
        if (data != null) *data = 1;
        if (properties != null) *properties = 1;
        if (archiveIndex != null) *archiveIndex = uint.MaxValue;
        return Target<Job>(self).Status;
    }

    [UnmanagedCallersOnly(CallConvs = [typeof(System.Runtime.CompilerServices.CallConvStdcall)])]
    private static int GetProperty(View* self, uint index, uint property, Variant* value)
    {
        *value = default;
        var job = Target<Job>(self);
        if (job.Status is int status && status != 0) return status;
        try
        {
            var item = job.Items[index];
            *value = property switch
            {
                3 => Variant.String(item.Name), // kpidPath
                6 => Variant.Boolean(item.IsDirectory), // kpidIsDir
                7 when !item.IsDirectory => new() { Type = 21, Integer = (ulong)item.Length }, // kpidSize / VT_UI8
                9 => Variant.UInt32((uint)item.Attributes), // kpidAttrib
                12 => new() { Type = 64, Integer = (ulong)item.LastWrite.ToFileTimeUtc() }, // kpidMTime / VT_FILETIME
                _ => default
            };
            return 0;
        }
        catch (Exception error) { return job.SaveError(error); }
    }

    [UnmanagedCallersOnly(CallConvs = [typeof(System.Runtime.CompilerServices.CallConvStdcall)])]
    private static int GetStream(View* self, uint index, nint* output)
    {
        *output = 0;
        var job = Target<Job>(self);
        if (job.Status is int status && status != 0) return status;
        FileStream? file = null;
        try
        {
            var item = job.Items[index];
            if (item.IsDirectory) return 0;
            file = OpenInput(item);
            job.Progress?.Opened(index, item.Name);
            *output = Create(new ArchiveStream(job, file, item, index), InputTable);
            file = null;
            return 0;
        }
        catch (Exception error) { return job.SaveError(error); }
        finally
        {
            try { file?.Dispose(); }
            catch (Exception error) { job.SaveError(error); }
        }
    }

    [UnmanagedCallersOnly(CallConvs = [typeof(System.Runtime.CompilerServices.CallConvStdcall)])]
    private static int SetOperationResult(View* self, int result)
    {
        var job = Target<Job>(self);
        return result == 0 ? job.Status : job.SaveError(new IOException($"7-Zip item error ({result})."));
    }

    [UnmanagedCallersOnly(CallConvs = [typeof(System.Runtime.CompilerServices.CallConvStdcall)])]
    private static int GetPassword(View* self, int* defined, nint* password)
    {
        *defined = 0;
        *password = 0;
        var job = Target<Job>(self);
        if (job.Status is int status && status != 0) return status;
        try
        {
            if (job.Password != null)
            {
                *password = Marshal.StringToBSTR(job.Password);
                *defined = 1;
            }
            return 0;
        }
        catch (Exception error) { return job.SaveError(error); }
    }

    [UnmanagedCallersOnly(CallConvs = [typeof(System.Runtime.CompilerServices.CallConvStdcall)])]
    private static int Read(View* self, void* data, uint size, uint* processed)
    {
        if (processed != null) *processed = 0;
        var input = Target<ArchiveStream>(self);
        if (input.Job.Status is int status && status != 0) return status;
        try
        {
            // Bound a single read so cancellation is checked again between blocks.
            int count = input.Stream.Read(new Span<byte>(data, (int)Math.Min(size, 256 * 1024u)));
            long start = input.Position;
            input.Position += count;
            if (start <= input.ReadThrough && input.Position > input.ReadThrough)
            {
                input.Job.Progress?.Read(input.Position - input.ReadThrough);
                input.ReadThrough = input.Position;
            }
            if (processed != null) *processed = (uint)count;
            return 0;
        }
        catch (Exception error) { return input.Job.SaveError(error); }
    }

    [UnmanagedCallersOnly(CallConvs = [typeof(System.Runtime.CompilerServices.CallConvStdcall)])]
    private static int Write(View* self, void* data, uint size, uint* processed)
    {
        if (processed != null) *processed = 0;
        var output = Target<ArchiveStream>(self);
        if (output.Job.Status is int status && status != 0) return status;
        try
        {
            int count = (int)Math.Min(size, 256 * 1024u);
            output.Writing?.Invoke(count);
            output.Stream.Write(new ReadOnlySpan<byte>(data, count));
            if (processed != null) *processed = (uint)count;
            return 0;
        }
        catch (Exception error) { return output.Job.SaveError(error); }
    }

    [UnmanagedCallersOnly(CallConvs = [typeof(System.Runtime.CompilerServices.CallConvStdcall)])]
    private static int Seek(View* self, long offset, uint origin, ulong* position)
    {
        var stream = Target<ArchiveStream>(self);
        if (stream.Job.Status is int status && status != 0) return status;
        try
        {
            stream.Position = stream.Stream.Seek(offset, (SeekOrigin)origin);
            if (position != null) *position = (ulong)stream.Position;
            return 0;
        }
        catch (Exception error) { return stream.Job.SaveError(error); }
    }

    [UnmanagedCallersOnly(CallConvs = [typeof(System.Runtime.CompilerServices.CallConvStdcall)])]
    private static int SetSize(View* self, ulong size)
    {
        var stream = Target<ArchiveStream>(self);
        if (stream.Job.Status is int status && status != 0) return status;
        try { stream.Stream.SetLength(checked((long)size)); return 0; }
        catch (Exception error) { return stream.Job.SaveError(error); }
    }
}
