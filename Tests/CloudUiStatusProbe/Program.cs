using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text.Json;
using Microsoft.Win32.SafeHandles;

// Only public Shell/Property System APIs. No file streams, mutation or binary-format parser.
internal static class Program
{
    [StructLayout(LayoutKind.Sequential)] private struct Key { public Guid Id; public uint Pid; }
    private static readonly Guid StoreIid = new("886D8EEB-8CF2-4446-8D02-CDBA1DBDCF99");
    private static readonly Guid PersistIid = new("E318AD57-0AA0-450F-ACA5-6FAB7103D917");
    private static readonly Key UiKey = new() { Id = new("E77E90DF-6271-4F5B-834F-2DD1F245DDA4"), Pid = 2 };
    private static readonly List<object> Rows = new();
    private static bool _validateBlob;
    private static readonly Dictionary<string, byte[]> RawUi = new(StringComparer.Ordinal);
    [UnmanagedFunctionPointer(CallingConvention.StdCall)] private delegate int PropertyCall(IntPtr self, ref Key key, IntPtr value);
    [UnmanagedFunctionPointer(CallingConvention.StdCall)] private delegate int DetailsCall(IntPtr self, IntPtr child, ref Key key, IntPtr value);
    [UnmanagedFunctionPointer(CallingConvention.StdCall)] private delegate int CountCall(IntPtr self, out uint count);
    [UnmanagedFunctionPointer(CallingConvention.StdCall)] private delegate int AtCall(IntPtr self, uint index, out Key key);
    [UnmanagedFunctionPointer(CallingConvention.StdCall)] private delegate int SerializeCall(IntPtr self, out IntPtr bytes, out uint length);
    [UnmanagedFunctionPointer(CallingConvention.StdCall)] private delegate int LoadCall(IntPtr self, IntPtr bytes, uint length);
    [UnmanagedFunctionPointer(CallingConvention.StdCall)] private delegate int StreamSeek(IntPtr self, long offset, uint origin, out ulong position);
    [UnmanagedFunctionPointer(CallingConvention.StdCall)] private delegate int StreamRead(IntPtr self, IntPtr buffer, uint count, out uint read);
    [UnmanagedFunctionPointer(CallingConvention.StdCall, CharSet = CharSet.Unicode)] private delegate int NamedValue(IntPtr self, string name, IntPtr value);
    [UnmanagedFunctionPointer(CallingConvention.StdCall)] private delegate int GetFolder(IntPtr self, ref Guid iid, out IntPtr folder);
    [UnmanagedFunctionPointer(CallingConvention.StdCall, CharSet = CharSet.Unicode)] private delegate int ParseName(IntPtr self, IntPtr window, IntPtr context, string name, out uint eaten, out IntPtr child, ref uint attributes);
    [DllImport("ole32.dll")] private static extern int OleInitialize(IntPtr reserved);
    [DllImport("ole32.dll")] private static extern void OleUninitialize();
    [DllImport("ole32.dll")] private static extern int PropVariantClear(IntPtr value);
    [DllImport("oleaut32.dll")] private static extern int VariantClear(IntPtr value);
    [DllImport("shell32.dll", CharSet = CharSet.Unicode)] private static extern int SHCreateItemFromParsingName(string path, IntPtr context, ref Guid iid, out IntPtr item);
    [DllImport("shell32.dll", CharSet = CharSet.Unicode)] private static extern int SHParseDisplayName(string path, IntPtr context, out IntPtr pidl, uint mask, out uint attributes);
    [DllImport("shell32.dll")] private static extern int SHBindToParent(IntPtr pidl, ref Guid iid, out IntPtr folder, out IntPtr child);
    [DllImport("propsys.dll")] private static extern int PSCreateMemoryPropertyStore(ref Guid iid, out IntPtr store);
    [DllImport("propsys.dll")] private static extern int PSGetNameFromPropertyKey(ref Key key, out IntPtr name);
    [DllImport("propsys.dll", CharSet = CharSet.Unicode)] private static extern int PSGetPropertyKeyFromName(string name, out Key key);
    [DllImport("propsys.dll")] private static extern int PSGetPropertyFromPropertyStorage(IntPtr bytes, uint length, ref Key key, IntPtr value);
    [DllImport("propsys.dll", CharSet = CharSet.Unicode)] private static extern int PSGetNamedPropertyFromPropertyStorage(IntPtr bytes, uint length, string name, IntPtr value);
    [DllImport("kernel32.dll")] private static extern IntPtr GetCurrentProcess();
    [DllImport("advapi32.dll", SetLastError = true)] private static extern bool OpenProcessToken(IntPtr process, uint access, out SafeFileHandle token);
    [DllImport("advapi32.dll")] private static extern bool GetTokenInformation(SafeFileHandle token, int info, out int value, uint length, out uint returned);
    private static T Method<T>(IntPtr obj, int slot) where T : Delegate => Marshal.GetDelegateForFunctionPointer<T>(Marshal.ReadIntPtr(Marshal.ReadIntPtr(obj), slot * IntPtr.Size));
    private static string Hr(int hr) => $"0x{unchecked((uint)hr):X8}";
    private static IntPtr Buffer() { var p = Marshal.AllocHGlobal(24); for (int i = 0; i < 24; i++) Marshal.WriteByte(p, i, 0); return p; }
    private static byte[] Bytes(IntPtr p, uint length)
    { if (length > 1024 * 1024 || p == IntPtr.Zero && length != 0) throw new InvalidDataException("Invalid metadata size"); var bytes = new byte[length]; if (length != 0) Marshal.Copy(p, bytes, 0, bytes.Length); return bytes; }
    private static object? Value(IntPtr p)
    {
        ushort type = (ushort)Marshal.ReadInt16(p);
        return type switch
        {
            0 or 1 => null,
            19 => unchecked((uint)Marshal.ReadInt32(p, 8)),
            3 => Marshal.ReadInt32(p, 8),
            11 => Marshal.ReadInt16(p, 8) != 0,
            31 => Marshal.PtrToStringUni(Marshal.ReadIntPtr(p, 8)),
            8 => Marshal.ReadIntPtr(p, 8) == IntPtr.Zero ? null : Marshal.PtrToStringBSTR(Marshal.ReadIntPtr(p, 8)),
            65 or 0x1011 => BlobSummary(p),
            0x101F => StringVector(p),
            _ => "opaque; not parsed"
        };
    }
    private static string?[] StringVector(IntPtr p)
    {
        int count = Marshal.ReadInt32(p, 8); var data = Marshal.ReadIntPtr(p, IntPtr.Size == 8 ? 16 : 12);
        if (count < 0 || count > 128 || count > 0 && data == IntPtr.Zero) throw new InvalidDataException("Invalid string vector");
        return Enumerable.Range(0, count).Select(i => Marshal.PtrToStringUni(Marshal.ReadIntPtr(data, i * IntPtr.Size))).ToArray();
    }
    private static object BlobSummary(IntPtr p)
    {
        uint size = unchecked((uint)Marshal.ReadInt32(p, 8));
        var bytes = Bytes(Marshal.ReadIntPtr(p, IntPtr.Size == 8 ? 16 : 12), size);
        return new { size, sha256 = Convert.ToHexString(SHA256.HashData(bytes)), provenance = "unverified; not loaded as serialized storage" };
    }
    private static void ValidateBlob(IntPtr value, string source, int depth = 0)
    {
        if (depth > 3) return;
        uint length = unchecked((uint)Marshal.ReadInt32(value, 8));
        IntPtr bytes = Marshal.ReadIntPtr(value, IntPtr.Size == 8 ? 16 : 12);
        var original = Bytes(bytes, length);
        var iid = StoreIid; int hr = PSCreateMemoryPropertyStore(ref iid, out var store);
        IntPtr persist = IntPtr.Zero, roundtrip = IntPtr.Zero;
        try
        {
            if (hr < 0) return;
            iid = PersistIid; hr = Marshal.QueryInterface(store, in iid, out persist);
            if (hr < 0) return;
            // Opt-in compatibility experiment: only Microsoft's parser receives the opaque bytes.
            // No properties are read until an exact GetPropertyStorage roundtrip proves acceptance.
            hr = Method<LoadCall>(persist, 4)(persist, bytes, length);
            Rows.Add(new { kind = "SetPropertyStorage.compatibility-check", source, hresult = Hr(hr), length,
                contract = "UIStatus producer provenance is not documented; experimental, not production approval" });
            if (hr < 0) return;
            hr = Method<SerializeCall>(persist, 5)(persist, out roundtrip, out uint returned);
            bool identical = hr >= 0 && returned <= 1024 * 1024 && original.AsSpan().SequenceEqual(Bytes(roundtrip, returned));
            Rows.Add(new { kind = "UIStatus.exact-roundtrip", source, hresult = Hr(hr), returned, identical });
            if (identical) ReadStore(store, source + "/validated-byte-roundtrip", depth);
        }
        finally
        {
            if (roundtrip != IntPtr.Zero) Marshal.FreeCoTaskMem(roundtrip);
            if (persist != IntPtr.Zero) Marshal.Release(persist);
            if (store != IntPtr.Zero) Marshal.Release(store);
        }
    }
    private static string Name(Key key)
    {
        IntPtr text = IntPtr.Zero;
        try { return PSGetNameFromPropertyKey(ref key, out text) >= 0 && text != IntPtr.Zero ? Marshal.PtrToStringUni(text)! : $"{{{key.Id}}}:{key.Pid}"; }
        finally { if (text != IntPtr.Zero) Marshal.FreeCoTaskMem(text); }
    }
    private static void ReadStore(IntPtr unknown, string source, int depth = 0)
    {
        if (depth > 3) return;
        var iid = StoreIid; int hr = Marshal.QueryInterface(unknown, in iid, out var store);
        Rows.Add(new { kind = "QueryInterface.IPropertyStore", source, hresult = Hr(hr) });
        if (hr < 0) return;
        try
        {
            hr = Method<CountCall>(store, 3)(store, out uint count);
            Rows.Add(new { kind = "IPropertyStore.GetCount", source, hresult = Hr(hr), count });
            if (hr < 0 || count > 128) return;
            for (uint i = 0; i < count; i++)
            {
                hr = Method<AtCall>(store, 4)(store, i, out var key); if (hr < 0) continue;
                var p = Buffer();
                try
                {
                    hr = Method<PropertyCall>(store, 5)(store, ref key, p);
                    Rows.Add(new { kind = "IPropertyStore.GetValue", source, property = Name(key), hresult = Hr(hr), type = (ushort)Marshal.ReadInt16(p), value = hr >= 0 ? Value(p) : null });
                    if (hr >= 0 && _validateBlob && Name(key) == "System.StorageProviderCustomStates" && Marshal.ReadInt16(p) is 65 or 0x1011)
                        ValidateBlob(p, source + "/" + Name(key), depth + 1);
                    if (hr >= 0 && Marshal.ReadInt16(p) == 13 && Marshal.ReadIntPtr(p, 8) != IntPtr.Zero)
                        ReadStore(Marshal.ReadIntPtr(p, 8), source + "/" + Name(key), depth + 1);
                }
                finally { PropVariantClear(p); Marshal.FreeHGlobal(p); }
            }
            Serialize(store, source);
        }
        finally { Marshal.Release(store); }
    }
    private static void Serialize(IntPtr store, string source)
    {
        var iid = PersistIid; int hr = Marshal.QueryInterface(store, in iid, out var persist);
        Rows.Add(new { kind = "QueryInterface.IPersistSerializedPropStorage", source, hresult = Hr(hr) });
        if (hr < 0) return;
        IntPtr serialized = IntPtr.Zero;
        try
        {
            hr = Method<SerializeCall>(persist, 5)(persist, out serialized, out uint length);
            Rows.Add(new { kind = "GetPropertyStorage", source, hresult = Hr(hr), length });
            if (hr < 0 || length > 1024 * 1024) return;
            // Provenance is established by GetPropertyStorage, never by inspecting bytes.
            foreach (string name in new[] { "System.PropList.StatusIcons", "System.PropList.StatusIconsDisplayFlag", "System.StorageProviderState", "System.StorageProviderCustomStates", "System.StorageProviderSharingStatus", "System.StorageProviderShareStatuses" })
            {
                var p = Buffer();
                try
                {
                    hr = PSGetNamedPropertyFromPropertyStorage(serialized, length, name, p);
                    Rows.Add(new { kind = "PSGetNamedPropertyFromPropertyStorage", source, property = name, hresult = Hr(hr), type = (ushort)Marshal.ReadInt16(p), value = hr >= 0 ? Value(p) : null });
                }
                finally { PropVariantClear(p); Marshal.FreeHGlobal(p); }
                if (PSGetPropertyKeyFromName(name, out var key) < 0) continue;
                p = Buffer();
                try
                {
                    hr = PSGetPropertyFromPropertyStorage(serialized, length, ref key, p);
                    Rows.Add(new { kind = "PSGetPropertyFromPropertyStorage", source, property = name, hresult = Hr(hr), type = (ushort)Marshal.ReadInt16(p), value = hr >= 0 ? Value(p) : null });
                }
                finally { PropVariantClear(p); Marshal.FreeHGlobal(p); }
            }
            var storeIid = StoreIid; hr = PSCreateMemoryPropertyStore(ref storeIid, out var copy);
            try
            {
                if (hr < 0) { Rows.Add(new { kind = "PSCreateMemoryPropertyStore", source, hresult = Hr(hr) }); return; }
                var persistIid = PersistIid; hr = Marshal.QueryInterface(copy, in persistIid, out var copyPersist);
                try
                {
                    if (hr >= 0) hr = Method<LoadCall>(copyPersist, 4)(copyPersist, serialized, length);
                    Rows.Add(new { kind = "SetPropertyStorage.official-buffer", source, hresult = Hr(hr) });
                }
                finally { if (copyPersist != IntPtr.Zero) Marshal.Release(copyPersist); }
            }
            finally { if (copy != IntPtr.Zero) Marshal.Release(copy); }
        }
        finally { if (serialized != IntPtr.Zero) Marshal.FreeCoTaskMem(serialized); Marshal.Release(persist); }
    }
    private static void Query(string path, string route, Func<IntPtr, int> call, bool variant)
    {
        var p = Buffer(); var timer = Stopwatch.StartNew();
        try
        {
            int hr = call(p); timer.Stop(); ushort type = (ushort)Marshal.ReadInt16(p);
            Rows.Add(new { kind = "UIStatus", path, route, hresult = Hr(hr), type, value = hr >= 0 ? Value(p) : null, milliseconds = timer.Elapsed.TotalMilliseconds });
            if (hr >= 0 && type == 65) RawUi[path] = Bytes(Marshal.ReadIntPtr(p, IntPtr.Size == 8 ? 16 : 12), unchecked((uint)Marshal.ReadInt32(p, 8)));
            if (hr >= 0 && type == 65 && _validateBlob) ValidateBlob(p, path + "/" + route);
            if (hr >= 0 && type == 13 && Marshal.ReadIntPtr(p, 8) != IntPtr.Zero)
            {
                var unknown = Marshal.ReadIntPtr(p, 8); ReadStore(unknown, path + "/" + route);
                var persistId = PersistIid; int qi = Marshal.QueryInterface(unknown, in persistId, out var persist);
                Rows.Add(new { kind = "VT_UNKNOWN.QueryInterface.IPersistSerializedPropStorage", path, hresult = Hr(qi) });
                if (persist != IntPtr.Zero) Marshal.Release(persist);
                ReadMetadataStream(unknown, path);
            }
        }
        finally { if (variant) VariantClear(p); else PropVariantClear(p); Marshal.FreeHGlobal(p); }
    }
    private static void ReadMetadataStream(IntPtr unknown, string path)
    {
        // PropVariantToVariant documents VT_BLOB -> VT_UNKNOWN containing IStream.
        var iid = new Guid("0000000C-0000-0000-C000-000000000046");
        int hr = Marshal.QueryInterface(unknown, in iid, out var stream);
        Rows.Add(new { kind = "VT_UNKNOWN.QueryInterface.IStream", path, hresult = Hr(hr) });
        if (hr < 0) return;
        IntPtr buffer = IntPtr.Zero; ulong start = 0; bool restore = false;
        try
        {
            Marshal.ThrowExceptionForHR(Method<StreamSeek>(stream, 5)(stream, 0, 1, out start)); restore = true;
            Marshal.ThrowExceptionForHR(Method<StreamSeek>(stream, 5)(stream, 0, 2, out ulong size));
            if (size > 1024 * 1024) throw new InvalidDataException("Oversized UI metadata stream");
            Marshal.ThrowExceptionForHR(Method<StreamSeek>(stream, 5)(stream, 0, 0, out _));
            buffer = Marshal.AllocHGlobal((int)size);
            hr = Method<StreamRead>(stream, 3)(stream, buffer, (uint)size, out uint read);
            var bytes = Bytes(buffer, read);
            Rows.Add(new { kind = "UIStatus.metadata-IStream", path, hresult = Hr(hr), size, read,
                sha256 = Convert.ToHexString(SHA256.HashData(bytes)), matchesGetProperty = RawUi.TryGetValue(path, out var original) ? original.AsSpan().SequenceEqual(bytes) : (bool?)null });
        }
        finally { if (restore) Method<StreamSeek>(stream, 5)(stream, (long)start, 0, out _); if (buffer != IntPtr.Zero) Marshal.FreeHGlobal(buffer); Marshal.Release(stream); }
    }
    [STAThread]
    private static int Main(string[] args)
    {
        int initialized = OleInitialize(IntPtr.Zero); if (initialized < 0) return 1;
        try
        {
            if (args.Length == 0) throw new ArgumentException("Specify absolute sample paths, --render [paths], --self-test, or --view [folder].");
            if (args[0] == "--view") { ShellViewWindow.Run(args[1], args.Skip(2).ToArray()); return 0; }
            if (args.SequenceEqual(["--self-test"])) { SelfTest(); return 0; }
            _validateBlob = args.Contains("--validate-public-roundtrip") || args.Contains("--render");
            bool? container = null;
            if (OpenProcessToken(GetCurrentProcess(), 8, out var token)) using (token)
                if (GetTokenInformation(token, 29, out int value, 4, out _)) container = value != 0;
            foreach (string path in args.Where(a => a != "--validate-public-roundtrip" && a != "--render"))
            {
                if (!Path.IsPathFullyQualified(path)) throw new ArgumentException("Absolute paths required");
                IntPtr item = IntPtr.Zero, pidl = IntPtr.Zero, parent = IntPtr.Zero;
                try
                {
                    var iid = new Guid("7E9FB0D3-919F-4307-AB2E-9B1860310C93");
                    int itemHr = SHCreateItemFromParsingName(path, IntPtr.Zero, ref iid, out item);
                    var key = UiKey;
                    Query(path, "IShellItem2.GetProperty", p => itemHr < 0 ? itemHr : Method<PropertyCall>(item, 13)(item, ref key, p), false);
                    int parentHr = SHParseDisplayName(path, IntPtr.Zero, out pidl, 0, out _); IntPtr child = IntPtr.Zero;
                    if (parentHr >= 0) { iid = new("93F2F68C-1D1B-11D3-A30E-00C04F79ABD1"); parentHr = SHBindToParent(pidl, ref iid, out parent, out child); }
                    Query(path, "IShellFolder2.GetDetailsEx", p => parentHr < 0 ? parentHr : Method<DetailsCall>(parent, 17)(parent, child, ref key, p), true);
                }
                finally { if (item != IntPtr.Zero) Marshal.Release(item); if (parent != IntPtr.Zero) Marshal.Release(parent); if (pidl != IntPtr.Zero) Marshal.FreeCoTaskMem(pidl); }
            }
            if (args.Contains("--render")) BadgePreview.Render(JsonSerializer.SerializeToElement(Rows));
            Console.WriteLine(JsonSerializer.Serialize(new { isAppContainer = container, os = Environment.OSVersion.VersionString, rows = Rows }, new JsonSerializerOptions { WriteIndented = true }));
            return 0;
        }
        catch (Exception ex) { Console.Error.WriteLine(ex); return 1; }
        finally { OleUninitialize(); }
    }
    internal static void InspectViewContext(IntPtr view, string folderPath, IReadOnlyList<string> names)
    {
        var iid = new Guid("1AF3A467-214F-4298-908E-06B03E0B39F9"); IntPtr folderView = IntPtr.Zero, folder = IntPtr.Zero;
        try
        {
            Marshal.ThrowExceptionForHR(Marshal.QueryInterface(view, in iid, out folderView));
            iid = new("93F2F68C-1D1B-11D3-A30E-00C04F79ABD1");
            Marshal.ThrowExceptionForHR(Method<GetFolder>(folderView, 5)(folderView, ref iid, out folder));
            foreach (string name in names)
            {
                if (Path.GetFileName(name) != name) throw new ArgumentException("View samples must be simple item names");
                IntPtr child = IntPtr.Zero, item = IntPtr.Zero; string path = Path.Combine(folderPath, name);
                try
                {
                    var itemIid = new Guid("7E9FB0D3-919F-4307-AB2E-9B1860310C93");
                    int itemHr = SHCreateItemFromParsingName(path, IntPtr.Zero, ref itemIid, out item); var key = UiKey;
                    Query(path, "hosted-context/direct-GetProperty", p => itemHr < 0 ? itemHr : Method<PropertyCall>(item, 13)(item, ref key, p), false);
                    uint attributes = 0;
                    int hr = Method<ParseName>(folder, 3)(folder, IntPtr.Zero, IntPtr.Zero, name, out _, out child, ref attributes);
                    Query(path, "hosted-IFolderView2.GetFolder.GetDetailsEx", p => hr < 0 ? hr : Method<DetailsCall>(folder, 17)(folder, child, ref key, p), true);
                }
                finally { if (child != IntPtr.Zero) Marshal.FreeCoTaskMem(child); if (item != IntPtr.Zero) Marshal.Release(item); }
            }
            Console.WriteLine(JsonSerializer.Serialize(new { hostedViewContext = true, rows = Rows }, new JsonSerializerOptions { WriteIndented = true }));
        }
        finally { if (folder != IntPtr.Zero) Marshal.Release(folder); if (folderView != IntPtr.Zero) Marshal.Release(folderView); }
    }
    private static void SelfTest()
    {
        int checks = 0;
        void Check(bool condition) { checks++; if (!condition) throw new InvalidOperationException("Check " + checks); }
        var iid = StoreIid; Marshal.ThrowExceptionForHR(PSCreateMemoryPropertyStore(ref iid, out var store));
        IntPtr persist = IntPtr.Zero, storage = IntPtr.Zero; var p = Buffer();
        try
        {
            Check(Value(p) == null);
            Marshal.ThrowExceptionForHR(PSGetPropertyKeyFromName("System.StorageProviderState", out var key));
            Marshal.WriteInt16(p, 19); Marshal.WriteInt32(p, 8, 2);
            Marshal.ThrowExceptionForHR(Method<PropertyCall>(store, 6)(store, ref key, p));
            Check(Value(p) is uint value && value == 2);
            iid = PersistIid; Marshal.ThrowExceptionForHR(Marshal.QueryInterface(store, in iid, out persist));
            Marshal.ThrowExceptionForHR(Method<SerializeCall>(persist, 5)(persist, out storage, out uint length));
            Check(length > 0 && length < 1024 * 1024);
            PropVariantClear(p);
            Marshal.ThrowExceptionForHR(PSGetPropertyFromPropertyStorage(storage, length, ref key, p));
            Check(Value(p) is uint result && result == 2);
            Marshal.WriteInt16(p, 0x1011); Marshal.WriteInt32(p, 8, unchecked((int)length));
            var vector = Marshal.AllocCoTaskMem((int)length); Marshal.Copy(Bytes(storage, length), 0, vector, (int)length);
            Marshal.WriteIntPtr(p, IntPtr.Size == 8 ? 16 : 12, vector);
            ValidateBlob(p, "self-test/system-generated");
            var rows = JsonSerializer.SerializeToElement(Rows);
            Check(rows.EnumerateArray().Any(r => r.GetProperty("kind").GetString() == "UIStatus.exact-roundtrip" && r.GetProperty("identical").GetBoolean()));
            Check(rows.EnumerateArray().Any(r => r.GetProperty("kind").GetString() == "SetPropertyStorage.official-buffer" && r.GetProperty("hresult").GetString() == "0x00000000"));
            PropVariantClear(p);
            Marshal.WriteInt16(p, 0x101F); Marshal.WriteInt32(p, 8, 2); vector = Marshal.AllocCoTaskMem(IntPtr.Size * 2);
            Marshal.WriteIntPtr(vector, Marshal.StringToCoTaskMemUni("test-label")); Marshal.WriteIntPtr(vector, IntPtr.Size, Marshal.StringToCoTaskMemUni("test-icon"));
            Marshal.WriteIntPtr(p, IntPtr.Size == 8 ? 16 : 12, vector);
            Check(StringVector(p).SequenceEqual(["test-label", "test-icon"]));
            PropVariantClear(p); Marshal.WriteInt16(p, 31); Marshal.WriteIntPtr(p, 8, Marshal.StringToCoTaskMemUni("synthetic"));
            var namedId = new Guid("71604B0F-97B0-4764-8577-2F13E98A1422");
            Marshal.ThrowExceptionForHR(Marshal.QueryInterface(store, in namedId, out var named));
            try { Marshal.ThrowExceptionForHR(Method<NamedValue>(named, 4)(named, "Probe.Named", p)); }
            finally { Marshal.Release(named); }
            PropVariantClear(p); Marshal.FreeCoTaskMem(storage); storage = IntPtr.Zero;
            Marshal.ThrowExceptionForHR(Method<SerializeCall>(persist, 5)(persist, out storage, out length));
            Marshal.ThrowExceptionForHR(PSGetNamedPropertyFromPropertyStorage(storage, length, "Probe.Named", p)); Check(Equals(Value(p), "synthetic"));
            Console.WriteLine($"PASS {checks} public-property-store checks; synthetic in-memory data only");
        }
        finally { PropVariantClear(p); Marshal.FreeHGlobal(p); if (storage != IntPtr.Zero) Marshal.FreeCoTaskMem(storage); if (persist != IntPtr.Zero) Marshal.Release(persist); Marshal.Release(store); }
    }
}
