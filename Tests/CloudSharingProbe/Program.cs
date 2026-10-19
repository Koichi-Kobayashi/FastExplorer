using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Text.Json;
using Microsoft.Win32.SafeHandles;

// Reads known Shell metadata only. Never opens file contents or changes sharing/pinning.
internal static class Program
{
    [StructLayout(LayoutKind.Sequential)] private struct Key { public Guid Id; public uint Pid; }
    private sealed record Property(string Name, Key Key);
    private static Key K(string id, uint pid) => new() { Id = new(id), Pid = pid };
    private static readonly Property[] Properties =
    [
        new("System.StorageProviderSharingStatus", K("FCEFF153-E839-4CF3-A9E7-EA22832094B8", 117)),
        new("System.StorageProviderShareStatuses", K("FCEFF153-E839-4CF3-A9E7-EA22832094B8", 111)),
        new("System.StorageProviderState", K("E77E90DF-6271-4F5B-834F-2DD1F245DDA4", 3)),
        new("System.IsShared", K("EF884C5B-2BFE-41BB-AAE5-76EEDF4F9902", 100)),
        new("System.SharingStatus", K("EF884C5B-2BFE-41BB-AAE5-76EEDF4F9902", 300)),
        new("System.StorageProviderUIStatus", K("E77E90DF-6271-4F5B-834F-2DD1F245DDA4", 2))
    ];
    [UnmanagedFunctionPointer(CallingConvention.StdCall)] private delegate int PropertyCall(IntPtr self, ref Key key, IntPtr value);
    [UnmanagedFunctionPointer(CallingConvention.StdCall)] private delegate int DetailsCall(IntPtr self, IntPtr child, ref Key key, IntPtr value);
    [UnmanagedFunctionPointer(CallingConvention.StdCall)] private delegate int StoreCall(IntPtr self, uint flags, ref Guid iid, out IntPtr store);
    [UnmanagedFunctionPointer(CallingConvention.StdCall)] private delegate int TypeCall(IntPtr self, out ushort type);
    [DllImport("ole32.dll")] private static extern int OleInitialize(IntPtr reserved);
    [DllImport("ole32.dll")] private static extern void OleUninitialize();
    [DllImport("ole32.dll")] private static extern int PropVariantClear(IntPtr value);
    [DllImport("oleaut32.dll")] private static extern int VariantClear(IntPtr value);
    [DllImport("shell32.dll", CharSet = CharSet.Unicode)] private static extern int SHCreateItemFromParsingName(string path, IntPtr context, ref Guid iid, out IntPtr item);
    [DllImport("shell32.dll", CharSet = CharSet.Unicode)] private static extern int SHParseDisplayName(string path, IntPtr context, out IntPtr pidl, uint mask, out uint attributes);
    [DllImport("shell32.dll")] private static extern int SHBindToParent(IntPtr pidl, ref Guid iid, out IntPtr parent, out IntPtr child);
    [DllImport("propsys.dll")] private static extern int PSGetImageReferenceForValue(ref Key key, IntPtr value, out IntPtr reference);
    [DllImport("propsys.dll", CharSet = CharSet.Unicode)] private static extern int PSGetPropertyKeyFromName(string name, out Key key);
    [DllImport("propsys.dll")] private static extern int PSGetPropertyDescription(ref Key key, ref Guid iid, out IntPtr description);
    [DllImport("kernel32.dll")] private static extern IntPtr GetCurrentProcess();
    [DllImport("advapi32.dll", SetLastError = true)] private static extern bool OpenProcessToken(IntPtr process, uint access, out SafeFileHandle token);
    [DllImport("advapi32.dll", SetLastError = true)] private static extern bool GetTokenInformation(SafeFileHandle token, int info, out int value, uint length, out uint returned);
    [DllImport("oleaut32.dll")] private static extern uint SafeArrayGetDim(IntPtr array);
    [DllImport("oleaut32.dll")] private static extern int SafeArrayGetLBound(IntPtr array, uint dim, out int bound);
    [DllImport("oleaut32.dll")] private static extern int SafeArrayGetUBound(IntPtr array, uint dim, out int bound);
    [DllImport("oleaut32.dll")] private static extern int SafeArrayGetElement(IntPtr array, ref int index, out IntPtr value);
    [DllImport("oleaut32.dll")] private static extern IntPtr SafeArrayCreateVector(ushort type, int lower, uint count);
    [DllImport("oleaut32.dll")] private static extern int SafeArrayPutElement(IntPtr array, ref int index, IntPtr value);
    private static T Method<T>(IntPtr obj, int slot) where T : Delegate => Marshal.GetDelegateForFunctionPointer<T>(Marshal.ReadIntPtr(Marshal.ReadIntPtr(obj), slot * IntPtr.Size));
    private static IntPtr Buffer()
    { var p = Marshal.AllocHGlobal(24); for (int i = 0; i < 24; i++) Marshal.WriteByte(p, i, 0); return p; }
    private static string Hr(int hr) => $"0x{unchecked((uint)hr):X8}";
    private static object? Value(IntPtr p)
    {
        int type = (ushort)Marshal.ReadInt16(p);
        switch (type)
        {
            case 0: case 1: return null;
            case 19: return unchecked((uint)Marshal.ReadInt32(p, 8));
            case 11: return Marshal.ReadInt16(p, 8) != 0;
            case 8: return Marshal.ReadIntPtr(p, 8) is var bstr && bstr != IntPtr.Zero ? Marshal.PtrToStringBSTR(bstr) : null;
            case 31: return Marshal.PtrToStringUni(Marshal.ReadIntPtr(p, 8));
            case 0x101F:
                int count = Marshal.ReadInt32(p, 8);
                if (count < 0 || count > 256) return "uninterpreted: excessive vector length";
                var data = Marshal.ReadIntPtr(p, IntPtr.Size == 8 ? 16 : 12);
                if (count > 0 && data == IntPtr.Zero) return "uninterpreted: null vector";
                return Enumerable.Range(0, count).Select(i => Marshal.PtrToStringUni(Marshal.ReadIntPtr(data, i * IntPtr.Size))).ToArray();
            case 0x2008:
                var array = Marshal.ReadIntPtr(p, 8);
                if (SafeArrayGetDim(array) != 1 || SafeArrayGetLBound(array, 1, out int low) < 0 || SafeArrayGetUBound(array, 1, out int high) < 0 || high - (long)low > 255)
                    return "uninterpreted: unsupported string array";
                var values = new List<string?>();
                for (int i = low; i <= high; i++)
                {
                    Marshal.ThrowExceptionForHR(SafeArrayGetElement(array, ref i, out var str));
                    try { values.Add(str == IntPtr.Zero ? null : Marshal.PtrToStringBSTR(str)); }
                    finally { if (str != IntPtr.Zero) Marshal.FreeBSTR(str); }
                }
                return values;
            default: return "uninterpreted (including UIStatus BLOB)";
        }
    }
    private static object Query(string path, int round, string route, Property property, Func<IntPtr, int> call, bool variant)
    {
        var p = Buffer(); var timer = Stopwatch.StartNew();
        try
        {
            int hr = call(p); timer.Stop();
            return new { path, round, route, property = property.Name, hresult = Hr(hr), type = (ushort)Marshal.ReadInt16(p), value = hr >= 0 ? Value(p) : null, milliseconds = timer.Elapsed.TotalMilliseconds };
        }
        finally { if (variant) VariantClear(p); else PropVariantClear(p); Marshal.FreeHGlobal(p); }
    }
    [STAThread]
    private static int Main(string[] args)
    {
        if (args.Length == 0) { Console.Error.WriteLine("Specify existing absolute item paths. No recursive enumeration is performed."); return 2; }
        int ole = OleInitialize(IntPtr.Zero);
        if (ole < 0) { Console.Error.WriteLine(Hr(ole)); return 1; }
        try
        {
            if (args.SequenceEqual(["--self-test"])) { SelfTest(); return 0; }
            bool? container = null;
            if (OpenProcessToken(GetCurrentProcess(), 8, out var token))
                using (token) if (GetTokenInformation(token, 29, out int value, 4, out _)) container = value != 0;
            var rows = new List<object>();
            foreach (string path in args)
            {
                if (!Path.IsPathFullyQualified(path)) throw new ArgumentException("Absolute path required: " + path);
                IntPtr item = IntPtr.Zero, pidl = IntPtr.Zero, parent = IntPtr.Zero, store = IntPtr.Zero;
                try
                {
                    var itemIid = new Guid("7E9FB0D3-919F-4307-AB2E-9B1860310C93");
                    int itemHr = SHCreateItemFromParsingName(path, IntPtr.Zero, ref itemIid, out item);
                    if (itemHr >= 0 && item == IntPtr.Zero) itemHr = unchecked((int)0x80004005);
                    var storeIid = new Guid("886D8EEB-8CF2-4446-8D02-CDBA1DBDCF99");
                    int storeHr = itemHr < 0 ? itemHr : Method<StoreCall>(item, 8)(item, 8 /* FAST: no content handler */, ref storeIid, out store);
                    if (storeHr >= 0 && store == IntPtr.Zero) storeHr = unchecked((int)0x80004005);
                    int parentHr = SHParseDisplayName(path, IntPtr.Zero, out pidl, 0, out _);
                    IntPtr child = IntPtr.Zero;
                    if (parentHr >= 0)
                    { var parentIid = new Guid("93F2F68C-1D1B-11D3-A30E-00C04F79ABD1"); parentHr = SHBindToParent(pidl, ref parentIid, out parent, out child); }
                    if (parentHr >= 0 && (parent == IntPtr.Zero || child == IntPtr.Zero)) parentHr = unchecked((int)0x80004005);
                    for (int round = 0; round < 3; round++) foreach (var property in Properties)
                    {
                        var key = property.Key;
                        rows.Add(Query(path, round, "IShellItem2.GetProperty", property,
                            p => itemHr < 0 ? itemHr : Method<PropertyCall>(item, 13)(item, ref key, p), false));
                        rows.Add(Query(path, round, "IShellFolder2.GetDetailsEx", property,
                            p => parentHr < 0 ? parentHr : Method<DetailsCall>(parent, 17)(parent, child, ref key, p), true));
                        rows.Add(Query(path, round, "IPropertyStore.FAST.GetValue", property,
                            p => storeHr < 0 ? storeHr : Method<PropertyCall>(store, 5)(store, ref key, p), false));
                    }
                }
                finally
                {
                    if (item != IntPtr.Zero) Marshal.Release(item);
                    if (store != IntPtr.Zero) Marshal.Release(store);
                    if (parent != IntPtr.Zero) Marshal.Release(parent);
                    // child belongs to pidl; never free it separately.
                    if (pidl != IntPtr.Zero) Marshal.FreeCoTaskMem(pidl);
                }
            }
            var schema = new List<object>();
            foreach (var property in Properties)
            {
                int hr = PSGetPropertyKeyFromName(property.Name, out var registered);
                var key = property.Key; var iid = new Guid("6F79D558-3E96-4549-A1D1-7D75D2288814"); IntPtr description = IntPtr.Zero;
                try
                {
                    int descriptionHr = PSGetPropertyDescription(ref key, ref iid, out description);
                    ushort type = 0;
                    int typeHr = descriptionHr < 0 ? descriptionHr : Method<TypeCall>(description, 5)(description, out type);
                    schema.Add(new { property = property.Name, keyHresult = Hr(hr), matchesSdk = hr >= 0 && registered.Id == key.Id && registered.Pid == key.Pid,
                        descriptionHresult = Hr(descriptionHr), typeHresult = Hr(typeHr), type });
                }
                finally { if (description != IntPtr.Zero) Marshal.Release(description); }
            }
            var images = new List<object>();
            for (uint state = 0; state <= 7; state++)
            {
                var p = Buffer(); IntPtr reference = IntPtr.Zero;
                try
                {
                    Marshal.WriteInt16(p, 19); Marshal.WriteInt32(p, 8, (int)state); var key = Properties[0].Key;
                    int hr = PSGetImageReferenceForValue(ref key, p, out reference);
                    images.Add(new { property = Properties[0].Name, state, hresult = Hr(hr), reference = reference == IntPtr.Zero ? null : Marshal.PtrToStringUni(reference) });
                }
                finally { if (reference != IntPtr.Zero) Marshal.FreeCoTaskMem(reference); PropVariantClear(p); Marshal.FreeHGlobal(p); }
            }
            foreach (uint state in new uint[] { 1, 2 })
            {
                var p = Buffer(); IntPtr reference = IntPtr.Zero;
                try
                {
                    Marshal.WriteInt16(p, 19); Marshal.WriteInt32(p, 8, (int)state); var key = Properties[2].Key;
                    int hr = PSGetImageReferenceForValue(ref key, p, out reference);
                    images.Add(new { property = Properties[2].Name, state, hresult = Hr(hr), reference = reference == IntPtr.Zero ? null : Marshal.PtrToStringUni(reference) });
                }
                finally { if (reference != IntPtr.Zero) Marshal.FreeCoTaskMem(reference); PropVariantClear(p); Marshal.FreeHGlobal(p); }
            }
            foreach (string state in new[] { "Private", "Shared", "Public", "Group", "Owner" })
            {
                var p = Buffer(); IntPtr reference = IntPtr.Zero;
                try
                {
                    // One enum member for the public image lookup; the item property itself is a vector.
                    Marshal.WriteInt16(p, 31); Marshal.WriteIntPtr(p, 8, Marshal.StringToCoTaskMemUni(state)); var key = Properties[1].Key;
                    int hr = PSGetImageReferenceForValue(ref key, p, out reference);
                    images.Add(new { property = Properties[1].Name, state, hresult = Hr(hr), reference = reference == IntPtr.Zero ? null : Marshal.PtrToStringUni(reference) });
                }
                finally { if (reference != IntPtr.Zero) Marshal.FreeCoTaskMem(reference); PropVariantClear(p); Marshal.FreeHGlobal(p); }
            }
            Console.WriteLine(JsonSerializer.Serialize(new { measuredAt = DateTimeOffset.Now, os = Environment.OSVersion.VersionString,
                runtime = RuntimeInformation.FrameworkDescription, architecture = RuntimeInformation.ProcessArchitecture.ToString(),
                isAppContainer = container, explorerSharingIcon = "not recorded; compare visually", schema, rows, images }, new JsonSerializerOptions { WriteIndented = true }));
            return 0;
        }
        catch (Exception ex) { Console.Error.WriteLine(ex); return 1; }
        finally { OleUninitialize(); }
    }

    private static void SelfTest()
    {
        int checks = 0;
        void Check(bool condition) { checks++; if (!condition) throw new InvalidOperationException("Probe decoder check " + checks); }
        var p = Buffer();
        try
        {
            Check(Value(p) == null);
            Marshal.WriteInt16(p, 1); Check(Value(p) == null);
            Marshal.WriteInt16(p, 19);
            foreach (uint state in new uint[] { 0, 1, 2, 3, 4, 5, 6, 7, uint.MaxValue })
            { Marshal.WriteInt32(p, 8, unchecked((int)state)); Check(Value(p) is uint result && result == state); }
            Marshal.WriteInt16(p, 11); Marshal.WriteInt16(p, 8, -1); Check(Value(p) is true);
            Marshal.WriteInt16(p, 8, 0); Check(Value(p) is false);
            Marshal.WriteInt16(p, 31); Marshal.WriteIntPtr(p, 8, Marshal.StringToCoTaskMemUni("Shared")); Check(Equals(Value(p), "Shared")); PropVariantClear(p);
            Marshal.WriteInt16(p, 8); Marshal.WriteIntPtr(p, 8, Marshal.StringToBSTR("Public")); Check(Equals(Value(p), "Public")); VariantClear(p);
            Marshal.WriteInt16(p, 8); Marshal.WriteIntPtr(p, 8, IntPtr.Zero); Check(Value(p) == null); VariantClear(p);
            Marshal.WriteInt16(p, 0x101F); Marshal.WriteInt32(p, 8, 2);
            var vector = Marshal.AllocCoTaskMem(IntPtr.Size * 2); Marshal.WriteIntPtr(p, IntPtr.Size == 8 ? 16 : 12, vector);
            Marshal.WriteIntPtr(vector, Marshal.StringToCoTaskMemUni("Shared")); Marshal.WriteIntPtr(vector, IntPtr.Size, Marshal.StringToCoTaskMemUni("Owner"));
            Check(Value(p) is string[] strings && strings.SequenceEqual(["Shared", "Owner"])); PropVariantClear(p);
            Marshal.WriteInt16(p, 0x2008); var array = SafeArrayCreateVector(8, 0, 2); Marshal.WriteIntPtr(p, 8, array);
            for (int i = 0; i < 2; i++)
            { var str = Marshal.StringToBSTR(i == 0 ? "Shared" : "Owner"); try { Marshal.ThrowExceptionForHR(SafeArrayPutElement(array, ref i, str)); } finally { Marshal.FreeBSTR(str); } }
            Check(Value(p) is List<string?> values && values.SequenceEqual(["Shared", "Owner"])); VariantClear(p);
            Marshal.WriteInt16(p, 65); Check(Value(p) is string text && text.Contains("uninterpreted")); Marshal.WriteInt16(p, 0);
            var failed = JsonSerializer.SerializeToElement(Query("fixture", 0, "mock", Properties[0], _ => unchecked((int)0x80070005), false));
            Check(failed.GetProperty("hresult").GetString() == "0x80070005" && failed.GetProperty("value").ValueKind == JsonValueKind.Null);
            Console.WriteLine($"PASS: {checks} read-only probe decoder checks");
        }
        finally { PropVariantClear(p); Marshal.FreeHGlobal(p); }
    }
}
