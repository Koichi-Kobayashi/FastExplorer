using System.IO;
using System.Runtime.InteropServices;
using FastExplorer.Models;

namespace FastExplorer.Services;

/// <summary>Reuses CloudUiStatusProbe's public property-store roundtrip. No opaque bytes are parsed.
/// UIStatus's serialized-store provenance is not a documented producer contract; reject any
/// unrecognized presentation and retain the independent synchronization result.</summary>
internal static class CloudStatusPresentationNative
{
    [StructLayout(LayoutKind.Sequential)] private struct Key { public Guid Id; public uint Pid; }
    [UnmanagedFunctionPointer(CallingConvention.StdCall)] private delegate int PropertyCall(IntPtr self, ref Key key, IntPtr value);
    [UnmanagedFunctionPointer(CallingConvention.StdCall)] private delegate int LoadCall(IntPtr self, IntPtr bytes, uint length);
    [UnmanagedFunctionPointer(CallingConvention.StdCall)] private delegate int SerializeCall(IntPtr self, out IntPtr bytes, out uint length);
    [UnmanagedFunctionPointer(CallingConvention.StdCall)] private delegate int CountCall(IntPtr self, out uint count);
    [DllImport("propsys.dll")] private static extern int PSCreateMemoryPropertyStore(ref Guid iid, out IntPtr store);
    [DllImport("propsys.dll", CharSet = CharSet.Unicode)] private static extern int PSGetPropertyKeyFromName(string name, out Key key);
    [DllImport("ole32.dll")] private static extern int PropVariantClear(IntPtr value);
    private static T Method<T>(IntPtr obj, int slot) where T : Delegate => Marshal.GetDelegateForFunctionPointer<T>(Marshal.ReadIntPtr(Marshal.ReadIntPtr(obj), slot * IntPtr.Size));
    private static IntPtr Buffer() { var p = Marshal.AllocHGlobal(24); for (int i = 0; i < 24; i++) Marshal.WriteByte(p, i, 0); return p; }
    private static void Check(int hr) { if (hr < 0) Marshal.ThrowExceptionForHR(hr); }
    private static void Require(bool valid) { if (!valid) throw new InvalidDataException("Unsupported UIStatus presentation"); }
    private static CloudStatusPresentation Empty(CloudPresentationOutcome outcome, int? hr = null) => new(outcome, Array.Empty<CloudStatusBadge>(), hr);

    internal static CloudStatusPresentation Read(IntPtr shellItem)
    {
        var value = Buffer();
        try
        {
            var key = new Key { Id = new("E77E90DF-6271-4F5B-834F-2DD1F245DDA4"), Pid = 2 };
            int hr = Method<PropertyCall>(shellItem, 13)(shellItem, ref key, value);
            return Decode(hr, value);
        }
        catch (Exception ex) { return Empty(CloudPresentationOutcome.Failed, ex.HResult); }
        finally { PropVariantClear(value); Marshal.FreeHGlobal(value); }
    }

    internal static CloudStatusPresentation Decode(int hr, IntPtr value)
    {
        if (hr < 0) return Empty(CloudPresentationOutcome.Failed, hr);
        ushort type = unchecked((ushort)Marshal.ReadInt16(value));
        if (type is 0 or 1) return Empty(CloudPresentationOutcome.NotProvided, hr);
        if (type != 65) return Empty(CloudPresentationOutcome.Unsupported, hr);
        try
        {
            using var outer = Store.FromVariant(value, 65);
            var order = outer.Get("System.PropList.StatusIcons") as string;
            var flag = outer.Get("System.PropList.StatusIconsDisplayFlag") as uint?;
            var state = outer.Get("System.StorageProviderState") as uint?;
            // Only the layout observed and roundtrip-validated in the probe is supported.
            // Flag 3 is a compatibility gate, not a guessed definition of flag bits.
            Require(flag == 3 && state is >= 1 and <= 10);
            var custom = outer.Get("System.StorageProviderCustomStates") as CustomValues;
            return Compose(order, flag, state, custom?.Ids, custom?.Values, custom?.References,
                CloudStatusNative.ImageReference);
        }
        catch (InvalidDataException) { return Empty(CloudPresentationOutcome.Unsupported, hr); }
        catch (Exception ex) { return Empty(CloudPresentationOutcome.Failed, ex.HResult); }
    }

    internal static CloudStatusPresentation Compose(string? order, uint? flag, uint? state,
        string[]? ids, string[]? values, string[]? references, Func<uint, string?> syncReference)
    {
        try
        {
            Require(flag == 3 && state is >= 1 and <= 10 && order?.StartsWith("prop:", StringComparison.Ordinal) == true);
            var names = order![5..].Split(';');
            Require(names.Length == 2 && names.Distinct(StringComparer.Ordinal).Count() == 2 &&
                names.Contains("System.StorageProviderState") && names.Contains("System.StorageProviderCustomStates"));
            bool absent = ids == null && values == null && references == null;
            Require(absent || ids != null && values != null && references != null &&
                ids.Length == values.Length && ids.Length == references.Length && ids.Length <= 32 &&
                references.All(ValidReference) && values.All(v => v != null && v.Length <= 4096) &&
                ids.All(v => !string.IsNullOrEmpty(v) && v.Length <= 256));
            string? sync = syncReference(state!.Value);
            Require(ValidReference(sync)); // Never produce an orphan custom badge.
            var badges = new List<CloudStatusBadge>();
            foreach (var name in names)
                if (name == "System.StorageProviderState") badges.Add(new(sync!));
                else if (!absent)
                    for (int i = 0; i < references!.Length; i++) badges.Add(new(references[i], values![i]));
            return new(CloudPresentationOutcome.Success, badges.AsReadOnly(), 0);
        }
        catch (InvalidDataException) { return Empty(CloudPresentationOutcome.Unsupported); }
        catch (Exception ex) { return Empty(CloudPresentationOutcome.Failed, ex.HResult); }
    }

    internal static bool ValidReference(string? reference) => !string.IsNullOrWhiteSpace(reference) &&
        reference.Length <= 32700 && reference.IndexOfAny(['\0', '\r', '\n']) < 0;
    private sealed record CustomValues(string[]? Ids, string[]? Values, string[]? References);

    private sealed class Store : IDisposable
    {
        private IntPtr _store;
        private Store(IntPtr store) => _store = store;
        internal static Store FromVariant(IntPtr value, ushort expected)
        {
            Require(unchecked((ushort)Marshal.ReadInt16(value)) == expected);
            uint length = unchecked((uint)Marshal.ReadInt32(value, 8));
            var bytes = Marshal.ReadIntPtr(value, IntPtr.Size == 8 ? 16 : 12);
            Require(length is > 0 and <= 1048576 && bytes != IntPtr.Zero);
            var original = new byte[length]; Marshal.Copy(bytes, original, 0, original.Length);
            IntPtr store = IntPtr.Zero, persist = IntPtr.Zero, roundtrip = IntPtr.Zero;
            try
            {
                var iid = new Guid("886D8EEB-8CF2-4446-8D02-CDBA1DBDCF99");
                Check(PSCreateMemoryPropertyStore(ref iid, out store));
                iid = new("E318AD57-0AA0-450F-ACA5-6FAB7103D917");
                Check(Marshal.QueryInterface(store, in iid, out persist));
                Check(Method<LoadCall>(persist, 4)(persist, bytes, length));
                Check(Method<SerializeCall>(persist, 5)(persist, out roundtrip, out uint returned));
                Require(returned == length && roundtrip != IntPtr.Zero);
                var copy = new byte[returned]; Marshal.Copy(roundtrip, copy, 0, copy.Length);
                Require(original.AsSpan().SequenceEqual(copy));
                Check(Method<CountCall>(store, 3)(store, out uint count)); Require(count <= 128);
                var result = new Store(store); store = IntPtr.Zero; return result;
            }
            finally
            {
                if (roundtrip != IntPtr.Zero) Marshal.FreeCoTaskMem(roundtrip);
                if (persist != IntPtr.Zero) Marshal.Release(persist);
                if (store != IntPtr.Zero) Marshal.Release(store);
            }
        }
        internal object? Get(string name)
        {
            Check(PSGetPropertyKeyFromName(name, out var key));
            var value = Buffer();
            try
            {
                Check(Method<PropertyCall>(_store, 5)(_store, ref key, value));
                ushort type = unchecked((ushort)Marshal.ReadInt16(value));
                if (type is 0 or 1) return null;
                if (name == "System.StorageProviderCustomStates")
                {
                    using var nested = FromVariant(value, 0x1011);
                    return new CustomValues(nested.Get("System.ItemCustomState.StateList") as string[],
                        nested.Get("System.ItemCustomState.Values") as string[], nested.Get("System.ItemCustomState.IconReferences") as string[]);
                }
                if (name is "System.StorageProviderState" or "System.PropList.StatusIconsDisplayFlag")
                { Require(type == 19); return unchecked((uint)Marshal.ReadInt32(value, 8)); }
                if (name == "System.PropList.StatusIcons")
                { Require(type == 31); string? text = Marshal.PtrToStringUni(Marshal.ReadIntPtr(value, 8)); Require(text?.Length <= 32700); return text; }
                Require(type == 0x101F);
                int count = Marshal.ReadInt32(value, 8); var data = Marshal.ReadIntPtr(value, IntPtr.Size == 8 ? 16 : 12);
                Require(count is >= 0 and <= 32 && (count == 0 || data != IntPtr.Zero));
                var strings = new string[count];
                for (int i = 0; i < count; i++)
                {
                    strings[i] = Marshal.PtrToStringUni(Marshal.ReadIntPtr(data, i * IntPtr.Size))!;
                    Require(strings[i] != null && strings[i].Length <= 32700);
                }
                return strings;
            }
            finally { PropVariantClear(value); Marshal.FreeHGlobal(value); }
        }
        public void Dispose() { if (_store != IntPtr.Zero) { Marshal.Release(_store); _store = IntPtr.Zero; } }
    }
}
