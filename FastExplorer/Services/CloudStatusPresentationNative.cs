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
            using var outer = Store.TryOpen(value, 65, out int error);
            if (outer is null ||
                !outer.TryGet("System.PropList.StatusIcons", out var order, out error) ||
                !outer.TryGet("System.PropList.StatusIconsDisplayFlag", out var flag, out error) ||
                !outer.TryGet("System.StorageProviderState", out var state, out error))
                return DecodeFailure(hr, error);

            // 検証済みの形式だけを表示に使い、未対応のデータは通常の結果として返す。
            if (flag is not uint displayFlag || displayFlag != 3 || state is not uint syncState || syncState is < 1 or > 10)
                return Empty(CloudPresentationOutcome.Unsupported, hr);
            if (!outer.TryGet("System.StorageProviderCustomStates", out var valueOfCustom, out error))
                return DecodeFailure(hr, error);

            var custom = valueOfCustom as CustomValues;
            return Compose(order as string, displayFlag, syncState, custom?.Ids, custom?.Values,
                custom?.References, CloudStatusNative.ImageReference);
        }
        catch (Exception ex) { return Empty(CloudPresentationOutcome.Failed, ex.HResult); }
    }

    private static CloudStatusPresentation DecodeFailure(int hr, int error) => error < 0
        ? Empty(CloudPresentationOutcome.Failed, error)
        : Empty(CloudPresentationOutcome.Unsupported, hr);

    internal static CloudStatusPresentation Compose(string? order, uint? flag, uint? state,
        string[]? ids, string[]? values, string[]? references, Func<uint, string?> syncReference)
    {
        if (flag != 3 || state is not (>= 1 and <= 10) ||
            order?.StartsWith("prop:", StringComparison.Ordinal) != true)
            return Empty(CloudPresentationOutcome.Unsupported);
        var names = order[5..].Split(';');
        if (names.Length != 2 || !names.Contains("System.StorageProviderState") ||
            !names.Contains("System.StorageProviderCustomStates"))
            return Empty(CloudPresentationOutcome.Unsupported);

        bool absent = ids is null && values is null && references is null;
        if (!absent && (ids is null || values is null || references is null ||
            ids.Length != values.Length || ids.Length != references.Length || ids.Length > 32 ||
            !references.All(ValidReference) || !values.All(value => value is not null && value.Length <= 4096) ||
            !ids.All(id => !string.IsNullOrEmpty(id) && id.Length <= 256)))
            return Empty(CloudPresentationOutcome.Unsupported);

        try
        {
            // 同期アイコンが解決できないときは、追加バッジだけを単独で表示しない。
            string? sync = syncReference(state.Value);
            if (!ValidReference(sync)) return Empty(CloudPresentationOutcome.Unsupported);
            var badges = new List<CloudStatusBadge>();
            foreach (var name in names)
                if (name == "System.StorageProviderState") badges.Add(new(sync!));
                else if (!absent)
                    for (int i = 0; i < references!.Length; i++) badges.Add(new(references[i], values![i]));
            return new(CloudPresentationOutcome.Success, badges.AsReadOnly(), 0);
        }
        catch (Exception ex) { return Empty(CloudPresentationOutcome.Failed, ex.HResult); }
    }

    internal static bool ValidReference(string? reference) => !string.IsNullOrWhiteSpace(reference) &&
        reference.Length <= 32700 && reference.IndexOfAny(['\0', '\r', '\n']) < 0;
    private sealed record CustomValues(string[]? Ids, string[]? Values, string[]? References);

    private sealed class Store : IDisposable
    {
        private IntPtr _store;
        private Store(IntPtr store) => _store = store;
        // 負の HRESULT は Windows 側の失敗、成功コードで値がない場合はデータ形式の不一致。
        internal static Store? TryOpen(IntPtr value, ushort expected, out int hr)
        {
            hr = 0;
            if (unchecked((ushort)Marshal.ReadInt16(value)) != expected) return null;
            uint length = unchecked((uint)Marshal.ReadInt32(value, 8));
            var bytes = Marshal.ReadIntPtr(value, IntPtr.Size == 8 ? 16 : 12);
            if (length is 0 or > 1048576 || bytes == IntPtr.Zero) return null;
            var original = new byte[length];
            Marshal.Copy(bytes, original, 0, original.Length);
            IntPtr store = IntPtr.Zero, persist = IntPtr.Zero, roundtrip = IntPtr.Zero;
            try
            {
                var iid = new Guid("886D8EEB-8CF2-4446-8D02-CDBA1DBDCF99");
                hr = PSCreateMemoryPropertyStore(ref iid, out store);
                if (hr < 0) return null;
                iid = new("E318AD57-0AA0-450F-ACA5-6FAB7103D917");
                hr = Marshal.QueryInterface(store, in iid, out persist);
                if (hr < 0) return null;
                hr = Method<LoadCall>(persist, 4)(persist, bytes, length);
                if (hr < 0) return null;
                hr = Method<SerializeCall>(persist, 5)(persist, out roundtrip, out uint returned);
                if (hr < 0 || returned != length || roundtrip == IntPtr.Zero) return null;
                var copy = new byte[returned];
                Marshal.Copy(roundtrip, copy, 0, copy.Length);
                if (!original.AsSpan().SequenceEqual(copy)) return null;
                hr = Method<CountCall>(store, 3)(store, out uint count);
                if (hr < 0 || count > 128) return null;
                var result = new Store(store);
                store = IntPtr.Zero;
                return result;
            }
            finally
            {
                if (roundtrip != IntPtr.Zero) Marshal.FreeCoTaskMem(roundtrip);
                if (persist != IntPtr.Zero) Marshal.Release(persist);
                if (store != IntPtr.Zero) Marshal.Release(store);
            }
        }

        internal bool TryGet(string name, out object? result, out int hr)
        {
            result = null;
            hr = PSGetPropertyKeyFromName(name, out var key);
            if (hr < 0) return false;
            var value = Buffer();
            try
            {
                hr = Method<PropertyCall>(_store, 5)(_store, ref key, value);
                if (hr < 0) return false;
                ushort type = unchecked((ushort)Marshal.ReadInt16(value));
                if (type is 0 or 1) return true;

                switch (name)
                {
                    case "System.StorageProviderCustomStates":
                        using (var nested = TryOpen(value, 0x1011, out hr))
                        {
                            if (nested is null ||
                                !nested.TryGet("System.ItemCustomState.StateList", out var ids, out hr) ||
                                !nested.TryGet("System.ItemCustomState.Values", out var values, out hr) ||
                                !nested.TryGet("System.ItemCustomState.IconReferences", out var references, out hr))
                                return false;
                            result = new CustomValues(ids as string[], values as string[], references as string[]);
                            return true;
                        }
                    case "System.StorageProviderState":
                    case "System.PropList.StatusIconsDisplayFlag":
                        if (type != 19) return false;
                        result = unchecked((uint)Marshal.ReadInt32(value, 8));
                        return true;
                    case "System.PropList.StatusIcons":
                        if (type != 31) return false;
                        var text = Marshal.PtrToStringUni(Marshal.ReadIntPtr(value, 8));
                        if (text is null || text.Length > 32700) return false;
                        result = text;
                        return true;
                    default:
                        if (type != 0x101F) return false;
                        result = ReadStrings(value);
                        return result is not null;
                }
            }
            finally { PropVariantClear(value); Marshal.FreeHGlobal(value); }
        }

        private static string[]? ReadStrings(IntPtr value)
        {
            int count = Marshal.ReadInt32(value, 8);
            var data = Marshal.ReadIntPtr(value, IntPtr.Size == 8 ? 16 : 12);
            if (count is < 0 or > 32 || (count > 0 && data == IntPtr.Zero)) return null;
            var strings = new string[count];
            for (int i = 0; i < count; i++)
            {
                var text = Marshal.PtrToStringUni(Marshal.ReadIntPtr(data, i * IntPtr.Size));
                if (text is null || text.Length > 32700) return null;
                strings[i] = text;
            }
            return strings;
        }

        public void Dispose() { if (_store != IntPtr.Zero) { Marshal.Release(_store); _store = IntPtr.Zero; } }
    }
}
