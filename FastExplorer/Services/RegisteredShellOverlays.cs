using Microsoft.Win32;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows;
using System.Windows.Interop;
using System.Windows.Media.Imaging;

namespace FastExplorer.Services;

/// <summary>Owned exclusively by the isolated worker's OLE STA.</summary>
internal sealed class RegisteredShellOverlays : IDisposable
{
    internal const string RegistryPath = @"SOFTWARE\Microsoft\Windows\CurrentVersion\Explorer\ShellIconOverlayIdentifiers";
    internal record Registration(string Name, Guid Clsid, RegistryView View);
    internal interface IHandler : IDisposable
    {
        int GetOverlayInfo(StringBuilder path, int capacity, out int index, out uint flags);
        int GetPriority(out int priority);
        int IsMemberOf(string path, uint attributes);
    }
    [ComImport, Guid("0C6C4200-C589-11D0-999A-00C04FD655E1"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface IIdentifier
    {
        [PreserveSig] int IsMemberOf([MarshalAs(UnmanagedType.LPWStr)] string path, uint attributes);
        [PreserveSig] int GetOverlayInfo([Out, MarshalAs(UnmanagedType.LPWStr)] StringBuilder path, int capacity, out int index, out uint flags);
        [PreserveSig] int GetPriority(out int priority);
    }
    private sealed class ComHandler(IIdentifier identifier) : IHandler
    {
        public int GetOverlayInfo(StringBuilder path, int capacity, out int index, out uint flags) => identifier.GetOverlayInfo(path, capacity, out index, out flags);
        public int GetPriority(out int priority) => identifier.GetPriority(out priority);
        public int IsMemberOf(string path, uint attributes) => identifier.IsMemberOf(path, attributes);
        public void Dispose() => Marshal.FinalReleaseComObject(identifier);
    }
    private sealed record Provider(Registration Registration, IHandler Handler, int Priority, string ImageKey, string Image);
    internal record Match(string Key, string Image);
    private readonly List<Provider> _providers = new();
    private readonly Action<string?> _progress;

    internal static IEnumerable<Registration> Enumerate()
    {
        var registrations = new List<Registration>();
        var native = Environment.Is64BitProcess ? RegistryView.Registry64 : RegistryView.Registry32;
        foreach (var view in Environment.Is64BitOperatingSystem ? new[] { native, native == RegistryView.Registry64 ? RegistryView.Registry32 : RegistryView.Registry64 } : new[] { native })
        {
            try
            {
                using var hive = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, view);
                using var root = hive.OpenSubKey(RegistryPath, false);
                if (root == null) continue;
                foreach (var name in root.GetSubKeyNames().OrderBy(n => n, StringComparer.Ordinal))
                {
                    try
                    {
                        using var key = root.OpenSubKey(name, false);
                        if (Guid.TryParse(key?.GetValue(null) as string, out var clsid)) registrations.Add(new(name, clsid, view));
                    }
                    catch (Exception ex) when (ex is System.Security.SecurityException or UnauthorizedAccessException or IOException) { }
                }
            }
            catch (Exception ex) when (ex is System.Security.SecurityException or UnauthorizedAccessException or IOException) { }
        }
        // Prefer the native registration. A foreign-view-only in-process DLL cannot be loaded;
        // COM activation will fail safely in the worker, never via a registry edit.
        return registrations.DistinctBy(r => r.Clsid);
    }

    internal RegisteredShellOverlays(IEnumerable<Registration> registrations, ISet<string> excluded, Action<string?> progress,
        Func<Guid, IHandler>? create = null, Func<string, int, string?>? load = null)
    {
        _progress = progress;
        create ??= clsid =>
        {
            object instance = Activator.CreateInstance(Type.GetTypeFromCLSID(clsid, true)!)!;
            try { return new ComHandler((IIdentifier)instance); }
            catch { if (Marshal.IsComObject(instance)) Marshal.FinalReleaseComObject(instance); throw; }
        };
        load ??= LoadIcon;
        foreach (var registration in registrations.DistinctBy(r => r.Clsid))
        {
            string id = registration.Clsid.ToString("D");
            if (excluded.Contains(id)) continue;
            IHandler? handler = null;
            try
            {
                progress(id);
                handler = create(registration.Clsid);
                var path = new StringBuilder(32768);
                // S_FALSE is not successful metadata, despite being a non-negative HRESULT.
                if (handler.GetOverlayInfo(path, path.Capacity, out int index, out uint flags) != 0 || (flags & 1) == 0) continue;
                string file = Environment.ExpandEnvironmentVariables(path.ToString());
                if (!Path.IsPathFullyQualified(file)) continue;
                if (handler.GetPriority(out int priority) != 0 || priority is < 0 or > 100) continue;
                var image = load(file, (flags & 2) != 0 ? index : 0);
                if (image == null) continue;
                _providers.Add(new(registration, handler, priority, id + ":" + file + ":" + index + ":" + image.GetHashCode(StringComparison.Ordinal), image));
                handler = null;
            }
            catch (Exception ex) { System.Diagnostics.Trace.WriteLine($"Overlay {id}: {ex.Message}"); }
            finally { if (handler != null) Release(handler); progress(null); }
        }
        _providers.Sort((a, b) =>
        {
            int order = a.Priority.CompareTo(b.Priority);
            if (order == 0) order = StringComparer.Ordinal.Compare(a.Registration.Name, b.Registration.Name);
            return order == 0 ? a.Registration.Clsid.CompareTo(b.Registration.Clsid) : order;
        });
    }

    internal Match? Find(string path, uint attributes)
    {
        foreach (var provider in _providers.ToArray())
        {
            _progress(provider.Registration.Clsid.ToString("D"));
            try
            {
                int hr = provider.Handler.IsMemberOf(path, attributes);
                if (hr == 0) return new(provider.ImageKey, provider.Image);
                if (hr != 1) Disable(provider); // S_FALSE alone is a normal negative result.
            }
            catch { Disable(provider); }
            finally { _progress(null); }
        }
        return null;
    }

    private static void Release(IHandler handler)
    { try { handler.Dispose(); } catch (Exception ex) { System.Diagnostics.Trace.WriteLine($"Overlay release: {ex.Message}"); } }
    private void Disable(Provider provider) { _providers.Remove(provider); Release(provider.Handler); }
    public void Dispose()
    {
        foreach (var provider in _providers) Release(provider.Handler);
        _providers.Clear();
    }

    [DllImport("shell32.dll", CharSet = CharSet.Unicode)]
    private static extern uint ExtractIconEx(string file, int index, out IntPtr large, out IntPtr small, uint count);
    [DllImport("user32.dll")] private static extern bool DestroyIcon(IntPtr icon);
    private static string? LoadIcon(string file, int index)
    {
        if (!File.Exists(file)) return null;
        IntPtr large = IntPtr.Zero, small = IntPtr.Zero;
        try
        {
            uint count = ExtractIconEx(file, index, out large, out small, 1);
            if (count == 0 || count == uint.MaxValue || large == IntPtr.Zero) return null;
            var bitmap = Imaging.CreateBitmapSourceFromHIcon(large, Int32Rect.Empty, BitmapSizeOptions.FromEmptyOptions());
            var encoder = new PngBitmapEncoder(); encoder.Frames.Add(BitmapFrame.Create(bitmap));
            using var stream = new MemoryStream(); encoder.Save(stream);
            return Convert.ToBase64String(stream.ToArray());
        }
        finally { if (large != IntPtr.Zero) DestroyIcon(large); if (small != IntPtr.Zero && small != large) DestroyIcon(small); }
    }
}
