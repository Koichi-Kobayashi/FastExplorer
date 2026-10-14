# Read-only capability probe. Output contains counts/timings/HRESULT only.
Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
[ComImport, Guid("4df99b70-e148-4432-b004-4c9eeb535a5e"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
interface IDiscovery {
    [PreserveSig] int GetInstanceCollection([MarshalAs(UnmanagedType.LPWStr)] string category,
        [MarshalAs(UnmanagedType.LPWStr)] string subcategory, [MarshalAs(UnmanagedType.Bool)] bool all,
        out IInstances instances);
}
[ComImport, Guid("f0a3d895-855c-42a2-948d-2f97d450ecb1"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
interface IInstances { [PreserveSig] int GetCount(out uint count); }
public static class DiscoveryProbe {
    public static string Run(string category) {
        object native = null; IInstances instances = null;
        var timer = System.Diagnostics.Stopwatch.StartNew();
        try {
            native = Activator.CreateInstance(Type.GetTypeFromCLSID(new Guid("C72BE2EC-8E90-452C-B29A-AB8FF1C071FC")));
            int hr = ((IDiscovery)native).GetInstanceCollection(category, null, false, out instances);
            uint count = 0;
            if (hr >= 0 && instances != null) hr = instances.GetCount(out count);
            return "Function Discovery " + category + ": HRESULT=0x" + hr.ToString("X8") + "; count=" + count + "; elapsedMs=" + timer.ElapsedMilliseconds;
        } finally {
            if (instances != null) Marshal.FinalReleaseComObject(instances);
            if (native != null) Marshal.FinalReleaseComObject(native);
        }
    }
}
'@
foreach ($category in @('Layered\Microsoft.Networking.Devices','Provider\Microsoft.Networking.WSD','Provider\Microsoft.Networking.SSDP','Provider\Microsoft.Networking.Netbios')) { [DiscoveryProbe]::Run($category) }
$shell = New-Object -ComObject Shell.Application
$windows = $null
$networkViews = 0
try {
    $windows = $shell.Windows()
    foreach ($window in $windows) {
        $document = $null
        $folder = $null
        $items = $null
        try {
            $document = $window.Document
            $folder = $document.Folder
            if ($folder.Self.Path -notlike '*F02C1A0D-BE21-4350-88B0-7367FC96EF3C*') { continue }
            $networkViews++
            $items = $folder.Items()
            'Open Windows Explorer network view: items=' + $items.Count
        } catch { 'Explorer view read failed: ' + $_.Exception.HResult }
        finally {
            foreach ($reference in @($items, $folder, $document)) {
                if ($null -ne $reference -and [Runtime.InteropServices.Marshal]::IsComObject($reference)) {
                    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($reference)
                }
            }
        }
    }
    'Open Windows Explorer network views=' + $networkViews
} catch { 'Windows Explorer comparison unavailable: HRESULT=' + $_.Exception.HResult }
finally {
    if ($null -ne $windows) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($windows) }
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($shell)
}
