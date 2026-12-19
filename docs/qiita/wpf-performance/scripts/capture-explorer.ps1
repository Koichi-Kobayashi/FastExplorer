param(
    [string] $Executable = (Join-Path $PSScriptRoot '../../../../FastExplorer/bin/Release/net10.0-windows10.0.22621.0/FastExplorer.exe'),
    [string] $Output
)

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing
Add-Type @'
using System;
using System.Runtime.InteropServices;
public static class QiitaExplorerCapture {
    [StructLayout(LayoutKind.Sequential)]
    public struct Rect { public int X, Y, Right, Bottom; }
    [DllImport("user32.dll")] public static extern bool GetClientRect(IntPtr window, out Rect rect);
    [DllImport("user32.dll")] public static extern bool PrintWindow(IntPtr window, IntPtr destination, uint flags);
}
'@

$root = (Resolve-Path (Join-Path $PSScriptRoot '../../../..')).Path
if (!$Output) { $Output = Join-Path $root 'logs/qiita-explorer-preview.png' }
$fixture = Join-Path $root ('logs/qiita-sample-' + [Guid]::NewGuid().ToString('N').Substring(0, 8))
New-Item -ItemType Directory -Path $fixture | Out-Null
1..32 | ForEach-Object { Set-Content -LiteralPath (Join-Path $fixture ('Sample-{0:00}.txt' -f $_)) -Value 'Fast Explorer screenshot fixture' }
$previous = $env:FASTEXPLORER_FASTDATAGRID
$env:FASTEXPLORER_FASTDATAGRID = '1'
$process = $null
try {
    $process = Start-Process -FilePath $Executable -ArgumentList ('--single-tab "' + $fixture + '"') -PassThru
    $end = [DateTime]::UtcNow.AddSeconds(25)
    do {
        Start-Sleep -Milliseconds 250
        $process.Refresh()
        if ($process.HasExited) { throw "Fast Explorer exited with code $($process.ExitCode)." }
        $window = $process.MainWindowHandle
    } until ($window -ne [IntPtr]::Zero -or [DateTime]::UtcNow -ge $end)
    if ($window -eq [IntPtr]::Zero) { throw 'Fast Explorer window did not open.' }
    Start-Sleep -Seconds 3
    $bounds = [QiitaExplorerCapture+Rect]::new()
    if (![QiitaExplorerCapture]::GetClientRect($window, [ref]$bounds) -or $bounds.Right -lt 1) {
        throw 'Fast Explorer client bounds are unavailable.'
    }
    $bitmap = [System.Drawing.Bitmap]::new($bounds.Right, $bounds.Bottom)
    try {
        $graphics = [System.Drawing.Graphics]::FromImage($bitmap)
        try {
            $hdc = $graphics.GetHdc()
            try {
                if (![QiitaExplorerCapture]::PrintWindow($window, $hdc, 3)) { throw 'PrintWindow failed.' }
            } finally { $graphics.ReleaseHdc($hdc) }
        } finally { $graphics.Dispose() }
        $bitmap.Save([IO.Path]::GetFullPath($Output), [System.Drawing.Imaging.ImageFormat]::Png)
    } finally { $bitmap.Dispose() }
} finally {
    if ($process -and !$process.HasExited) { $null = $process.CloseMainWindow() }
    $env:FASTEXPLORER_FASTDATAGRID = $previous
}
