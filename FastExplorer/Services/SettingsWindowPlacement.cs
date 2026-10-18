using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Interop;

namespace FastExplorer.Services;

/// <summary>Get/SetWindowPlacementで共通のワークスペース座標を保存する。</summary>
public sealed class SavedWindowPlacement
{
    public int Left { get; set; }
    public int Top { get; set; }
    public int Right { get; set; }
    public int Bottom { get; set; }
    public bool IsMaximized { get; set; }

    internal bool IsValid => (long)Right - Left is > 0 and <= int.MaxValue &&
                             (long)Bottom - Top is > 0 and <= int.MaxValue;
}

internal static class SettingsWindowPlacement
{
    internal static void Attach(Window window, WindowSettingsService settings)
    {
        var saved = settings.GetSettings().SettingsWindowPlacement;
        if (saved?.IsValid == true)
        {
            window.WindowStartupLocation = WindowStartupLocation.Manual;
            window.SourceInitialized += (_, _) =>
            {
                var placement = NativePlacement.Create();
                placement.ShowCommand = saved.IsMaximized ? 3 : 1; // SW_SHOWMAXIMIZED / SW_SHOWNORMAL
                placement.NormalPosition = new NativeRect { Left = saved.Left, Top = saved.Top, Right = saved.Right, Bottom = saved.Bottom };
                // Windowsが解像度変更・モニター取り外し後の画面外座標も補正する。
                if (!SetWindowPlacement(new WindowInteropHelper(window).Handle, ref placement))
                    window.WindowStartupLocation = WindowStartupLocation.CenterOwner;
            };
        }

        window.Closing += (_, _) =>
        {
            var placement = NativePlacement.Create();
            if (!GetWindowPlacement(new WindowInteropHelper(window).Handle, ref placement)) return;
            var bounds = placement.NormalPosition;
            var value = new SavedWindowPlacement
            {
                Left = bounds.Left, Top = bounds.Top, Right = bounds.Right, Bottom = bounds.Bottom,
                // 最小化中でも通常サイズを保持し、最大化から最小化した場合は最大化へ戻す。
                IsMaximized = placement.ShowCommand == 3 || (placement.Flags & 2) != 0
            };
            if (!value.IsValid) return;
            try
            {
                var config = settings.GetSettings();
                config.SettingsWindowPlacement = value;
                settings.SaveSettings(config);
            }
            catch (Exception ex) { Debug.WriteLine($"Saving settings window placement failed: {ex}"); }
        };
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct NativePoint { public int X, Y; }

    [StructLayout(LayoutKind.Sequential)]
    private struct NativeRect { public int Left, Top, Right, Bottom; }

    [StructLayout(LayoutKind.Sequential)]
    private struct NativePlacement
    {
        public int Length, Flags, ShowCommand;
        public NativePoint MinimumPosition, MaximumPosition;
        public NativeRect NormalPosition;
        public static NativePlacement Create() => new() { Length = Marshal.SizeOf<NativePlacement>() };
    }

    [DllImport("user32.dll", SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool GetWindowPlacement(IntPtr window, ref NativePlacement placement);

    [DllImport("user32.dll", SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool SetWindowPlacement(IntPtr window, ref NativePlacement placement);
}
