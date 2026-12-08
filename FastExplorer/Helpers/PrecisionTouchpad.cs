using System.Runtime.InteropServices;
using static Vanara.PInvoke.User32;

namespace FastExplorer.Helpers;

internal static unsafe class PrecisionTouchpad
{
    // These APIs are exported by ordinal on supported versions of Windows.
    private static readonly nint User32 = GetModuleHandle("user32.dll");
    private static readonly delegate* unmanaged[Stdcall]<nint, int, int> RegisterWindow =
        (delegate* unmanaged[Stdcall]<nint, int, int>)GetProcAddress(User32, 2689);
    private static readonly delegate* unmanaged[Stdcall]<uint, uint*, POINTER_TOUCH_INFO*, int> ReadFrame =
        (delegate* unmanaged[Stdcall]<uint, uint*, POINTER_TOUCH_INFO*, int>)GetProcAddress(User32, 2693);

    public static bool TrySetEnabled(nint hwnd, bool enabled) =>
        OperatingSystem.IsWindowsVersionAtLeast(10, 0, 26100) &&
        RegisterWindow != null && ReadFrame != null && RegisterWindow(hwnd, enabled ? 1 : 0) != 0;

    public static bool TryReadTwoContacts(uint pointerId, out POINTER_INFO first, out POINTER_INFO second)
    {
        POINTER_TOUCH_INFO* frame = stackalloc POINTER_TOUCH_INFO[2];
        uint count = 2;
        if (ReadFrame(pointerId, &count, frame) == 0 || count != 2)
        {
            first = second = default;
            return false;
        }

        first = frame[0].pointerInfo;
        second = frame[1].pointerInfo;
        if (first.pointerId > second.pointerId)
            (first, second) = (second, first);
        return true;
    }

    public static bool IsPanningEnabled()
    {
        const uint getTouchpadParameters = 0x00AE;
        const uint panEnabled = 1 << 7;
        var parameters = new TouchpadParameters { Version = 1 };
        return SystemParametersInfo(getTouchpadParameters, (uint)sizeof(TouchpadParameters), &parameters, 0) != 0 &&
            (parameters.Settings & panEnabled) != 0;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct TouchpadParameters
    {
        public uint Version;
        public uint MaxSupportedContacts;
        public uint LegacyTouchpadFeatures;
        public uint DeviceFlags;
        public uint Settings;
        public uint SensitivityLevel;
        public uint CursorSpeed;
        public uint FeedbackIntensity;
        public uint ClickForceSensitivity;
        public uint RightClickZoneWidth;
        public uint RightClickZoneHeight;
    }

    [DllImport("kernel32.dll", EntryPoint = "GetModuleHandleW", ExactSpelling = true, CharSet = CharSet.Unicode)]
    private static extern nint GetModuleHandle(string moduleName);

    [DllImport("kernel32.dll", ExactSpelling = true)]
    private static extern nint GetProcAddress(nint module, nint ordinal);

    [DllImport("user32.dll", EntryPoint = "SystemParametersInfoW", ExactSpelling = true)]
    private static extern int SystemParametersInfo(uint action, uint size, TouchpadParameters* data, uint flags);
}
