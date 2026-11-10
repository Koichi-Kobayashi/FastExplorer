using System.ComponentModel;
using FastExplorer.Helpers;

namespace FastExplorer.Services;

internal static class RenameErrors
{
    internal static (string Message, bool CanRetry) Describe(Exception error, bool directory)
    {
        // Move/lease wrappers retain the native exception as the innermost cause.
        var cause = error.GetBaseException();
        int code = NativeCode(cause);
        var key = code switch
        {
            32 => "RenameErrorInUse",
            33 => "RenameErrorLocked",
            5 => directory ? "RenameErrorDirectoryAccessDenied" : "RenameErrorAccessDenied",
            80 or 183 => "RenameErrorAlreadyExists",
            2 or 3 => "RenameErrorNotFound",
            206 => "RenameErrorPathTooLong",
            123 or 161 or 267 => "RenameErrorInvalidPath",
            51 or 53 or 54 or 58 or 59 or 64 or 67 or 1201 or 1222 or 1231 or 1232
                => "RenameErrorNetwork",
            _ => null
        };
        var message = key == null
            ? LocalizationHelper.GetString("RenameFailedWithError", new object[] { FormatDetails(cause, code) })
            : LocalizationHelper.GetString(key);
        if (key == "RenameErrorNetwork")
            message += $"{Environment.NewLine}{Environment.NewLine}{cause.Message} (Win32 {code})";
        // Windows can report access denied when a directory contains an open file.
        return (message, code is 32 or 33 || (code == 5 && directory));
    }

    private static string FormatDetails(Exception cause, int code) => code != 0
        ? $"{cause.Message} (Win32 {code}, HRESULT 0x{cause.HResult:X8})"
        : $"{cause.Message} (HRESULT 0x{cause.HResult:X8})";

    internal static int NativeCode(Exception cause) => cause is Win32Exception native ? native.NativeErrorCode :
        ((uint)cause.HResult & 0xffff0000u) == 0x80070000u ? cause.HResult & 0xffff : 0;
}
