using System.ComponentModel;
using System.IO;
using FastExplorer.Helpers;

namespace FastExplorer.Services;

internal static class RenameErrors
{
    internal static string Message(Exception error)
    {
        // Wrappers used by move/lease code retain the original native cause.
        for (Exception? cause = error; cause != null; cause = cause.InnerException)
        {
            int code = cause is Win32Exception native ? native.NativeErrorCode :
                ((uint)cause.HResult & 0xffff0000u) == 0x80070000u ? cause.HResult & 0xffff : 0;
            var key = code switch
            {
                32 or 33 => "RenameErrorInUse",
                5 => "RenameErrorAccessDenied",
                80 or 183 => "RenameErrorAlreadyExists",
                2 or 3 => "RenameErrorNotFound",
                206 => "RenameErrorPathTooLong",
                123 => "InvalidFileNameCharacters",
                _ => null
            };
            if (key != null) return LocalizationHelper.GetString(key);
        }
        return LocalizationHelper.GetString(error switch
        {
            UnauthorizedAccessException => "RenameErrorAccessDenied",
            FileNotFoundException or DirectoryNotFoundException => "RenameErrorNotFound",
            PathTooLongException => "RenameErrorPathTooLong",
            _ => "RenameErrorFailed"
        });
    }
}
