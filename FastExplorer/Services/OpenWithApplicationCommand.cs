using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using static Vanara.PInvoke.ShlwApi;

namespace FastExplorer.Services;

/// <summary>Shellが返したWin32アプリ識別名から、そのアプリの登録コマンドを解決する。</summary>
internal static class OpenWithApplicationCommand
{
    [DllImport("shell32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern IntPtr CommandLineToArgvW(string commandLine, out int count);
    [DllImport("kernel32.dll")]
    private static extern IntPtr LocalFree(IntPtr memory);

    internal static ProcessStartInfo? Resolve(string application, string path)
    {
        // Packaged handlers expose an application ID, not a Win32 executable.
        if (!Path.IsPathFullyQualified(application) || !Path.GetExtension(application).Equals(".exe", StringComparison.OrdinalIgnoreCase))
            return null;
        if (!File.Exists(application)) throw new FileNotFoundException("The selected application is no longer installed.", application);
        var name = Path.GetFileName(application);
        string? Query(ASSOCSTR kind)
        {
            var buffer = new StringBuilder(32768);
            uint length = (uint)buffer.Capacity;
            var result = AssocQueryString(ASSOCF.ASSOCF_OPEN_BYEXENAME, kind, name, "open", buffer, ref length);
            return (int)result == 0 ? buffer.ToString() : null;
        }
        // Do not turn DDE, COM or drop-target activation into a new process.
        if (!string.IsNullOrWhiteSpace(Query(ASSOCSTR.ASSOCSTR_DELEGATEEXECUTE)) ||
            !string.IsNullOrWhiteSpace(Query(ASSOCSTR.ASSOCSTR_DDECOMMAND)) ||
            !string.IsNullOrWhiteSpace(Query(ASSOCSTR.ASSOCSTR_DDEIFEXEC)) ||
            !string.IsNullOrWhiteSpace(Query(ASSOCSTR.ASSOCSTR_DDEAPPLICATION)) ||
            !string.IsNullOrWhiteSpace(Query(ASSOCSTR.ASSOCSTR_DDETOPIC)) ||
            !string.IsNullOrWhiteSpace(Query(ASSOCSTR.ASSOCSTR_DROPTARGET))) return null;
        var command = Query(ASSOCSTR.ASSOCSTR_COMMAND);
        var executable = Query(ASSOCSTR.ASSOCSTR_EXECUTABLE);
        if (string.IsNullOrWhiteSpace(command) || string.IsNullOrWhiteSpace(executable)) return null;
        return Create(application, executable, command, path);
    }

    internal static ProcessStartInfo? Create(string application, string executable, string command, string path)
    {
        executable = Environment.ExpandEnvironmentVariables(executable);
        // The application name can be shared by registrations. Never substitute
        // a different installation for the exact handler selected by the user.
        if (!Path.IsPathFullyQualified(executable) ||
            !Path.GetFullPath(executable).Equals(Path.GetFullPath(application), StringComparison.OrdinalIgnoreCase)) return null;
        var arguments = Split(Environment.ExpandEnvironmentVariables(command));
        if (arguments.Length == 0 || !Path.IsPathFullyQualified(arguments[0]) ||
            !Path.GetFullPath(arguments[0]).Equals(Path.GetFullPath(executable), StringComparison.OrdinalIgnoreCase)) return null;
        var result = new ProcessStartInfo(executable) { UseShellExecute = false };
        bool hasFile = false;
        foreach (var argument in arguments.Skip(1))
        {
            const string filePlaceholder = @"%[1lL*](?![A-Za-z0-9_])";
            var remainder = System.Text.RegularExpressions.Regex.Replace(argument, filePlaceholder, "");
            // Unknown Shell syntax or unresolved environment variables stay native.
            if (System.Text.RegularExpressions.Regex.IsMatch(remainder, @"%[A-Za-z0-9%]")) return null;
            var expanded = System.Text.RegularExpressions.Regex.Replace(argument, filePlaceholder, _ =>
            {
                hasFile = true;
                return path;
            });
            result.ArgumentList.Add(expanded);
        }
        return hasFile ? result : null;
    }

    private static string[] Split(string command)
    {
        var memory = CommandLineToArgvW(command, out var count);
        if (memory == IntPtr.Zero) throw new System.ComponentModel.Win32Exception(Marshal.GetLastWin32Error());
        try
        {
            var values = new string[count];
            for (int i = 0; i < count; i++) values[i] = Marshal.PtrToStringUni(Marshal.ReadIntPtr(memory, i * IntPtr.Size))!;
            return values;
        }
        finally { LocalFree(memory); }
    }
}
