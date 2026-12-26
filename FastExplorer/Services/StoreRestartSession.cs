using System.IO;
using System.Runtime.InteropServices;
using System.Text.Json;

namespace FastExplorer.Services;

/// <summary>One restart ticket per explorer process, independent of shared user settings.</summary>
internal sealed class StoreRestartSession : IDisposable
{
    internal const string Argument = "--store-restart";
    // Permit patch restarts only. In particular, do not include RESTART_NO_PATCH (4).
    internal const uint RestartFlags = 1 | 2 | 8;
    private readonly FileStream _lease;
    private readonly string _path;
    private Snapshot? _lastSaved;
    internal string Token { get; }
    internal string CommandLine => $"{Argument} {Token}";
    internal sealed record Snapshot(string SettingsJson, bool WasResident, int ActivePane = 0, bool Prewarmed = false);

    internal StoreRestartSession(string directory, string? token = null)
    {
        Token = token ?? Guid.NewGuid().ToString("N");
        if (!Guid.TryParseExact(Token, "N", out _)) throw new ArgumentException("Invalid restart ticket.");
        Directory.CreateDirectory(directory);
        // Crash/forced-shutdown checkpoints have no reliable completion notification.
        // Bound their retention, but never remove a ticket leased by a running process.
        foreach (string stale in Directory.EnumerateFiles(directory, "*.json"))
        {
            try
            {
                if (Path.GetFileNameWithoutExtension(stale) == Token ||
                    File.GetLastWriteTimeUtc(stale) >= DateTime.UtcNow.AddDays(-7)) continue;
                using var staleLease = new FileStream(Path.ChangeExtension(stale, ".lock"), FileMode.OpenOrCreate,
                    FileAccess.ReadWrite, FileShare.None, 4096, FileOptions.DeleteOnClose);
                File.Delete(stale);
            }
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }
        }
        _path = Path.Combine(directory, Token + ".json");
        // Retain the lease for the entire process lifetime, including after consuming a ticket.
        _lease = new FileStream(Path.Combine(directory, Token + ".lock"), FileMode.OpenOrCreate,
            FileAccess.ReadWrite, FileShare.None, 4096, FileOptions.DeleteOnClose);
    }

    internal int Register() => RegisterApplicationRestart(CommandLine, RestartFlags);
    internal static int Unregister() => UnregisterApplicationRestart();

    internal void Save(Snapshot snapshot)
    {
        if (snapshot == _lastSaved && File.Exists(_path)) return;
        var temporary = _path + ".tmp";
        using (var stream = new FileStream(temporary, FileMode.Create, FileAccess.Write, FileShare.None,
            4096, FileOptions.WriteThrough))
        {
            JsonSerializer.Serialize(stream, snapshot);
            stream.Flush(true);
        }
        File.Move(temporary, _path, true);
        _lastSaved = snapshot;
    }

    internal Snapshot Read() => JsonSerializer.Deserialize<Snapshot>(File.ReadAllText(_path))
        ?? throw new InvalidDataException("Restart session is empty.");

    // A duplicate/late activation cannot restore a consumed ticket after the lease is released.
    internal void Consume() => File.Delete(_path);
    public void Dispose() => _lease.Dispose();

    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, ExactSpelling = true)]
    private static extern int RegisterApplicationRestart(string commandLine, uint flags);
    [DllImport("kernel32.dll", ExactSpelling = true)]
    private static extern int UnregisterApplicationRestart();
}
