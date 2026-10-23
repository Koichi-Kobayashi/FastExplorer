using System.IO;
using FastExplorer.Models;
using FastExplorer.Helpers;
using Microsoft.Extensions.Logging;

namespace FastExplorer.Services;

public partial class FileSystemService
{
    internal sealed record RenameResult(bool Success, RenameOperation? History, string? Error, long? Size = null);
    private static readonly object RenameGate = new();
    private static readonly HashSet<string> PendingRenames = new(StringComparer.OrdinalIgnoreCase);

    internal Task<RenameResult> RenameItemWithHistoryAsync(string oldPath, string newName)
    {
        var source = Path.GetFullPath(oldPath);
        lock (RenameGate)
            if (!PendingRenames.Add(source)) return Task.FromResult(new RenameResult(false, null, LocalizationHelper.GetString("RenameErrorInProgress")));
        // Do not time out an in-flight SMB call and pretend that it was cancelled.
        // Keep tracking it, release the UI, and only report the observed result.
        return BackgroundFileWork.Run(() =>
        {
            using var operation = RenameDiagnostics.BeginOperation();
            try
            {
                if (!IsValidNewItemName(newName)) return new RenameResult(false, null, LocalizationHelper.GetString("InvalidFileNameCharacters"));
                var destination = Path.Combine(Path.GetDirectoryName(source)!, newName);
                RenameOperation history;
                using (RenameDiagnostics.Measure("history.capture"))
                    history = RenameOperation.FromPending(source, destination, Directory.Exists(source), this);
                bool renamed;
                using (RenameDiagnostics.Measure("rename.core")) renamed = RenameItemCore(source, newName);
                long? size = null;
                if (renamed)
                {
                    using var metadata = RenameDiagnostics.Measure("metadata.after-rename");
                    // Attribute metadata only: never open/read the placeholder's contents.
                    try { if (!Directory.Exists(destination)) size = new FileInfo(destination).Length; }
                    catch { /* Rename committed. Keep the old metadata until the next listing. */ }
                }
                return renamed
                    ? new RenameResult(true, history, null, size)
                    : new RenameResult(false, null, LocalizationHelper.GetString("RenameErrorFailed"));
            }
            catch (Exception error)
            {
                LogRenameError(error, source);
                return new RenameResult(false, null, RenameErrors.Message(error));
            }
            finally { lock (RenameGate) PendingRenames.Remove(source); }
        });
    }

    private static void LogRenameError(Exception error, string source, string stage = "operation")
    {
        try
        {
            (App.Services.GetService(typeof(ILoggerFactory)) as ILoggerFactory)?.CreateLogger("FastExplorer.Rename")
                .LogError(error, "Rename stage {Stage} failed for {Source}", stage, source);
        }
        catch { /* Logging must not change the observed file operation result. */ }
    }

    internal FileIdentity RenameExpectedItem(string source, string destination, bool directory, FileIdentity identity)
    {
        var moved = MoveExpectedItem(source, destination, directory, identity, updateTags: false);
        using var timing = RenameDiagnostics.Measure("tags.after-rename");
        try { _updateMovedTags(source, destination); }
        catch (Exception error) { LogRenameError(error, source, "tags.after-rename"); } // Native rename already committed.
        return moved;
    }
}
