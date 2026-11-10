using System.IO;
using FastExplorer.Models;
using FastExplorer.Helpers;
using Microsoft.Extensions.Logging;

namespace FastExplorer.Services;

public partial class FileSystemService
{
    internal sealed record RenameResult(bool Success, RenameOperation? History, string? Error, long? Size = null,
        Func<Task<RenameResult>>? Retry = null);
    private static readonly object RenameGate = new();
    private static readonly HashSet<string> PendingRenames = new(StringComparer.OrdinalIgnoreCase);

    internal Task<RenameResult> RenameItemWithHistoryAsync(string oldPath, string newName)
    {
        string source;
        try { source = Path.GetFullPath(oldPath); }
        catch (ArgumentException)
        {
            return Task.FromResult(new RenameResult(false, null, LocalizationHelper.GetString("RenameErrorInvalidPath")));
        }
        return RunRenameAsync(source, newName, pending: null);
    }

    private Task<RenameResult> RunRenameAsync(string source, string newName, RenameOperation? pending)
    {
        lock (RenameGate)
            if (!PendingRenames.Add(source)) return Task.FromResult(new RenameResult(false, null, LocalizationHelper.GetString("RenameErrorInProgress")));
        // Do not time out an in-flight SMB call and pretend that it was cancelled.
        // Keep tracking it, release the UI, and only report the observed result.
        return BackgroundFileWork.Run(() =>
        {
#if DEBUG
            using var operation = RenameDiagnostics.BeginOperation();
#endif
            try
            {
                if (!IsValidNewItemName(newName)) return new RenameResult(false, null, LocalizationHelper.GetString("InvalidFileNameCharacters"));
                var parent = Path.GetDirectoryName(source);
                if (parent == null) return new RenameResult(false, null, LocalizationHelper.GetString("RenameErrorInvalidPath"));
                var destination = Path.Combine(parent, newName);
                if (source == destination) return new RenameResult(false, null, LocalizationHelper.GetString("RenameErrorFailed"));
#if DEBUG
                using (RenameDiagnostics.Measure("history.capture"))
#endif
                    pending ??= CaptureRename(source, destination);
#if DEBUG
                using (RenameDiagnostics.Measure("rename.core"))
#endif
                    ExecuteRename(pending);
                long? size = null;
                if (!pending.IsDirectory)
                {
#if DEBUG
                    using var metadata = RenameDiagnostics.Measure("metadata.after-rename");
#endif
                    // Attribute metadata only: never open/read the placeholder's contents.
                    try { size = new FileInfo(destination).Length; }
                    catch { /* Rename committed. Keep the old metadata until the next listing. */ }
                }
                return new RenameResult(true, pending, null, size);
            }
            catch (Exception error)
            {
                LogRenameError(error, source);
                var (message, canRetry) = RenameErrors.Describe(error, pending?.IsDirectory == true);
                return new RenameResult(false, null, message, Retry: canRetry && pending != null
                    ? () => RunRenameAsync(source, newName, pending) : null);
            }
            finally { lock (RenameGate) PendingRenames.Remove(source); }
        });
    }

    private RenameOperation CaptureRename(string source, string destination)
        => RenameOperation.FromPending(source, destination,
            File.GetAttributes(source).HasFlag(FileAttributes.Directory), this);

    protected virtual void ExecuteRename(RenameOperation operation) => operation.ExecutePending();

    private static void LogRenameError(Exception error, string source, string stage = "operation")
    {
#if DEBUG
        if (RenameDiagnostics.Log.IsEnabled())
            for (Exception? cause = error; cause != null; cause = cause.InnerException)
                RenameDiagnostics.Log.Failure(stage, cause.GetType().FullName ?? cause.GetType().Name,
                    cause.HResult, RenameErrors.NativeCode(cause));
#endif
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
#if DEBUG
        using var timing = RenameDiagnostics.Measure("tags.after-rename");
#endif
        try { _updateMovedTags(source, destination); }
        catch (Exception error) { LogRenameError(error, source, "tags.after-rename"); } // Native rename already committed.
        return moved;
    }
}
