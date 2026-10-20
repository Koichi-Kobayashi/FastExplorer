using System.IO;
using FastExplorer.Models;

namespace FastExplorer.Services;

public partial class FileSystemService
{
    internal sealed record RenameResult(bool Success, RenameOperation? History, string? Error);
    private static readonly object RenameGate = new();
    private static readonly HashSet<string> PendingRenames = new(StringComparer.OrdinalIgnoreCase);

    internal Task<RenameResult> RenameItemWithHistoryAsync(string oldPath, string newName)
    {
        var source = Path.GetFullPath(oldPath);
        lock (RenameGate)
            if (!PendingRenames.Add(source)) return Task.FromResult(new RenameResult(false, null, "この項目の名前変更は既に処理中です。"));
        // Do not time out an in-flight SMB call and pretend that it was cancelled.
        // Keep tracking it, release the UI, and only report the observed result.
        return BackgroundFileWork.Run(() =>
        {
            try
            {
                if (!IsValidNewItemName(newName)) return new RenameResult(false, null, "無効なファイル名です。");
                var destination = Path.Combine(Path.GetDirectoryName(source)!, newName);
                var history = RenameOperation.FromPending(source, destination, Directory.Exists(source), this);
                return RenameItemCore(source, newName)
                    ? new RenameResult(true, history, null)
                    : new RenameResult(false, null, "名前変更に失敗しました。対象の存在と保存先の名前を確認してください。");
            }
            catch (Exception error) { return new RenameResult(false, null, error.Message); }
            finally { lock (RenameGate) PendingRenames.Remove(source); }
        });
    }
}
