using System.Windows;
using System.Windows.Input;
using FastExplorer.Models;
using FastExplorer.ViewModels.Pages;

namespace FastExplorer.Helpers;

internal static class FileDropInput
{
    internal static List<string> GetPaths(IDataObject data)
    {
        // FileDropはドラッグ開始時のパス。Watcherが書き換える一覧項目より優先する。
        static List<string> Unique(IEnumerable<string> paths) => paths.Where(p => !string.IsNullOrWhiteSpace(p))
            .Distinct(StringComparer.OrdinalIgnoreCase).ToList();
        if (data.GetDataPresent(DataFormats.FileDrop) && data.GetData(DataFormats.FileDrop) is string[] paths)
        {
            var filePaths = Unique(paths);
            if (filePaths.Count > 0) return filePaths;
        }
        if (data.GetDataPresent("FileSystemItems") && data.GetData("FileSystemItems") is IEnumerable<FileSystemItem> items)
        {
            var itemPaths = Unique(items.Where(i => i != null).Select(i => i.FullPath));
            if (itemPaths.Count > 0) return itemPaths;
        }
        if (data.GetDataPresent("FileSystemItem") && data.GetData("FileSystemItem") is FileSystemItem item && !string.IsNullOrWhiteSpace(item.FullPath))
            return [item.FullPath];
        return [];
    }

    internal static bool ForceCopy(DragDropKeyStates keys, DragDropEffects allowed)
        => keys.HasFlag(DragDropKeyStates.ControlKey) || (!keys.HasFlag(DragDropKeyStates.ShiftKey) && !allowed.HasFlag(DragDropEffects.Move));

    internal static bool ForceMove(DragDropKeyStates keys) =>
        !keys.HasFlag(DragDropKeyStates.ControlKey) && keys.HasFlag(DragDropKeyStates.ShiftKey);

    internal static DragDropEffects GetEffect(string source, string destination, DragDropKeyStates keys, DragDropEffects allowed)
    {
        var effect = ExplorerPageViewModel.ShouldCopyDropWithIntent(source, destination, ForceCopy(keys, allowed), ForceMove(keys))
            ? DragDropEffects.Copy : DragDropEffects.Move;
        return allowed.HasFlag(effect) ? effect : DragDropEffects.None;
    }
}
