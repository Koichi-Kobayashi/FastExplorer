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
        if (data.GetDataPresent(DataFormats.FileDrop) && data.GetData(DataFormats.FileDrop) is string[] paths)
            return paths.Where(p => !string.IsNullOrEmpty(p)).ToList();
        if (data.GetDataPresent("FileSystemItems") && data.GetData("FileSystemItems") is IEnumerable<FileSystemItem> items)
            return items.Where(i => i != null && !string.IsNullOrEmpty(i.FullPath)).Select(i => i.FullPath).ToList();
        if (data.GetDataPresent("FileSystemItem") && data.GetData("FileSystemItem") is FileSystemItem item && !string.IsNullOrEmpty(item.FullPath))
            return [item.FullPath];
        return [];
    }

    internal static bool ForceCopy(DragDropKeyStates keys, DragDropEffects allowed)
        => keys.HasFlag(DragDropKeyStates.ControlKey) || !allowed.HasFlag(DragDropEffects.Move);

    internal static DragDropEffects GetEffect(string source, string destination, DragDropKeyStates keys, DragDropEffects allowed)
    {
        var effect = ExplorerPageViewModel.ShouldCopyDrop(source, destination, ForceCopy(keys, allowed))
            ? DragDropEffects.Copy : DragDropEffects.Move;
        return allowed.HasFlag(effect) ? effect : DragDropEffects.None;
    }
}
