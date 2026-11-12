using System.IO;
using System.Threading;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;

namespace FastExplorer.Helpers;

internal static class TabFileDrop
{
    internal static FileLocation? Validate(IReadOnlyList<string> paths, string destination, CancellationToken cancellation)
    {
        if (cancellation.IsCancellationRequested || paths.Count == 0 || !Path.IsPathFullyQualified(destination)) return null;
        try
        {
            if (!Directory.Exists(destination)) return null;
            FileTransfer.EnsureNoReparseAncestors(destination);
            var location = FileLocation.CaptureParents(Path.Combine(destination, "child"));
            if (location == null) return null;

            // Directory identities also catch aliases such as short names and mapped drives.
            var ancestors = new HashSet<FileIdentity>();
            for (string? path = Path.TrimEndingDirectorySeparator(destination); path != null; path = Path.GetDirectoryName(path))
            {
                if (FileIdentity.CaptureTarget(path) is not { } identity) return null;
                ancestors.Add(identity);
            }
            var parents = new Dictionary<string, FileIdentity>(StringComparer.OrdinalIgnoreCase);
            var destinationIdentity = FileIdentity.CaptureTarget(destination);
            bool files = false, folders = false;
            foreach (string path in paths)
            {
                if (cancellation.IsCancellationRequested || !Path.IsPathFullyQualified(path) ||
                    ExplorerPageViewModel.IsNoOpDrop(path, destination)) return null;
                string source = Path.TrimEndingDirectorySeparator(Path.GetFullPath(path));
                if (Path.GetDirectoryName(source) is not { } parent) return null;
                if (!parents.TryGetValue(parent, out var parentIdentity))
                {
                    if (FileIdentity.CaptureTarget(parent) is not { } identity) return null;
                    parents[parent] = parentIdentity = identity;
                }
                if (parentIdentity == destinationIdentity) return null;

                var attributes = File.GetAttributes(source);
                if ((attributes & FileAttributes.Directory) != 0)
                {
                    if (FileIdentity.CaptureTarget(source) is not { } identity || ancestors.Contains(identity)) return null;
                    folders = true;
                }
                else files = true;
            }
            return FileIdentity.CanAddChildren(destination, files, folders) && location.IsCurrent ? location : null;
        }
        catch (Exception error) when (error is IOException or UnauthorizedAccessException or ArgumentException or NotSupportedException)
        {
            return null;
        }
    }

    internal static DragDropEffects GetEffect(IReadOnlyList<string> paths, string destination,
        DragDropKeyStates keys, DragDropEffects allowed)
    {
        if ((keys & (DragDropKeyStates.AltKey | DragDropKeyStates.RightMouseButton)) != 0 ||
            (keys & (DragDropKeyStates.ControlKey | DragDropKeyStates.ShiftKey)) ==
            (DragDropKeyStates.ControlKey | DragDropKeyStates.ShiftKey))
            return DragDropEffects.None;

        var representative = DragDropEffects.None;
        foreach (string path in paths)
        {
            if (!Path.IsPathFullyQualified(path) || ExplorerPageViewModel.IsNoOpDrop(path, destination))
                return DragDropEffects.None;
            var effect = FileDropInput.GetEffect(path, destination, keys, allowed);
            // The existing transfer service preserves the source on cross-drive moves.
            if (effect == DragDropEffects.None ||
                (effect == DragDropEffects.Move && ExplorerPageViewModel.IsDifferentDrive(path, destination)))
                return DragDropEffects.None;
            if (representative == DragDropEffects.None) representative = effect;
        }
        return representative;
    }
}
