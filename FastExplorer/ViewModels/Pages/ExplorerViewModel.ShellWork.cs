using System.IO;
using System.Text.RegularExpressions;
using FastExplorer.Helpers;
using FastExplorer.Models;
using FastExplorer.Services;

namespace FastExplorer.ViewModels.Pages;

public partial class ExplorerViewModel
{
    private static readonly StaWorkScheduler ShortcutWorker = new(1);
    private static readonly StaWorkScheduler FileOpenWorker = new(2);
    internal Action<string, string>? ShortcutCreatorOverride { get; set; }
    internal string? StartMenuDirectoryOverride { get; set; }
    internal Func<string, FileSystemItem> RecentFileMetadataReader { get; set; } = ReadRecentFileMetadata;
    private long _recentFileSerial;
    private readonly Dictionary<string, long> _recentFileVersions = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, int> _recentFilePending = new(StringComparer.OrdinalIgnoreCase);

    private static FileSystemItem ReadRecentFileMetadata(string path)
    {
        var file = new FileInfo(path);
        return new FileSystemItem { Name = file.Name, FullPath = file.FullName, Extension = file.Extension,
            Size = file.Length, LastModified = file.LastWriteTime, DateCreated = file.CreationTime, Attributes = file.Attributes };
    }

    public async Task AddToRecentFilesAsync(string filePath)
    {
        string path;
        try { path = Path.GetFullPath(filePath); } catch { return; }
        long version = ++_recentFileSerial;
        _recentFileVersions[path] = version;
        _recentFilePending[path] = _recentFilePending.GetValueOrDefault(path) + 1;
        var reader = RecentFileMetadataReader;
        try
        {
            var item = await Task.Run(() => reader(path));
            if (!_isClosed && _recentFileVersions.GetValueOrDefault(path) == version) RecordRecentFile(item, version);
        }
        catch { /* 開けないファイルの履歴は追加しない。 */ }
        finally
        {
            if (--_recentFilePending[path] == 0) _recentFilePending.Remove(path);
            TrimRecentFileVersions();
        }
    }

    private void RecordRecentFile(FileSystemItem item, long version)
    {
        _recentFileVersions[item.FullPath] = version;
        _recentFiles.RemoveAll(existing => existing.FullPath.Equals(item.FullPath, StringComparison.OrdinalIgnoreCase));
        int index = _recentFiles.FindIndex(existing => _recentFileVersions.GetValueOrDefault(existing.FullPath) < version);
        _recentFiles.Insert(index < 0 ? _recentFiles.Count : index, item);
        if (_recentFiles.Count > 20) _recentFiles.RemoveRange(20, _recentFiles.Count - 20);
        if (IsHomePage) RequestHomeWidgetsRefresh();
    }

    private void TrimRecentFileVersions()
    {
        var retained = _recentFiles.Select(item => item.FullPath).ToHashSet(StringComparer.OrdinalIgnoreCase);
        foreach (var path in _recentFileVersions.Keys.ToArray())
            if (!retained.Contains(path) && !_recentFilePending.ContainsKey(path)) _recentFileVersions.Remove(path);
    }

    private Task<T> RunShortcutWorkAsync<T>(Func<T> work)
        => BackgroundFileWork.RunAsync(() => ShortcutWorker.RunAsync(work));

    private string CreateUniqueShortcut(string parent, string target, string name, bool copyLink = false)
    {
        var baseName = Path.GetFileNameWithoutExtension(name);
        foreach (var invalid in Path.GetInvalidFileNameChars()) baseName = baseName.Replace(invalid, '_');
        if (string.IsNullOrWhiteSpace(baseName)) baseName = "Shortcut";
        string destination = Path.Combine(parent, baseName + ".lnk");
        for (int i = 1; File.Exists(destination) || Directory.Exists(destination); i++)
            destination = Path.Combine(parent, $"{baseName} ({i}).lnk");
        var publication = new FilePublication(destination, overwrite: false);
        string stage = Path.Combine(parent, ".fastexplorer-" + Guid.NewGuid() + ".lnk");
        try
        {
            if (copyLink) File.Copy(target, stage, overwrite: false);
            else if (ShortcutCreatorOverride is { } create) create(stage, target);
            else CreateShortcut(stage, target);
            publication.Publish(stage);
            return destination;
        }
        finally { if (File.Exists(stage)) File.Delete(stage); }
    }

    internal Task<string?> CreateShortcutInFolderAsync(string parent, string target, string? name = null, bool copyLink = false)
        => RunShortcutWorkAsync(() =>
        {
            if (!Directory.Exists(parent) || (!File.Exists(target) && !Directory.Exists(target))) return null;
            return CreateUniqueShortcut(parent, target, name ?? Path.GetFileName(target) + ".lnk", copyLink);
        });

    internal Task<int> PasteShortcutDataAsync(string parent, string[] paths, string? text)
        => RunShortcutWorkAsync(() =>
        {
            if (!Directory.Exists(parent)) return 0;
            int count = 0;
            foreach (var path in paths.Distinct(StringComparer.OrdinalIgnoreCase))
            {
                if (!File.Exists(path) && !Directory.Exists(path)) continue;
                bool copy = path.EndsWith(".lnk", StringComparison.OrdinalIgnoreCase) && File.Exists(path);
                string name = copy ? Path.GetFileName(path) : Path.GetFileName(path.TrimEnd('\\', '/')) + ".lnk";
                CreateUniqueShortcut(parent, path, name, copy); ++count;
            }
            if (count != 0 || string.IsNullOrWhiteSpace(text)) return count;
            // A whole path (including spaces) wins over tokenization. Otherwise process
            // all copied paths, rather than returning after the first matching token.
            var whole = text.Trim().Trim('"', '\'');
            IEnumerable<string> candidates = File.Exists(whole) || Directory.Exists(whole) ? [whole] :
                text.Split(['\r', '\n'], StringSplitOptions.RemoveEmptyEntries).SelectMany(line =>
                {
                    var target = line.Trim().Trim('"', '\'');
                    return File.Exists(target) || Directory.Exists(target) ? new[] { target } :
                        Regex.Matches(line, "\\\"([^\\\"]+)\\\"|'([^']+)'|\\S+")
                            .Select(match => match.Value.Trim('"', '\''));
                });
            foreach (var target in candidates.Distinct(StringComparer.OrdinalIgnoreCase))
            {
                if (!File.Exists(target) && !Directory.Exists(target)) continue;
                CreateUniqueShortcut(parent, target, Path.GetFileName(target.TrimEnd('\\', '/')) + ".lnk");
                ++count;
            }
            return count;
        });

    private static string[] ReadShortcutDropPaths(System.Windows.IDataObject data)
    {
        try { return data.GetData(System.Windows.DataFormats.FileDrop) as string[] ?? []; }
        catch { return []; }
    }

    private static string? ReadShortcutText(System.Windows.IDataObject data)
    {
        try { return data.GetData(System.Windows.DataFormats.UnicodeText) as string ?? data.GetData(System.Windows.DataFormats.Text) as string; }
        catch { return null; }
    }
}
