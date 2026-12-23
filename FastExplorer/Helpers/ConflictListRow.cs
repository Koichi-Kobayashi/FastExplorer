using System.ComponentModel;
using System.IO;
using System.Runtime.CompilerServices;
using FastExplorer.Services;

namespace FastExplorer.Helpers;

internal enum ConflictAction { Unselected, Replace, Skip, KeepBoth }
internal sealed record ConflictActionOption(ConflictAction Value, string Label);

// UI state only. A row never executes or registers a transfer when its selection changes.
internal sealed class ConflictListRow(ConflictPath path, string sourceBase, string destinationBase,
    IReadOnlyList<ConflictActionOption>? actions = null) : INotifyPropertyChanged
{
    internal ConflictPath Path { get; } = path;
    internal ConflictDetails? Details { get; private set; }
    private FastExplorer.Models.FileSystemItem? _icon;
    public FastExplorer.Models.FileSystemItem IconItem => _icon ??= new()
    { FullPath = Path.Source, Name = SourceName, Extension = System.IO.Path.GetExtension(Path.Source) };
    public string SourcePath => Path.Source;
    public string DestinationPath => Path.Destination;
    public string SourceLabel => ConflictResolutionView.Text("ConflictFrom", "コピー元");
    public string DestinationLabel => ConflictResolutionView.Text("ConflictTo", "コピー先");
    public string SourceInformation => Details is { } detail ? $"{ConflictResolutionView.FormatSize(detail.SourceSize)} · {detail.SourceModified:g}" : DetailText;
    public string DestinationInformation => Details is { } detail ? $"{ConflictResolutionView.FormatSize(detail.DestinationSize)} · {detail.DestinationModified:g}" : DetailText;
    public string SourceName => System.IO.Path.GetFileName(Path.Source);
    public string DestinationName => System.IO.Path.GetFileName(Path.Destination);
    public string Name => SourceName + " → " + DestinationName;
    public string SourceDisplayPath => ShortPath(sourceBase, Path.Source);
    public string DestinationDisplayPath => ShortPath(destinationBase, Path.Destination);
    public string Location => ShortLocation(sourceBase, Path.Source) + " → " + ShortLocation(destinationBase, Path.Destination);
    public string AbsolutePaths => Path.Source + "\n→\n" + Path.Destination;
    public string DetailText => Details is { } detail
        ? $"{ConflictResolutionView.Text("ConflictFrom", "コピー元")}: {Path.Source}\n{ConflictResolutionView.FormatSize(detail.SourceSize)} · {detail.SourceModified:g}\n\n{ConflictResolutionView.Text("ConflictTo", "コピー先")}: {Path.Destination}\n{ConflictResolutionView.FormatSize(detail.DestinationSize)} · {detail.DestinationModified:g}\n{System.IO.Path.GetExtension(Path.Source)}"
        : Error ?? ConflictResolutionView.Text("ConflictLoading", "ファイル情報を読み込んでいます…");
    public string? Error { get; private set; }
    private ConflictAction _action;
    public ConflictAction Action { get => _action; set { if (_action == value) return; _action = value; Notify(); } }
    private bool _expanded;
    public bool DetailsExpanded { get => _expanded; set { if (_expanded == value) return; _expanded = value; Notify(); } }
    private bool _compact;
    public bool IsCompact { get => _compact; set { if (_compact == value) return; _compact = value; Notify(); } }
    public IReadOnlyList<ConflictActionOption> Actions { get; } = actions ?? CreateActions();
    public string DetailLabel => ConflictResolutionView.Text("ConflictDetails", "詳細");
    public event PropertyChangedEventHandler? PropertyChanged;
    private void Notify([CallerMemberName] string? name = null) => PropertyChanged?.Invoke(this, new(name));

    internal void SetDetails(ConflictDetails? details, string? error)
    {
        Details = details; Error = error;
        if (error != null) Notify(nameof(Error));
        Notify(nameof(SourceInformation));
        Notify(nameof(DestinationInformation));
    }

    internal static IReadOnlyList<ConflictActionOption> CreateActions() => new[]
    {
        new ConflictActionOption(ConflictAction.Unselected, ConflictResolutionView.Text("ConflictChooseAction", "操作を選択")),
        new ConflictActionOption(ConflictAction.Replace, ConflictResolutionView.Text("ConflictReplace", "ファイルを置き換える")),
        new ConflictActionOption(ConflictAction.Skip, ConflictResolutionView.Text("ConflictListSkip", "スキップする")),
        new ConflictActionOption(ConflictAction.KeepBoth, ConflictResolutionView.Text("ConflictKeepBoth", "名前を変更して両方保持"))
    };

    internal static string CommonParent(IEnumerable<string> paths)
    {
        var parents = paths.Select(path => System.IO.Path.GetDirectoryName(System.IO.Path.GetFullPath(path))!).ToArray();
        string? common = parents.FirstOrDefault();
        while (common != null && parents.Any(parent => !parent.Equals(common, StringComparison.OrdinalIgnoreCase)
            && !parent.StartsWith(System.IO.Path.TrimEndingDirectorySeparator(common) + System.IO.Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase)))
            common = System.IO.Path.GetDirectoryName(common);
        return common ?? string.Empty;
    }

    private static string ShortLocation(string root, string file)
    {
        return System.IO.Path.GetDirectoryName(ShortPath(root, file)) ?? file;
    }

    private static string ShortPath(string root, string file)
    {
        if (string.IsNullOrEmpty(root)) return file;
        var relative = System.IO.Path.GetRelativePath(root, file);
        // A late conflict outside the planned roots must keep its absolute identity.
        if (System.IO.Path.IsPathRooted(relative) || relative == ".."
            || relative.StartsWith(".." + System.IO.Path.DirectorySeparatorChar, StringComparison.Ordinal)) return file;
        var name = System.IO.Path.GetFileName(System.IO.Path.TrimEndingDirectorySeparator(root));
        return name.Length == 0 ? file : System.IO.Path.Combine(name, relative);
    }
}
