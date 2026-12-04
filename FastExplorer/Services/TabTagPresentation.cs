using System.Globalization;
using System.IO;
using FastExplorer.Data;
using FastExplorer.Models;

namespace FastExplorer.Services;

internal static class TabTagPresentation
{
    private static readonly HashSet<ExplorerTab> Pending = new();
    private static bool _scheduled;

    internal static void RequestRefresh(ExplorerTab tab)
    {
        if (Application.Current is not { } app) return;
        Pending.Add(tab);
        ScheduleRefresh(app.Dispatcher);
    }

    internal static void RequestRefresh(IEnumerable<ExplorerTab> tabs)
    {
        if (Application.Current is not { } app) return;
        Pending.UnionWith(tabs);
        ScheduleRefresh(app.Dispatcher);
    }

    private static void ScheduleRefresh(System.Windows.Threading.Dispatcher dispatcher)
    {
        if (_scheduled || Pending.Count == 0) return;
        _scheduled = true;
        // タブの復元とページ表示で同じパスが要求されても、1回の照会にまとめる。
        dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.Background, new Action(() =>
        {
            _scheduled = false;
            var tabs = Pending.ToArray();
            Pending.Clear();
            _ = RefreshAsync(tabs);
        }));
    }

    internal static bool CanTag(string path) => !string.IsNullOrWhiteSpace(path) &&
        Path.IsPathFullyQualified(path) && !NetworkBrowserService.IsNetworkContainer(path);

    internal static string Label(IReadOnlyList<string> names)
    {
        if (names.Count == 0) return string.Empty;
        var offsets = StringInfo.ParseCombiningCharacters(names[0]);
        var first = offsets.Length > 3 ? names[0][..offsets[3]] : names[0];
        return "[" + first + (names.Count > 1 ? " +" + (names.Count - 1) : string.Empty) + "]";
    }

    internal static async Task RefreshAsync(IEnumerable<ExplorerTab> tabs, TagDatabaseService? database = null)
    {
        var dispatcher = Application.Current?.Dispatcher;
        if (dispatcher == null) return;
        // Capture paths and versions on UI; navigation or a later notification invalidates the result.
        var targets = tabs.Distinct().Select(tab => (Tab: tab, Path: tab.CurrentPath, Version: ++tab.TagLoadGeneration)).ToArray();
        database ??= targets.Select(target => target.Tab.ViewModel?.TagDatabase).FirstOrDefault(db => db != null) ?? new();
        try
        {
            var paths = targets.Select(target => target.Path).Where(CanTag).Distinct(StringComparer.OrdinalIgnoreCase).ToArray();
            var tags = paths.Length == 0 ? new Dictionary<string, List<TagDto>>() :
                await database.ReadAsync((conn, ct) => TagLookupRepository.GetTagsByPathsAsync(conn, paths, null, ct),
                    new Dictionary<string, List<TagDto>>());
            await dispatcher.InvokeAsync(() =>
            {
                foreach (var target in targets)
                {
                    if (target.Tab.TagLoadGeneration != target.Version || target.Tab.CurrentPath != target.Path) continue;
                    target.Tab.SetFolderTags(tags.TryGetValue(target.Path, out var found)
                        ? found.Select(tag => tag.displayName) : Array.Empty<string>());
                }
            });
        }
        catch { /* A failed read must not replace a newer display. */ }
    }
}
