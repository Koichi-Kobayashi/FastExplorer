using System.IO;
using System.Text.Json;
using System.Text.Json.Nodes;
using System.Text.Json.Serialization;

namespace FastExplorer.Services;

public partial class WindowSettingsService
{
    private static readonly JsonSerializerOptions WriteOptions = new()
    {
        WriteIndented = true,
        NumberHandling = JsonNumberHandling.AllowNamedFloatingPointLiterals
    };

    private string? _localSnapshot;
    private bool _published;

    internal static string ReadSettingsText(string path)
    {
        // ReplaceFile 中の短い共有違反・名前の切り替えも初回起動と誤認しない。
        using var gate = EnterSettingsGate(path);
        try { return ReadUnderGate(path); }
        finally { gate.ReleaseMutex(); }
    }

    private static string ReadUnderGate(string path)
    {
        using var stream = File.Open(path, FileMode.Open, FileAccess.Read, FileShare.Read | FileShare.Delete);
        using var reader = new StreamReader(stream);
        return reader.ReadToEnd();
    }

    private static Mutex EnterSettingsGate(string path)
    {
        var identity = System.Security.Cryptography.SHA256.HashData(System.Text.Encoding.UTF8.GetBytes(
            Path.GetFullPath(path).ToUpperInvariant()));
        var gate = new Mutex(false, @"Local\FastExplorer.SettingsWrite." + Convert.ToHexString(identity));
        try
        {
            if (!gate.WaitOne(TimeSpan.FromSeconds(2)))
                throw new IOException("Window settings are being saved by another window.");
        }
        catch (AbandonedMutexException) { /* The current thread acquired the abandoned mutex. */ }
        catch { gate.Dispose(); throw; }
        return gate;
    }

    private void PublishSettings(string tempPath, bool replace)
    {
        try
        {
            // 通常の読み手も同じ Mutex を使うため、同一ディレクトリの rename で公開できる。
            File.Move(tempPath, _settingsFilePath, overwrite: replace);
            return;
        }
        catch (UnauthorizedAccessException ex) when (replace && (ex.HResult & 0xffff) == 5)
        {
            // 削除共有を許す外部の読み手がいても MoveFileEx はアクセス拒否になる場合がある。
            // ReplaceFile でも拒否された場合は呼び出し側に返す。元ファイルは削除しない。
        }
        catch (IOException ex) when (replace && (ex.HResult & 0xffff) is 32 or 33)
        {
            // 以前のバージョンなど共有を許さない読み手の競合も下の上限内で扱う。
        }

        for (int attempt = 0; ; attempt++)
        {
            try
            {
                File.Replace(tempPath, _settingsFilePath, null);
                return;
            }
            catch (IOException ex) when (attempt < 3 && (ex.HResult & 0xffff) is 32 or 33)
            {
                // Retry sharing violations only.
                Thread.Sleep(4 << attempt);
            }
        }
    }

    // A session is a single logical value. Never mix indices, locks and paths from different windows.
    private static readonly string[][] Groups =
    [
        ["Width", "Height", "Left", "Top", "State"],
        ["TabPaths", "TabLocks", "TabGroupIds", "TabGroups", "SelectedTabIndex",
         "LeftPaneTabPaths", "LeftPaneTabLocks", "LeftPaneTabGroupIds", "LeftPaneTabGroups", "SelectedLeftPaneTabIndex",
         "RightPaneTabPaths", "RightPaneTabLocks", "RightPaneTabGroupIds", "RightPaneTabGroups", "SelectedRightPaneTabIndex"],
        ["ThemeColorName", "ThemeColorCode", "ThemeSecondaryColorCode", "ThemeThirdColorCode"],
        ["QuickAccessFolderUsages", "QuickAccessRecentFolderPaths"]
    ];

    private static string MergeChanges(string previous, string local, string disk)
    {
        var before = JsonNode.Parse(previous)!.AsObject();
        var after = JsonNode.Parse(local)!.AsObject();
        JsonObject latest;
        try
        {
            latest = JsonNode.Parse(disk, documentOptions: new JsonDocumentOptions {
                AllowTrailingCommas = true, CommentHandling = JsonCommentHandling.Skip
            }) as JsonObject ?? throw new JsonException();
        }
        catch (JsonException ex) { throw new IOException("Refusing to replace unreadable settings.", ex); }

        var changes = after.Where(p => !JsonNode.DeepEquals(p.Value, before[p.Key]))
            .Select(p => p.Key).ToHashSet(StringComparer.Ordinal);
        foreach (var group in Groups)
            if (group.Any(changes.Contains)) changes.UnionWith(group);
        // A new tab session chooses which set of paths to restore. A mode-only toggle
        // must not republish stale tab vectors from another window.
        if (changes.Contains(nameof(WindowSettings.TabPaths)))
            changes.Add(nameof(WindowSettings.IsSplitPaneEnabled));

        const string history = nameof(WindowSettings.QuickAccessFolderUsages);
        if (changes.Contains(history) && !JsonNode.DeepEquals(before[history], latest[history]) &&
            after[history] is JsonArray { Count: > 0 } && latest[history] is JsonArray)
        {
            // Apply only the local increases to the most recently published counters.
            var original = Usages(before);
            var merged = Usages(latest);
            foreach (var (path, usage) in Usages(after))
            {
                original.TryGetValue(path, out var old);
                long increase = (long)usage.AccessCount - (old?.AccessCount ?? 0);
                if (increase <= 0) continue;
                if (!merged.TryGetValue(path, out var item)) merged[path] = item = new() { Path = path };
                item.AccessCount = (int)Math.Min(int.MaxValue, item.AccessCount + increase);
                item.LastAccessedUtcTicks = Math.Max(item.LastAccessedUtcTicks, usage.LastAccessedUtcTicks);
            }
            const string maxCount = nameof(WindowSettings.QuickAccessRecentFoldersMaxCount);
            var limit = (changes.Contains(maxCount) ? after : latest)[maxCount]?.GetValue<int>() ?? 10;
            var recent = merged.Values.OrderByDescending(u => u.AccessCount).ThenByDescending(u => u.LastAccessedUtcTicks)
                .ThenBy(u => u.Path, StringComparer.OrdinalIgnoreCase).Take(Math.Clamp(limit, 1, 10)).ToArray();
            after[history] = JsonSerializer.SerializeToNode(recent);
            after[nameof(WindowSettings.QuickAccessRecentFolderPaths)] = JsonSerializer.SerializeToNode(recent.Select(u => u.Path));
        }
        foreach (string key in changes) latest[key] = after[key]?.DeepClone();
        return latest.ToJsonString(WriteOptions);

        static Dictionary<string, QuickAccessFolderUsage> Usages(JsonObject source)
        {
            var result = new Dictionary<string, QuickAccessFolderUsage>(StringComparer.OrdinalIgnoreCase);
            foreach (var item in source[history]?.Deserialize<List<QuickAccessFolderUsage>>() ?? [])
                if (!string.IsNullOrWhiteSpace(item?.Path)) result[item.Path] = item;
            return result;
        }
    }
}
