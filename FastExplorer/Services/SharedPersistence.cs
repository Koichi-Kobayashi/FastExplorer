using System.IO;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;

namespace FastExplorer.Services;

// 設定とお気に入りの「再読込→差分反映→置換」を両実装で同じ排他区間にする。
internal static class SharedPersistence
{
    internal static string DirectoryPath => Environment.GetEnvironmentVariable("FAST_EXPLORER_SETTINGS_DIR") is { } path
        ? Path.IsPathFullyQualified(path) ? path : throw new IOException("An absolute settings path is required.")
        : Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "FastExplorer");

    internal static string Identity(string path) =>
        Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(Path.GetFullPath(path).ToUpperInvariant())));

    internal static void Locked(string path, Action action)
    {
        using var gate = new Mutex(false, @"Local\FastExplorer.SettingsWrite." + Identity(path));
        bool entered;
        try { entered = gate.WaitOne(TimeSpan.FromSeconds(2)); }
        catch (AbandonedMutexException) { entered = true; }
        if (!entered) throw new IOException("Window settings are being saved by another window.");
        try { action(); }
        finally { gate.ReleaseMutex(); }
    }

    // 設定を UI スレッドでスナップショット化した後、再読込と Flush(true) は順番にワーカーで行う。
    // アプリの外からサービスを利用する場合は、保存結果を呼び出し元が直ちに確認できるよう同期で行う。
    private static readonly object QueueLock = new();
    private static Task _tail = Task.CompletedTask;
    internal static void Submit(Action save)
    {
        if (System.Windows.Application.Current is not App)
        {
            save();
            return;
        }
        lock (QueueLock)
        {
            _tail = _tail.ContinueWith(_ =>
            {
                try { save(); }
                catch (Exception ex) { System.Diagnostics.Trace.WriteLine(ex); }
            }, CancellationToken.None, TaskContinuationOptions.None, TaskScheduler.Default);
        }
    }
    internal static void Flush()
    {
        Task pending;
        lock (QueueLock) pending = _tail;
        pending.GetAwaiter().GetResult();
    }

    private static T Retry<T>(Func<T> action)
    {
        for (int i = 0; ; i++)
        {
            try { return action(); }
            catch (IOException error) when (i < 3 && (error.HResult & 0xffff) is 32 or 33)
            { Thread.Sleep(i switch { 0 => 10, 1 => 30, _ => 60 }); }
        }
    }

    private static readonly JsonDocumentOptions Read = new() { AllowTrailingCommas = true, CommentHandling = JsonCommentHandling.Skip };
    private static readonly JsonSerializerOptions Write = new(WindowSettingsService.ReadOptions) { WriteIndented = true };
    internal static JsonObject Snapshot(WindowSettings value) => JsonNode.Parse(JsonSerializer.Serialize(value, Write))!.AsObject();
    internal static JsonArray Favorites(IEnumerable<Models.FavoriteItem> value) => JsonNode.Parse(JsonSerializer.Serialize(value, Write))!.AsArray();

    private static void Update(string file, Func<JsonNode?, JsonNode> edit) => Locked(file, () =>
    {
        JsonNode? disk;
        try { disk = JsonNode.Parse(Retry(() => File.ReadAllText(file)), null, Read) ?? throw new JsonException(); }
        catch (FileNotFoundException) { disk = null; }
        var original = disk?.DeepClone();
        var next = edit(disk);
        if (JsonNode.DeepEquals(original, next)) return;
        var tmp = file + ".tmp." + Guid.NewGuid().ToString("N");
        try
        {
            using (var stream = new FileStream(tmp, FileMode.CreateNew, FileAccess.Write, FileShare.None))
            {
                JsonSerializer.Serialize(stream, next, Write);
                stream.Flush(true);
            }
            Retry(() =>
            {
                if (original == null) File.Move(tmp, file);
                else File.Replace(tmp, file, null);
                return true;
            });
        }
        finally
        {
            try { File.Delete(tmp); }
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }
        }
    });

    // 型付きモデルから消える拡張プロパティは、ディスク上のノードを土台に残す。
    private static JsonNode? Overlay(JsonNode? old, JsonNode? current, JsonNode? disk, string property)
    {
        if (current is JsonObject obj && disk is JsonObject result)
        {
            result = (JsonObject)result.DeepClone();
            foreach (var (name, value) in obj)
                if (old == null || !JsonNode.DeepEquals(old[name], value))
                    result[name] = Overlay(old?[name], value, result[name], name);
            return result;
        }
        if (current is JsonArray array && disk is JsonArray saved &&
            (property.EndsWith("TabGroups", StringComparison.Ordinal) || property == "DetailsColumns"))
        {
            var before = old as JsonArray ?? new();
            var next = new JsonArray();
            foreach (var item in array.OfType<JsonObject>())
            {
                bool Same(JsonNode? node) => node is JsonObject row && JsonNode.DeepEquals(row["Id"], item["Id"]);
                next.Add(Overlay(before.FirstOrDefault(Same), item, saved.FirstOrDefault(Same), ""));
            }
            if (property == "DetailsColumns")
                foreach (var item in saved.OfType<JsonObject>())
                    if (!array.OfType<JsonObject>().Any(x => JsonNode.DeepEquals(x["Id"], item["Id"])) && !Models.DetailsColumnSetting.Defaults().Any(c => c.Id == item["Id"]?.ToString()))
                        next.Add(item.DeepClone());
            return next;
        }
        return current?.DeepClone();
    }

    private static readonly string[] Session = [
        "Width","Height","Left","Top","State","IsSplitPaneEnabled",
        "TabPaths","TabLocks","TabGroupIds","TabGroups","SelectedTabIndex",
        "LeftPaneTabPaths","LeftPaneTabLocks","LeftPaneTabGroupIds","LeftPaneTabGroups","SelectedLeftPaneTabIndex",
        "RightPaneTabPaths","RightPaneTabLocks","RightPaneTabGroupIds","RightPaneTabGroups","SelectedRightPaneTabIndex",
        "LeftSideTabWidth","RightSideTabWidth","LeftSideTabVerticalOffset","RightSideTabVerticalOffset"
    ];

    internal static void Save(string file, JsonObject old, JsonObject now, bool allowSession) => Update(file, node =>
    {
        var latest = node?.AsObject() ?? new JsonObject();
        var model = latest.Deserialize<WindowSettings>(WindowSettingsService.ReadOptions) ?? throw new JsonException();
        var disk = Snapshot(model);
        bool Changed(string key) => !JsonNode.DeepEquals(now[key], old[key]);
        var active = now["IsSplitPaneEnabled"]!.GetValue<bool>() ? "LeftPaneTabPaths" : "TabPaths";
        bool replace = allowSession && Session.Any(Changed) && now[active] is JsonArray {Count: > 0}
            && (active == "TabPaths" || now["RightPaneTabPaths"] is JsonArray {Count: > 0})
            && (node == null || Session.All(k => JsonNode.DeepEquals(old[k], disk[k])));
        foreach (var (key, value) in now)
        {
            if (key is "QuickAccessFolderUsages" or "QuickAccessRecentFolderPaths") continue;
            if (Session.Contains(key) ? !replace && node != null : !Changed(key) && node != null) continue;
            latest[key] = Overlay(old[key], value, latest[key], key);
        }
        if (node == null || Changed("QuickAccessFolderUsages"))
        {
            var usages = (latest["QuickAccessFolderUsages"] as JsonArray ?? new()).OfType<JsonObject>().Select(x => x.DeepClone().AsObject()).ToList();
            foreach (var item in now["QuickAccessFolderUsages"]!.AsArray().OfType<JsonObject>())
            {
                bool Match(JsonNode? row) => string.Equals(row?["Path"]?.ToString(), item["Path"]?.ToString(), StringComparison.OrdinalIgnoreCase);
                var previous = old["QuickAccessFolderUsages"]!.AsArray().FirstOrDefault(Match);
                var found = usages.FirstOrDefault(Match);
                if (found == null) { if (previous == null || node == null) usages.Add(item.DeepClone().AsObject()); continue; }
                long delta = item["AccessCount"]!.GetValue<int>() - (previous?["AccessCount"]?.GetValue<int>() ?? 0);
                found["AccessCount"] = Math.Clamp((found["AccessCount"]?.GetValue<int>() ?? 0) + Math.Max(0, delta), 0, int.MaxValue);
                found["LastAccessedUtcTicks"] = Math.Max(found["LastAccessedUtcTicks"]?.GetValue<long>() ?? 0, item["LastAccessedUtcTicks"]!.GetValue<long>());
            }
            var ordered = usages.OrderByDescending(x => x["AccessCount"]?.GetValue<long>()).ThenByDescending(x => x["LastAccessedUtcTicks"]?.GetValue<long>())
                .Take(Math.Max(1, latest["QuickAccessRecentFoldersMaxCount"]?.GetValue<int>() ?? 10)).ToArray();
            latest["QuickAccessFolderUsages"] = new JsonArray(ordered);
            latest["QuickAccessRecentFolderPaths"] = ordered.Length == 0 ? now["QuickAccessRecentFolderPaths"]?.DeepClone()
                : new JsonArray(ordered.Select(row => row["Path"]?.DeepClone()).ToArray());
        }
        return latest;
    });

    internal static void SaveFavorites(string file, JsonArray old, JsonArray now) => Update(file, node =>
    {
        var latest = node?.AsArray() ?? new JsonArray();
        static JsonNode? Find(JsonArray rows, JsonNode? item) => rows.FirstOrDefault(x => x?["Id"]?.ToString() == item?["Id"]?.ToString()
            || string.Equals(x?["Path"]?.ToString(), item?["Path"]?.ToString(), StringComparison.OrdinalIgnoreCase));
        foreach (var row in old)
            if (Find(now, row) == null && Find(latest, row) is { } deleted) latest.Remove(deleted);
        foreach (var row in now)
        {
            var before = Find(old, row);
            if (Find(latest, row) is { } match)
            {
                if (!JsonNode.DeepEquals(before, row)) latest[latest.IndexOf(match)] = Overlay(before, row, match, "");
            }
            else if (before == null || node == null) latest.Add(row?.DeepClone());
        }
        return latest;
    });
}
