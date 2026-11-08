using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Runtime.CompilerServices;
using System.Text.Json;
using FastExplorer.Helpers;
using FastExplorer.Models;
using FastExplorer.Services;

internal static class Program
{
    private const BindingFlags Private = BindingFlags.Instance | BindingFlags.NonPublic;
    private static readonly string Root = Path.Combine(Path.GetTempPath(), "FastExplorer-additional-bugs-" + Guid.NewGuid());
    private static int checks;

    [STAThread]
    private static int Main()
    {
        Directory.CreateDirectory(Root);
        var audits = new (string Name, Action Check)[]
        {
            ("01 スラッシュ区切りの直接パスを開く", CheckForwardSlashPath),
            ("02 ドライブ相対パスを補完する", CheckDriveRelativeCompletion),
            ("03 仮想フォルダーとネットワークコンテナーへ移動する", CheckVirtualNavigation),
            ("04 UNCパスの親へ移動する", CheckNetworkParent),
            ("05 外部アプリへ対象パスを渡す", CheckExternalTargets),
            ("06 同じ場所を示すお気に入りを重複登録しない", CheckEquivalentFavorites),
            ("07 空のお気に入り名を補完する", CheckFavoriteLabels),
            ("08 不正な保存済みお気に入りを処理する", CheckInvalidFavorites),
            ("09 破損したお気に入りデータを保全する", CheckCorruptFavorites),
            ("10 PATH上のPowerShell 7を優先する", CheckPowerShellPreference),
            ("11 旧形式のお気に入りとピン留めの変更を保持する", CheckFavoritePins),
            ("12 標準ピンと翻訳名を保持する", CheckStandardPins),
            ("13 手動登録した標準フォルダーの表示名を翻訳する", CheckManualStandardFavorites)
        };
        int failures = 0;
        try
        {
            foreach (var audit in audits)
            {
                try { audit.Check(); Console.WriteLine("PASS " + audit.Name); }
                catch (Exception ex)
                {
                    failures++;
                    Console.WriteLine("FAIL " + audit.Name + ": " + (ex.InnerException ?? ex).Message);
                }
            }
            Console.WriteLine($"{audits.Length - failures}/{audits.Length} audits passed; {checks} assertions; {failures} failures.");
            return failures == 0 ? 0 : 1;
        }
        finally
        {
            if (Path.GetDirectoryName(Root) != Path.TrimEndingDirectorySeparator(Path.GetTempPath()))
                throw new InvalidOperationException("Unexpected test directory.");
            Directory.Delete(Root, true);
        }
    }

    private static void Assert(bool condition, string message)
    {
        checks++;
        if (!condition) throw new InvalidOperationException(message);
    }

    private static CommandBarService Service() => new(new FileSystemService((_, _) => { }));
    private static CommandResult Run(CommandBarService service, string input, string? currentPath = null) =>
        service.ExecuteCommandAsync(service.ParseInput(input, 0, currentPath ?? Root, true)).GetAwaiter().GetResult();

    private static void CheckForwardSlashPath()
    {
        string folder = Path.Combine(Root, "slash path"); Directory.CreateDirectory(folder);
        string rooted = folder[(Path.GetPathRoot(folder)!.Length - 1)..].Replace('\\', '/');
        var service = Service(); string? navigated = null; int target = -1;
        service.NavigationRequested += (path, pane) => { navigated = path; target = pane; return Task.CompletedTask; };
        foreach (string prefix in new[] { "", "r ", "/R " })
            Assert(Run(service, prefix + rooted).Success && navigated == folder && target == (prefix == "" ? 0 : 2),
                "Root-relative paths beginning with / must navigate on the pane's current drive.");
        Assert(service.GetSuggestions(rooted[..^2], Root).Any(s => s.DisplayText == "slash path"),
            "Forward-slash root-relative paths must complete.");
        Assert(Run(service, "refresh /R").Success && service.ParseInput("/R", 0, Root, true).CommandName == "",
            "Legacy pane options must remain supported.");
    }

    private static void CheckDriveRelativeCompletion()
    {
        string folder = Path.Combine(Root, "drive child"); Directory.CreateDirectory(folder);
        var service = Service(); string drive = Path.GetPathRoot(Root)![..2];
        foreach (string input in new[] { drive + "drive", "cd " + drive + "drive", "r cd " + drive + "drive" })
        {
            var candidate = service.GetSuggestions(input, Root).SingleOrDefault(s => s.DisplayText == "drive child");
            Assert(candidate != null, "C:prefix completion must search relative to the current folder on the same drive.");
            var context = service.ParseInput(candidate!.CompletionText, 0, Root, true);
            Assert(context.Arguments.Single() == folder + "\\" && context.TargetPane == (input.StartsWith("r ") ? 2 : 0),
                "Drive-relative completion must preserve the whole path and pane.");
        }
        string? navigated = null;
        service.NavigationRequested += (path, _) => { navigated = path; return Task.CompletedTask; };
        Assert(Run(service, "cd \"" + drive + "drive child\"").Success && navigated == folder,
            "Existing drive-relative execution must remain supported.");
    }

    private static void CheckVirtualNavigation()
    {
        var service = Service(); string? navigated = null; int target = -1;
        service.NavigationRequested += (path, pane) => { navigated = path; target = pane; return Task.CompletedTask; };
        foreach (string path in new[] { "shell:RecycleBinFolder", "tag:Work files", @"\\AuditServer" })
        foreach (string input in new[] { "cd \"" + path + "\"", "r \"" + path + "\"" })
        {
            navigated = null;
            Assert(Run(service, input).Success && navigated == path && target == (input.StartsWith("r ") ? 2 : 0),
                "Supported shell/tag/server containers must reach the navigation handler without Directory.Exists.");
        }
        string? opened = null;
        service.NewTabRequested += (path, _) => opened = path;
        Assert(Run(service, @"newtab \\AuditServer").Success && opened == @"\\AuditServer",
            "newtab must support a network server container.");
        Assert(!Run(service, "cd missing-local-folder").Success, "Missing ordinary folders must still fail.");
    }

    private static void CheckNetworkParent()
    {
        var service = Service(); string? navigated = null; int target = -1;
        service.NavigationRequested += (path, pane) => { navigated = path; target = pane; return Task.CompletedTask; };
        foreach (var pair in new[]
        {
            (Path: @"\\AuditServer", Parent: NetworkBrowserService.RootPath),
            (Path: @"\\AuditServer\Share", Parent: @"\\AuditServer"),
            (Path: @"\\AuditServer\Share\Folder", Parent: @"\\AuditServer\Share")
        })
            Assert(Run(service, "r ..", pair.Path).Success && navigated == pair.Parent && target == 2,
                "The command parent must follow the same Network/server/share hierarchy as the Up button.");
        Assert(!Run(service, "..", Path.GetPathRoot(Root)).Success, "A local drive root must still have no parent.");
    }

    private static void CheckExternalTargets()
    {
        const string variable = "FASTEXPLORER_AUDIT_EXTERNAL_PATH";
        string? old = Environment.GetEnvironmentVariable(variable);
        try
        {
            Environment.SetEnvironmentVariable(variable, Root);
            var service = Service(); ProcessStartInfo? launched = null;
            typeof(CommandBarService).GetProperty("ProcessLauncherOverride", Private)!.SetValue(service,
                (Action<ProcessStartInfo>)(info => launched = info));
            foreach (string command in new[] { "explorer", "code" })
            foreach (string argument in new[] { "%" + variable + "%", Root[(Path.GetPathRoot(Root)!.Length - 1)..], "." })
            {
                launched = null;
                Assert(Run(service, command + " \"" + argument + "\"").Success && launched != null &&
                    (launched.ArgumentList.SingleOrDefault() ?? launched.Arguments.Trim('"')) == Root,
                    "External paths must expand variables and resolve root-relative paths on the pane's drive.");
            }
            launched = null;
            Assert(Run(service, "terminal", Path.GetPathRoot(Root)).Success && launched?.ArgumentList.SequenceEqual(new[] { "-d", Path.GetPathRoot(Root)! }) == true,
                "Terminal must pass a drive root as a separate argument without losing the trailing backslash.");
            foreach (string command in new[] { "cmd", "powershell", "terminal", "code", "explorer" })
            {
                launched = null;
                Assert(!Run(service, command, "tag:Work").Success && launched == null,
                    "An external filesystem application must not launch against a virtual path.");
            }
        }
        finally { Environment.SetEnvironmentVariable(variable, old); }
    }

    private static FavoriteService Favorites(string name, string json = "[]")
    {
        string file = Path.Combine(Root, name + ".json"); File.WriteAllText(file, json);
        return LoadFavorites(file);
    }

    private static FavoriteService LoadFavorites(string file)
    {
        var service = (FavoriteService)RuntimeHelpers.GetUninitializedObject(typeof(FavoriteService));
        typeof(FavoriteService).GetField("_favoritesFilePath", Private)!.SetValue(service, file);
        typeof(FavoriteService).GetField("_favorites", Private)!.SetValue(service, new List<FavoriteItem>());
        typeof(FavoriteService).GetMethod("LoadFavorites", Private)!.Invoke(service, null);
        return service;
    }

    private static void CheckEquivalentFavorites()
    {
        var service = Favorites("equivalent");
        service.AddFavorite("one", Root); service.AddFavorite("two", Root + "\\");
        service.AddFavorite("three", Root.Replace('\\', '/')); service.AddFavorite("four", Path.Combine(Root, "."));
        Assert(service.GetFavorites().Count == 1, "One folder must not appear multiple times due to trailing or alternative separators or dot segments.");
        service.RemoveFavoriteByPath(Root + "\\");
        Assert(service.GetFavorites().Count == 0, "Removing an equivalent path must remove the favorite.");
        service.AddFavorite("network", "shell:NetworkPlacesFolder"); service.AddFavorite("duplicate", "SHELL:NetworkPlacesFolder");
        Assert(service.GetFavorites().Count == 1, "Virtual favorites must preserve case-insensitive identity.");
    }

    private static void CheckFavoriteLabels()
    {
        var service = Favorites("labels"); service.AddFavorite("", Root + "\\");
        Assert(service.GetFavorites().Single().Name == Path.GetFileName(Root), "A trailing separator must not produce a blank favorite label.");
        service.AddFavorite("", Path.GetPathRoot(Root)!);
        Assert(service.GetFavorites().All(f => !string.IsNullOrWhiteSpace(f.Name)), "A drive root must have a visible fallback label.");
    }

    private static void CheckFavoritePins()
    {
        const string oldJson = """
            [
              {"Id":"legacy-first","Name":"Custom name","Path":"C:\\Archives"},
              {"Id":"legacy-second","Name":"Recycle bin","Path":"shell:RecycleBinFolder"},
              {"Id":"already-unpinned","Name":"Reference","Path":"C:\\Reference","IsPinned":false}
            ]
            """;
        var service = Favorites("pins", oldJson);
        var file = Path.Combine(Root, "pins.json");
        Assert(File.ReadAllText(file) == oldJson, "Loading legacy data must leave the original file intact.");
        Assert(service.GetFavorites().Select(f => (f.Id, f.Name, f.Path, f.IsPinned)).SequenceEqual(new[]
        {
            ("legacy-first", "Custom name", @"C:\Archives", true),
            ("legacy-second", "Recycle bin", "shell:RecycleBinFolder", true),
            ("already-unpinned", "Reference", @"C:\Reference", false)
        }), "Legacy entries must remain in registration order with their original identities, names and paths.");

        service.AddFavorite("New favorite", Root);
        var added = service.GetFavorites().Last();
        Assert(!added.IsPinned, "New favorites must start unpinned.");
        service.SetPinned(added.Id, true);
        service.SetPinned("legacy-first", false);

        var reloaded = LoadFavorites(file);
        Assert(reloaded.GetFavorites().Select(f => (f.Id, f.IsPinned)).SequenceEqual(new[]
        {
            ("legacy-first", false), ("legacy-second", true), ("already-unpinned", false), (added.Id, true)
        }), "Pinning and unpinning must survive restart without removing or reordering registrations.");
        reloaded.AddFavorite("Different name", Root);
        Assert(reloaded.GetFavorites().Last().Name == "New favorite" && reloaded.GetFavorites().Last().IsPinned,
            "Registering the same folder again must retain the name and pin state.");
        reloaded.RemoveFavorite(added.Id);
        Assert(LoadFavorites(file).GetFavorites().Select(f => f.Id).SequenceEqual(
            new[] { "legacy-first", "legacy-second", "already-unpinned" }), "Only explicit removal deletes the registration.");
    }

    private static void CheckStandardPins()
    {
        string previousLanguage = LocalizationHelper.CurrentLanguageCode;
        try
        {
            LocalizationHelper.CurrentLanguageCode = "ja-JP";
            var keys = new[] { "Desktop", "Downloads", "Documents", "Pictures", "Music", "Videos", "RecycleBin" };
            var paths = keys.Take(6).Select(KnownFolderDisplayNames.GetPath).Append("shell:RecycleBinFolder");
            var expected = keys.Zip(paths).Where(pair => !string.IsNullOrWhiteSpace(pair.Second))
                .DistinctBy(pair => pair.Second, StringComparer.OrdinalIgnoreCase).Select(pair => pair.First);
            var file = Path.Combine(Root, "default-pins.json");
            var service = LoadFavorites(file);
            Assert(service.GetFavorites().Where(f => f.IsPinned).Select(f => f.NameResourceKey).SequenceEqual(expected),
                "Only the standard folders and Recycle Bin are pinned in a fresh profile.");

            var recycleBin = service.GetFavorites().Single(f => f.NameResourceKey == "RecycleBin");
            string japaneseName = recycleBin.Name;
            Assert(japaneseName == "ごみ箱", "The initial name uses the configured language.");
            service.SetPinned(recycleBin.Id, false);
            var toRemove = service.GetFavorites().First(f => f.IsPinned);
            service.RemoveFavorite(toRemove.Id);

            LocalizationHelper.CurrentLanguageCode = "en-US";
            var reloaded = LoadFavorites(file);
            var restored = reloaded.GetFavorites().Single(f => f.Id == recycleBin.Id);
            Assert(restored.DisplayName == "Recycle Bin" && restored.Name == japaneseName && !restored.IsPinned,
                "Language changes must translate the display without changing saved names or pin choices.");
            Assert(reloaded.GetFavorites().All(f => f.Id != toRemove.Id), "Removed default pins must stay removed.");

            var legacy = Favorites("legacy-standard-label", """
                [{"Id":"legacy-bin","Name":"ごみ箱","Path":"shell:RecycleBinFolder","IsPinned":false}]
                """).GetFavorites().Single();
            Assert(legacy.DisplayName == "Recycle Bin" && legacy.Name == japaneseName && !legacy.IsPinned,
                "A legacy standard name must be recognized even if saved in a different language.");
            var custom = Favorites("custom-standard-label", """
                [{"Id":"custom-bin","Name":"My custom label","Path":"shell:RecycleBinFolder"}]
                """).GetFavorites().Single();
            Assert(custom.DisplayName == "My custom label", "Custom labels on a standard path must be preserved.");
            Assert(Favorites("no-default-reseed").GetFavorites().Count == 0, "An existing empty list must stay empty.");

            foreach (var language in new[] { "ja-JP", "en-US", "es-ES", "de-DE", "fr-FR", "ko-KR", "hi-IN", "zh-Hans" })
            {
                LocalizationHelper.CurrentLanguageCode = language;
                Assert(keys.All(key => !string.IsNullOrWhiteSpace(LocalizationHelper.GetString(key, string.Empty))),
                    $"Every standard pin must have a localized name in {language}.");
            }
        }
        finally { LocalizationHelper.CurrentLanguageCode = previousLanguage; }
    }

    private static void CheckManualStandardFavorites()
    {
        const string recycleBin = "shell:RecycleBinFolder";
        var keys = new[] { "Desktop", "Downloads", "Documents", "Pictures", "Music", "Videos", "RecycleBin" };
        var paths = keys.Take(6).Select(KnownFolderDisplayNames.GetPath).Append(recycleBin);
        var standard = keys.Zip(paths).Where(pair => !string.IsNullOrWhiteSpace(pair.Second))
            .DistinctBy(pair => pair.Second, StringComparer.OrdinalIgnoreCase).ToArray();
        string previousLanguage = LocalizationHelper.CurrentLanguageCode;
        try
        {
            LocalizationHelper.CurrentLanguageCode = "ja-JP";
            var service = Favorites("manual-standard");
            foreach (var (_, path) in standard)
                service.AddFavorite(Path.GetFileName(Path.TrimEndingDirectorySeparator(path)), path);

            Assert(service.GetFavorites().Select(f => f.NameResourceKey).SequenceEqual(standard.Select(pair => pair.First)),
                "Manually added standard folders must receive resource keys immediately.");
            Assert(service.GetFavorites().All(f => !f.IsPinned), "Manual registration remains unpinned.");
            Assert(service.GetFavorites().Last().DisplayName == "ごみ箱", "The Recycle Bin shell path must use its Japanese label.");

            var legacyEntries = standard.Select((pair, index) => new FavoriteItem
            {
                Id = $"legacy-{index}",
                Path = pair.Second,
                Name = Path.GetFileName(Path.TrimEndingDirectorySeparator(pair.Second)),
                IsPinned = index % 2 == 0
            }).ToArray();
            var legacy = Favorites("manual-standard-legacy", JsonSerializer.Serialize(legacyEntries));
            Assert(legacy.GetFavorites().Select(f => (f.Id, f.Name, f.IsPinned)).SequenceEqual(
                legacyEntries.Select(f => (f.Id, f.Name, f.IsPinned))), "Migration must preserve saved labels, IDs, order and pins.");
            Assert(legacy.GetFavorites().Select(f => f.NameResourceKey).SequenceEqual(standard.Select(pair => pair.First)),
                "Existing generated labels for standard folders must also become localizable.");

            var unrelated = Favorites("manual-standard-custom");
            unrelated.AddFavorite("My recycle bin", recycleBin);
            unrelated.AddFavorite("Desktop", Path.Combine(Root, "Desktop"));
            Assert(unrelated.GetFavorites().All(f => f.NameResourceKey == null),
                "Custom labels and folders that only share a standard name must remain literal.");

            var reloaded = LoadFavorites(Path.Combine(Root, "manual-standard.json"));
            foreach (var language in new[] { "ja-JP", "en-US", "es-ES", "de-DE", "fr-FR", "ko-KR", "hi-IN", "zh-Hans" })
            {
                LocalizationHelper.CurrentLanguageCode = language;
                var names = standard.Select(pair => LocalizationHelper.GetString(pair.First)).ToArray();
                Assert(reloaded.GetFavorites().Select(f => f.DisplayName).SequenceEqual(names) &&
                    legacy.GetFavorites().Select(f => f.DisplayName).SequenceEqual(names),
                    $"Both new and previously registered standard folders must display the names for {language}.");
            }
        }
        finally { LocalizationHelper.CurrentLanguageCode = previousLanguage; }
    }

    private static void CheckInvalidFavorites()
    {
        string json = "[null,{\"Path\":null},{\"Path\":\"\"}," +
            JsonSerializer.Serialize(new FavoriteItem { Id = "valid", Name = "valid", Path = Root }) + "]";
        var service = Favorites("invalid", json);
        service.AddFavorite("other", Path.Combine(Root, "other"));
        Assert(service.GetFavorites().Count == 2 && service.GetFavorites().All(f => f != null && !string.IsNullOrWhiteSpace(f.Path)),
            "Null and empty persisted entries must not crash or discard valid favorites.");
        service.RemoveFavoriteByPath(Root);
        Assert(service.GetFavorites().Single().Name == "other", "Valid favorites must remain removable after repair.");
    }

    private static void CheckCorruptFavorites()
    {
        const string broken = "[{\"Name\":\"Personal favorite\",\"Path\":";
        var service = Favorites("corrupt", broken);
        Assert(Directory.EnumerateFiles(Root, "corrupt.json.bak.*").Any(p => File.ReadAllText(p) == broken),
            "Repair must preserve the original corrupt bytes before replacing favorites.json.");
        service.AddFavorite("audit", Root);
        Assert(JsonSerializer.Deserialize<List<FavoriteItem>>(File.ReadAllText(Path.Combine(Root, "corrupt.json")))!.Any(f => f.Path == Root),
            "Favorites must persist normally after recovery.");
        Assert(!Directory.EnumerateFiles(Root, "corrupt.json.tmp*").Any(), "Atomic writes must clean up temporary files.");

        string unreadable = Path.Combine(Root, "unreadable.json"); File.WriteAllText(unreadable, broken);
        FavoriteService unavailable;
        using (var locked = new FileStream(unreadable, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
            unavailable = LoadFavorites(unreadable);
        unavailable.AddFavorite("later edit", Root);
        Assert(File.ReadAllText(unreadable) == broken, "A failed read must not permit later edits to overwrite the only original copy.");

        string blocked = Path.Combine(Root, "blocked.json");
        var blockedService = Favorites("blocked");
        using (var locked = new FileStream(blocked, FileMode.Open, FileAccess.Read, FileShare.Read))
        {
            blockedService.AddFavorite("blocked write", Root);
            Assert(File.ReadAllText(blocked) == "[]", "A failed publication must preserve the last saved JSON.");
            Assert(!Directory.EnumerateFiles(Root, "blocked.json.tmp*").Any(), "A failed publication must remove its temporary file.");
        }
    }

    private static void CheckPowerShellPreference()
    {
        string oldFolder = Path.Combine(Root, "legacy"), newFolder = Path.Combine(Root, "portable PowerShell 7");
        Directory.CreateDirectory(oldFolder); Directory.CreateDirectory(newFolder);
        string system = Path.Combine(Root, "system-powershell.exe"), legacy = Path.Combine(oldFolder, "powershell.exe"), modern = Path.Combine(newFolder, "pwsh.exe");
        File.WriteAllText(system, "fixture"); File.WriteAllText(legacy, "fixture"); File.WriteAllText(modern, "fixture");
        string? Find(string fallback, string paths) => (string?)typeof(PowerShellPathHelper).GetMethod("FindPowerShellPath", BindingFlags.Static | BindingFlags.NonPublic)!
            .Invoke(null, new object[] { Array.Empty<string>(), fallback, paths });
        Assert(Find(system, oldFolder + ";" + newFolder) == modern, "Portable pwsh on PATH must beat installed Windows PowerShell 5.1.");
        Assert(Find("missing", oldFolder + ";" + newFolder) == modern, "An earlier legacy PATH entry must not hide a later PowerShell 7 entry.");
        Assert(Find(system, "\"" + newFolder + "\"") == modern, "Quoted PATH directories must be searched.");
        Assert(Find(system, "") == system, "PowerShell 5.1 fallback must remain available.");
        Assert(Find("missing", oldFolder) == legacy && Find("missing", "") == null,
            "PATH-only PowerShell 5.1 and absence of both executables must retain their fallbacks.");
        var service = Service(); ProcessStartInfo? launched = null;
        typeof(CommandBarService).GetProperty("ProcessLauncherOverride", Private)!.SetValue(service,
            (Action<ProcessStartInfo>)(info => launched = info));
        string? installed = PowerShellPathHelper.GetPowerShellPath();
        var result = Run(service, "powershell");
        Assert(installed == null ? !result.Success && launched == null : result.Success && launched?.FileName == installed,
            "The command bar and context menus must use the same PowerShell executable selection.");
    }
}
