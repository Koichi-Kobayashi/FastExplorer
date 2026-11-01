using System.Text.Json;
using System.IO;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Helpers;

internal static partial class Program
{
    private static void CheckFolderSortModes(string root)
    {
        string path = Path.Combine(root, "folder-mode.json");
        Assert(new WindowSettings().FolderSortMode == FolderSortMode.AlwaysFoldersFirst, "New default A");
        File.WriteAllText(path, "{}");
        var service = new WindowSettingsService(path);
        Assert(service.GetSettings().FolderSortMode == FolderSortMode.AlwaysFoldersFirst, "Legacy default A");
        var invalid = JsonSerializer.Deserialize<WindowSettings>("{\"FolderSortMode\":999}")!;
        Assert(invalid.FolderSortMode == FolderSortMode.AlwaysFoldersFirst, "Invalid mode falls back to A");
        var settings = new SettingsViewModel(service);
        var model = new ExplorerViewModel(new FileSystemService((_,_)=>{}), windowSettingsService:service);
        var second = new ExplorerViewModel(new FileSystemService((_,_)=>{}), windowSettingsService:service);
        string[] names = ["file1.txt", "file2.txt", "file10.txt", "file1-2.txt", "file1-10.txt", "資料2.txt", "資料10.txt", "FILE2.txt", "file02.txt"];
        var rows = names.SelectMany((n,i) => new[] {false,true}.Select(d => new FileSystemItem {
            Name = d ? n.Replace("file","folder",StringComparison.OrdinalIgnoreCase) : n,
            FullPath = @"Z:\not-present\" + (d ? "dir-" : "file-") + i + "-" + n,
            IsDirectory = d, Size = i % 3, LastModified = new DateTime(2026,1,1).AddDays(i%3),
            DateCreated = new DateTime(2026,2,1).AddDays(i%3), DeletedDate = new DateTime(2026,3,1).AddDays(i%3),
            Extension = d ? "" : i%2 == 0 ? ".txt" : ".csv", OriginalPath = "original" + i%3, TagsText = "tag" + i%3
        })).ToArray();
        foreach (var row in rows) { model.Items.Add(row); second.Items.Add(row); }
        foreach (var column in new[] { "Name", "LastModified", "Size", "Extension", "DateCreated", "DeletedDate", "FullPath", "OriginalPath", "TagsText" })
        foreach (bool ascending in new[] { true, false }) {
            model.SortByColumn(column); Wait(model.PendingSort); model.SortByColumn(ascending ? "Ascending" : "Descending"); Wait(model.PendingSort);
            settings.FolderSortMode = FolderSortMode.AlwaysFoldersFirst; Wait(model.PendingSort); Wait(second.PendingSort);
            var baseline = model.Items.ToArray();
            Assert(baseline.Take(names.Length).All(r=>r.IsDirectory), "A folders first " + column);
            foreach (var mode in new[] { FolderSortMode.Explorer, FolderSortMode.AlwaysFoldersFirst }) {
                settings.FolderSortMode = mode; Wait(model.PendingSort); Wait(second.PendingSort);
                var expected = mode == FolderSortMode.Explorer && !ascending ? baseline.Skip(names.Length).Concat(baseline.Take(names.Length)).ToArray() : baseline;
                Assert(model.Items.SequenceEqual(expected), "Only groups change " + column + "/" + ascending + "/" + mode);
                Assert(model.SortColumn == column && model.SortAscending == ascending, "Keep independent column/direction");
                Assert(second.SortColumn == "Name" && second.SortAscending && second.Items[0].IsDirectory, "Second tab remains ascending");
                foreach (var method in new[] { "SortItemList", "SortItemListParallel" }) {
                    var list = rows.Reverse().ToList(); typeof(ExplorerViewModel).GetMethod(method, Private)!.Invoke(model,[list]);
                    Assert(list.SequenceEqual(expected), "Initial and direct sorting agree");
                }
                var compare = (Comparison<FileSystemItem>)typeof(ExplorerViewModel).GetMethod("CreateItemComparison",Private)!.Invoke(model,null)!;
                foreach (var a in rows) foreach (var b in rows)
                    Assert(Math.Sign(compare(a,b)) == -Math.Sign(compare(b,a)), "Comparison antisymmetry");
                for(int i=0;i<expected.Length-2;i++)
                    Assert(compare(expected[i],expected[i+1]) <= 0 && compare(expected[i+1],expected[i+2]) <= 0 && compare(expected[i],expected[i+2]) <= 0,"Comparison transitivity");
            }
        }
        settings.FolderSortMode = FolderSortMode.Explorer; Wait(model.PendingSort); Wait(second.PendingSort);
        Assert(new WindowSettingsService(path).GetSettings().FolderSortMode == FolderSortMode.Explorer,"Persist and reload B");
        service.SetFolderSortMode((FolderSortMode)999); Wait(model.PendingSort); Wait(second.PendingSort);
        Assert(new WindowSettingsService(path).GetSettings().FolderSortMode == FolderSortMode.AlwaysFoldersFirst,"Persist and reload A");
        foreach(var mode in new[] {FolderSortMode.AlwaysFoldersFirst,FolderSortMode.Explorer})
        foreach(bool ascending in new[] {true,false}) {
            string fixture=Path.Combine(root,"mode-watch-"+mode+"-"+ascending); Directory.CreateDirectory(fixture);
            foreach(int n in new[] {1,2,10}) { Directory.CreateDirectory(Path.Combine(fixture,"folder"+n)); File.WriteAllText(Path.Combine(fixture,"file"+n+".txt"),"x"); }
            settings.FolderSortMode=mode; Wait(model.PendingSort);
            Wait(model.TryNavigateToPathAsync(fixture)); model.SortByColumn("Name"); Wait(model.PendingSort);
            model.SortByColumn(ascending?"Ascending":"Descending"); Wait(model.PendingSort);
            void Order(string step) {
                var files=Directory.GetFiles(fixture).Select(Path.GetFileName).Cast<string>();
                var folders=Directory.GetDirectories(fixture).Select(Path.GetFileName).Cast<string>();
                var comparer=Comparer<string>.Create((a,b)=>ascending?Expected(a,b):Expected(b,a));
                files=files.OrderBy(n=>n,comparer); folders=folders.OrderBy(n=>n,comparer);
                bool first=mode==FolderSortMode.AlwaysFoldersFirst || ascending;
                Assert(model.Items.Select(i=>i.Name).SequenceEqual(first?folders.Concat(files):files.Concat(folders)),"Watcher order "+step+"/"+mode+"/"+ascending);
            }
            Order("navigation");
            File.WriteAllText(Path.Combine(fixture,"file3.txt"),"x"); Until(()=>model.Items.Any(i=>i.Name=="file3.txt")); Order("create");
            Directory.Move(Path.Combine(fixture,"folder2"),Path.Combine(fixture,"folder20"));
            Until(()=>model.Items.Any(i=>i.Name=="folder20") && model.Items.All(i=>i.Name!="folder2")); Order("folder rename");
            File.Move(Path.Combine(fixture,"file3.txt"),Path.Combine(fixture,"file12.txt"));
            Until(()=>model.Items.Any(i=>i.Name=="file12.txt") && model.Items.All(i=>i.Name!="file3.txt")); Order("file rename");
            File.Delete(Path.Combine(fixture,"file12.txt")); Until(()=>model.Items.All(i=>i.Name!="file12.txt")); Order("delete");
            string empty=Path.Combine(root,"empty-mode"); Directory.CreateDirectory(empty); Wait(model.TryNavigateToPathAsync(empty));
            Wait(model.TryNavigateToPathAsync(fixture)); Order("return");
        }
        model.CleanupTabResources(); second.CleanupTabResources();
        Console.WriteLine("PASS: both folder modes, all 9 columns, directions, comparator laws, live settings and persistence");
    }
}
