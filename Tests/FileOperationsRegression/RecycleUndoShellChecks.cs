using System.IO;
using System.Reflection;
using FastExplorer.Models;
using FastExplorer.Services;

internal static partial class Program
{
    private sealed class UndoShell(UndoBin bin)
    {
        public object? NameSpace(int id) => id == 10 ? bin : null;
    }
    private sealed class UndoBin(List<UndoBinItem> entries)
    {
        public object Items() => new UndoBinItems(entries);
    }
    private sealed class UndoBinItems(List<UndoBinItem> entries)
    {
        public int Count => entries.Count;
        public object? Item(int index) => index >= 0 && index < entries.Count ? entries[index] : null;
    }
    private sealed class UndoBinItem(string physicalPath, string originalPath, bool cancelled)
    {
        private readonly DateTime deletedAt = DateTime.SpecifyKind(DateTime.UtcNow, DateTimeKind.Unspecified);
        public string Path => physicalPath;
        // Windowsの拡張子非表示設定を再現する。
        public string Name => System.IO.Path.GetFileNameWithoutExtension(originalPath);
        internal int Invocations;
        internal ApartmentState Apartment;
        public object? ExtendedProperty(string name) => name switch
        {
            "System.Recycle.DeletedFrom" => System.IO.Path.GetDirectoryName(originalPath),
            "System.Recycle.DateDeleted" => deletedAt,
            "System.ItemNameDisplay" => System.IO.Path.GetFileName(originalPath),
            _ => null // 誤った OriginalLocation は取得できない。
        };
        public void InvokeVerb(string verb)
        {
            if (verb != "undelete") throw new InvalidOperationException("Only the canonical restore verb is supported.");
            Invocations++;
            Apartment = Thread.CurrentThread.GetApartmentState();
            if (cancelled) return;
            if (Directory.Exists(physicalPath)) Directory.Move(physicalPath, originalPath);
            else File.Move(physicalPath, originalPath);
        }
    }

    private static void CheckRecycleUndoShell(string root)
    {
        var normalize = typeof(RecycleBinService).GetMethod("ToLocalDeletionTime", BindingFlags.Static | BindingFlags.NonPublic)!;
        var utc = new DateTime(2026, 10, 17, 19, 0, 0, DateTimeKind.Utc);
        foreach (var date in new[] { utc, DateTime.SpecifyKind(utc, DateTimeKind.Unspecified), utc.ToLocalTime() })
            Assert((DateTime)normalize.Invoke(null, [date])! == utc.ToLocalTime(), "Shell deletion timestamps must be normalized to local time exactly once.");
        Assert(normalize.Invoke(null, [null]) == null, "Missing deletion timestamps must remain unavailable.");
        foreach (bool directory in new[] { false, true })
        foreach (string mode in new[] { "success", "cancel", "destination-exists", "other-location", "ambiguous" })
        {
            string fixture = Path.Combine(root, $"undo-shell-{directory}-{mode}"); Directory.CreateDirectory(fixture);
            string original = Path.Combine(fixture, "original.txt"), recycled = Path.Combine(fixture, "$Rfixture.txt");
            if (directory) Directory.CreateDirectory(original);
            File.WriteAllText(directory ? Path.Combine(original, "data.txt") : original, "original data");
            void Recycle(string path)
            {
                if (directory) Directory.Move(path, recycled); else File.Move(path, recycled);
            }
            Recycle(original);
            var entry = new UndoBinItem(recycled,
                mode == "other-location" ? Path.Combine(fixture, "elsewhere", "original.txt") : original,
                mode == "cancel");
            var entries = new List<UndoBinItem> { entry };
            if (mode == "ambiguous") entries.Add(entry);
            // 固定した削除日時で、同じ世代の曖昧さの判定を再現する。
            var service = new RecycleBinService();
            typeof(RecycleBinService).GetProperty("ShellFactoryOverride", BindingFlags.Instance | BindingFlags.NonPublic)!
                .SetValue(service, (Func<object?>)(() => new UndoShell(new UndoBin(entries))));
            var operation = new DeleteOperation(original, directory, service);
            var history = new UndoRedoService(); history.AddOperation(operation);
            if (mode == "destination-exists") File.WriteAllText(original, "new unrelated data");
            bool result = history.UndoAsync().GetAwaiter().GetResult();
            Assert(result == (mode == "success"), $"Recycle Undo returned an incorrect result: {directory}, {mode}");
            Assert(history.CanRedo == result && history.CanUndo != result,
                "Failed restore must keep its Undo history; successful restore must enable Redo.");
            Assert(entry.Invocations == (mode is "success" or "cancel" ? 1 : 0),
                "Undo must invoke only the uniquely identified original and must not retry cancelled restoration.");
            if (mode == "success")
            {
                Assert(entry.Apartment == ApartmentState.STA && !File.Exists(recycled) && !Directory.Exists(recycled),
                    "Undo must restore through the STA worker and move its recycled source.");
                Assert(File.ReadAllText(directory ? Path.Combine(original, "data.txt") : original) == "original data",
                    "Undo did not preserve the deleted data.");
                typeof(DeleteOperation).GetProperty("RecycleItemOverride", BindingFlags.Instance | BindingFlags.NonPublic)!
                    .SetValue(operation, (Func<string, bool>)(path => { Recycle(path); return true; }));
                Assert(history.RedoAsync().GetAwaiter().GetResult() && history.CanUndo && !File.Exists(original) && !Directory.Exists(original),
                    "Redo must recycle the restored original and enable Undo again.");
                Assert(history.UndoAsync().GetAwaiter().GetResult() && entry.Invocations == 2,
                    "A second Undo after Redo must restore the same target.");
            }
            else
            {
                Assert(File.ReadAllText(directory ? Path.Combine(recycled, "data.txt") : recycled) == "original data",
                    "Failed restoration changed the recycled data.");
                if (mode == "destination-exists") Assert(File.ReadAllText(original) == "new unrelated data", "Undo overwrote an unrelated file.");
            }
        }
    }

    private static void CheckRealRecycleUndo(string root)
    {
        foreach (bool directory in new[] { false, true })
        {
            string original = Path.Combine(root, directory ? "real-recycle-folder" : "real-recycle-file.txt");
            if (directory) Directory.CreateDirectory(original);
            string data = directory ? Path.Combine(original, "contents.txt") : original;
            File.WriteAllText(data, "FastExplorer isolated recycle Undo verification");
            var service = new FileSystemService((_, _) => { });
            Assert(service.DeleteToRecycleBin(original), "Real recycle failed for its isolated fixture.");
            var history = new UndoRedoService(); history.AddOperation(new DeleteOperation(original, directory));
            Assert(history.UndoAsync().GetAwaiter().GetResult(), "Real recycle Undo failed: " + original);
            Assert(File.ReadAllText(data) == "FastExplorer isolated recycle Undo verification", "Real restore changed file contents.");
            Assert(history.RedoAsync().GetAwaiter().GetResult(), "Real recycle Redo failed.");
            Assert(history.UndoAsync().GetAwaiter().GetResult() && File.Exists(data), "Real recycle second Undo failed.");
            Console.WriteLine("PASS real recycle Undo/Redo: " + (directory ? "folder" : "file"));
        }
    }
}
