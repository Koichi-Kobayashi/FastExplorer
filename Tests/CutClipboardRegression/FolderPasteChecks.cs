using System.ComponentModel;
using System.Diagnostics;
using System.IO;
using System.Windows;
using System.Windows.Threading;
using FastExplorer.Helpers;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;

internal static partial class Program
{
    private static void CheckLocalizedTransferErrors()
    {
        var keys = new[] { "CutFailed", "PasteFailed", "TransferAccessDenied", "TransferItemInUse",
            "TransferIntoSubfolder", "FileRecoveryRequiredTitle", "FileRecoveryRequiredDetails" };
        var translations = LocalizationHelper.GetTranslations(keys);
        Check(keys.All(key => translations[key].Count == 8), "Transfer error messages are translated in all eight languages");
        var originalLanguage = LocalizationHelper.CurrentLanguageCode;
        try
        {
            foreach (var locale in new[] { "ja-JP", "en-US", "zh-Hans", "es-ES", "de-DE", "fr-FR", "ko-KR", "hi-IN" })
            {
                LocalizationHelper.LoadLanguage(locale);
                Check(ExplorerViewModel.GetPasteFailureReason(new IOException("raw message", new Win32Exception(5))) ==
                        LocalizationHelper.GetString("TransferAccessDenied") &&
                    ExplorerViewModel.GetPasteFailureReason(new Win32Exception(32)) == LocalizationHelper.GetString("TransferItemInUse") &&
                    ExplorerViewModel.GetPasteFailureReason(new InvalidDataException("raw message")) == null,
                    $"Paste uses localized failure reasons ({locale})");
                Check(new[] { "TransferIntoSubfolder", "FileRecoveryRequiredDetails" }.All(key =>
                {
                    var message = LocalizationHelper.GetString(key, new object[] { @"C:\source", @"C:\target" });
                    return message.Contains(@"C:\source", StringComparison.Ordinal) &&
                        message.Contains(@"C:\target", StringComparison.Ordinal);
                }), $"Transfer dialogs include both paths ({locale})");
            }
        }
        finally { LocalizationHelper.LoadLanguage(originalLanguage); }
    }

    private sealed class FolderPasteService : FileSystemService
    {
        internal int Prompts { get; private set; }
        internal FolderPasteService() : base((_, _) => { }) { }
        protected override Task<string> ConfirmOverwriteAsync(string source, string destination)
        {
            Prompts++;
            return Task.FromResult("Yes");
        }
    }

    private static void CheckFolderPaste(string root, string? crossDriveRoot)
    {
        var source = Directory.CreateDirectory(Path.Combine(root, "source")).FullName;
        var destination = Directory.CreateDirectory(Path.Combine(root, "destination")).FullName;
        var service = new FolderPasteService();
        var left = new ExplorerViewModel(service);
        var right = new ExplorerViewModel(service);
        var nested = new ExplorerViewModel(service);
        int ticks = 0;
        var timer = new DispatcherTimer(TimeSpan.FromMilliseconds(5), DispatcherPriority.Background,
            (_, _) => ticks++, Dispatcher.CurrentDispatcher);
        timer.Stop();

        void Run(Task task) { Pump(() => task.IsCompleted); task.GetAwaiter().GetResult(); }
        string Target(string path) => Path.Combine(destination, Path.GetFileName(path));
        string Make(string name, int files, string subpath = "")
        {
            var folder = Directory.CreateDirectory(Path.Combine(source, name)).FullName;
            var parent = Directory.CreateDirectory(Path.Combine(folder, subpath)).FullName;
            for (int i = 0; i < files; i++) File.WriteAllText(Path.Combine(parent, $"{i:D5}.txt"), i.ToString());
            return folder;
        }

        void Cut(params string[] paths)
        {
            left.SelectedItems.Clear();
            foreach (var path in paths)
                left.SelectedItems.Add(new FileSystemItem { FullPath = path, Name = Path.GetFileName(path), IsDirectory = true });
            WriteClipboard(() => left.CutItemsCommand.Execute(null));
            Check(CutClipboardState.ReadPaths(Clipboard.GetDataObject()).SequenceEqual(paths), "Cut publishes file-drop paths and move effect");
            Pump(() => paths.All(CutClipboardState.Current.Contains));
        }

        FileTransferContext Paste(ExplorerViewModel? target = null)
        {
            target ??= right;
            ticks = 0;
            timer.Start();
            var watch = Stopwatch.StartNew();
            try { Run(target.PasteItemsCommand.ExecuteAsync(null)); }
            finally { timer.Stop(); }
            var result = target.LastTransferOperation ?? throw new InvalidOperationException("Paste did not start");
            Console.WriteLine($"Paste {watch.ElapsedMilliseconds} ms, dispatcher heartbeats {ticks}: " +
                string.Join(", ", result.Items.Where(item => item.Error != null || item.Children.Count == 0)
                    .Select(item => $"{Path.GetFileName(item.SourcePath)} {item.Status} {item.Error?.GetBaseException().Message} " +
                        (item.Error is { } error ? $"(Win32 {RenameErrors.NativeCode(error.GetBaseException())})" : "")).Take(8)));
            return result;
        }

        void Moved(string path, int count)
        {
            Check(!Directory.Exists(path) && Directory.GetFiles(Target(path), "*", SearchOption.AllDirectories).Length == count &&
                Directory.EnumerateFiles(Target(path), "*.txt", SearchOption.AllDirectories)
                    .All(file => int.Parse(Path.GetFileNameWithoutExtension(file)).ToString() == File.ReadAllText(file)),
                $"Folder moved with all {count} files ({Path.GetFileName(path)})");
            Check(!CutClipboardState.Current.Contains(path), "Successful move clears cut appearance");
            Pump(() => left.Items.All(item => item.FullPath != path) && right.Items.Any(item => item.FullPath == Target(path)));
        }

        try
        {
            Run(left.NavigateToDirectoryAsync(source));
            Run(right.NavigateToDirectoryAsync(destination));
            left.CleanupFileSystemWatcher();
            right.CleanupFileSystemWatcher();
            foreach (int count in new[] { 0, 1, 100, 1_000, 10_000 })
            {
                var path = Make($"files-{count}", count);
                Run(left.Refresh());
                Check(left.Items.Any(item => item.FullPath == path), "Source row is visible before paste");
                Cut(path);
                Check(Paste().Items.Single().Status == TransferStatus.Success, $"Move succeeds for {count} files");
                Moved(path, count);
            }
            var japanese = Make("日本語のフォルダー", 3, Path.Combine("資料", "年度", "詳細"));
            var longPath = Make(new string('a', 250), 1, new string('b', 90));
            Check(longPath.Length > 260, "Selected folder exceeds MAX_PATH");
            var truncatedPath = Directory.CreateDirectory(longPath[..260]).FullName;
            Run(nested.NavigateToDirectoryAsync(Path.Combine(japanese, "資料")));
            Cut(japanese, longPath);
            Check(Paste().Items.All(item => item.Status == TransferStatus.Success), "Multiple selected directories move");
            Moved(japanese, 3);
            Moved(longPath, 1);
            Check(Directory.Exists(truncatedPath) && !Directory.Exists(Target(truncatedPath)), "A folder whose name matches the truncated path is untouched");
            Check(nested.CurrentPath == Path.Combine(Target(japanese), "資料"), "An open descendant tab follows the moved directory");

            var collision = Make("collision", 1);
            Directory.CreateDirectory(Target(collision));
            File.WriteAllText(Path.Combine(Target(collision), "00000.txt"), "existing");
            Cut(collision);
            Check(Paste().Items[0].Status == TransferStatus.Success && service.Prompts == 1, "Same-name directory merges with overwrite confirmation");
            Moved(collision, 1);

            var locked = Make("locked", 1, "child");
            var first = Make("first-in-batch", 1);
            Cut(first, locked);
            using (File.Open(Path.Combine(locked, "child", "00000.txt"), FileMode.Open, FileAccess.ReadWrite, FileShare.None))
            {
                var batch = Paste();
                Check(batch.Items[0].Status == TransferStatus.Success, "Unlocked item succeeds in the same paste");
                var result = batch.Items[1];
                Check(result.Status == TransferStatus.Failed && result.Error != null && Directory.Exists(locked) &&
                    !Directory.Exists(Target(locked)) && CutClipboardState.Current.Contains(locked),
                    "A locked descendant leaves the original and cut state available for retry");
            }
            Moved(first, 1);
            Make("first-in-batch", 2);
            Check(Paste().Items.Single().Status == TransferStatus.Success, "Retry succeeds after the lock is released");
            Moved(locked, 1);
            Check(Directory.GetFiles(first).Length == 2 && Directory.GetFiles(Target(first)).Length == 1,
                "Retry leaves a replacement at an already completed source path alone");

            var copied = Make("copied", 1);
            left.SelectedItems.Clear();
            left.SelectedItems.Add(new FileSystemItem { FullPath = copied, Name = Path.GetFileName(copied), IsDirectory = true });
            left.CopyItemsCommand.Execute(null);
            Check(Paste().Items.Single() is { Kind: TransferKind.Copy, Status: TransferStatus.Success } &&
                File.ReadAllText(Path.Combine(Target(copied), "00000.txt")) == "0" && Directory.Exists(copied),
                "Copy and paste leaves the source intact");

            if (crossDriveRoot != null)
            {
                var crossDrivePath = Path.Combine(crossDriveRoot, "FastExplorer-cut-" + Guid.NewGuid());
                Directory.CreateDirectory(crossDrivePath);
                var other = new ExplorerViewModel(service);
                try
                {
                    Run(other.NavigateToDirectoryAsync(crossDrivePath));
                    var crossSource = Make("cross-drive", 2, "child");
                    Cut(crossSource);
                    Check(Paste(other).Items.Single() is { Kind: TransferKind.Copy, Status: TransferStatus.Success } &&
                        Directory.GetFiles(crossSource, "*.txt", SearchOption.AllDirectories).Length == 2 &&
                        File.ReadAllText(Path.Combine(crossDrivePath, "cross-drive", "child", "00001.txt")) == "1",
                        "Cross-drive paste copies all contents and retains the source per existing policy");
                }
                finally
                {
                    other.CleanupTabResources();
                    Directory.Delete(crossDrivePath, true);
                }
            }
        }
        finally
        {
            left.CleanupTabResources();
            right.CleanupTabResources();
            nested.CleanupTabResources();
        }
    }
}
