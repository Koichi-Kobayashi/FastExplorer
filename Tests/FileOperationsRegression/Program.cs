using System.Collections;
using System.IO;
using System.IO.Compression;
using System.Reflection;
using FastExplorer.Data;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ShellContextMenu;
using FastExplorer.ViewModels.Pages;
using Microsoft.Data.Sqlite;

internal static partial class Program
{
    private static int assertions;
    [STAThread]
    private static void Main(string[] args)
    {
        var root = Path.Combine(Path.GetTempPath(), "FastExplorer-regression-" + Guid.NewGuid());
        Directory.CreateDirectory(root);
        // ExplorerViewModel may resolve the shared settings service when no explicit service
        // is supplied. Isolate that fallback before navigation or page commands can save.
        var sharedSettings = (WindowSettingsService)FastExplorer.App.Services.GetService(typeof(WindowSettingsService))!;
        var fields = BindingFlags.Instance | BindingFlags.NonPublic;
        var pathField = typeof(WindowSettingsService).GetField("_settingsFilePath", fields)!;
        var userSettingsPath = (string)pathField.GetValue(sharedSettings)!;
        var userSettingsBytes = File.Exists(userSettingsPath) ? File.ReadAllBytes(userSettingsPath) : null;
        var userSettingsWriteTime = File.Exists(userSettingsPath) ? File.GetLastWriteTimeUtc(userSettingsPath) : DateTime.MinValue;
        pathField.SetValue(sharedSettings, Path.Combine(root, "application-settings.json"));
        typeof(WindowSettingsService).GetField("_settings", fields)!.SetValue(sharedSettings, new WindowSettings());
        typeof(WindowSettingsService).GetField("_preserveUnreadSettings", fields)!.SetValue(sharedSettings, false);
        try
        {
            if (args.Contains("--directory-transfer-only"))
            {
                CheckCopiedDirectoryAttributes(root).GetAwaiter().GetResult();
                CheckLateMergeLinks(root).GetAwaiter().GetResult();
                CheckLateFolderStreams(root).GetAwaiter().GetResult();
                Console.WriteLine($"PASS: {assertions} directory transfer safety assertions.");
                return;
            }
            if (args.Contains("--transfer-cancellation-only"))
            {
                CheckTransferCancellation(root);
                CheckOverwriteConfirmation();
                CheckSmbPublicationRecovery(root);
                CheckPublicationRollback(root);
                CheckFinalPublicationSafety(root);
                CheckConfirmedPublicationRetention(root);
                CheckCopyHistory(root);
                Console.WriteLine($"PASS: {assertions} transfer cancellation, batch answers and publication safety assertions.");
                return;
            }
            if (args.Contains("--deleted-probe-only"))
            {
                CheckDeletedFileProbes(root);
                Console.WriteLine($"PASS: {assertions} deleted-file probe assertions.");
                return;
            }
            CheckDeletedFileProbes(root);
            if (args.Contains("--grouped-delete-only"))
            {
                CheckGroupedDeletion(root);
                CheckBatch(root);
                CheckRecycleUndoShell(root);
                CheckRecycleRetrySafety(root);
                CheckRecycleRestorationIdentity(root);
                Console.WriteLine($"PASS: {assertions} grouped deletion/history assertions.");
                return;
            }
            if (args.Contains("--recycle-delete-only") || args.Contains("--real-recycle-delete"))
            {
                CheckRecycleDeleteShell(root);
                CheckRecycleDeleteConfirmation();
                CheckRecycleGenerationSafety(root);
                CheckRecycleCancellation(root);
                CheckRecycleOperationResults(root);
                CheckPendingRecycleTargets(root);
                if (args.Contains("--real-recycle-delete")) CheckRealRecycleDelete(root);
                Console.WriteLine($"PASS: {assertions} recycle deletion assertions.");
                return;
            }
            CheckSmbPublicationRecovery(root);
            if (args.Contains("--smb-publication-only"))
            {
                CheckPublicationRollback(root);
                CheckFinalPublicationSafety(root);
                CheckConfirmedPublicationRetention(root);
                CheckCopyHistory(root);
                Console.WriteLine($"PASS: {assertions} SMB publication/recovery assertions.");
                return;
            }
            CheckRecycleDeleteShell(root);
            CheckRecycleDeleteConfirmation();
            CheckRecycleUndoShell(root);
            CheckGroupedDeletion(root);
            if (args.Contains("--real-recycle-undo")) CheckRealRecycleUndo(root);
            if (args.Contains("--recycle-undo-only") || args.Contains("--real-recycle-undo"))
            {
                Console.WriteLine($"PASS: {assertions} recycle Undo/Redo assertions.");
                return;
            }
            CheckRecycleGenerationSafety(root);
            CheckRecycleRetrySafety(root);
            CheckQueuedOperationSafety(root);
            CheckDeletionPlanAndDropHistory(root);
            CheckFinalPublicationSafety(root);
            CheckConfirmedPublicationRetention(root);
            CheckNewStreamDuringLease(root);
            CheckPublicationRollback(root);
            CheckZipOverwriteConsent(root);
            CheckDelayedCopyHistory(root);
            CheckHistoryLocationSafety(root);
            CheckParentLinkSafety(root).GetAwaiter().GetResult();
            CheckRecycleCancellation(root);
            CheckRecycleRestorationIdentity(root);
            CheckPendingDropTargets(root).GetAwaiter().GetResult();
            CheckConcurrentFilePublication(root);
            CheckSavingDuringZipExtraction(root);
            CheckEditingDuringOverwrite(root).GetAwaiter().GetResult();
            CheckLateMergeLinks(root).GetAwaiter().GetResult();
            CheckLateFolderStreams(root).GetAwaiter().GetResult();
            CheckAtomicCreation(root);
            CheckTemporaryCleanupLinks(root);
            CheckFolderStreamMoveSafety(root).GetAwaiter().GetResult();
            CheckZipDestinationConflicts(root);
            CheckLateZipCorruption(root);
            CheckDirectoryStreamCopy(root).GetAwaiter().GetResult();
            CheckCopyDeletionLeases(root);
            CheckConcurrentOverwriteDecisions(root).GetAwaiter().GetResult();
            CheckUnapprovedPublishCollision(root).GetAwaiter().GetResult();
            CheckReplacementDuringOverwriteConfirmation(root).GetAwaiter().GetResult();
            CheckMergeLinks(root).GetAwaiter().GetResult();
            CheckCopyMetadataProtection(root);
            CheckCopyReplacementProtection(root);
            CheckMoveReplacementProtection(root);
            CheckDeleteReplacementProtection(root);
            CheckDeleteTargetSnapshot(root);
            CheckLongPathHistory(root);
            CheckZip(root);
            CheckZipRoundTripAndFailure(root);
            CheckZipExtractionFailure(root);
            CheckZipNameCollisions(root);
            CheckZipCrcValidation(root);
            CheckRecycleMatching();
            CheckStaQueue();
            CheckTags().GetAwaiter().GetResult();
            CheckRenameDuringEditing();
            CheckBatch(root);
            CheckCaseRename(root);
            CheckTransfers(root).GetAwaiter().GetResult();
            CheckReadonlyDirectoryMerge(root).GetAwaiter().GetResult();
            CheckCopiedDirectoryAttributes(root).GetAwaiter().GetResult();
            CheckServiceDirectoryCopyFailure(root).GetAwaiter().GetResult();
            CheckTrailingDirectoryPaths(root).GetAwaiter().GetResult();
            CheckCommands(root).GetAwaiter().GetResult();
            CheckTabPaths();
            CheckLanguages();
            CheckCopyHistory(root);
            CheckWatchedRename(root);
            CheckMergeTabsAndCompletion(root);
            CheckUiSynchronization(root);
            CheckRecycleOperationResults(root);
            CheckPendingRecycleTargets(root);
            CheckTabClosingAndCopyNames(root);
            CheckContextDeleteTargetSafety(root);
            CheckPasteCreationAndAttributes(root);
            CheckPasteRecoveryAndHistory(root);
            CheckPendingPasteTargets(root);
            CheckSelectionAndDisplayCommands(root);
            CheckReadonlyCopyUndo(root);
            CheckOverwriteConfirmation();
            CheckPreviewRefreshAndTagSelection(root);
            CheckAutomaticContentRefresh(root);
            CheckRefreshDuringRenameEditing(root);
            CheckWatcherErrorRecovery(root);
            CheckDropTransfers(root).GetAwaiter().GetResult();
            CheckTransferCancellation(root);
            Assert(userSettingsBytes == null ? !File.Exists(userSettingsPath) :
                File.ReadAllBytes(userSettingsPath).SequenceEqual(userSettingsBytes) && File.GetLastWriteTimeUtc(userSettingsPath) == userSettingsWriteTime,
                "Regression tests must leave real user settings and their timestamp unchanged.");
            Console.WriteLine($"PASS: {assertions} assertions covering file safety, commands, tab paths, languages, tags and Undo/Redo.");
        }
        finally { Directory.Delete(root, recursive: true); }
    }
    private static void Assert(bool condition, string message)
    {
        assertions++;
        if (!condition) throw new InvalidOperationException(message);
    }

    private static async Task CheckTrailingDirectoryPaths(string root)
    {
        var folder = Path.Combine(root, "trailing-directory-paths"); Directory.CreateDirectory(folder);
        var service = new TransferService((_, _) => { });
        int index = 0;
        foreach (var suffix in new[] { "\\", "/", "\\\\", "\\.\\" })
        foreach (var mode in new[] { "copy", "move" })
        {
            var parent = Path.Combine(folder, (++index).ToString());
            var source = Path.Combine(parent, "source"); var target = Path.Combine(parent, "target");
            Directory.CreateDirectory(source); Directory.CreateDirectory(target);
            File.WriteAllText(Path.Combine(source, "child.txt"), "contents");
            File.WriteAllText(Path.Combine(target, "keep.txt"), "keep");
            var path = source + suffix;
            bool success = mode == "copy" ? await service.CopyItemAsync(path, target)
                : await service.MoveItemAsync(path, target);
            Assert(success && File.Exists(Path.Combine(target, "source", "child.txt")), "Trailing directory path lost folder name: " + mode + suffix);
            Assert(!File.Exists(Path.Combine(target, "child.txt")) && File.ReadAllText(Path.Combine(target, "keep.txt")) == "keep", "Trailing directory path flattened folder contents.");
            Assert(Directory.Exists(source) == (mode == "copy"), "Trailing directory path changed copy/move behavior.");
        }
        var drop = typeof(ExplorerPageViewModel).GetMethod("DropItemsCoreAsync", BindingFlags.Static | BindingFlags.NonPublic)!;
        foreach (bool copy in new[] { true, false })
        {
            var parent = Path.Combine(folder, "drop-" + copy); var source = Path.Combine(parent, "source"); var target = Path.Combine(parent, "target");
            Directory.CreateDirectory(source); Directory.CreateDirectory(target); File.WriteAllText(Path.Combine(source, "child.txt"), "contents");
            var history = new UndoRedoService();
            Assert(await (Task<bool>)drop.Invoke(null, [new List<string> { source + "\\" }, target, copy, service, history])!, "Trailing-path drop failed.");
            Assert(File.Exists(Path.Combine(target, "source", "child.txt")) && history.CanUndo, "Trailing-path drop registered wrong destination history.");
            Assert(history.Undo() && Directory.Exists(source) && !Directory.Exists(Path.Combine(target, "source")), "Trailing-path drop Undo failed.");
            Assert(history.Redo() && File.Exists(Path.Combine(target, "source", "child.txt")), "Trailing-path drop Redo failed.");
        }
        var driveRoot = Path.GetPathRoot(folder)!;
        var rejectedTarget = Path.Combine(folder, "rejected-root");
        Assert(!await service.MoveItemAsync(driveRoot, rejectedTarget), "Move accepted a drive root.");
        Assert(!await service.CopyItemAsync(driveRoot, rejectedTarget), "Copy accepted a drive root.");
        Assert(!Directory.Exists(rejectedTarget), "Rejected drive root created a destination.");
    }

    private static async Task CheckCopiedDirectoryAttributes(string root)
    {
        var folder = Path.Combine(root, "copied-directory-attributes"); Directory.CreateDirectory(folder);
        var source = Path.Combine(folder, "source"); var child = Path.Combine(source, "child");
        Directory.CreateDirectory(child); File.WriteAllText(Path.Combine(child, "file.txt"), "contents");
        var attributes = FileAttributes.Hidden | FileAttributes.ReadOnly | FileAttributes.NotContentIndexed;
        File.SetAttributes(source, File.GetAttributes(source) | attributes);
        File.SetAttributes(child, File.GetAttributes(child) | attributes);
        var targetParent = Path.Combine(folder, "target"); Directory.CreateDirectory(targetParent);
        var target = Path.Combine(targetParent, "source");
        var service = new TransferService((_, _) => { });
        bool Preserved(string path) => (File.GetAttributes(path) & attributes) == attributes;
        try
        {
            Assert(await service.CopyItemAsync(source, targetParent), "Attribute-preserving directory copy failed.");
            Assert(Preserved(target) && Preserved(Path.Combine(target, "child")), "Directory copy lost hidden/read-only/indexing attributes.");
            var operation = new CopyOperation(source, target, true);
            Assert(operation.Undo() && !Directory.Exists(target) && Preserved(source) && Preserved(child), "Undo failed for read-only directories or changed source attributes.");
            Assert(operation.Redo() && Preserved(target) && Preserved(Path.Combine(target, "child")), "Redo lost directory attributes.");
            Assert(File.ReadAllText(Path.Combine(target, "child", "file.txt")) == "contents", "Attribute-preserving Redo damaged contents.");
            Assert(operation.Undo(), "Repeated Undo failed for read-only directories.");

            // 既存フォルダーの属性は保持し、新しく作る子フォルダーには元の属性を引き継ぐ。
            Directory.CreateDirectory(target); var existingAttributes = File.GetAttributes(target);
            File.WriteAllText(Path.Combine(target, "keep.txt"), "keep");
            Assert(await service.CopyItemAsync(source, targetParent, overwrite: true), "Directory merge failed.");
            Assert(File.GetAttributes(target) == existingAttributes && Preserved(Path.Combine(target, "child")) && File.ReadAllText(Path.Combine(target, "keep.txt")) == "keep", "Merge lost new-child attributes or changed existing destination: original=" + existingAttributes + "; current=" + File.GetAttributes(target) + "; child=" + File.GetAttributes(Path.Combine(target, "child")) + "; source=" + File.GetAttributes(child));

            var transfer = typeof(FileSystemService).Assembly.GetType("FastExplorer.Services.FileTransfer")!;
            var flags = BindingFlags.Static | BindingFlags.NonPublic;
            bool rejected = false;
            try { transfer.GetMethod("CopyNewDirectory", flags)!.Invoke(null, [source, target]); }
            catch (TargetInvocationException ex) when (ex.InnerException is IOException) { rejected = true; }
            Assert(rejected && !Directory.EnumerateDirectories(targetParent, ".fastexplorer-*").Any(), "Publish collision left read-only staging directories.");
            Assert(File.ReadAllText(Path.Combine(target, "keep.txt")) == "keep" && Preserved(source) && Preserved(child), "Publish failure damaged destination or source attributes.");

            rejected = false;
            try { transfer.GetMethod("DeleteEmptyDirectory", flags)!.Invoke(null, [child]); }
            catch (TargetInvocationException ex) when (ex.InnerException is IOException) { rejected = true; }
            Assert(rejected && Preserved(child) && File.ReadAllText(Path.Combine(child, "file.txt")) == "contents", "Failed directory deletion did not restore read-only attributes.");
        }
        finally
        {
            // テスト用の属性だけを解除して一時ディレクトリを後片付けする。
            foreach (var directory in Directory.EnumerateDirectories(folder, "*", SearchOption.AllDirectories))
                File.SetAttributes(directory, File.GetAttributes(directory) & ~FileAttributes.ReadOnly);
        }
    }

    private static async Task CheckServiceDirectoryCopyFailure(string root)
    {
        var folder = Path.Combine(root, "service-directory-copy-failure"); Directory.CreateDirectory(folder);
        var source = Path.Combine(folder, "tree"); var branch = Path.Combine(source, "branch"); Directory.CreateDirectory(branch);
        var first = Path.Combine(branch, "first.txt"); var lockedPath = Path.Combine(branch, "locked.txt");
        File.WriteAllText(first, "first"); File.WriteAllText(lockedPath, "locked contents");
        File.SetAttributes(first, File.GetAttributes(first) | FileAttributes.ReadOnly);
        File.SetAttributes(branch, File.GetAttributes(branch) | FileAttributes.ReadOnly | FileAttributes.Hidden);
        var service = new TransferService((_, _) => { });
        async Task<bool> Transfer(string mode, string targetParent) => mode == "copy"
            ? await service.CopyItemAsync(source, targetParent)
            // 拡張パス表記で別ルートのコピー分岐を通す。実際のドライブは作成しない。
            : await service.MoveItemAsync(@"\\?\" + source, targetParent);
        try
        {
            foreach (var mode in new[] { "copy", "async-cross-move" })
            {
                var targetParent = Path.Combine(folder, mode); Directory.CreateDirectory(targetParent);
                var target = Path.Combine(targetParent, "tree");
                using (var locked = new FileStream(lockedPath, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
                {
                    Assert(!await Transfer(mode, targetParent), "Locked source transfer unexpectedly succeeded: " + mode);
                    Assert(!Directory.Exists(target) && !Directory.EnumerateFileSystemEntries(targetParent).Any(), "Failed transfer left incomplete new directory: " + mode);
                    Assert(File.ReadAllText(first) == "first" && (File.GetAttributes(first) & FileAttributes.ReadOnly) != 0, "Failed transfer changed source: " + mode);
                }
                Assert(await Transfer(mode, targetParent), "Directory transfer retry failed: " + mode);
                Assert(File.ReadAllText(Path.Combine(target, "branch", "locked.txt")) == "locked contents" && File.Exists(lockedPath), "Cross-root copy lost source or retry contents: " + mode);
                Assert((File.GetAttributes(Path.Combine(target, "branch")) & (FileAttributes.Hidden | FileAttributes.ReadOnly)) == (FileAttributes.Hidden | FileAttributes.ReadOnly), "Transfer retry lost directory attributes: " + mode);
            }

            var mergeParent = Path.Combine(folder, "merge"); var mergeTarget = Path.Combine(mergeParent, "tree"); Directory.CreateDirectory(mergeTarget);
            var keep = Path.Combine(mergeTarget, "keep.txt"); File.WriteAllText(keep, "keep");
            using (var locked = new FileStream(lockedPath, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
            {
                Assert(!await service.CopyItemAsync(source, mergeParent), "Locked merge unexpectedly succeeded.");
                Assert(File.ReadAllText(keep) == "keep" && !Directory.Exists(Path.Combine(mergeTarget, "branch")) && !Directory.EnumerateDirectories(mergeTarget, ".fastexplorer-*").Any(), "Merge left incomplete new child or damaged existing file.");
            }
            Assert(await service.CopyItemAsync(source, mergeParent) && File.ReadAllText(keep) == "keep" && File.ReadAllText(Path.Combine(mergeTarget, "branch", "locked.txt")) == "locked contents", "Merge retry failed or damaged existing data.");
        }
        finally
        {
            foreach (var file in Directory.EnumerateFiles(folder, "*", SearchOption.AllDirectories))
                File.SetAttributes(file, File.GetAttributes(file) & ~FileAttributes.ReadOnly);
            foreach (var directory in Directory.EnumerateDirectories(folder, "*", SearchOption.AllDirectories))
                File.SetAttributes(directory, File.GetAttributes(directory) & ~FileAttributes.ReadOnly);
        }
    }

    private static async Task CheckDropTransfers(string root)
    {
        var flags = BindingFlags.Static | BindingFlags.NonPublic;
        var classify = typeof(ExplorerPageViewModel).GetMethod("ShouldCopyDrop", flags)!;
        bool Copy(string source, string destination, bool force = false)
            => (bool)classify.Invoke(null, [source, destination, force])!;
        Assert(!Copy(@"C:\source\a.txt", @"C:\target"), "Same-drive drop must move.");
        Assert(Copy(@"D:\source\b.txt", @"C:\target"), "Other-drive drop must copy.");
        Assert(Copy(@"C:\source\a.txt", @"C:\target", true), "Explicit copy must retain source.");
        var drop = typeof(ExplorerPageViewModel).GetMethod("DropItemsCoreAsync", flags)!;
        foreach (bool reverse in new[] { false, true })
        {
            var folder = Path.Combine(root, "drop-transfers-" + reverse);
            var target = Path.Combine(folder, "target"); Directory.CreateDirectory(target);
            var move = Path.Combine(folder, "move.txt"); var copy = Path.Combine(folder, "copy.txt");
            File.WriteAllText(move, "move contents"); File.WriteAllText(copy, "copy contents");
            // 拡張パスは実在する同じ一時ファイルを指すが、別ルートのコピー分岐を通る。
            // ドライブを作成せず、混在する移動・コピーの実処理と履歴を検証する。
            var copyPath = @"\\?\" + copy;
            Assert(Copy(copyPath, target), "Extended path must exercise different-root branch.");
            var paths = reverse ? new List<string> { copyPath, move } : new List<string> { move, copyPath };
            var history = new UndoRedoService(); var service = new TransferService((_, _) => { });
            Assert(await (Task<bool>)drop.Invoke(null, [paths, target, false, service, history])!, "Mixed drop failed.");
            var movedTarget = Path.Combine(target, "move.txt"); var copiedTarget = Path.Combine(target, "copy.txt");
            Assert(!File.Exists(move) && File.Exists(copy) && File.Exists(movedTarget) && File.Exists(copiedTarget), "First source changed subsequent transfer behavior.");
            Assert(history.Undo() && File.Exists(move) && File.Exists(copy) && !File.Exists(movedTarget) && !File.Exists(copiedTarget), "Mixed drop Undo failed or deleted source.");
            Assert(history.Redo() && !File.Exists(move) && File.Exists(copy) && File.ReadAllText(movedTarget) == "move contents" && File.ReadAllText(copiedTarget) == "copy contents", "Mixed drop Redo failed.");
        }
    }

    private static void CheckAutomaticContentRefresh(string root)
    {
        void PumpUntil(Func<bool> ready)
        {
            var deadline = DateTime.UtcNow.AddSeconds(15);
            while (!ready())
            {
                if (DateTime.UtcNow > deadline) throw new TimeoutException("Automatic content refresh timed out.");
                var frame = new System.Windows.Threading.DispatcherFrame();
                System.Windows.Threading.Dispatcher.CurrentDispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.ApplicationIdle, new Action(() => frame.Continue = false));
                System.Windows.Threading.Dispatcher.PushFrame(frame); Thread.Sleep(1);
            }
        }
        var previousContext = SynchronizationContext.Current;
        SynchronizationContext.SetSynchronizationContext(new System.Windows.Threading.DispatcherSynchronizationContext());
        var folder = Path.Combine(root, "automatic-content-refresh"); Directory.CreateDirectory(folder);
        var path = Path.Combine(folder, "first.txt"); File.WriteAllText(path, "old contents");
        var vm = new PreviewTagViewModel { CurrentPath = folder, IsHomePage = false };
        var grid = new System.Windows.Controls.DataGrid { ItemsSource = vm.FilteredItemsView, DataContext = vm, CanUserAddRows = false };
        grid.SetBinding(System.Windows.Controls.Primitives.Selector.SelectedItemProperty, new System.Windows.Data.Binding("SelectedItem") { Mode = System.Windows.Data.BindingMode.TwoWay });
        grid.SelectionChanged += (_, _) => { vm.SelectedItems.Clear(); foreach (FileSystemItem selected in grid.SelectedItems) vm.SelectedItems.Add(selected); };
        try
        {
            var refresh = vm.Refresh(showProgressRing: false); PumpUntil(() => refresh.IsCompleted); refresh.GetAwaiter().GetResult();
            Assert(vm.Items.Any(x => x.FullPath == path), "Automatic test initial load failed.");
            var item = vm.Items.Single(x => x.FullPath == path);
            Assert(item.Size == 12, "Initial size was incorrect.");
            vm.IsPreviewPaneVisible = true; grid.SelectedItem = item;
            PumpUntil(() => vm.PreviewText == "old contents");
            var watcherField = typeof(ExplorerViewModel).GetField("_fileSystemWatcher", BindingFlags.Instance | BindingFlags.NonPublic)!;
            PumpUntil(() => watcherField.GetValue(vm) is FileSystemWatcher { EnableRaisingEvents: true });
            var modified = item.LastModified;
            File.WriteAllText(path, "new replacement contents");
            File.SetLastWriteTime(path, modified.AddMinutes(1));
            PumpUntil(() => item.Size == new FileInfo(path).Length && item.LastModified != modified && vm.PreviewText == "new replacement contents");
            Assert(grid.SelectedItem == item && vm.PreviewItem == item, "Automatic content refresh lost selection or preview identity.");
            File.SetAttributes(path, File.GetAttributes(path) | FileAttributes.ReadOnly);
            PumpUntil(() => (item.Attributes & FileAttributes.ReadOnly) != 0);
            Assert(grid.SelectedItem == item, "Automatic attribute refresh lost selection.");
        }
        finally
        {
            typeof(ExplorerViewModel).GetMethod("CleanupTabResources", BindingFlags.Instance | BindingFlags.NonPublic)!.Invoke(vm, null);
            File.SetAttributes(path, FileAttributes.Normal);
            SynchronizationContext.SetSynchronizationContext(previousContext);
        }
    }
    private static void Extract(string zip, string destination)
    {
        var type = typeof(FileSystemService).Assembly.GetType("FastExplorer.ShellContextMenu.FilesContextMenuWrapper")!;
        try { type.GetMethod("ExtractZipFile", BindingFlags.Static | BindingFlags.NonPublic)!.Invoke(null, [zip, destination]); }
        catch (TargetInvocationException ex) when (ex.InnerException != null)
        {
            System.Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(ex.InnerException).Throw();
        }
    }

    private static void CheckZipExtractionFailure(string root)
    {
        var folder = Path.Combine(root, "zip-extraction-failure"); Directory.CreateDirectory(folder);
        var validZip = Path.Combine(folder, "valid.zip");
        var content = new string('x', 10000);
        using (var archive = ZipFile.Open(validZip, ZipArchiveMode.Create))
        {
            using var writer = new StreamWriter(archive.CreateEntry("file.txt", CompressionLevel.Optimal).Open());
            writer.Write(content);
        }
        var bytes = File.ReadAllBytes(validZip);
        Assert(BitConverter.ToUInt16(bytes, 8) == 8, "Corruption test needs a Deflate entry.");
        int dataOffset = 30 + BitConverter.ToUInt16(bytes, 26) + BitConverter.ToUInt16(bytes, 28);
        bytes[dataOffset] = 7; // 予約済みの Deflate ブロック形式で展開中に失敗させる。
        var brokenZip = Path.Combine(folder, "broken.zip"); File.WriteAllBytes(brokenZip, bytes);
        bool Fails(string zip, string destination)
        {
            try { Extract(zip, destination); return false; }
            catch (InvalidDataException) { return true; }
            catch (IOException) { return true; }
            catch (UnauthorizedAccessException) { return true; }
            catch (Exception ex) when (ex.GetType().Name == "ZlibException") { return true; }
        }
        bool NoStaging(string destination) => !Directory.EnumerateFiles(destination, ".fastexplorer-extract-*", SearchOption.AllDirectories).Any();
        var output = Path.Combine(folder, "output"); Directory.CreateDirectory(output);
        var target = Path.Combine(output, "file.txt"); File.WriteAllText(target, "original important contents");
        var original = File.ReadAllBytes(target); var timestamp = File.GetLastWriteTimeUtc(target);
        Assert(Fails(brokenZip, output), "Broken ZIP unexpectedly extracted successfully.");
        Assert(original.SequenceEqual(File.ReadAllBytes(target)) && File.GetLastWriteTimeUtc(target) == timestamp, "Broken ZIP damaged existing file.");
        Assert(NoStaging(output), "Broken ZIP left staging file.");

        var newOutput = Path.Combine(folder, "new-output"); Directory.CreateDirectory(newOutput);
        Assert(Fails(brokenZip, newOutput), "Broken ZIP to new destination unexpectedly succeeded.");
        Assert(!File.Exists(Path.Combine(newOutput, "file.txt")) && NoStaging(newOutput), "Broken ZIP left an incomplete new file.");

        using (var locked = new FileStream(target, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
        {
            // 書き込みは許可するが置換・削除は許可しないロックで、公開失敗を確認する。
            Assert(Fails(validZip, output), "ZIP replacement ignored delete lock.");
            Assert(original.SequenceEqual(File.ReadAllBytes(target)) && NoStaging(output), "Failed ZIP replacement damaged existing file or left staging file.");
        }
        File.SetAttributes(target, File.GetAttributes(target) | FileAttributes.ReadOnly);
        try
        {
            Assert(Fails(validZip, output), "ZIP replacement overwrote a read-only file.");
            Assert(original.SequenceEqual(File.ReadAllBytes(target)) && (File.GetAttributes(target) & FileAttributes.ReadOnly) != 0 && NoStaging(output), "ZIP replacement changed read-only file or left staging file.");
        }
        finally { File.SetAttributes(target, FileAttributes.Normal); }
        Extract(validZip, output);
        Assert(File.ReadAllText(target) == content && NoStaging(output), "ZIP retry failed to replace file cleanly.");
        Extract(validZip, newOutput);
        Assert(File.ReadAllText(Path.Combine(newOutput, "file.txt")) == content && NoStaging(newOutput), "ZIP retry failed to create new file cleanly.");

        var collisionOutput = Path.Combine(folder, "collision-output");
        var collision = Path.Combine(collisionOutput, "file.txt"); Directory.CreateDirectory(collision);
        var keep = Path.Combine(collision, "keep.txt"); File.WriteAllText(keep, "keep");
        Assert(Fails(validZip, collisionOutput) && File.ReadAllText(keep) == "keep" && NoStaging(collisionOutput), "ZIP replacement damaged existing directory or left staging file.");
    }

    private static void CheckZipNameCollisions(string root)
    {
        var folder = Path.Combine(root, "zip-name-collisions"); Directory.CreateDirectory(folder);
        string Source(string parent, string name, string content)
        {
            var directory = Path.Combine(folder, parent); Directory.CreateDirectory(directory);
            var path = Path.Combine(directory, name); File.WriteAllText(path, content); return path;
        }
        var first = Source("one", "same.txt", "first contents");
        var second = Source("two", "same.txt", "second contents");
        var numbered = Source("three", "same (1).txt", "numbered contents");
        var differentCase = Source("four", "SAME.txt", "uppercase contents");
        var firstDirectory = Path.Combine(folder, "five", "same.txt"); Directory.CreateDirectory(Path.Combine(firstDirectory, "empty"));
        File.WriteAllText(Path.Combine(firstDirectory, "child.txt"), "first directory contents");
        var secondDirectory = Path.Combine(folder, "six", "same.txt"); Directory.CreateDirectory(secondDirectory);
        File.WriteAllText(Path.Combine(secondDirectory, "child.txt"), "second directory contents");
        var numberedDirectory = Path.Combine(folder, "seven", "same.txt (1)"); Directory.CreateDirectory(numberedDirectory);
        File.WriteAllText(Path.Combine(numberedDirectory, "child.txt"), "numbered directory contents");
        var zip = Path.Combine(folder, "result.zip");
        var wrapper = typeof(FileSystemService).Assembly.GetType("FastExplorer.ShellContextMenu.FilesContextMenuWrapper")!;
        wrapper.GetMethod("CompressToZip", BindingFlags.Static | BindingFlags.NonPublic)!.Invoke(null,
            [new[] { first, second, numbered, differentCase, firstDirectory, secondDirectory, numberedDirectory }, zip]);
        using (var archive = ZipFile.OpenRead(zip))
        {
            var names = archive.Entries.Select(e => e.FullName.TrimEnd('/')).ToArray();
            Assert(names.Distinct(StringComparer.OrdinalIgnoreCase).Count() == names.Length, "Compression created duplicate entry names.");
            Assert(archive.GetEntry("same.txt") != null && archive.GetEntry("same (1).txt") != null && archive.GetEntry("same.txt (1)/") != null, "Collision numbering changed a reserved original name.");
        }
        var output = Path.Combine(folder, "output"); Extract(zip, output);
        var expected = new[] { "first contents", "second contents", "numbered contents", "uppercase contents", "first directory contents", "second directory contents", "numbered directory contents" };
        var files = Directory.GetFiles(output, "*", SearchOption.AllDirectories);
        Assert(files.Length == expected.Length && files.Select(File.ReadAllText).Order().SequenceEqual(expected.Order()), "Same-name roundtrip lost file contents.");
        Assert(Directory.GetDirectories(output, "empty", SearchOption.AllDirectories).Length == 1, "Renamed archive directory lost empty child.");
        Assert(File.ReadAllText(first) == "first contents" && File.ReadAllText(second) == "second contents", "Collision handling changed source files.");
    }

    private static void CheckZipCrcValidation(string root)
    {
        var folder = Path.Combine(root, "zip-crc-validation"); Directory.CreateDirectory(folder);
        foreach (var (label, level, content) in new[]
        {
            ("stored", CompressionLevel.NoCompression, "ZIP ORIGINAL CONTENTS"),
            ("empty", CompressionLevel.Optimal, string.Empty),
            ("high-bit-crc", CompressionLevel.Optimal, "123456789"),
            ("multiple-buffers", CompressionLevel.Optimal, new string('x', 200000)),
        })
        {
            var zip = Path.Combine(folder, label + ".zip");
            using (var archive = ZipFile.Open(zip, ZipArchiveMode.Create))
            {
                using var entry = archive.CreateEntry("file.txt", level).Open();
                entry.Write(System.Text.Encoding.UTF8.GetBytes(content));
            }
            var output = Path.Combine(folder, label); Directory.CreateDirectory(output);
            var target = Path.Combine(output, "file.txt"); File.WriteAllText(target, "existing important contents");
            var original = File.ReadAllBytes(target); var timestamp = File.GetLastWriteTimeUtc(target);
            var bytes = File.ReadAllBytes(zip);
            if (label == "stored")
            {
                int offset = 30 + BitConverter.ToUInt16(bytes, 26) + BitConverter.ToUInt16(bytes, 28);
                bytes[offset] ^= 1; // サイズと形式を保ったまま内容だけを破損させる。
            }
            else
            {
                int central = Enumerable.Range(0, bytes.Length - 3).First(i => BitConverter.ToUInt32(bytes, i) == 0x02014b50);
                bytes[central + 16] ^= 1; // 正常に読める内容に対する CRC 不一致も拒否する。
            }
            var corrupt = Path.Combine(folder, label + "-corrupt.zip"); File.WriteAllBytes(corrupt, bytes);
            bool rejected = false;
            try { Extract(corrupt, output); } catch (InvalidDataException) { rejected = true; }
            Assert(rejected, "CRC mismatch was accepted: " + label);
            Assert(original.SequenceEqual(File.ReadAllBytes(target)) && timestamp == File.GetLastWriteTimeUtc(target), "CRC mismatch damaged existing file: " + label);
            Assert(!Directory.EnumerateFiles(output, ".fastexplorer-extract-*").Any(), "CRC mismatch left staging file: " + label);
            var newOutput = Path.Combine(folder, label + "-new"); Directory.CreateDirectory(newOutput); rejected = false;
            try { Extract(corrupt, newOutput); } catch (InvalidDataException) { rejected = true; }
            Assert(rejected && !Directory.EnumerateFileSystemEntries(newOutput).Any(), "CRC mismatch left new output file: " + label);
            Extract(zip, output); Extract(zip, newOutput);
            Assert(File.ReadAllText(target) == content && File.ReadAllText(Path.Combine(newOutput, "file.txt")) == content, "Valid CRC archive failed to extract: " + label);
        }
    }
    private static void CheckZip(string root)
    {
        var destination = Path.Combine(root, "extract");
        Directory.CreateDirectory(destination);
        var victim = Path.Combine(root, "victim.txt");
        File.WriteAllText(victim, "original");
        foreach (var key in new[] { "../victim.txt", "..\\victim.txt", victim, "C:/victim.txt", "//server/share/victim.txt", "file.txt:stream", "../extract-other/victim.txt", ".. /victim.txt", "folder./victim.txt" })
        {
            var zip = Path.Combine(root, Guid.NewGuid() + ".zip");
            using (var archive = ZipFile.Open(zip, ZipArchiveMode.Create))
            {
                using (var writer = new StreamWriter(archive.CreateEntry("first.txt").Open())) writer.Write("safe");
                using (var writer = new StreamWriter(archive.CreateEntry(key).Open())) writer.Write("bad");
            }
            bool rejected = false;
            try { Extract(zip, destination); } catch (InvalidDataException) { rejected = true; }
            Assert(rejected, "Unsafe ZIP entry was accepted: " + key);
            Assert(File.ReadAllText(victim) == "original", "ZIP overwrote a file outside its destination.");
            Assert(!File.Exists(Path.Combine(destination, "first.txt")), "Unsafe archive partially extracted before validation.");
        }
        var validZip = Path.Combine(root, "valid.zip");
        using (var archive = ZipFile.Open(validZip, ZipArchiveMode.Create))
        {
            archive.CreateEntry("./");
            using var writer = new StreamWriter(archive.CreateEntry("folder/valid.txt").Open());
            writer.Write("valid");
        }
        Extract(validZip, destination + Path.DirectorySeparatorChar);
        Assert(File.ReadAllText(Path.Combine(destination, "folder", "valid.txt")) == "valid", "Valid ZIP failed to extract.");
    }
    private static void CheckZipRoundTripAndFailure(string root)
    {
        void Compress(string[] paths, string output)
        {
            var wrapper = typeof(FileSystemService).Assembly.GetType("FastExplorer.ShellContextMenu.FilesContextMenuWrapper")!;
            try { wrapper.GetMethod("CompressToZip", BindingFlags.Static | BindingFlags.NonPublic)!.Invoke(null, [paths, output]); }
            catch (TargetInvocationException ex) when (ex.InnerException != null)
            {
                System.Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(ex.InnerException).Throw();
            }
        }
        var folder = Path.Combine(root, "zip-roundtrip"); Directory.CreateDirectory(folder);
        var empty = Path.Combine(folder, "空フォルダー"); Directory.CreateDirectory(Path.Combine(empty, "nested-empty"));
        var emptyZip = Path.Combine(folder, "empty.zip"); Compress([empty], emptyZip);
        using (var archive = ZipFile.OpenRead(emptyZip))
            Assert(archive.GetEntry("空フォルダー/") != null && archive.GetEntry("空フォルダー/nested-empty/") != null, "Compression omitted empty folder entries.");
        var emptyOutput = Path.Combine(folder, "empty-output"); Extract(emptyZip, emptyOutput);
        Assert(Directory.Exists(Path.Combine(emptyOutput, "空フォルダー", "nested-empty")), "Empty folder roundtrip lost directory structure.");

        var externalZip = Path.Combine(folder, "external.zip");
        using (var archive = ZipFile.Open(externalZip, ZipArchiveMode.Create))
        {
            archive.CreateEntry("empty/"); archive.CreateEntry("nested/empty/");
            using var writer = new StreamWriter(archive.CreateEntry("file.txt").Open()); writer.Write("valid");
        }
        var externalOutput = Path.Combine(folder, "external-output"); Extract(externalZip, externalOutput);
        Assert(Directory.Exists(Path.Combine(externalOutput, "empty")) && Directory.Exists(Path.Combine(externalOutput, "nested", "empty")) &&
            File.ReadAllText(Path.Combine(externalOutput, "file.txt")) == "valid", "External archive did not restore directory entries and file content.");

        var mixed = Path.Combine(folder, "mixed"); Directory.CreateDirectory(Path.Combine(mixed, "empty-child"));
        File.WriteAllText(Path.Combine(mixed, "日本語.txt"), "mixed contents");
        var first = Path.Combine(folder, "first.txt"); File.WriteAllText(first, "first");
        var mixedZip = Path.Combine(folder, "mixed.zip"); Compress([first, mixed], mixedZip);
        var mixedOutput = Path.Combine(folder, "mixed-output"); Extract(mixedZip, mixedOutput);
        Assert(File.ReadAllText(Path.Combine(mixedOutput, "first.txt")) == "first" && File.ReadAllText(Path.Combine(mixedOutput, "mixed", "日本語.txt")) == "mixed contents" &&
            Directory.Exists(Path.Combine(mixedOutput, "mixed", "empty-child")), "Mixed file/folder ZIP roundtrip lost content or empty folders.");

        var lockedPath = Path.Combine(folder, "locked.txt"); File.WriteAllText(lockedPath, "locked");
        var partialZip = Path.Combine(folder, "partial.zip");
        using (var locked = new FileStream(lockedPath, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
        {
            bool failed = false;
            try { Compress([first, lockedPath], partialZip); } catch (IOException) { failed = true; }
            Assert(failed && !File.Exists(partialZip), "Failed compression published partial ZIP.");
            Assert(!Directory.EnumerateFiles(folder, ".fastexplorer-zip-*").Any(), "Failed compression left staging file.");
        }
        Assert(File.ReadAllText(first) == "first" && File.ReadAllText(lockedPath) == "locked", "Compression failure changed source data.");
        Compress([first, lockedPath], partialZip);
        using (var archive = ZipFile.OpenRead(partialZip))
            Assert(archive.Entries.Count == 2 && archive.GetEntry("locked.txt") != null, "Compression could not retry after unlocking source.");
        Assert(!Directory.EnumerateFiles(folder, ".fastexplorer-zip-*").Any(), "Successful compression left staging file.");

        var savedZip = File.ReadAllBytes(partialZip); bool collisionRejected = false;
        try { Compress([first], partialZip); } catch (IOException) { collisionRejected = true; }
        Assert(collisionRejected && savedZip.SequenceEqual(File.ReadAllBytes(partialZip)), "ZIP publish collision overwrote existing archive.");
        var directoryCollision = Path.Combine(folder, "occupied.zip"); Directory.CreateDirectory(directoryCollision);
        File.WriteAllText(Path.Combine(directoryCollision, "keep.txt"), "keep");
        collisionRejected = false;
        try { Compress([first], directoryCollision); } catch (IOException) { collisionRejected = true; }
        Assert(collisionRejected && File.ReadAllText(Path.Combine(directoryCollision, "keep.txt")) == "keep" &&
            !Directory.EnumerateFiles(folder, ".fastexplorer-zip-*").Any(), "ZIP publish collision damaged existing directory or left staging file.");
        var missingZip = Path.Combine(folder, "missing.zip"); bool missingRejected = false;
        try { Compress([first, Path.Combine(folder, "missing.txt")], missingZip); } catch (FileNotFoundException) { missingRejected = true; }
        Assert(missingRejected && !File.Exists(missingZip) && !Directory.EnumerateFiles(folder, ".fastexplorer-zip-*").Any(), "Missing input produced incomplete ZIP.");

        var unsafeZip = Path.Combine(folder, "unsafe-directory.zip");
        using (var archive = ZipFile.Open(unsafeZip, ZipArchiveMode.Create))
        {
            archive.CreateEntry("safe/"); archive.CreateEntry("../outside/");
        }
        var unsafeOutput = Path.Combine(folder, "unsafe-output"); bool rejected = false;
        try { Extract(unsafeZip, unsafeOutput); } catch (InvalidDataException) { rejected = true; }
        Assert(rejected && !Directory.Exists(unsafeOutput) && !Directory.Exists(Path.Combine(folder, "outside")), "Unsafe directory entry created folders before validation.");
    }

    private static void CheckRecycleMatching()
    {
        var method = typeof(RecycleBinService).GetMethod("GetRecycleBinMatchScore", BindingFlags.NonPublic | BindingFlags.Static)!;
        var deleted = new DateTime(2026, 10, 4, 12, 0, 0);
        int Score(string? location, string? name, DateTime? actual) => (int)method.Invoke(null,
            [@"C:\target\file.txt", location, name, deleted, actual, TimeSpan.FromSeconds(1)])!;
        Assert(Score(@"C:\target", "file.txt", deleted) >= 0, "Exact recycle identity rejected.");
        Assert(Score(@"C:\target", "other.txt", deleted) < 0, "Same directory matched an unrelated name.");
        Assert(Score(@"C:\other", "file.txt", deleted) < 0, "Same name matched a different directory.");
        Assert(Score(null, "file.txt", deleted) < 0, "Missing original path matched.");
        Assert(Score(@"C:\target", "file.txt", deleted.AddMinutes(-5)) < 0, "Different deleted version matched.");
        Assert(Score(@"C:\target", "file.txt", null) < 0, "Missing deletion time matched a timed selection.");
        Assert(Score(@"C:\target\file.txt", "$R123.txt", deleted) >= 0, "Full original path failed to match.");
        var entryType = typeof(RecycleBinService).GetNestedType("RecycleBinEntry", BindingFlags.NonPublic)!;
        var entries = (IList)Activator.CreateInstance(typeof(List<>).MakeGenericType(entryType))!;
        var target = new FileSystemItem { FullPath = @"C:\target\file.txt", OriginalPath = @"C:\target", DeletedDate = deleted };
        object Entry(string name) => Activator.CreateInstance(entryType, [new object(), @"C:\target", name, deleted])!;
        var match = typeof(RecycleBinService).GetMethod("MatchRecycleBinEntries", BindingFlags.NonPublic | BindingFlags.Static)!;
        (int matched, int missing) Match()
        {
            object?[] args = [new List<FileSystemItem> { target }, entries, null];
            return (((IList)match.Invoke(null, args)!).Count, ((IList)args[2]!).Count);
        }
        entries.Add(Entry("other.txt")); Assert(Match() == (0, 1), "Unrelated recycle entry selected for drag.");
        entries.Add(Entry("file.txt")); Assert(Match() == (1, 0), "Matching recycle entry missing.");
        entries.Add(Entry("file.txt")); Assert(Match() == (0, 1), "Ambiguous recycle identity must fail safely.");
        entries.Clear(); Assert(Match() == (0, 1), "Empty list did not mark the target missing.");
    }
    private static void CheckStaQueue()
    {
        var queue = new ThreadWithMessageQueue();
        var results = Task.WhenAll(Enumerable.Range(0, 12).Select(_ => queue.PostMethod<(int Id, ApartmentState Apartment)>(() =>
            (Environment.CurrentManagedThreadId, Thread.CurrentThread.GetApartmentState())))).GetAwaiter().GetResult();
        Assert(results.All(r => r.Apartment == ApartmentState.STA), "Shell work ran outside STA.");
        Assert(results.Select(r => r.Id).Distinct().Count() == 1, "Shell work changed its owning thread.");
        int actionId = 0;
        queue.PostMethod(() => { actionId = Environment.CurrentManagedThreadId; }).GetAwaiter().GetResult();
        Assert(actionId == results[0].Id, "Action overload did not use the owning STA.");
        var nested = queue.PostMethod<int>(() => queue.PostMethod<int>(() => 42).GetAwaiter().GetResult()).GetAwaiter().GetResult();
        Assert(nested == 42, "Nested owning-thread work deadlocked or failed.");
        bool drained = false;
        var pending = queue.PostMethod(() => { Thread.Sleep(30); drained = true; });
        queue.Dispose(); pending.GetAwaiter().GetResult();
        Assert(drained, "Shutdown discarded queued shell work.");
        queue.Dispose();
        Assert(queue.PostMethod<int>(() => throw new Exception("must not run")).GetAwaiter().GetResult() == 0, "Disposed queue accepted work.");
    }
    private static async Task<SqliteConnection> NewDatabase()
    {
        var conn = new SqliteConnection("Data Source=:memory:");
        await conn.OpenAsync();
        var bootstrap = typeof(DbInitializer).Assembly.GetType("FastExplorer.Data.DbBootstrapper")!;
        await (Task)bootstrap.GetMethod("EnsureDatabaseAsync", BindingFlags.Public | BindingFlags.Static)!
            .Invoke(null, [conn, "Regression", "1", CancellationToken.None])!;
        return conn;
    }
    private static async Task CheckTags()
    {
        await using var conn = await NewDatabase();
        foreach (var path in new[] { @"C:\old_%", @"C:\old_%\child.txt", @"C:\old_%\sub\deep.txt", @"C:\old_%other\stay.txt", @"C:\oldXY\stay.txt" })
            await TagAssignmentsRepository.AssignTagAsync(conn, path, "work");
        await TagAssignmentsRepository.UpdatePathAsync(conn, @"c:\OLD_%\", @"C:\new\");
        foreach (var path in new[] { @"C:\new", @"C:\new\child.txt", @"C:\new\sub\deep.txt" })
            Assert((await TagAssignmentsRepository.GetTagsForPathAsync(conn, path)).Count == 1, "Renamed tree lost tags: " + path);
        foreach (var path in new[] { @"C:\old_%other\stay.txt", @"C:\oldXY\stay.txt" })
            Assert((await TagAssignmentsRepository.GetTagsForPathAsync(conn, path)).Count == 1, "Rename changed unrelated paths: " + path);
        Assert((await TagAssignmentsRepository.GetTagsForPathAsync(conn, @"C:\old_%\child.txt")).Count == 0, "Old path remained tagged.");
        await TagAssignmentsRepository.UpdatePathAsync(conn, @"C:\new\child.txt", @"C:\new\CHILD.txt");
        Assert((await TagAssignmentsRepository.GetTagsForPathAsync(conn, @"C:\new\CHILD.txt")).Count == 1, "Case-only rename lost tags.");
    }
    private static void CheckRenameDuringEditing()
    {
        using var conn = NewDatabase().GetAwaiter().GetResult();
        TagAssignmentsRepository.AssignTagAsync(conn, @"C:\watched\old.txt", "work").GetAwaiter().GetResult();
        var vm = new TestExplorerViewModel(conn) { CurrentPath = @"C:\watched" };
        vm.BeginRename();
        try
        {
            typeof(ExplorerViewModel).GetMethod("OnFileSystemRenamed", BindingFlags.NonPublic | BindingFlags.Instance)!
                .Invoke(vm, [new object(), new RenamedEventArgs(WatcherChangeTypes.Renamed, @"C:\watched", "new.txt", "old.txt")]);
            vm.Updated.Task.WaitAsync(TimeSpan.FromSeconds(5)).GetAwaiter().GetResult();
            Assert(TagAssignmentsRepository.GetTagsForPathAsync(conn, @"C:\watched\new.txt").GetAwaiter().GetResult().Count == 1,
                "Rename while editing skipped tag update.");
        }
        finally { vm.EndRename(); }
    }
    private sealed class TestExplorerViewModel(SqliteConnection conn) : ExplorerViewModel(new FileSystemService())
    {
        public TaskCompletionSource Updated { get; } = new(TaskCreationOptions.RunContinuationsAsynchronously);
        protected override async Task UpdateTagsAfterRenameAsync(string oldPath, string newPath)
        {
            try { await TagAssignmentsRepository.UpdatePathAsync(conn, oldPath, newPath); Updated.SetResult(); }
            catch (Exception ex) { Updated.SetException(ex); }
        }
    }
    private static void CheckBatch(string root)
    {
        var source = Path.Combine(root, "source.txt"); var moved = Path.Combine(root, "moved.txt");
        File.WriteAllText(moved, "content");
        var retry = new RetryOperation(); var history = new UndoRedoService();
        history.AddOperation(new BatchOperation([retry, new MoveOperation(source, moved, false, new FileSystemService((_, _) => { }))], "test"));
        Assert(!history.Undo() && File.Exists(source), "Partial Undo state was not preserved.");
        Assert(!history.Undo(), "Unresolved failure unexpectedly succeeded.");
        retry.FailUndo = false;
        Assert(history.Undo() && history.CanRedo, "Undo retry could not finish.");
        retry.FailRedo = true;
        Assert(!history.Redo() && File.Exists(moved), "Partial Redo state was not preserved.");
        retry.FailRedo = false;
        Assert(history.Redo() && history.CanUndo, "Redo retry repeated an already completed file move.");
        Assert(history.Undo(), "Completed batch could not be undone again.");
        var throwing = new RetryOperation { ThrowUndo = true };
        history.AddOperation(new BatchOperation([throwing], "throwing"));
        Assert(!history.Undo() && history.CanUndo, "Exception discarded batch history.");
        throwing.ThrowUndo = false; throwing.FailUndo = false;
        Assert(history.Undo(), "Batch could not recover from an exception.");
    }
    private sealed class RetryOperation : IUndoableOperation
    {
        public string Description => "retry";
        public bool FailUndo = true, FailRedo, ThrowUndo;
        public bool Undo() => ThrowUndo ? throw new IOException("transient") : !FailUndo;
        public bool Redo() => !FailRedo;
    }
    private static void CheckCaseRename(string root)
    {
        var service = new FileSystemService((_, _) => { });
        foreach (bool directory in new[] { false, true })
        {
            var name = directory ? "folder" : "case.txt";
            var source = Path.Combine(root, name); var destination = Path.Combine(root, name.ToUpperInvariant());
            if (directory) Directory.CreateDirectory(source); else File.WriteAllText(source, "case");
            Assert(service.RenameItem(source, name.ToUpperInvariant()), "Case-only rename failed: " + name);
            Assert(Directory.EnumerateFileSystemEntries(root).Contains(destination, StringComparer.Ordinal), "Disk name retained old case.");
            var undo = new RenameOperation(source, destination, directory, service);
            Assert(undo.Undo(), "Case-only Undo failed.");
            Assert(Directory.EnumerateFileSystemEntries(root).Contains(source, StringComparer.Ordinal), "Undo did not restore disk case.");
            Assert(undo.Redo(), "Case-only Redo failed.");
        }
        var collision = Path.Combine(root, "collision.txt"); var original = Path.Combine(root, "original.txt");
        File.WriteAllText(collision, "keep"); File.WriteAllText(original, "original");
        Assert(!service.RenameItem(original, "collision.txt"), "Rename accepted an unrelated destination.");
        Assert(File.ReadAllText(collision) == "keep" && File.ReadAllText(original) == "original", "Failed rename changed data.");
    }

    private sealed class TransferService(Action<string, string> updateTags) : FileSystemService(updateTags)
    {
        public string Decision = "Yes";
        protected override Task<string> ConfirmOverwriteAsync(string source, string destination) => Task.FromResult(Decision);
    }

    private static async Task CheckTransfers(string root)
    {
        using var conn = await NewDatabase();
        var service = new TransferService((oldPath, newPath) =>
            TagAssignmentsRepository.UpdatePathAsync(conn, oldPath, newPath).GetAwaiter().GetResult());
        var sourceFolder = Path.Combine(root, "transfer-source");
        var targetFolder = Path.Combine(root, "transfer-target");
        Directory.CreateDirectory(sourceFolder); Directory.CreateDirectory(targetFolder);
        var source = Path.Combine(sourceFolder, "file.txt");
        var target = Path.Combine(targetFolder, "file.txt");
        File.WriteAllText(source, "new"); File.WriteAllText(target, "old");
        using (var locked = new FileStream(source, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
        {
            Assert(!await service.CopyItemAsync(source, targetFolder, true), "Locked source copy succeeded.");
            Assert(File.ReadAllText(target) == "old", "Failed copy erased destination.");
            Assert(!await service.MoveItemAsync(source, targetFolder), "Locked source move succeeded.");
            Assert(File.ReadAllText(target) == "old", "Failed move erased destination.");
        }
        using (var locked = new FileStream(target, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
        {
            File.SetAttributes(source, FileAttributes.ReadOnly);
            Assert(!await service.CopyItemAsync(source, targetFolder, true), "Locked target copy succeeded.");
            Assert(!Directory.EnumerateFiles(targetFolder, ".fastexplorer-*").Any(), "Read-only source left staging file after failure.");
            File.SetAttributes(source, FileAttributes.Normal);
            Assert(File.ReadAllText(source) == "new", "Failed copy changed source.");
            Assert(!await service.MoveItemAsync(source, targetFolder), "Locked target move succeeded.");
            Assert(File.ReadAllText(source) == "new", "Failed move lost source.");
        }
        Assert(File.ReadAllText(target) == "old", "Locked target changed.");
        service.Decision = "No";
        Assert(!await service.CopyItemAsync(source, targetFolder), "Declined overwrite copied file.");
        service.Decision = "Yes";
        Assert(await service.CopyItemAsync(source, targetFolder), "Confirmed overwrite failed.");
        Assert(File.ReadAllText(target) == "new" && File.Exists(source), "Successful copy damaged source/destination.");
        Assert(!Directory.EnumerateFiles(targetFolder, ".fastexplorer-*").Any(), "Copy left staging files.");

        await TagAssignmentsRepository.AssignTagAsync(conn, source, "work");
        await TagAssignmentsRepository.AssignTagAsync(conn, target, "work");
        Assert(await service.MoveItemAsync(source, targetFolder), "Tagged overwrite move failed.");
        Assert(!File.Exists(source) && File.ReadAllText(target) == "new", "Overwrite move failed to move data.");
        Assert((await TagAssignmentsRepository.GetTagsForPathAsync(conn, target)).Count == 1, "Move lost tags or duplicate tag merge failed.");
        Assert((await TagAssignmentsRepository.GetTagsForPathAsync(conn, source)).Count == 0, "Move left old tag path.");
        var undo = new MoveOperation(source, target, false, service);
        Assert(undo.Undo() && (await TagAssignmentsRepository.GetTagsForPathAsync(conn, source)).Count == 1, "Undo lost moved tags.");
        Assert(undo.Redo() && (await TagAssignmentsRepository.GetTagsForPathAsync(conn, target)).Count == 1, "Redo lost moved tags.");

        var tree = Path.Combine(sourceFolder, "tree");
        var destTree = Path.Combine(targetFolder, "tree");
        Directory.CreateDirectory(tree); Directory.CreateDirectory(destTree);
        var child = Path.Combine(tree, "child.txt"); var destChild = Path.Combine(destTree, "child.txt");
        File.WriteAllText(child, "child"); File.WriteAllText(destChild, "keep");
        await TagAssignmentsRepository.AssignTagAsync(conn, child, "work");
        await TagAssignmentsRepository.AssignTagAsync(conn, tree, "work");
        using (var locked = new FileStream(child, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
        {
            Assert(!await service.MoveItemAsync(tree, targetFolder), "Merge accepted locked child.");
            Assert(File.ReadAllText(destChild) == "keep", "Failed merge erased child destination.");
        }
        Assert(await service.CopyItemAsync(tree, targetFolder, true), "Directory overwrite failed.");
        Assert(File.ReadAllText(destChild) == "child", "Directory overwrite ignored explicit overwrite.");
        Assert(await service.MoveItemAsync(tree, targetFolder), "Directory merge move failed.");
        Assert(!Directory.Exists(tree), "Completed merge left source directory.");
        Assert((await TagAssignmentsRepository.GetTagsForPathAsync(conn, destChild)).Count == 1, "Merge lost child tags.");
        Assert((await TagAssignmentsRepository.GetTagsForPathAsync(conn, destTree)).Count == 1, "Merge lost directory tag.");
    }

    private static async Task CheckReadonlyDirectoryMerge(string root)
    {
        var folder = Path.Combine(root, "readonly-directory-merge"); Directory.CreateDirectory(folder);
        var movedTags = new List<(string Source, string Destination)>();
        var service = new TransferService((source, destination) => movedTags.Add((source, destination)));
        const FileAttributes attributes = FileAttributes.ReadOnly | FileAttributes.Hidden | FileAttributes.NotContentIndexed;
        try
        {
            foreach (bool readOnly in new[] { false, true })
            {
                var source = Path.Combine(folder, "source-" + readOnly, "tree"); var child = Path.Combine(source, "nested");
                var parent = Path.Combine(folder, "target-" + readOnly); var target = Path.Combine(parent, "tree");
                Directory.CreateDirectory(child); Directory.CreateDirectory(target);
                File.WriteAllText(Path.Combine(child, "moved.txt"), "move"); File.WriteAllText(Path.Combine(target, "keep.txt"), "keep");
                if (readOnly) { File.SetAttributes(source, attributes); File.SetAttributes(child, attributes); }
                var destinationAttributes = File.GetAttributes(target); movedTags.Clear();
                Assert(await service.MoveItemAsync(source, parent), "Read-only directory merge failed.");
                Assert(!Directory.Exists(source) && !Directory.Exists(child), "Completed merge left empty read-only source directories.");
                Assert(File.ReadAllText(Path.Combine(target, "nested", "moved.txt")) == "move" && File.ReadAllText(Path.Combine(target, "keep.txt")) == "keep", "Directory merge lost moved or existing contents.");
                Assert(File.GetAttributes(target) == destinationAttributes, "Directory merge changed existing destination attributes.");
                Assert(movedTags.Contains((source, target)) && movedTags.Contains((child, Path.Combine(target, "nested"))), "Completed merge did not update directory tags.");
            }

            var skipped = Path.Combine(folder, "skipped", "tree"); var skippedParent = Path.Combine(folder, "skipped-target");
            Directory.CreateDirectory(skipped); Directory.CreateDirectory(Path.Combine(skippedParent, "tree"));
            File.WriteAllText(Path.Combine(skipped, "same.txt"), "source"); File.WriteAllText(Path.Combine(skippedParent, "tree", "same.txt"), "target");
            File.SetAttributes(skipped, attributes); var skippedAttributes = File.GetAttributes(skipped);
            service.Decision = "No"; movedTags.Clear();
            Assert(await service.MoveItemAsync(skipped, skippedParent), "Skipped merge changed existing partial-success behavior.");
            Assert(Directory.Exists(skipped) && File.GetAttributes(skipped) == skippedAttributes, "Skipped merge deleted source or changed its attributes.");
            Assert(File.ReadAllText(Path.Combine(skipped, "same.txt")) == "source" && File.ReadAllText(Path.Combine(skippedParent, "tree", "same.txt")) == "target", "Skipped overwrite changed contents.");
            Assert(!movedTags.Any(x => x.Source == skipped), "Skipped source directory was marked as moved.");

            var lockedSource = Path.Combine(folder, "locked", "tree"); var lockedParent = Path.Combine(folder, "locked-target"); var lockedTarget = Path.Combine(lockedParent, "tree");
            Directory.CreateDirectory(lockedSource); Directory.CreateDirectory(lockedTarget);
            File.WriteAllText(Path.Combine(lockedSource, "moved.txt"), "move"); File.WriteAllText(Path.Combine(lockedTarget, "keep.txt"), "keep");
            File.SetAttributes(lockedSource, attributes); var lockedAttributes = File.GetAttributes(lockedSource);
            service.Decision = "Yes"; movedTags.Clear();
            // 一時フォルダーの削除だけを拒否し、中のファイルは移動できるハンドルを保持する。
            using (var handle = OpenDirectoryForMergeTest(lockedSource, 0x80000000, 3, IntPtr.Zero, 3, 0x02000000, IntPtr.Zero))
            {
                Assert(!handle.IsInvalid, "Could not open directory deletion lock.");
                Assert(!await service.MoveItemAsync(lockedSource, lockedParent), "Source directory deletion failure was reported as success.");
                Assert(Directory.Exists(lockedSource) && File.GetAttributes(lockedSource) == lockedAttributes, "Failed directory deletion lost source attributes.");
                Assert(File.ReadAllText(Path.Combine(lockedTarget, "moved.txt")) == "move" && File.ReadAllText(Path.Combine(lockedTarget, "keep.txt")) == "keep", "Deletion failure lost completed file moves or existing contents.");
                Assert(!movedTags.Any(x => x.Source == lockedSource), "Failed source directory deletion updated directory tags.");
            }
            Assert(await service.MoveItemAsync(lockedSource, lockedParent) && !Directory.Exists(lockedSource), "Merge retry did not remove the empty source after unlocking.");
            Assert(movedTags.Contains((lockedSource, lockedTarget)), "Successful merge retry did not update directory tags.");
        }
        finally
        {
            foreach (var directory in Directory.EnumerateDirectories(folder, "*", SearchOption.AllDirectories))
                File.SetAttributes(directory, File.GetAttributes(directory) & ~FileAttributes.ReadOnly);
        }
    }

    [System.Runtime.InteropServices.DllImport("kernel32.dll", EntryPoint = "CreateFileW", CharSet = System.Runtime.InteropServices.CharSet.Unicode, SetLastError = true)]
    private static extern Microsoft.Win32.SafeHandles.SafeFileHandle OpenDirectoryForMergeTest(string path, uint access, uint share,
        IntPtr security, uint disposition, uint flags, IntPtr template);

    private static async Task CheckCommands(string root)
    {
        var commands = new CommandBarService(new FileSystemService((_, _) => { }));
        var context = commands.ParseInput("find \"abc /R def\"", 0, root, true);
        Assert(context.TargetPane == 0 && context.Arguments.Single() == "abc /R def", "Pane option removed quoted text.");
        context = commands.ParseInput("find 'abc /L def' /R", 0, root, true);
        Assert(context.TargetPane == 2 && context.Arguments.Single() == "abc /L def", "Pane option broke single-quoted text.");
        context = commands.ParseInput("cd\t\"" + root + "\"", 0, root, true);
        Assert(context.CommandName == "cd" && context.Arguments.Single() == root, "Tab-separated command failed.");
        string? navigated = null;
        commands.NavigationRequested += (path, _) => { navigated = path; return Task.CompletedTask; };
        Assert((await commands.ExecuteCommandAsync(commands.ParseInput("%TEMP%", 0, root, false))).Success, "Environment path navigation failed.");
        Assert(navigated == Path.TrimEndingDirectorySeparator(Path.GetFullPath(Environment.ExpandEnvironmentVariables("%TEMP%"))), "Navigation did not expand environment variables.");
        Assert((await commands.ExecuteCommandAsync(commands.ParseInput("\"" + root + "\"", 0, root, false))).Success, "Quoted path navigation failed.");
        var tree = Path.Combine(root, "command-tree"); Directory.CreateDirectory(tree);
        File.WriteAllText(Path.Combine(tree, "file.txt"), "content");
        foreach (var destination in new[] { "command-tree", "command-tree\\child", "command-tree\\other\\..\\child" })
            Assert(!(await commands.ExecuteCommandAsync(commands.ParseInput("copy command-tree " + destination, 0, root, false))).Success,
                "Command accepted self/descendant copy: " + destination);
        Assert(!Directory.Exists(Path.Combine(tree, "child")), "Rejected command created destination.");
        Assert((await commands.ExecuteCommandAsync(commands.ParseInput("copy command-tree command-copy", 0, root, false))).Success, "Normal command copy failed.");
        Assert(File.ReadAllText(Path.Combine(root, "command-copy", "file.txt")) == "content", "Command copy content differs.");
        Assert(!(await commands.ExecuteCommandAsync(commands.ParseInput("copy \"" + Path.GetPathRoot(root) + "\" \"" + Path.Combine(root, "rejected-root-copy") + "\"", 0, root, false))).Success,
            "Command accepted copy of drive root into its own descendant.");
        Assert(!Directory.Exists(Path.Combine(root, "rejected-root-copy")), "Root copy created destination before rejection.");

        var failureRoot = Path.Combine(root, "command-copy-recovery"); Directory.CreateDirectory(failureRoot);
        var failureSource = Path.Combine(failureRoot, "source"); Directory.CreateDirectory(Path.Combine(failureSource, "nested"));
        var first = Path.Combine(failureSource, "first.txt"); File.WriteAllText(first, "first");
        var lockedPath = Path.Combine(failureSource, "nested", "locked.txt"); File.WriteAllText(lockedPath, "locked");
        var failureTarget = Path.Combine(failureRoot, "output");
        File.SetAttributes(first, File.GetAttributes(first) | FileAttributes.ReadOnly);
        try
        {
            using (var locked = new FileStream(lockedPath, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
            {
                var result = await commands.ExecuteCommandAsync(commands.ParseInput("copy source output", 0, failureRoot, false));
                Assert(!result.Success && !Directory.Exists(failureTarget), "Failed command copy published incomplete destination.");
                Assert(!Directory.EnumerateFileSystemEntries(failureRoot, ".fastexplorer-*").Any(), "Failed command copy left readonly staging data.");
            }
            Assert(File.ReadAllText(first) == "first" && File.ReadAllText(lockedPath) == "locked" && File.GetAttributes(first).HasFlag(FileAttributes.ReadOnly), "Failed command copy changed source content or attributes.");
        }
        finally { File.SetAttributes(first, File.GetAttributes(first) & ~FileAttributes.ReadOnly); }
        Assert((await commands.ExecuteCommandAsync(commands.ParseInput("copy source output", 0, failureRoot, false))).Success &&
            File.ReadAllText(Path.Combine(failureTarget, "nested", "locked.txt")) == "locked", "Command copy could not retry after unlocking source.");
        Assert(!Directory.EnumerateFileSystemEntries(failureRoot, ".fastexplorer-*").Any(), "Successful command copy left staging data.");
        File.WriteAllText(Path.Combine(failureTarget, "keep.txt"), "existing");
        File.WriteAllText(Path.Combine(failureTarget, "first.txt"), "previous");
        Assert((await commands.ExecuteCommandAsync(commands.ParseInput("copy source output", 0, failureRoot, false))).Success &&
            File.ReadAllText(Path.Combine(failureTarget, "first.txt")) == "first" && File.ReadAllText(Path.Combine(failureTarget, "keep.txt")) == "existing", "Command merge failed to overwrite copies or preserve unrelated existing data.");
        var deepTarget = Path.Combine(failureRoot, "new-parent", "child");
        Assert((await commands.ExecuteCommandAsync(commands.ParseInput("copy source new-parent/child", 0, failureRoot, false))).Success &&
            File.ReadAllText(Path.Combine(deepTarget, "nested", "locked.txt")) == "locked", "New command copy failed when destination parent did not exist.");
        var occupiedFile = Path.Combine(failureRoot, "occupied"); File.WriteAllText(occupiedFile, "preserve");
        Assert(!(await commands.ExecuteCommandAsync(commands.ParseInput("copy source occupied", 0, failureRoot, false))).Success &&
            File.ReadAllText(occupiedFile) == "preserve" && !Directory.EnumerateFileSystemEntries(failureRoot, ".fastexplorer-*").Any(), "Publishing command copy damaged a conflicting file or left staging data.");

        using var conn = await NewDatabase();
        var trackedCommands = new CommandBarService(new FileSystemService((oldPath, newPath) =>
            TagAssignmentsRepository.UpdatePathAsync(conn, oldPath, newPath).GetAwaiter().GetResult()));
        var moved = Path.Combine(root, "command-moved");
        await TagAssignmentsRepository.AssignTagAsync(conn, Path.Combine(tree, "file.txt"), "work");
        Assert((await trackedCommands.ExecuteCommandAsync(trackedCommands.ParseInput("move command-tree command-moved", 0, root, false))).Success, "Command directory move failed.");
        Assert((await TagAssignmentsRepository.GetTagsForPathAsync(conn, Path.Combine(moved, "file.txt"))).Count == 1, "Command directory move lost child tag.");
    }

    private static void CheckTabPaths()
    {
        var oldPath = @"C:\__regression_nonexistent_" + Guid.NewGuid() + @"\old";
        var newPath = oldPath + "-new";
        var page = new ExplorerPageViewModel(new FileSystemService((_, _) => { }));
        var vm = new ExplorerViewModel(new FileSystemService((_, _) => { })) { CurrentPath = oldPath + @"\sub" };
        var item = new FileSystemItem { FullPath = vm.CurrentPath + @"\file.txt", Name = "file.txt" };
        vm.Items.Add(item); vm.SelectedItem = item; vm.SelectedItems.Add(item);
        var tab = new ExplorerTab { ViewModel = vm, CurrentPath = vm.CurrentPath };
        page.Tabs.Add(tab);
        // ApplyRename publishes an all-properties notification, which also updates FullPath bindings.
        bool notified = false; item.PropertyChanged += (_, e) => notified |= string.IsNullOrEmpty(e.PropertyName) || e.PropertyName == nameof(FileSystemItem.FullPath);
        page.UpdateTabPathsAfterRename(oldPath + "\\", newPath + "\\", null);
        Assert(vm.CurrentPath == newPath + @"\sub" && tab.CurrentPath == vm.CurrentPath, "Tab retained old directory path.");
        Assert(item.FullPath == newPath + @"\sub\file.txt" && notified, "Loaded item retained old path or did not notify bindings.");
        Assert(vm.SelectedItem!.FullPath == item.FullPath && vm.SelectedItems.Single().FullPath == item.FullPath, "Selection retained old path.");
    }

    private static void CheckLanguages()
    {
        FastExplorer.Helpers.LocalizationHelper.SetLanguageCodeForStartup("ja");
        Assert(FastExplorer.Helpers.LocalizationHelper.CurrentLanguageCode == "ja-JP", "Short Japanese startup code was not normalized.");
        Assert(FastExplorer.Helpers.LocalizationHelper.GetString("Copy") == "コピー", "Japanese startup loaded English.");
        FastExplorer.Helpers.LocalizationHelper.CurrentLanguageCode = "en";
        Assert(FastExplorer.Helpers.LocalizationHelper.GetString("Copy") == "Copy", "Changing language retained cached Japanese.");
        FastExplorer.Helpers.LocalizationHelper.CurrentLanguageCode = "ja-JP";
        Assert(FastExplorer.Helpers.LocalizationHelper.GetString("Copy") == "コピー", "Changing language retained cached English.");
        foreach (var code in new[] { "es", "de", "fr", "ko", "hi", "zh" })
        {
            FastExplorer.Helpers.LocalizationHelper.SetLanguageCodeForStartup(code);
            Assert(FastExplorer.Helpers.LocalizationHelper.GetString("Copy") != "Copy", "Short code loaded English: " + code);
        }
    }

    private static void CheckCopyHistory(string root)
    {
        var source = Path.Combine(root, "history-source");
        var target = Path.Combine(root, "history-target");
        Directory.CreateDirectory(source); Directory.CreateDirectory(target);
        Directory.CreateDirectory(Path.Combine(target, "empty"));
        File.WriteAllText(Path.Combine(source, "a.txt"), "original");
        File.WriteAllText(Path.Combine(source, "b.txt"), "second");
        File.WriteAllText(Path.Combine(target, "a.txt"), "original");
        var originalModified = File.GetLastWriteTimeUtc(Path.Combine(target, "a.txt"));
        var copy = new CopyOperation(source, target, true);
        var added = Path.Combine(target, "added.txt");
        File.WriteAllText(added, "new user data");
        Assert(!copy.Undo(), "Undo removed data added after copy.");
        Assert(File.ReadAllText(added) == "new user data" && File.Exists(Path.Combine(target, "a.txt")), "Rejected Undo changed files.");
        File.Delete(added);
        Directory.CreateDirectory(Path.Combine(target, "new-empty"));
        Assert(!copy.Undo() && Directory.Exists(Path.Combine(target, "new-empty")), "Undo removed a new empty folder.");
        Directory.Delete(Path.Combine(target, "new-empty"));
        File.WriteAllText(Path.Combine(target, "a.txt"), "modified");
        Assert(!copy.Undo() && File.ReadAllText(Path.Combine(target, "a.txt")) == "modified", "Undo erased edited copied file.");
        File.WriteAllText(Path.Combine(target, "a.txt"), "original");
        File.SetLastWriteTimeUtc(Path.Combine(target, "a.txt"), originalModified);
        Assert(copy.Undo() && !Directory.Exists(target), "Unchanged copy could not be undone.");
        var ordered = Directory.GetFiles(source);
        using (var locked = new FileStream(ordered.Last(), FileMode.Open, FileAccess.ReadWrite, FileShare.None))
        {
            Assert(!copy.Redo(), "Redo accepted locked source.");
            Assert(!Directory.Exists(target), "Failed Redo published partial destination.");
            Assert(!Directory.EnumerateFileSystemEntries(root, "history-target.redo-*").Any(), "Failed Redo left staging data.");
        }
        Assert(copy.Redo() && File.ReadAllText(Path.Combine(target, "b.txt")) == "second", "Redo could not retry after unlocking source.");
        Assert(copy.Undo() && copy.Redo(), "Successful Redo did not refresh its Undo snapshot.");

        var fileTarget = Path.Combine(root, "history-file.txt");
        File.Copy(ordered[0], fileTarget);
        var fileModified = File.GetLastWriteTimeUtc(fileTarget);
        var fileCopy = new CopyOperation(ordered[0], fileTarget, false);
        File.WriteAllText(fileTarget, "user change");
        Assert(!fileCopy.Undo() && File.ReadAllText(fileTarget) == "user change", "File Undo erased edited data.");
        File.WriteAllText(fileTarget, File.ReadAllText(ordered[0]));
        File.SetLastWriteTimeUtc(fileTarget, fileModified);
        Assert(fileCopy.Undo() && fileCopy.Redo(), "Unchanged file Undo/Redo failed.");
    }

    private static void CheckReadonlyCopyUndo(string root)
    {
        var folder = Path.Combine(root, "readonly-copy-history"); Directory.CreateDirectory(folder);
        var source = Path.Combine(folder, "source.txt"); File.WriteAllText(source, "original");
        var target = Path.Combine(folder, "target.txt");
        File.SetAttributes(source, File.GetAttributes(source) | FileAttributes.ReadOnly);
        try
        {
            File.Copy(source, target);
            var copy = new CopyOperation(source, target, false);
            Assert(copy.Undo() && !File.Exists(target), "Readonly copied file could not be undone.");
            Assert(File.ReadAllText(source) == "original" && File.GetAttributes(source).HasFlag(FileAttributes.ReadOnly), "Undo changed source content or attributes.");
            Assert(copy.Redo() && File.GetAttributes(target).HasFlag(FileAttributes.ReadOnly), "Readonly file Redo lost content or attributes.");
            using (var locked = new FileStream(target, FileMode.Open, FileAccess.Read, FileShare.Read))
                Assert(!copy.Undo() && File.Exists(target) && File.GetAttributes(target).HasFlag(FileAttributes.ReadOnly), "Failed Undo removed readonly protection from locked target.");
            Assert(copy.Undo() && !File.Exists(target), "Readonly file Undo could not retry after unlocking.");
            Assert(copy.Redo(), "Readonly file Redo failed after retry.");
            File.SetAttributes(target, File.GetAttributes(target) & ~FileAttributes.ReadOnly);
            File.WriteAllText(target, "user change");
            File.SetAttributes(target, File.GetAttributes(target) | FileAttributes.ReadOnly);
            Assert(!copy.Undo() && File.ReadAllText(target) == "user change" && File.GetAttributes(target).HasFlag(FileAttributes.ReadOnly), "Undo changed edited readonly data or attributes.");

            var sourceFolder = Path.Combine(folder, "source-folder"); Directory.CreateDirectory(Path.Combine(sourceFolder, "nested"));
            File.WriteAllText(Path.Combine(sourceFolder, "first.txt"), "first");
            var readonlySource = Path.Combine(sourceFolder, "nested", "last.txt"); File.WriteAllText(readonlySource, "last");
            File.SetAttributes(readonlySource, File.GetAttributes(readonlySource) | FileAttributes.ReadOnly);
            var targetFolder = Path.Combine(folder, "target-folder"); Directory.CreateDirectory(Path.Combine(targetFolder, "nested"));
            File.Copy(Path.Combine(sourceFolder, "first.txt"), Path.Combine(targetFolder, "first.txt"));
            File.Copy(readonlySource, Path.Combine(targetFolder, "nested", "last.txt"));
            var folderCopy = new CopyOperation(sourceFolder, targetFolder, true);
            Assert(folderCopy.Undo() && !Directory.Exists(targetFolder), "Readonly folder Undo stopped after deleting only writable files.");
            Assert(File.ReadAllText(readonlySource) == "last" && File.GetAttributes(readonlySource).HasFlag(FileAttributes.ReadOnly), "Folder Undo changed readonly source.");
            Assert(folderCopy.Redo() && File.GetAttributes(Path.Combine(targetFolder, "nested", "last.txt")).HasFlag(FileAttributes.ReadOnly), "Folder Redo lost readonly attributes.");
            Assert(folderCopy.Undo() && !Directory.Exists(targetFolder), "Readonly folder Undo failed after Redo.");
        }
        finally
        {
            foreach (var file in Directory.EnumerateFiles(folder, "*", SearchOption.AllDirectories))
                File.SetAttributes(file, File.GetAttributes(file) & ~FileAttributes.ReadOnly);
        }
    }

    private static void CheckOverwriteConfirmation()
    {
        foreach (bool content in new[] { false, true })
        foreach (var (button, expected) in new[] { ("Primary", "Yes"), ("Secondary", "YesToAll"), ("Close", "No"), ("Dismiss", "Cancel"), ("Escape", "Cancel"), ("Cancel", "Cancel") })
        {
            var dialog = content ? (object)new FastExplorer.Helpers.OverwriteContentDialog(new Wpf.Ui.Controls.ContentDialogHost())
                : new FastExplorer.Helpers.OverwriteMessageBox();
            var type = dialog.GetType();
            var baseType = content ? typeof(Wpf.Ui.Controls.ContentDialog) : typeof(Wpf.Ui.Controls.MessageBox);
            var resultType = content ? typeof(Wpf.Ui.Controls.ContentDialogResult) : typeof(Wpf.Ui.Controls.MessageBoxResult);
            if (content) FastExplorer.Helpers.OverwriteConfirmation.Configure((Wpf.Ui.Controls.ContentDialog)dialog);
            else FastExplorer.Helpers.OverwriteConfirmation.Configure((Wpf.Ui.Controls.MessageBox)dialog);
            var completionType = typeof(TaskCompletionSource<>).MakeGenericType(resultType);
            var completion = Activator.CreateInstance(completionType)!;
            baseType.GetProperty("Tcs", BindingFlags.Instance | BindingFlags.NonPublic)!.SetValue(dialog, completion);
            if (button == "Dismiss")
            {
                if (content) ((Wpf.Ui.Controls.ContentDialog)dialog).Hide();
                else baseType.GetMethod("OnClosing", BindingFlags.Instance | BindingFlags.NonPublic)!.Invoke(dialog, [new System.ComponentModel.CancelEventArgs()]);
            }
            else if (button == "Escape")
            {
                using var source = new System.Windows.Interop.HwndSource(new System.Windows.Interop.HwndSourceParameters("transfer-escape-test") { Width = 1, Height = 1 });
                var key = new System.Windows.Input.KeyEventArgs(System.Windows.Input.Keyboard.PrimaryDevice, source, 0, System.Windows.Input.Key.Escape)
                    { RoutedEvent = System.Windows.UIElement.PreviewKeyDownEvent };
                type.GetMethod("OnPreviewKeyDown", BindingFlags.Instance | BindingFlags.NonPublic)!.Invoke(dialog, [key]);
                Assert(key.Handled, "Escape was not consumed by overwrite confirmation.");
            }
            else if (button == "Cancel")
            {
                var panel = (System.Windows.Controls.StackPanel)baseType.GetProperty("Content")!.GetValue(dialog)!;
                ((System.Windows.Controls.Button)panel.Children[1]).RaiseEvent(new System.Windows.RoutedEventArgs(System.Windows.Controls.Button.ClickEvent));
            }
            else
            {
                var buttonType = content ? typeof(Wpf.Ui.Controls.ContentDialogButton) : typeof(Wpf.Ui.Controls.MessageBoxButton);
                type.GetMethod("OnButtonClick", BindingFlags.Instance | BindingFlags.NonPublic)!.Invoke(dialog, [Enum.Parse(buttonType, button)]);
            }
            var task = (Task)completionType.GetProperty("Task")!.GetValue(completion)!;
            Assert(task.IsCompleted, "Overwrite action did not complete: " + content + " " + button);
            var result = task.GetType().GetProperty("Result")!.GetValue(task)!;
            var answer = content
                ? FastExplorer.Helpers.OverwriteConfirmation.GetDecision((FastExplorer.Helpers.OverwriteContentDialog)dialog, (Wpf.Ui.Controls.ContentDialogResult)result)
                : FastExplorer.Helpers.OverwriteConfirmation.GetDecision((FastExplorer.Helpers.OverwriteMessageBox)dialog, (Wpf.Ui.Controls.MessageBoxResult)result);
            Assert(answer == expected, "Overwrite action confused Skip and Cancel: " + content + " " + button);
        }
    }

    private static void CheckWatchedRename(string root)
    {
        var oldPath = Path.Combine(root, "watched-parent");
        var newPath = Path.Combine(root, "watched-renamed");
        Directory.CreateDirectory(Path.Combine(oldPath, "child"));
        File.WriteAllText(Path.Combine(oldPath, "child", "file.txt"), "content");
        var service = new FileSystemService((_, _) => { });
        var vm = new ExplorerViewModel(service) { CurrentPath = Path.Combine(oldPath, "child") };
        var rootVm = new ExplorerViewModel(service) { CurrentPath = oldPath };
        var item = new FileSystemItem { FullPath = Path.Combine(vm.CurrentPath, "file.txt"), Name = "file.txt" };
        vm.Items.Add(item); vm.SelectedItem = item;
        var watcherField = typeof(ExplorerViewModel).GetField("_fileSystemWatcher", BindingFlags.NonPublic | BindingFlags.Instance)!;
        try
        {
            Assert(watcherField.GetValue(vm) is FileSystemWatcher { EnableRaisingEvents: true }, "Test did not establish child watcher.");
            Assert(service.RenameItem(oldPath, Path.GetFileName(newPath)), "Watched descendant blocked parent rename.");
            Assert(vm.CurrentPath == Path.Combine(newPath, "child") && rootVm.CurrentPath == newPath, "Rename failed to update open tabs.");
            Assert(item.FullPath == Path.Combine(newPath, "child", "file.txt"), "Rename left loaded file path stale.");
            Assert(watcherField.GetValue(vm) is FileSystemWatcher watcher && watcher.Path == vm.CurrentPath && watcher.EnableRaisingEvents, "Rename did not restore watcher.");
            var operation = new RenameOperation(oldPath, newPath, true, service);
            Assert(operation.Undo() && vm.CurrentPath == Path.Combine(oldPath, "child") && rootVm.CurrentPath == oldPath, "Undo left renamed tab path stale.");
            Assert(item.FullPath == Path.Combine(oldPath, "child", "file.txt") && Directory.Exists(vm.CurrentPath), "Undo left item path stale.");
            Assert(operation.Redo() && Directory.Exists(vm.CurrentPath) && vm.CurrentPath == Path.Combine(newPath, "child"), "Redo did not update watched tab.");

            // 実行時に別プロセス等のロックがある失敗経路でも監視を戻す。
            using (var locked = new FileStream(item.FullPath, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
            {
                Assert(!service.RenameItem(newPath, "watched-blocked"), "Parent rename ignored open child file.");
                Assert(vm.CurrentPath == Path.Combine(newPath, "child"), "Failed rename changed tab path.");
                Assert(watcherField.GetValue(vm) is FileSystemWatcher { EnableRaisingEvents: true }, "Failed rename did not restore watcher.");
            }
        }
        finally { vm.CurrentPath = string.Empty; rootVm.CurrentPath = string.Empty; }
    }

    private static void CheckMergeTabsAndCompletion(string root)
    {
        var service = new TransferService((_, _) => { });
        var source = Path.Combine(root, "merge-tabs-source", "tree");
        var destinationParent = Path.Combine(root, "merge-tabs-target");
        var destination = Path.Combine(destinationParent, "tree");
        Directory.CreateDirectory(Path.Combine(source, "child"));
        Directory.CreateDirectory(destination);
        File.WriteAllText(Path.Combine(source, "child", "file.txt"), "child");
        var vm = new ExplorerViewModel(service) { CurrentPath = Path.Combine(source, "child") };
        var rootVm = new ExplorerViewModel(service) { CurrentPath = source };
        var item = new FileSystemItem { FullPath = Path.Combine(vm.CurrentPath, "file.txt"), Name = "file.txt" };
        vm.Items.Add(item);
        try
        {
            Assert(service.MoveItemAsync(source, destinationParent).GetAwaiter().GetResult(), "Watched directory merge failed.");
            Assert(vm.CurrentPath == Path.Combine(destination, "child") && rootVm.CurrentPath == destination, "Merge left tab paths at deleted source.");
            Assert(File.Exists(item.FullPath) && item.FullPath == Path.Combine(vm.CurrentPath, "file.txt"), "Merge left loaded item path stale.");
            var watcherField = typeof(ExplorerViewModel).GetField("_fileSystemWatcher", BindingFlags.NonPublic | BindingFlags.Instance)!;
            Assert(watcherField.GetValue(vm) is FileSystemWatcher watcher && watcher.Path == vm.CurrentPath && watcher.EnableRaisingEvents, "Merge did not restore watcher at destination.");
        }
        finally { vm.CurrentPath = string.Empty; rootVm.CurrentPath = string.Empty; }

        // 部分スキップ時は、移動できた子フォルダーだけを更新する。
        Directory.CreateDirectory(Path.Combine(source, "moved"));
        Directory.CreateDirectory(destination);
        File.WriteAllText(Path.Combine(source, "stay.txt"), "source");
        File.WriteAllText(Path.Combine(destination, "stay.txt"), "target");
        rootVm.CurrentPath = source; vm.CurrentPath = Path.Combine(source, "moved");
        service.Decision = "No";
        try
        {
            Assert(service.MoveItemAsync(source, destinationParent).GetAwaiter().GetResult(), "Partial merge failed unexpectedly.");
            Assert(rootVm.CurrentPath == source && File.Exists(Path.Combine(source, "stay.txt")), "Skipped source tab was incorrectly relocated.");
            Assert(vm.CurrentPath == Path.Combine(destination, "moved") && Directory.Exists(vm.CurrentPath), "Moved subtree tab was not relocated after partial merge.");
        }
        finally { vm.CurrentPath = string.Empty; rootVm.CurrentPath = string.Empty; }

        var browsed = Path.Combine(root, "completion folder");
        var alpha = Path.Combine(browsed, "alpha space");
        Directory.CreateDirectory(alpha);
        var commands = new CommandBarService(service);
        foreach (var input in new[] { "cd ./alp", @"cd .\alp", "cd alp", "cd\t./alp" })
        {
            var suggestion = commands.GetSuggestions(input, browsed).Single(s => s.DisplayText == "alpha space");
            var parsed = commands.ParseInput(suggestion.CompletionText, 0, browsed, false);
            Assert(parsed.CommandName == "cd" && parsed.Arguments.Single() == alpha + "\\", "Relative completion used wrong base or lost quoting: " + input);
        }
        foreach (var input in new[] { "copy \"original file.txt\" ./alp", "copy \"original file.txt\" ", "/R copy \"original file.txt\" ./alp", "copy \"original file.txt\" ./alp /R" })
        {
            var suggestion = commands.GetSuggestions(input, browsed).Single(s => s.DisplayText == "alpha space");
            var parsed = commands.ParseInput(suggestion.CompletionText, 0, browsed, true);
            Assert(parsed.CommandName == "copy" && parsed.Arguments.Count == 2 && parsed.Arguments[0] == "original file.txt" && parsed.Arguments[1] == alpha + "\\", "Completion lost command/source/destination: " + input);
            Assert(parsed.TargetPane == (input.Contains("/R") ? 2 : 0), "Completion lost pane selection.");
        }

        var renameSource = Path.Combine(root, "ren-command-old");
        Directory.CreateDirectory(Path.Combine(renameSource, "child"));
        vm.CurrentPath = Path.Combine(renameSource, "child");
        try
        {
            var result = commands.ExecuteCommandAsync(commands.ParseInput("ren ren-command-old ren-command-new", 0, root, false)).GetAwaiter().GetResult();
            Assert(result.Success, "Ren command failed while descendant tab was watched.");
            Assert(vm.CurrentPath == Path.Combine(root, "ren-command-new", "child") && Directory.Exists(vm.CurrentPath), "Ren command did not update descendant tab.");
        }
        finally { vm.CurrentPath = string.Empty; }
    }

    private static void CheckTabClosingAndCopyNames(string root)
    {
        var service = new FileSystemService((_, _) => { });
        var commands = new CommandBarService(service);
        var folder = Path.Combine(root, "closing-and-copy");
        var alpha = Path.Combine(folder, "alpha space"); Directory.CreateDirectory(alpha);
        foreach (var input in new[] { "cd alpha ", "cd \"alpha space\" ", "cd alpha\t", "/R cd alpha " })
        {
            var suggestion = commands.GetSuggestions(input, folder).Single(s => s.DisplayText == "alpha space");
            var context = commands.ParseInput(suggestion.CompletionText, 0, folder, true);
            Assert(context.Arguments.Count == 1 && commands.ExecuteCommandAsync(context).GetAwaiter().GetResult().Success, "Trailing separator produced too many cd arguments.");
            Assert(context.TargetPane == (input.StartsWith("/R") ? 2 : 0), "Trailing separator lost pane option.");
        }
        var copySuggestion = commands.GetSuggestions("copy source.txt alpha ", folder).Single(s => s.DisplayText == "alpha space");
        Assert(commands.ParseInput(copySuggestion.CompletionText, 0, folder, false).Arguments.SequenceEqual(new[] { "source.txt", alpha + "\\" }), "Completion appended a third copy argument.");

        var testApplication = System.Windows.Application.Current ?? new System.Windows.Application();
        // 非表示ダイアログの終了で、後続の表示更新テストの Application を終了させない。
        testApplication.ShutdownMode = System.Windows.ShutdownMode.OnExplicitShutdown;
        var previousContext = SynchronizationContext.Current;
        SynchronizationContext.SetSynchronizationContext(new System.Windows.Threading.DispatcherSynchronizationContext());
        FieldInfo Field(Type type, string name) => type.GetField(name, BindingFlags.Instance | BindingFlags.NonPublic)!;
        var watcherField = Field(typeof(ExplorerViewModel), "_fileSystemWatcher");
        var create = typeof(ExplorerPageViewModel).GetMethod("CreateTabInternal", BindingFlags.Instance | BindingFlags.NonPublic)!;
        var viewModels = new List<ExplorerViewModel>();
        ExplorerTab Create(ExplorerPageViewModel page)
        {
            var tab = (ExplorerTab)create.Invoke(page, [null, true])!;
            viewModels.Add(tab.ViewModel); tab.ViewModel.CurrentPath = folder;
            return tab;
        }
        void Pump(Func<bool> done)
        {
            var deadline = DateTime.UtcNow.AddSeconds(15);
            while (!done())
            {
                if (DateTime.UtcNow > deadline) throw new TimeoutException("UI regression timed out.");
                var frame = new System.Windows.Threading.DispatcherFrame();
                System.Windows.Threading.Dispatcher.CurrentDispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.ApplicationIdle, new Action(() => frame.Continue = false));
                System.Windows.Threading.Dispatcher.PushFrame(frame);
                Thread.Sleep(1);
            }
        }
        try
        {
            foreach (var split in new[] { false, true })
            {
                var page = new ExplorerPageViewModel(service) { IsSplitPaneEnabled = split };
                var tabs = split ? new[] { page.LeftPaneTabs, page.RightPaneTabs } : new[] { page.Tabs };
                foreach (var pane in tabs)
                {
                    var only = Create(page); pane.Add(only);
                    page.CloseTabCommand.Execute(only);
                    var handlers = (IDictionary)Field(typeof(ExplorerPageViewModel), "_propertyChangedHandlers").GetValue(page)!;
                    Assert(pane.Contains(only) && handlers.Contains(only) && watcherField.GetValue(only.ViewModel) is FileSystemWatcher { EnableRaisingEvents: true }, "Closing last tab disabled its watcher or handler.");
                }
            }
            var closingPage = new ExplorerPageViewModel(service);
            var retained = Create(closingPage); closingPage.Tabs.Add(retained); closingPage.SelectedTab = retained;
            var pending = Create(closingPage); closingPage.Tabs.Add(pending);
            pending.ViewModel.IsPreviewPaneVisible = true;
            pending.ViewModel.SelectedItem = new FileSystemItem { Name = "preview.bin", FullPath = Path.Combine(folder, "preview.bin") };
            var flags = BindingFlags.Instance | BindingFlags.NonPublic;
            bool closed = false;
            pending.ViewModel.PropertyChanged += (_, e) =>
            {
                if (e.PropertyName == nameof(ExplorerViewModel.IsHomePage) && !pending.ViewModel.IsHomePage && !closed)
                {
                    typeof(ExplorerViewModel).GetMethod("ScheduleRefresh", flags)!.Invoke(pending.ViewModel, null);
                    closed = true; closingPage.CloseTabCommand.Execute(pending);
                }
            };
            var navigation = pending.ViewModel.NavigateToDirectoryAsync(alpha);
            Pump(() => navigation.IsCompleted); navigation.GetAwaiter().GetResult();
            var cancellation = Field(typeof(ExplorerViewModel), "_navigationCancellationTokenSource");
            Assert(closed && !closingPage.Tabs.Contains(pending), "Loading tab was not removed.");
            Assert(watcherField.GetValue(pending.ViewModel) == null && cancellation.GetValue(pending.ViewModel) == null, "Closed tab resumed watcher or retained navigation.");
            Assert(pending.ViewModel.PreviewItem == null && Field(typeof(ExplorerViewModel), "_previewCancellationTokenSource").GetValue(pending.ViewModel) == null, "Closed tab retained preview resources.");
            // 既にキューにある監視更新と更新タイマーも、閉じたタブで再開しないことを確認。
            typeof(ExplorerViewModel).GetMethod("UpdateFileSystemWatcher", flags)!.Invoke(pending.ViewModel, [folder]);
            typeof(ExplorerViewModel).GetMethod("ScheduleRefresh", flags)!.Invoke(pending.ViewModel, null);
            Assert(watcherField.GetValue(pending.ViewModel) == null && Field(typeof(ExplorerViewModel), "_refreshTimer").GetValue(pending.ViewModel) == null, "Queued work revived closed-tab resources.");
            Assert(watcherField.GetValue(retained.ViewModel) is FileSystemWatcher { EnableRaisingEvents: true }, "Closing another tab disabled retained watcher.");
            var validating = Create(closingPage); closingPage.Tabs.Add(validating);
            var validation = validating.ViewModel.NavigateToDirectoryAsync(alpha);
            closingPage.CloseTabCommand.Execute(validating);
            Pump(() => validation.IsCompleted); validation.GetAwaiter().GetResult();
            Assert(watcherField.GetValue(validating.ViewModel) == null && cancellation.GetValue(validating.ViewModel) == null, "Closing during path validation started new navigation.");

            var source = Path.Combine(folder, "source-folder"); Directory.CreateDirectory(source);
            File.WriteAllText(Path.Combine(source, "content.txt"), "source");
            var copyName = "source-folder" + FastExplorer.Helpers.LocalizationHelper.GetString("CopySuffix");
            var first = Path.Combine(folder, copyName); File.WriteAllText(first, "first existing");
            var second = Path.Combine(folder, copyName + " (2)"); File.WriteAllText(second, "second existing");
            var copyVm = new ExplorerViewModel(service) { CurrentPath = folder, IsHomePage = false }; viewModels.Add(copyVm);
            var data = new System.Windows.DataObject(); data.SetData(System.Windows.DataFormats.FileDrop, new[] { source });
            // システムのクリップボードを変更せず、画面と同じ貼り付け本体にデータを渡す。
            var paste = (Task)typeof(ExplorerViewModel).GetMethod("PasteItemsAsync", flags)!.Invoke(copyVm, [data])!;
            Pump(() => paste.IsCompleted); paste.GetAwaiter().GetResult();
            Assert(File.ReadAllText(Path.Combine(folder, copyName + " (3)", "content.txt")) == "source", "Folder copy failed on colliding file names.");
            Assert(File.ReadAllText(first) == "first existing" && File.ReadAllText(second) == "second existing", "Folder copy changed colliding files.");
        }
        finally
        {
            foreach (var vm in viewModels) vm.CurrentPath = string.Empty;
            SynchronizationContext.SetSynchronizationContext(previousContext);
        }
    }

    private static void CheckPasteCreationAndAttributes(string root)
    {
        void Pump(Task task)
        {
            var deadline = DateTime.UtcNow.AddSeconds(15);
            while (!task.IsCompleted)
            {
                if (DateTime.UtcNow > deadline) throw new TimeoutException("Paste regression timed out.");
                var frame = new System.Windows.Threading.DispatcherFrame();
                System.Windows.Threading.Dispatcher.CurrentDispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.ApplicationIdle, new Action(() => frame.Continue = false));
                System.Windows.Threading.Dispatcher.PushFrame(frame);
                Thread.Sleep(1);
            }
            task.GetAwaiter().GetResult();
        }
        var flags = BindingFlags.Instance | BindingFlags.NonPublic;
        Task Paste(ExplorerViewModel vm, string[] paths, bool cut = false)
        {
            var data = new System.Windows.DataObject(); data.SetData(System.Windows.DataFormats.FileDrop, paths);
            if (cut) data.SetData("FastExplorer.CutOperation", true);
            return (Task)typeof(ExplorerViewModel).GetMethod("PasteItemsAsync", flags)!.Invoke(vm, [data])!;
        }
        var previousContext = SynchronizationContext.Current;
        SynchronizationContext.SetSynchronizationContext(new System.Windows.Threading.DispatcherSynchronizationContext());
        var service = new FileSystemService((_, _) => { });
        var folder = Path.Combine(root, "paste-creation-attributes"); Directory.CreateDirectory(folder);
        var vm = new ExplorerViewModel(service) { CurrentPath = folder, IsHomePage = false };
        try
        {
            var folderName = FastExplorer.Helpers.LocalizationHelper.GetString("NewFolder", "新しいフォルダー");
            var conflictingFile = Path.Combine(folder, folderName); File.WriteAllText(conflictingFile, "preserve");
            var newFolder = vm.CreateNewFolderAsync(); Pump(newFolder);
            Assert(newFolder.Result != null && Directory.Exists(newFolder.Result), "New folder failed on same-name file.");
            Assert(File.ReadAllText(conflictingFile) == "preserve", "New folder changed existing file.");
            var textName = FastExplorer.Helpers.LocalizationHelper.GetString("NewTextDocument", "新しいテキスト ドキュメント.txt");
            if (!textName.EndsWith(".txt", StringComparison.OrdinalIgnoreCase)) textName += ".txt";
            var conflictingFolder = Path.Combine(folder, textName); Directory.CreateDirectory(conflictingFolder);
            File.WriteAllText(Path.Combine(conflictingFolder, "keep.txt"), "preserve");
            var newText = vm.CreateNewTextFileAsync(); Pump(newText);
            Assert(newText.Result != null && File.Exists(newText.Result) && new FileInfo(newText.Result).Length == 0, "New text file failed on same-name directory.");
            Assert(File.ReadAllText(Path.Combine(conflictingFolder, "keep.txt")) == "preserve", "New text file changed existing directory.");

            var attributesPath = Path.Combine(folder, "attributes.txt"); File.WriteAllText(attributesPath, "preserve");
            File.SetAttributes(attributesPath, FileAttributes.Archive);
            var properties = new FastExplorer.ViewModels.Windows.PropertiesDialogViewModel(attributesPath) { IsHidden = true };
            // ダイアログを開いた後に変更された未編集属性も保存時に保持する。
            File.SetAttributes(attributesPath, FileAttributes.Archive | FileAttributes.NotContentIndexed);
            Pump(properties.SaveAttributesCommand.ExecuteAsync(null));
            var attributes = File.GetAttributes(attributesPath);
            Assert(string.IsNullOrEmpty(properties.ErrorMessage) && attributes.HasFlag(FileAttributes.Hidden) && attributes.HasFlag(FileAttributes.NotContentIndexed), "Attribute save removed unedited attribute.");
            properties.IsHidden = false; properties.IsArchive = false;
            Pump(properties.SaveAttributesCommand.ExecuteAsync(null));
            attributes = File.GetAttributes(attributesPath);
            Assert(!attributes.HasFlag(FileAttributes.Hidden) && !attributes.HasFlag(FileAttributes.Archive) && attributes.HasFlag(FileAttributes.NotContentIndexed), "Clearing editable attributes changed unedited attribute.");

            var source = Path.Combine(folder, "source", "merge-folder"); Directory.CreateDirectory(source);
            var target = Path.Combine(folder, "target"); Directory.CreateDirectory(Path.Combine(target, "merge-folder"));
            Directory.CreateDirectory(Path.Combine(source, "nested"));
            File.WriteAllText(Path.Combine(source, "nested", "moved.txt"), "move");
            File.WriteAllText(Path.Combine(target, "merge-folder", "keep.txt"), "keep");
            vm.CurrentPath = target; Pump(Paste(vm, [source], cut: true));
            Assert(!Directory.Exists(source) && File.ReadAllText(Path.Combine(target, "merge-folder", "nested", "moved.txt")) == "move", "Cut paste did not merge existing folder.");
            Assert(File.ReadAllText(Path.Combine(target, "merge-folder", "keep.txt")) == "keep", "Cut paste removed existing destination content.");

            var history = (UndoRedoService)FastExplorer.App.Services.GetService(typeof(UndoRedoService))!;
            foreach (bool cut in new[] { false, true })
            {
                var trailingSource = Path.Combine(folder, "trailing-source-" + cut);
                Directory.CreateDirectory(trailingSource); File.WriteAllText(Path.Combine(trailingSource, "child.txt"), "contents");
                var copiedFolder = Path.Combine(target, Path.GetFileName(trailingSource));
                history.Clear(); Pump(Paste(vm, [trailingSource + "\\"], cut));
                Assert(File.Exists(Path.Combine(copiedFolder, "child.txt")) && !File.Exists(Path.Combine(target, "child.txt")), "Trailing-path paste flattened folder contents.");
                Assert(Directory.Exists(trailingSource) == !cut && history.CanUndo, "Trailing-path paste changed copy/move behavior or history.");
                Assert(history.Undo() && Directory.Exists(trailingSource) && !Directory.Exists(copiedFolder), "Trailing-path paste Undo failed.");
                Assert(history.Redo() && File.Exists(Path.Combine(copiedFolder, "child.txt")), "Trailing-path paste Redo failed.");
            }
            history.Clear();

            var oldTarget = Path.Combine(folder, "original-target"); Directory.CreateDirectory(oldTarget);
            var newTarget = Path.Combine(folder, "navigated-target"); Directory.CreateDirectory(newTarget);
            var first = Path.Combine(folder, "first.txt"); var second = Path.Combine(folder, "second.txt");
            File.WriteAllText(first, "first"); File.WriteAllText(second, "second");
            foreach (var cut in new[] { false, true })
            {
                vm.CurrentPath = oldTarget;
                var paste = Paste(vm, [first, second], cut);
                vm.CurrentPath = newTarget; Pump(paste);
                Assert(File.ReadAllText(Path.Combine(oldTarget, "first.txt")) == "first" && File.ReadAllText(Path.Combine(oldTarget, "second.txt")) == "second", "Navigation changed active paste destination.");
                Assert(!Directory.EnumerateFileSystemEntries(newTarget).Any(), "Paste transferred files to navigated directory.");
                Assert(File.Exists(first) == !cut && File.Exists(second) == !cut, "Paste used incorrect copy/move semantics.");
                File.Delete(Path.Combine(oldTarget, "first.txt")); File.Delete(Path.Combine(oldTarget, "second.txt"));
            }
        }
        finally { vm.CurrentPath = string.Empty; SynchronizationContext.SetSynchronizationContext(previousContext); }
    }

    private static void CheckPasteRecoveryAndHistory(string root)
    {
        void Pump(Task task)
        {
            var deadline = DateTime.UtcNow.AddSeconds(15);
            while (!task.IsCompleted)
            {
                if (DateTime.UtcNow > deadline) throw new TimeoutException("Paste history regression timed out.");
                var frame = new System.Windows.Threading.DispatcherFrame();
                System.Windows.Threading.Dispatcher.CurrentDispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.ApplicationIdle, new Action(() => frame.Continue = false));
                System.Windows.Threading.Dispatcher.PushFrame(frame);
                Thread.Sleep(1);
            }
            task.GetAwaiter().GetResult();
        }
        Task Paste(ExplorerViewModel vm, string[] paths, bool cut = false)
        {
            var data = new System.Windows.DataObject(); data.SetData(System.Windows.DataFormats.FileDrop, paths);
            if (cut) data.SetData("FastExplorer.CutOperation", true);
            return (Task)typeof(ExplorerViewModel).GetMethod("PasteItemsAsync", BindingFlags.Instance | BindingFlags.NonPublic)!.Invoke(vm, [data])!;
        }
        var folder = Path.Combine(root, "paste-recovery-history"); Directory.CreateDirectory(folder);
        var source = Path.Combine(folder, "source"); Directory.CreateDirectory(Path.Combine(source, "nested"));
        var first = Path.Combine(source, "first.txt"); File.WriteAllText(first, "first");
        var locked = Path.Combine(source, "nested", "locked.txt"); File.WriteAllText(locked, "locked");
        var target = Path.Combine(folder, "target"); Directory.CreateDirectory(target);
        var duplicate = source + FastExplorer.Helpers.LocalizationHelper.GetString("CopySuffix");
        var service = new TransferService((_, _) => { });
        var vm = new ExplorerViewModel(service) { CurrentPath = folder, IsHomePage = false };
        var history = (UndoRedoService)FastExplorer.App.Services.GetService(typeof(UndoRedoService))!;
        var previousContext = SynchronizationContext.Current;
        SynchronizationContext.SetSynchronizationContext(new System.Windows.Threading.DispatcherSynchronizationContext());
        history.Clear();
        try
        {
            var earlierSource = Path.Combine(folder, "earlier.txt"); File.WriteAllText(earlierSource, "earlier");
            var earlierCopy = Path.Combine(folder, "earlier-copy.txt"); File.Copy(earlierSource, earlierCopy);
            history.AddOperation(new CopyOperation(earlierSource, earlierCopy, false));
            File.SetAttributes(first, File.GetAttributes(first) | FileAttributes.ReadOnly);
            using (var stream = new FileStream(locked, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
                Pump(Paste(vm, [source]));
            Assert(!Directory.Exists(duplicate) && !Directory.EnumerateFileSystemEntries(folder, ".fastexplorer-*").Any(), "Failed same-folder paste left incomplete output or staging files.");
            Assert(File.ReadAllText(first) == "first" && File.ReadAllText(locked) == "locked", "Failed paste changed source files.");
            Assert(history.Undo() && !File.Exists(earlierCopy), "Failed paste added a spurious Undo entry.");
            Assert(history.Redo() && File.Exists(earlierCopy), "Failed paste invalidated earlier Redo history.");
            File.SetAttributes(first, File.GetAttributes(first) & ~FileAttributes.ReadOnly);
            Pump(Paste(vm, [source]));
            Assert(Directory.Exists(duplicate) && File.ReadAllText(Path.Combine(duplicate, "nested", "locked.txt")) == "locked" && !Directory.Exists(duplicate + " (2)"), "Retry left an extra or incomplete duplicate.");
            Assert(history.Undo() && !Directory.Exists(duplicate) && Directory.Exists(source) && File.Exists(earlierCopy), "Paste Undo targeted previous history instead of the new duplicate.");
            Assert(history.Redo() && File.ReadAllText(Path.Combine(duplicate, "first.txt")) == "first", "Same-folder paste Redo failed.");

            history.Clear(); vm.CurrentPath = target;
            using (var stream = new FileStream(locked, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
                Pump(Paste(vm, [source]));
            Assert(!Directory.Exists(Path.Combine(target, "source")) && !Directory.EnumerateFileSystemEntries(target).Any() && !history.CanUndo, "Failed new-folder paste published partial output or history.");
            Pump(Paste(vm, [first, source]));
            Assert(history.CanUndo && File.Exists(Path.Combine(target, "first.txt")) && Directory.Exists(Path.Combine(target, "source")), "Successful batch paste was not registered.");
            Assert(history.Undo() && !Directory.EnumerateFileSystemEntries(target).Any() && File.Exists(first) && Directory.Exists(source) && !history.CanUndo, "Batch paste was not undone as one operation.");
            Assert(history.Redo() && File.ReadAllText(Path.Combine(target, "first.txt")) == "first" && File.ReadAllText(Path.Combine(target, "source", "nested", "locked.txt")) == "locked", "Batch paste Redo failed.");
            Assert(history.Undo(), "Batch paste cleanup Undo failed.");

            history.Clear();
            using (var stream = new FileStream(locked, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
                Pump(Paste(vm, [first, locked]));
            Assert(File.Exists(Path.Combine(target, "first.txt")) && !File.Exists(Path.Combine(target, "locked.txt")), "Partial batch paste left a failed file.");
            Assert(history.Undo() && !Directory.EnumerateFileSystemEntries(target).Any(), "Successful item in partial batch was not undoable.");

            history.Clear();
            var moveFile = Path.Combine(folder, "move.txt"); File.WriteAllText(moveFile, "move");
            var moveFolder = Path.Combine(folder, "move-folder"); Directory.CreateDirectory(moveFolder);
            File.WriteAllText(Path.Combine(moveFolder, "inside.txt"), "inside");
            Pump(Paste(vm, [moveFile, moveFolder], cut: true));
            Assert(!File.Exists(moveFile) && !Directory.Exists(moveFolder) && history.CanUndo, "Cut paste did not move or register history.");
            Assert(history.Undo() && File.ReadAllText(moveFile) == "move" && File.ReadAllText(Path.Combine(moveFolder, "inside.txt")) == "inside" && !Directory.EnumerateFileSystemEntries(target).Any(), "Cut paste Undo failed to restore source paths.");
            Assert(history.Redo() && !File.Exists(moveFile) && !Directory.Exists(moveFolder) && File.Exists(Path.Combine(target, "move.txt")) && Directory.Exists(Path.Combine(target, "move-folder")), "Cut paste Redo failed.");
            Assert(history.Undo(), "Cut paste cleanup Undo failed.");

            history.Clear();
            var merged = Path.Combine(target, "source"); Directory.CreateDirectory(merged);
            File.WriteAllText(Path.Combine(merged, "keep.txt"), "keep");
            Pump(Paste(vm, [source]));
            Assert(!history.CanUndo && File.ReadAllText(Path.Combine(merged, "keep.txt")) == "keep" && File.Exists(Path.Combine(merged, "first.txt")), "Merge registered unsafe deletion history or lost existing data.");
            Pump(Paste(vm, [source], cut: true));
            Assert(!history.CanUndo && File.ReadAllText(Path.Combine(merged, "keep.txt")) == "keep", "Cut merge registered unsafe history.");
        }
        finally
        {
            if (File.Exists(first)) File.SetAttributes(first, File.GetAttributes(first) & ~FileAttributes.ReadOnly);
            history.Clear(); vm.CurrentPath = string.Empty; SynchronizationContext.SetSynchronizationContext(previousContext);
        }
    }

    private static void CheckSelectionAndDisplayCommands(string root)
    {
        var service = new FileSystemService((_, _) => { });
        var folder = Path.Combine(root, "selection-and-display"); Directory.CreateDirectory(folder);
        var aPath = Path.Combine(folder, "alpha.txt"); var bPath = Path.Combine(folder, "beta.bin");
        File.WriteAllText(aPath, "alpha"); File.WriteAllText(bPath, "beta");
        var vm = new ExplorerViewModel(service) { CurrentPath = folder, IsHomePage = false };
        foreach (var item in service.GetItems(folder)) vm.Items.Add(item);
        var a = vm.Items.Single(item => item.FullPath == aPath); var b = vm.Items.Single(item => item.FullPath == bPath);
        var grid = new System.Windows.Controls.DataGrid { DataContext = vm, ItemsSource = vm.FilteredItemsView, CanUserAddRows = false, SelectionMode = System.Windows.Controls.DataGridSelectionMode.Extended };
        grid.SetBinding(System.Windows.Controls.Primitives.Selector.SelectedItemProperty, new System.Windows.Data.Binding("SelectedItem") { Mode = System.Windows.Data.BindingMode.TwoWay });
        grid.SelectionChanged += (_, _) =>
        {
            vm.SelectedItems.Clear(); foreach (FileSystemItem item in grid.SelectedItems) vm.SelectedItems.Add(item);
        };
        var page = new ExplorerPageViewModel(service);
        var tab = new ExplorerTab { ViewModel = vm, CurrentPath = folder, IsItemsLoaded = true }; page.Tabs.Add(tab); page.SelectedTab = tab;
        var previousFormat = FastExplorer.Helpers.DateFormatHelper.CurrentDateFormat;
        var flags = BindingFlags.Instance | BindingFlags.NonPublic;
        try
        {
            grid.SelectedItems.Add(a); grid.SelectedItems.Add(b);
            vm.SortByColumn("Descending");
            Assert(vm.Items.First() == b && grid.SelectedItems.Contains(a) && grid.SelectedItems.Contains(b), "Sorting lost selected items or did not reorder.");
            var updated = service.GetItems(folder).ToList();
            updated.Single(item => item.FullPath == aPath).Attributes |= FileAttributes.Hidden;
            typeof(ExplorerViewModel).GetMethod("ReplaceItemsInPlace", flags)!.Invoke(vm, [updated, CancellationToken.None]);
            Assert(grid.SelectedItems.Count == 2 && grid.SelectedItems.Contains(a) && grid.SelectedItems.Contains(b), "Refresh replaced selected identities.");
            Assert(a.IsHidden, "Refresh did not update retained item metadata.");
            // 選択行より前への追加・削除でも、行番号ではなく同じファイルを選択し続ける。
            var insertedPath = Path.Combine(folder, "000-added.txt");
            File.WriteAllText(insertedPath, "new file");
            var withInserted = service.GetItems(folder).OrderBy(item => item.Name, StringComparer.OrdinalIgnoreCase).ToList();
            typeof(ExplorerViewModel).GetMethod("ReplaceItemsInPlace", flags)!.Invoke(vm, [withInserted, CancellationToken.None]);
            Assert(grid.SelectedItems.Count == 2 && grid.SelectedItems.Contains(a) && grid.SelectedItems.Contains(b), "Insertion before selected rows changed multi-selection.");
            grid.SelectedItems.Clear(); grid.SelectedItem = b;
            typeof(ExplorerViewModel).GetMethod("ReplaceItemsInPlace", flags)!.Invoke(vm, [withInserted.AsEnumerable().Reverse().ToList(), CancellationToken.None]);
            Assert(ReferenceEquals(grid.SelectedItem, b) && vm.SelectedItem == b && vm.SelectedItems.SequenceEqual(new[] { b }), "Reordering after insertion transferred single selection to another file.");
            File.Delete(insertedPath);
            typeof(ExplorerViewModel).GetMethod("ReplaceItemsInPlace", flags)!.Invoke(vm, [service.GetItems(folder).ToList(), CancellationToken.None]);
            Assert(ReferenceEquals(grid.SelectedItem, b) && grid.SelectedItems.Count == 1, "Removing an unselected preceding row changed selection.");
            grid.SelectedItems.Add(a);
            a.Attributes |= FileAttributes.Hidden; // 後続の非表示フィルターテスト用メタデータを戻す。
            int dateNotifications = 0;
            a.PropertyChanged += (_, e) => { if (e.PropertyName == nameof(FileSystemItem.FormattedDate)) dateNotifications++; };
            typeof(ExplorerPageViewModel).GetMethod("OnDateFormatChanged", flags)!.Invoke(page, null);
            var frame = new System.Windows.Threading.DispatcherFrame();
            System.Windows.Threading.Dispatcher.CurrentDispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.ApplicationIdle, new Action(() => frame.Continue = false));
            System.Windows.Threading.Dispatcher.PushFrame(frame);
            Assert(dateNotifications > 0 && grid.SelectedItems.Count == 2, $"Date format update: notifications={dateNotifications}, selected={grid.SelectedItems.Count}, items={vm.Items.Count}.");

            var commands = new CommandBarService(service);
            commands.FilterRequested += (pattern, _) => vm.SearchText = pattern;
            foreach (var pattern in new[] { "*.txt", "ALPHA.?XT", "alpha", "txt" })
            {
                var result = commands.ExecuteCommandAsync(commands.ParseInput("filter " + pattern, 0, folder, false)).GetAwaiter().GetResult();
                Assert(result.Success && vm.FilteredItemsView!.Cast<FileSystemItem>().SequenceEqual(new[] { a }), "Filter failed: " + pattern);
            }
            vm.SearchText = string.Empty;
            // 実際のページイベント経路に一時ViewModelだけを注入し、設定ファイルには触れない。
            var view = (FastExplorer.Views.Pages.ExplorerPage)System.Runtime.CompilerServices.RuntimeHelpers.GetUninitializedObject(typeof(FastExplorer.Views.Pages.ExplorerPage));
            typeof(FastExplorer.Views.Pages.ExplorerPage).GetField("<ViewModel>k__BackingField", flags)!.SetValue(view, page);
            var hiddenHandler = typeof(FastExplorer.Views.Pages.ExplorerPage).GetMethod("CommandBarService_ToggleHiddenRequested", flags)!;
            commands.ToggleHiddenRequested += pane => hiddenHandler.Invoke(view, [pane]);
            var hidden = commands.ParseInput("hidden", 0, folder, false);
            Assert(commands.ExecuteCommandAsync(hidden).GetAwaiter().GetResult().Success && !vm.ShowHiddenFiles && vm.FilteredItemsView!.Cast<FileSystemItem>().SequenceEqual(new[] { b }), "Hidden command failed to hide files.");
            Assert(commands.ExecuteCommandAsync(hidden).GetAwaiter().GetResult().Success && vm.ShowHiddenFiles && vm.FilteredItemsView!.Cast<FileSystemItem>().Count() == 2, "Hidden command failed to restore files.");
            var right = new ExplorerViewModel(service);
            page.IsSplitPaneEnabled = true; page.SelectedLeftPaneTab = tab; page.SelectedRightPaneTab = new ExplorerTab { ViewModel = right, IsItemsLoaded = true };
            commands.ExecuteCommandAsync(commands.ParseInput("/R hidden", 0, folder, true)).GetAwaiter().GetResult();
            Assert(vm.ShowHiddenFiles && !right.ShowHiddenFiles, "Hidden command changed wrong pane.");
            grid.SelectedItem = b;
            typeof(ExplorerViewModel).GetMethod("ReplaceItemsInPlace", flags)!.Invoke(vm, [new List<FileSystemItem> { a }, CancellationToken.None]);
            Assert(grid.SelectedItem == null && grid.SelectedItems.Count == 0, "Removing selected file transferred selection to another row.");
            var duplicates = new List<FileSystemItem>
            {
                new() { Name = "version1", FullPath = aPath, DeletedDate = new DateTime(2026, 1, 1) },
                new() { Name = "version2", FullPath = aPath, DeletedDate = new DateTime(2026, 1, 2) }
            };
            typeof(ExplorerViewModel).GetMethod("ReplaceItemsInPlace", flags)!.Invoke(vm, [duplicates, CancellationToken.None]);
            Assert(vm.Items.Count == 2 && vm.Items[0] != vm.Items[1] && vm.Items[0].DeletedDate != vm.Items[1].DeletedDate, "Duplicate original paths collapsed separate entries.");
        }
        finally { page.Tabs.Clear(); vm.CurrentPath = string.Empty; FastExplorer.Helpers.DateFormatHelper.CurrentDateFormat = previousFormat; }
    }

    private static void CheckRecycleOperationResults(string root)
    {
        void Pump(Task task)
        {
            var deadline = DateTime.UtcNow.AddSeconds(15);
            while (!task.IsCompleted)
            {
                if (DateTime.UtcNow > deadline) throw new TimeoutException("Recycle operation timed out.");
                var frame = new System.Windows.Threading.DispatcherFrame();
                System.Windows.Threading.Dispatcher.CurrentDispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.ApplicationIdle, new Action(() => frame.Continue = false));
                System.Windows.Threading.Dispatcher.PushFrame(frame); Thread.Sleep(1);
            }
            task.GetAwaiter().GetResult();
        }
        var pageType = typeof(FastExplorer.Views.Pages.ExplorerPage);
        var core = pageType.GetMethod("ProcessRecycleBinItemsAsync", BindingFlags.Static | BindingFlags.NonPublic)!;
        var previousContext = SynchronizationContext.Current;
        SynchronizationContext.SetSynchronizationContext(new System.Windows.Threading.DispatcherSynchronizationContext());
        var vm = new PreviewTagViewModel();
        try
        {
            var original = Path.Combine(root, "recycle-conflict.txt"); File.WriteAllText(original, "keep");
            // 元パスが既に存在するため、COMや実際のごみ箱に触れる前に復元が失敗する。
            var page = System.Runtime.CompilerServices.RuntimeHelpers.GetUninitializedObject(pageType);
            foreach (var name in new[] { "RestoreRecycleBinItemsAsync", "RestoreRecycleBinItemsToAsync" })
            {
                vm.Items.Clear();
                var item = new FileSystemItem { Name = "conflict", FullPath = original };
                vm.Items.Add(item);
                object?[] args = name.EndsWith("ToAsync") ? [new[] { item }, vm, root] : [new[] { item }, vm];
                Pump((Task)pageType.GetMethod(name, BindingFlags.Instance | BindingFlags.NonPublic)!.Invoke(page, args)!);
                Assert(vm.Items.Contains(item), "Failed restore removed recycle item: " + name);
                Assert(File.ReadAllText(original) == "keep", "Failed restore changed original file.");
            }

            foreach (var mode in new[] { "restore", "delete", "restore-to" })
            {
                vm.Items.Clear();
                var firstDate = new DateTime(2026, 1, 1); var secondDate = firstDate.AddDays(1);
                var success = new FileSystemItem { FullPath = original, DeletedDate = firstDate };
                var failure = new FileSystemItem { FullPath = original, DeletedDate = secondDate };
                var fallback = new FileSystemItem { FullPath = " ", OriginalPath = Path.Combine(root, "fallback.txt") };
                var invalid = new FileSystemItem();
                var items = new[] { success, failure, fallback, invalid };
                foreach (var item in items) vm.Items.Add(item);
                var calls = new List<(string Path, DateTime? Date)>();
                var followUps = new List<string>();
                var uiThread = Environment.CurrentManagedThreadId;
                bool removedOnUiThread = true;
                System.Collections.Specialized.NotifyCollectionChangedEventHandler changed = (_, _) =>
                    removedOnUiThread &= Environment.CurrentManagedThreadId == uiThread;
                vm.Items.CollectionChanged += changed;
                bool retry = false;
                Func<string, DateTime?, Task<bool>> operation = (path, date) => Task.Run(() =>
                {
                    calls.Add((path, date));
                    return retry || date == firstDate || path == fallback.OriginalPath;
                });
                // 復元後の移動失敗を模擬する。ごみ箱からの復元自体は完了している。
                Func<string, Task>? after = mode == "restore-to" ? path => { followUps.Add(path); return Task.FromResult(false); } : null;
                try
                {
                    Pump((Task)core.Invoke(null, [items, vm, operation, after])!);
                    Assert(vm.Items.SequenceEqual(new[] { failure, invalid }), "Mixed recycle results removed failed items or retained successful ones: " + mode);
                    Assert(calls.SequenceEqual(new[] { (original, (DateTime?)firstDate), (original, (DateTime?)secondDate), (fallback.OriginalPath, (DateTime?)null) }), "Recycle operation lost deletion identity or original-path fallback.");
                    Assert(removedOnUiThread, "Recycle items were removed outside the UI thread.");
                    Assert(mode != "restore-to" || followUps.SequenceEqual(new[] { original, fallback.OriginalPath }), "Failed restore triggered a move or successful restore remained in recycle view after move failure.");
                    retry = true; calls.Clear(); followUps.Clear();
                    Pump((Task)core.Invoke(null, [new[] { failure, invalid }, vm, operation, after])!);
                    Assert(vm.Items.SequenceEqual(new[] { invalid }) && calls.Count == 1, "Recycle retry removed invalid item or retained successful retry.");
                }
                finally { vm.Items.CollectionChanged -= changed; }
            }
        }
        finally { SynchronizationContext.SetSynchronizationContext(previousContext); }
    }

    private sealed class PreviewTagViewModel() : ExplorerViewModel(new FileSystemService((_, _) => { }))
    {
        public string TagName = "initial";
        public int TagLoads;
        public Task? TagLoadGate;
        protected override Task UpdateTagsAfterRenameAsync(string oldPath, string newPath) => Task.CompletedTask;
        protected override async Task LoadTagsForItemsAsync(List<FileSystemItem> items, CancellationToken cancellationToken)
        {
            TagLoads++;
            if (TagLoadGate != null) await TagLoadGate;
            if (cancellationToken.IsCancellationRequested) return;
            foreach (var item in items)
            {
                item.TagsText = TagName;
                item.Tags = new[] { new TagBadge { Key = TagName, DisplayName = TagName } };
            }
        }
    }

    private static void CheckRefreshDuringRenameEditing(string root)
    {
        void PumpUntil(Func<bool> ready)
        {
            var deadline = DateTime.UtcNow.AddSeconds(15);
            while (!ready())
            {
                if (DateTime.UtcNow > deadline) throw new TimeoutException("Rename editing refresh timed out.");
                var frame = new System.Windows.Threading.DispatcherFrame();
                System.Windows.Threading.Dispatcher.CurrentDispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.ApplicationIdle, new Action(() => frame.Continue = false));
                System.Windows.Threading.Dispatcher.PushFrame(frame); Thread.Sleep(1);
            }
        }
        void Pump(Task task) { PumpUntil(() => task.IsCompleted); task.GetAwaiter().GetResult(); }
        void WaitForTimer() { var end = DateTime.UtcNow.AddSeconds(1.2); PumpUntil(() => DateTime.UtcNow >= end); }
        var previousContext = SynchronizationContext.Current;
        SynchronizationContext.SetSynchronizationContext(new System.Windows.Threading.DispatcherSynchronizationContext());
        var folder = Path.Combine(root, "rename-editing-refresh"); Directory.CreateDirectory(folder);
        var first = Path.Combine(folder, "first.txt"); var second = Path.Combine(folder, "second.txt");
        File.WriteAllText(first, "first"); File.WriteAllText(second, "old");
        var vm = new PreviewTagViewModel { CurrentPath = folder, IsHomePage = false };
        var edit = (System.ComponentModel.IEditableCollectionView)vm.FilteredItemsView!;
        var textBox = new System.Windows.Controls.TextBox();
        var flags = BindingFlags.Instance | BindingFlags.NonPublic;
        var watcher = typeof(ExplorerViewModel).GetField("_fileSystemWatcher", flags)!;
        var cleanup = typeof(ExplorerViewModel).GetMethod("CleanupTabResources", flags)!;
        try
        {
            Pump(vm.Refresh(showProgressRing: false));
            PumpUntil(() => watcher.GetValue(vm) is FileSystemWatcher { EnableRaisingEvents: true });
            var item = vm.Items.Single(x => x.FullPath == first); var other = vm.Items.Single(x => x.FullPath == second);
            Assert(other.Size == 3, "Initial editing test size was incorrect.");
            textBox.SetBinding(System.Windows.Controls.TextBox.TextProperty, new System.Windows.Data.Binding("Name")
                { Source = item, Mode = System.Windows.Data.BindingMode.TwoWay, UpdateSourceTrigger = System.Windows.Data.UpdateSourceTrigger.Explicit });
            edit.EditItem(item); textBox.SetCurrentValue(System.Windows.Controls.TextBox.TextProperty, "draft-name.txt");
            var added = Path.Combine(folder, "added.txt");
            File.WriteAllText(second, "new longer contents"); File.WriteAllText(added, "added");
            WaitForTimer();
            Assert(edit.IsEditingItem && textBox.Text == "draft-name.txt" && item.Name == "first.txt", "Automatic refresh erased rename input.");
            Assert(other.Size == 3 && vm.Items.Count == 2, "Automatic refresh rebuilt list during editing.");
            // Explicit バインドの入力はファイル名に反映せず、編集だけ終了する。
            edit.CommitEdit();
            PumpUntil(() => vm.Items.Count == 3 && other.Size == new FileInfo(second).Length);
            Assert(vm.CurrentPath == folder && !vm.IsHomePage && vm.Items.Contains(item), "Deferred refresh changed directory or retained-item identity.");

            // 読み込み開始後に編集を始めても、適用時に入力を保護する。
            var gate = new TaskCompletionSource(); vm.TagLoadGate = gate.Task;
            int loads = vm.TagLoads; var refresh = vm.Refresh(showProgressRing: false);
            PumpUntil(() => vm.TagLoads > loads);
            edit.EditItem(item); textBox.SetCurrentValue(System.Windows.Controls.TextBox.TextProperty, "second-draft.txt");
            gate.SetResult(); Pump(refresh); vm.TagLoadGate = null;
            Assert(textBox.Text == "second-draft.txt" && edit.IsEditingItem, "In-flight refresh erased rename input.");
            edit.CommitEdit(); WaitForTimer();

            // Rename 通知も捨てずに、処理終了後に反映する（タグDBは模擬処理）。
            vm.BeginRename(); var renamed = Path.Combine(folder, "renamed.txt"); File.Move(second, renamed);
            WaitForTimer();
            Assert(vm.Items.Any(x => x.FullPath == second) && !vm.Items.Any(x => x.FullPath == renamed), "Rename notification refreshed during rename operation.");
            vm.EndRename(); PumpUntil(() => vm.Items.Any(x => x.FullPath == renamed));
            Assert(!vm.Items.Any(x => x.FullPath == second), "Deferred rename notification was lost.");

            edit.EditItem(item); File.WriteAllText(first, "changed while closing"); WaitForTimer();
            loads = vm.TagLoads; cleanup.Invoke(vm, null); edit.CommitEdit(); WaitForTimer();
            Assert(vm.TagLoads == loads && watcher.GetValue(vm) == null, "Closing edited tab restarted deferred refresh.");
        }
        finally
        {
            if (edit.IsEditingItem) edit.CommitEdit();
            vm.EndRename(); cleanup.Invoke(vm, null);
            SynchronizationContext.SetSynchronizationContext(previousContext);
        }
    }

    private static void CheckWatcherErrorRecovery(string root)
    {
        void PumpUntil(Func<bool> ready)
        {
            var deadline = DateTime.UtcNow.AddSeconds(15);
            while (!ready())
            {
                if (DateTime.UtcNow > deadline) throw new TimeoutException("Watcher recovery timed out.");
                var frame = new System.Windows.Threading.DispatcherFrame();
                System.Windows.Threading.Dispatcher.CurrentDispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.ApplicationIdle, new Action(() => frame.Continue = false));
                System.Windows.Threading.Dispatcher.PushFrame(frame); Thread.Sleep(1);
            }
        }
        void Pump(Task task) { PumpUntil(() => task.IsCompleted); task.GetAwaiter().GetResult(); }
        void WaitForTimer() { var end = DateTime.UtcNow.AddSeconds(1.2); PumpUntil(() => DateTime.UtcNow >= end); }
        var previousContext = SynchronizationContext.Current;
        SynchronizationContext.SetSynchronizationContext(new System.Windows.Threading.DispatcherSynchronizationContext());
        var folder = Path.Combine(root, "watcher-recovery"); Directory.CreateDirectory(folder);
        var first = Path.Combine(folder, "first.txt"); var removed = Path.Combine(folder, "removed.txt");
        File.WriteAllText(first, "old"); File.WriteAllText(removed, "remove");
        var vm = new PreviewTagViewModel { CurrentPath = folder, IsHomePage = false };
        var flags = BindingFlags.Instance | BindingFlags.NonPublic;
        var watcherField = typeof(ExplorerViewModel).GetField("_fileSystemWatcher", flags)!;
        var error = typeof(ExplorerViewModel).GetMethod("OnFileSystemWatcherError", flags)!;
        var cleanup = typeof(ExplorerViewModel).GetMethod("CleanupTabResources", flags)!;
        FileSystemWatcher Watcher() => (FileSystemWatcher)watcherField.GetValue(vm)!;
        void Error(FileSystemWatcher watcher) => error.Invoke(vm, [watcher, new System.IO.ErrorEventArgs(new InternalBufferOverflowException())]);
        var edit = (System.ComponentModel.IEditableCollectionView)vm.FilteredItemsView!;
        try
        {
            Pump(vm.Refresh(showProgressRing: false));
            PumpUntil(() => watcherField.GetValue(vm) is FileSystemWatcher { EnableRaisingEvents: true });
            var retained = vm.Items.Single(x => x.FullPath == first);
            Assert(retained.Size == 3, "Initial recovery test size was incorrect.");
            var oldWatcher = Watcher(); oldWatcher.EnableRaisingEvents = false;
            var added = Path.Combine(folder, "added.txt"); File.WriteAllText(added, "added");
            File.WriteAllText(first, "updated longer contents"); File.Delete(removed);
            // 実際のバッファ超過を起こさず、取りこぼした状態と同じエラー通知を再現する。
            Error(oldWatcher);
            PumpUntil(() => !ReferenceEquals(Watcher(), oldWatcher) && Watcher().EnableRaisingEvents);
            WaitForTimer();
            Assert(vm.Items.Any(x => x.FullPath == added) && !vm.Items.Any(x => x.FullPath == removed) && retained.Size == new FileInfo(first).Length, "Watcher recovery did not reload missed changes.");
            Assert(vm.Items.Contains(retained) && vm.CurrentPath == folder, "Watcher recovery changed folder or retained-item identity.");

            // 復旧要求をキューに積んだ後に移動しても、元のフォルダーの監視へ戻さない。
            oldWatcher = Watcher(); Error(oldWatcher);
            var secondFolder = Path.Combine(root, "watcher-recovery-second"); Directory.CreateDirectory(secondFolder);
            var second = Path.Combine(secondFolder, "second.txt"); File.WriteAllText(second, "second");
            vm.CurrentPath = secondFolder; var newWatcher = Watcher(); int loads = vm.TagLoads;
            Error(oldWatcher); WaitForTimer();
            Assert(ReferenceEquals(Watcher(), newWatcher) && Watcher().Path == secondFolder && vm.TagLoads == loads, "Stale watcher error restarted old-folder monitoring or refreshed new folder.");
            Pump(vm.Refresh(showProgressRing: false));
            PumpUntil(() => watcherField.GetValue(vm) is FileSystemWatcher { EnableRaisingEvents: true });

            // エラー復旧による再読み込みも、名前編集中は保留する。
            var item = vm.Items.Single(x => x.FullPath == second); edit.EditItem(item);
            var textBox = new System.Windows.Controls.TextBox();
            textBox.SetBinding(System.Windows.Controls.TextBox.TextProperty, new System.Windows.Data.Binding("Name")
                { Source = item, Mode = System.Windows.Data.BindingMode.TwoWay, UpdateSourceTrigger = System.Windows.Data.UpdateSourceTrigger.Explicit });
            textBox.SetCurrentValue(System.Windows.Controls.TextBox.TextProperty, "draft-name.txt");
            oldWatcher = Watcher(); oldWatcher.EnableRaisingEvents = false;
            var missed = Path.Combine(secondFolder, "missed.txt"); File.WriteAllText(missed, "missed"); Error(oldWatcher);
            PumpUntil(() => !ReferenceEquals(Watcher(), oldWatcher) && Watcher().EnableRaisingEvents); WaitForTimer();
            Assert(edit.IsEditingItem && textBox.Text == "draft-name.txt" && !vm.Items.Any(x => x.FullPath == missed), "Watcher recovery erased rename input or rebuilt list while editing.");
            edit.CommitEdit(); PumpUntil(() => vm.Items.Any(x => x.FullPath == missed));
            Assert(vm.CurrentPath == secondFolder && vm.Items.Contains(item), "Deferred error recovery did not retain active folder and item.");

            oldWatcher = Watcher(); Error(oldWatcher); loads = vm.TagLoads; cleanup.Invoke(vm, null); WaitForTimer();
            Assert(watcherField.GetValue(vm) == null && vm.TagLoads == loads, "Queued error recovery restarted closed tab.");
        }
        finally
        {
            if (edit.IsEditingItem) edit.CommitEdit();
            cleanup.Invoke(vm, null); SynchronizationContext.SetSynchronizationContext(previousContext);
        }
    }

    private static void CheckPreviewRefreshAndTagSelection(string root)
    {
        void PumpUntil(Func<bool> ready)
        {
            var deadline = DateTime.UtcNow.AddSeconds(15);
            while (!ready())
            {
                if (DateTime.UtcNow > deadline) throw new TimeoutException("Preview/tag refresh regression timed out.");
                var frame = new System.Windows.Threading.DispatcherFrame();
                System.Windows.Threading.Dispatcher.CurrentDispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.ApplicationIdle, new Action(() => frame.Continue = false));
                System.Windows.Threading.Dispatcher.PushFrame(frame);
                Thread.Sleep(1);
            }
        }
        void Pump(Task task) { PumpUntil(() => task.IsCompleted); task.GetAwaiter().GetResult(); }
        void WriteImage(string path, byte green)
        {
            var bitmap = System.Windows.Media.Imaging.BitmapSource.Create(1, 1, 96, 96, System.Windows.Media.PixelFormats.Bgra32, null, new byte[] { 0, green, (byte)(255 - green), 255 }, 4);
            var encoder = new System.Windows.Media.Imaging.BmpBitmapEncoder();
            encoder.Frames.Add(System.Windows.Media.Imaging.BitmapFrame.Create(bitmap));
            using var stream = File.Create(path); encoder.Save(stream);
        }
        byte Green(System.Windows.Media.Imaging.BitmapSource image)
        {
            var converted = new System.Windows.Media.Imaging.FormatConvertedBitmap(image, System.Windows.Media.PixelFormats.Bgra32, null, 0);
            var pixel = new byte[4]; converted.CopyPixels(new System.Windows.Int32Rect(0, 0, 1, 1), pixel, 4, 0); return pixel[1];
        }
        var previousContext = SynchronizationContext.Current;
        SynchronizationContext.SetSynchronizationContext(new System.Windows.Threading.DispatcherSynchronizationContext());
        var folder = Path.Combine(root, "preview-tag-refresh"); Directory.CreateDirectory(folder);
        var first = Path.Combine(folder, "first.txt"); File.WriteAllText(first, "old contents");
        var second = Path.Combine(folder, "second.txt"); File.WriteAllText(second, "second");
        var imagePath = Path.Combine(folder, "image.bmp"); WriteImage(imagePath, 0);
        var vm = new PreviewTagViewModel { CurrentPath = folder, IsHomePage = false };
        var grid = new System.Windows.Controls.DataGrid { DataContext = vm, ItemsSource = vm.FilteredItemsView, CanUserAddRows = false, SelectionMode = System.Windows.Controls.DataGridSelectionMode.Extended };
        grid.SetBinding(System.Windows.Controls.Primitives.Selector.SelectedItemProperty, new System.Windows.Data.Binding("SelectedItem") { Mode = System.Windows.Data.BindingMode.TwoWay });
        grid.SelectionChanged += (_, _) => { vm.SelectedItems.Clear(); foreach (FileSystemItem item in grid.SelectedItems) vm.SelectedItems.Add(item); };
        try
        {
            Pump(vm.Refresh(showProgressRing: false));
            var a = vm.Items.Single(item => item.FullPath == first); var b = vm.Items.Single(item => item.FullPath == second);
            vm.IsPreviewPaneVisible = true; grid.SelectedItem = a;
            PumpUntil(() => vm.PreviewText == "old contents");
            File.WriteAllText(first, "new replacement contents");
            Pump(vm.Refresh(showProgressRing: false)); PumpUntil(() => vm.PreviewText == "new replacement contents");
            Assert(grid.SelectedItem == a && vm.PreviewItem == a && a.Size == new FileInfo(first).Length, "Text refresh lost selection, preview identity or metadata.");

            var image = vm.Items.Single(item => item.FullPath == imagePath); grid.SelectedItem = image;
            PumpUntil(() => vm.PreviewImage != null); var oldImage = vm.PreviewImage!;
            Assert(Green(oldImage) == 0, "Initial image preview was incorrect.");
            var timestamp = File.GetLastWriteTimeUtc(imagePath); var length = new FileInfo(imagePath).Length;
            WriteImage(imagePath, 255); File.SetLastWriteTimeUtc(imagePath, timestamp);
            Pump(vm.Refresh(showProgressRing: false));
            PumpUntil(() => vm.PreviewImage != null && !ReferenceEquals(vm.PreviewImage, oldImage));
            Assert(new FileInfo(imagePath).Length == length && Green(vm.PreviewImage!) == 255 && grid.SelectedItem == image, "Same-path image refresh reused cached pixels or lost selection.");

            grid.SelectedItems.Clear(); grid.SelectedItems.Add(a); grid.SelectedItems.Add(b);
            PumpUntil(() => vm.PreviewText == "new replacement contents");
            int resets = 0, notifications = 0;
            vm.Items.CollectionChanged += (_, _) => resets++;
            a.PropertyChanged += (_, e) => { if (e.PropertyName == nameof(FileSystemItem.TagsText) || e.PropertyName == nameof(FileSystemItem.Tags)) notifications++; };
            var tagText = new System.Windows.Controls.TextBlock();
            tagText.SetBinding(System.Windows.Controls.TextBlock.TextProperty, new System.Windows.Data.Binding(nameof(FileSystemItem.TagsText)) { Source = a });
            vm.TagName = "updated"; Pump(vm.RefreshTagsAsync());
            Assert(grid.SelectedItems.Count == 2 && grid.SelectedItems.Contains(a) && grid.SelectedItems.Contains(b) && resets == 0, "Tag refresh rebuilt the list or lost multiple selection.");
            Assert(notifications == 2 && tagText.Text == "updated" && a.Tags.Single().Key == "updated", "Tag text/badges were not notified to WPF bindings.");
            Assert(vm.PreviewItem == a && vm.PreviewText == "new replacement contents", "Tag refresh disturbed preview.");
            int loads = vm.TagLoads; notifications = 0;
            vm.TagName = "cancelled"; Pump(vm.RefreshTagsAsync(new CancellationToken(true)));
            Assert(vm.TagLoads == loads && notifications == 0 && tagText.Text == "updated" && grid.SelectedItems.Count == 2, "Pre-cancelled tag refresh changed data or selection.");
            var gate = new TaskCompletionSource(); vm.TagLoadGate = gate.Task;
            using var cancellation = new CancellationTokenSource();
            var pending = vm.RefreshTagsAsync(cancellation.Token); cancellation.Cancel(); gate.SetResult(); Pump(pending);
            Assert(notifications == 0 && a.TagsText == "updated" && grid.SelectedItems.Count == 2, "Cancelled in-flight tag refresh changed data or selection.");
            grid.SelectedItems.Clear();
            Assert(vm.PreviewItem == null && vm.PreviewText == string.Empty && vm.PreviewImage == null, "Deselecting after refresh retained preview.");
        }
        finally
        {
            typeof(ExplorerViewModel).GetMethod("CleanupTabResources", BindingFlags.Instance | BindingFlags.NonPublic)!.Invoke(vm, null);
            SynchronizationContext.SetSynchronizationContext(previousContext);
        }
    }

    private static void CheckUiSynchronization(string root)
    {
        var service = new FileSystemService((_, _) => { });
        var commands = new CommandBarService(service);
        var folder = Path.Combine(root, "quoted-completion");
        Directory.CreateDirectory(Path.Combine(folder, "alpha space"));
        Directory.CreateDirectory(Path.Combine(folder, "alphax"));
        foreach (var input in new[] { "cd \"alpha ", "cd 'alpha ", "/R cd \"alpha " })
        {
            var suggestions = commands.GetSuggestions(input, folder);
            Assert(suggestions.Count == 1 && suggestions.Single().DisplayText == "alpha space", "Quoted trailing space was treated as an argument separator.");
            var context = commands.ParseInput(suggestions.Single().CompletionText, 0, folder, true);
            Assert(context.Arguments.Count == 1 && commands.ExecuteCommandAsync(context).GetAwaiter().GetResult().Success, "Quoted completion added an extra argument.");
            Assert(context.TargetPane == (input.StartsWith("/R") ? 2 : 0), "Quoted completion lost pane selection.");
        }
        foreach (var (input, expected, pane) in new[] { ("/R sort si", "sort size", 2), ("view de /L", "view details", 0), ("/R vi", "view ", 2) })
        {
            var suggestion = commands.GetSuggestions(input, folder).Single(s => s.CompletionText.EndsWith(expected, StringComparison.Ordinal));
            Assert(commands.ParseInput(suggestion.CompletionText, 0, folder, true).TargetPane == pane, "Command-specific completion lost pane selection: " + input);
        }

        // 実際のWPF選択イベントとTwoWayバインディングを使い、画面と同じ同期順序を確認。
        var preview = new ExplorerViewModel(service) { IsPreviewPaneVisible = true };
        var a = new FileSystemItem { Name = "a.bin", FullPath = Path.Combine(root, "a.bin") };
        var b = new FileSystemItem { Name = "b.bin", FullPath = Path.Combine(root, "b.bin") };
        var grid = new System.Windows.Controls.DataGrid { DataContext = preview, ItemsSource = new[] { a, b } };
        grid.SetBinding(System.Windows.Controls.Primitives.Selector.SelectedItemProperty,
            new System.Windows.Data.Binding("SelectedItem") { Mode = System.Windows.Data.BindingMode.TwoWay });
        grid.SelectionChanged += (_, _) =>
        {
            preview.SelectedItems.Clear();
            foreach (FileSystemItem item in grid.SelectedItems) preview.SelectedItems.Add(item);
        };
        grid.SelectedItem = a;
        Assert(preview.PreviewItem == a, "Initial DataGrid selection did not update preview.");
        grid.SelectedItem = b;
        Assert(preview.SelectedItem == b && preview.SelectedItems.Single() == b && preview.PreviewItem == b, "Preview lagged behind real DataGrid selection.");
        grid.SelectedItem = null;
        Assert(preview.PreviewItem == null, "Deselection did not clear preview.");
        var oldSelection = preview.SelectedItems;
        preview.SelectedItems = new System.Collections.ObjectModel.ObservableCollection<FileSystemItem> { a };
        preview.SelectedItems.Clear(); preview.SelectedItems.Add(b);
        Assert(preview.PreviewItem == b, "Replacement selection collection was not observed.");
        preview.PreviewItem = null;
        oldSelection.Add(a);
        Assert(preview.PreviewItem == null, "Old selection collection retained event subscription.");
        preview.IsPreviewPaneVisible = false;

        // コンストラクターを実行せず、一時設定だけを注入してユーザー設定を保護する。
        var settings = (WindowSettingsService)System.Runtime.CompilerServices.RuntimeHelpers.GetUninitializedObject(typeof(WindowSettingsService));
        FieldInfo Field(Type type, string name) => type.GetField(name, BindingFlags.Instance | BindingFlags.NonPublic)!;
        Field(typeof(WindowSettingsService), "_settingsFilePath").SetValue(settings, Path.Combine(root, "ui-test-settings.json"));
        Field(typeof(WindowSettingsService), "_settings").SetValue(settings, new WindowSettings { IsSplitPaneEnabled = true });
        var page = new ExplorerPageViewModel(service, null, settings) { IsSplitPaneEnabled = true };
        var create = typeof(ExplorerPageViewModel).GetMethod("CreateTabInternal", BindingFlags.Instance | BindingFlags.NonPublic)!;
        var left = (ExplorerTab)create.Invoke(page, [null, true])!;
        var right = (ExplorerTab)create.Invoke(page, [null, true])!;
        var watched = Path.Combine(root, "split-watched"); Directory.CreateDirectory(watched);
        right.ViewModel.CurrentPath = watched; left.ViewModel.CurrentPath = folder;
        page.LeftPaneTabs.Add(left); page.RightPaneTabs.Add(right);
        page.SelectedLeftPaneTab = left; page.SelectedRightPaneTab = right;
        Field(typeof(ExplorerPageViewModel), "_cachedSettingsViewModel").SetValue(page,
            System.Runtime.CompilerServices.RuntimeHelpers.GetUninitializedObject(typeof(SettingsViewModel)));
        try
        {
            page.ToggleSplitPaneCommand.Execute(null);
            var handlers = (IDictionary)Field(typeof(ExplorerPageViewModel), "_propertyChangedHandlers").GetValue(page)!;
            var watcherField = Field(typeof(ExplorerViewModel), "_fileSystemWatcher");
            Assert(page.RightPaneTabs.Contains(right) && handlers.Contains(right), "Split disable lost the retained right tab or its handler.");
            Assert(watcherField.GetValue(right.ViewModel) is FileSystemWatcher { EnableRaisingEvents: true }, "Split disable stopped the retained right-tab watcher.");
            Assert(page.Tabs.Contains(left) && handlers.Contains(left) && watcherField.GetValue(left.ViewModel) is FileSystemWatcher { EnableRaisingEvents: true }, "Split disable disposed retained left tab.");
        }
        finally { left.ViewModel.CurrentPath = string.Empty; right.ViewModel.CurrentPath = string.Empty; }
    }
}
