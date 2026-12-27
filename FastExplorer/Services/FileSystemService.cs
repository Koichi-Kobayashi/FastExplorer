using System;
using System.IO;
using System.IO.Enumeration;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Threading;
using System.Runtime.InteropServices;
using System.Linq;
using System.Threading;
using FastExplorer.Helpers;
using FastExplorer.Models;
using Wpf.Ui;
using Wpf.Ui.Controls;
using Wpf.Ui.Appearance;
using MessageBox = Wpf.Ui.Controls.MessageBox;
using Microsoft.VisualBasic.FileIO;
using FileSystem = Microsoft.VisualBasic.FileIO.FileSystem;

namespace FastExplorer.Services
{
    /// <summary>
    /// ファイルシステム操作を提供するサービス。
    /// 意図：フォルダ一覧の取得・ナビゲーション・コピー・移動・削除・リネーム・新規作成等のファイル操作を ExplorerViewModel 等から委譲される窓口。
    /// 必要性：System.IO や Microsoft.VisualBasic.FileIO をラップし、エラーハンドリング・確認ダイアログ・非同期処理を一元化する。
    /// </summary>
    public partial class FileSystemService
    {
        private readonly Action<string, string> _updateMovedTags;
        internal Action<string, bool>? RecycleItemOverride { get; set; }

        private void RecycleItem(string path, bool directory, ICollection<string>? changedPaths)
        {
            try
            {
                if (RecycleItemOverride is { } recycle) { recycle(path, directory); return; }
                if (directory) FileSystem.DeleteDirectory(path, UIOption.OnlyErrorDialogs, RecycleOption.SendToRecycleBin, UICancelOption.ThrowException);
                else FileSystem.DeleteFile(path, UIOption.OnlyErrorDialogs, RecycleOption.SendToRecycleBin, UICancelOption.ThrowException);
            }
            finally
            {
                if (changedPaths == null) FileOperationChanges.Notify(path);
                else changedPaths.Add(path);
            }
        }

        public FileSystemService(Action<string, string>? updateMovedTags = null)
        {
            _updateMovedTags = updateMovedTags ?? FileTransfer.UpdateTags;
        }

        public void MoveFile(string source, string destination, bool overwrite = false)
        {
            var identity = FileIdentity.Capture(source) ?? throw new IOException("移動元を識別できません。");
            if (overwrite) new FilePublication(destination, overwrite: true).PublishExpectedSource(source, identity);
            else FileTransfer.MoveFileExpected(source, destination, identity);
            _updateMovedTags(source, destination);
        }

        internal void MoveFileChecked(string source, string destination, FilePublication publication)
            => MoveFileSelected(source, destination, publication, FileIdentity.Capture(source) ?? throw new IOException("移動元を識別できません。"));

        private void MoveFileSelected(string source, string destination, FilePublication? publication, FileIdentity identity)
        {
            if (publication != null) publication.PublishExpectedSource(source, identity);
            else FileTransfer.MoveFileExpected(source, destination, identity);
            _updateMovedTags(source, destination);
        }

        public void MoveDirectory(string source, string destination)
            => MoveExpectedItem(source, destination, true, FileIdentity.Capture(source) ?? throw new IOException("移動元を識別できません。"));

        internal FileIdentity MoveExpectedItem(string source, string destination, bool directory, FileIdentity expected, bool updateTags = true)
        {
            var sourceLocation = FileLocation.CaptureParents(source);
            var destinationLocation = FileLocation.CaptureExistingParents(destination);
            using var change = directory ? new DirectoryPathChange(source) : null;
            if (sourceLocation is not { IsCurrent: true } || destinationLocation is not { IsCurrent: true })
                throw new IOException("移動元または保存先の親フォルダーが変更されました。");
            var moved = FileTransfer.MoveItemExpected(source, destination, expected, directory);
            change?.Complete(destination);
            if (updateTags) _updateMovedTags(source, destination);
            return moved;
        }

        private ContentPresenter? _contentPresenter;
        private readonly AsyncLocal<ConflictPrompt?> _conflictPrompt = new();
        
        /// <summary>
        /// ContentDialogを表示するためのContentPresenterを設定します。
        /// 意図：コピー先が既に存在するときの確認ダイアログ等を表示するため、MainWindow の ContentPresenter を渡す。
        /// 必要性：ContentDialog はビジュアルツリー上に配置する必要があるため、起動後に ExplorerPage 等から SetContentPresenter で設定する。
        /// </summary>
        /// <param name="contentPresenter">ContentDialogを表示するためのContentPresenter</param>
        public void SetContentPresenter(ContentPresenter contentPresenter)
        {
            _contentPresenter = contentPresenter;
        }

        #region ファイル・ディレクトリ取得

        /// <summary>
        /// 指定されたパスのディレクトリとファイルの一覧を取得します。
        /// 意図：ExplorerViewModel がナビゲーション時にフォルダ内容を取得する窓口。隠しファイルは AttributesToSkip=System で表示する。
        /// 必要性：列挙したメタデータからサイズも確定し、表示時の追加I/Oを避ける。
        /// </summary>
        /// <param name="path">取得するパス</param>
        /// <returns>ディレクトリを先に、その後ファイルを名前順でソートしたアイテムのコレクション</returns>
        public IEnumerable<FileSystemItem> GetItems(string path, bool throwOnError = false)
            => GetItems(path, throwOnError, CancellationToken.None);

        internal IEnumerable<FileSystemItem> GetItems(string path, bool throwOnError, CancellationToken cancellationToken)
        {
            var items = EnumerateDirectory(path, throwOnError, cancellationToken);
            SortDirectoryByName(items, cancellationToken);
            return items;
        }

        internal static void SortDirectoryByName(List<FileSystemItem> items, CancellationToken cancellationToken)
        {
            static int Compare(FileSystemItem x, FileSystemItem y)
            {
                int grouping = DisplayItemGrouping.Compare(x.IsDirectory, y.IsDirectory, true, FolderSortMode.AlwaysFoldersFirst);
                return grouping != 0 ? grouping : DisplayFileNameComparer.Compare(x.Name, y.Name);
            }

            // 列挙順は保証されない。大規模一覧だけ、同じ比較器で全隣接対を確認する。
            if (items.Count >= 10_000)
            {
                int i = 1;
                for (; i < items.Count; i++)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (Compare(items[i - 1], items[i]) > 0) break;
                }
                if (i == items.Count) return;
            }
            items.Sort(Compare);
        }

        // 表示順は保証しない。呼び出し側が最終ソートする場合のみ直接使用する。
        internal List<FileSystemItem> EnumerateDirectory(string path, bool throwOnError, CancellationToken cancellationToken)
        {
            cancellationToken.ThrowIfCancellationRequested();
            var items = new List<FileSystemItem>(512);

            try
            {
                var options = new EnumerationOptions
                {
                    IgnoreInaccessible = !throwOnError,
                    AttributesToSkip = FileAttributes.System,
                    // Windows から一度に多めの項目を受け取り、列挙バッファの補充回数を減らす。
                    BufferSize = 16 * 1024
                };

                // 列挙が返した属性・サイズ・日時から表示項目を作り、項目ごとの FileInfo と DirectoryInfo の生成を省く。
                var entries = new FileSystemEnumerable<FileSystemItem>(path, static (ref FileSystemEntry entry) =>
                {
                    var name = entry.FileName;
                    bool isDirectory = entry.IsDirectory;
                    return new FileSystemItem
                    {
                        Name = name.ToString(),
                        FullPath = entry.ToFullPath(),
                        Extension = isDirectory ? string.Empty : Path.GetExtension(name).ToString(),
                        LastModified = entry.LastWriteTimeUtc.LocalDateTime,
                        DateCreated = entry.CreationTimeUtc.LocalDateTime,
                        IsDirectory = isDirectory,
                        Attributes = entry.Attributes,
                        Size = isDirectory ? 0 : entry.Length
                    };
                }, options);
                foreach (var item in entries)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    items.Add(item);
                }
            }
            catch (Exception ex) when (!throwOnError && ex is not OperationCanceledException)
            {
                return [];
            }

            cancellationToken.ThrowIfCancellationRequested();
            return items;
        }

        #endregion

        #region パス操作

        /// <summary>
        /// 指定されたパスの親ディレクトリのパスを取得します
        /// </summary>
        /// <param name="path">親パスを取得するパス</param>
        /// <returns>親ディレクトリのパス。取得できない場合は空文字列</returns>
        public string GetParentPath(string path)
        {
            if (string.IsNullOrEmpty(path))
                return string.Empty;

            try
            {
                var parent = Directory.GetParent(Path.TrimEndingDirectorySeparator(path));
                return parent?.FullName ?? string.Empty;
            }
            catch
            {
                return string.Empty;
            }
        }

        #endregion

        #region パス検証

        /// <summary>
        /// 指定されたパスが有効かどうかを確認します
        /// </summary>
        /// <param name="path">確認するパス</param>
        /// <returns>パスが有効な場合はtrue、それ以外の場合はfalse</returns>
        public bool IsValidPath(string path)
        {
            try
            {
                return Directory.Exists(path) || File.Exists(path);
            }
            catch
            {
                return false;
            }
        }

        #endregion

        #region ドライブ操作

        /// <summary>
        /// システム上のすべての論理ドライブを取得します
        /// </summary>
        /// <returns>ドライブ文字列の配列</returns>
        public string[] GetDrives()
        {
            return Directory.GetLogicalDrives();
        }

        #endregion

        #region ファイル操作

        /// <summary>
        /// ファイルまたはフォルダーを指定されたディレクトリに移動します（非同期、上書き確認付き）
        /// </summary>
        /// <param name="sourcePath">移動元のパス</param>
        /// <param name="destinationDirectory">移動先のディレクトリパス</param>
        /// <returns>移動に成功した場合はtrue、それ以外の場合はfalse</returns>
        public async Task<bool> MoveItemAsync(string sourcePath, string destinationDirectory)
        {
            if (string.IsNullOrEmpty(sourcePath) || string.IsNullOrEmpty(destinationDirectory)) return false;
            var operation = new FileTransferContext();
            var result = await MoveItemWithResultAsync(sourcePath, destinationDirectory, operation);
            return result.Status is TransferStatus.Success or TransferStatus.PartialSuccess || result.Status == TransferStatus.Skipped && result.Children.Count > 0;
        }

        public async Task<bool> CopyItemAsync(string sourcePath, string destinationDirectory, bool overwrite = false)
        {
            if (string.IsNullOrEmpty(sourcePath) || string.IsNullOrEmpty(destinationDirectory)) return false;
            try { sourcePath = Path.TrimEndingDirectorySeparator(Path.GetFullPath(sourcePath)); }
            catch (ArgumentException) { return false; }
            var operation = new FileTransferContext { OverwriteAll = overwrite };
            var result = await CopyItemWithResultAsync(sourcePath, Path.Combine(destinationDirectory, Path.GetFileName(Path.TrimEndingDirectorySeparator(sourcePath))), operation);
            return result.Status is TransferStatus.Success or TransferStatus.PartialSuccess || result.Status == TransferStatus.Skipped && result.Children.Count > 0;
        }

        internal async Task<(bool Success, CopyOperation? History)> CopyItemWithHistoryAsync(string sourcePath, string destinationDirectory, bool overwrite = false)
        {
            if (string.IsNullOrEmpty(sourcePath) || string.IsNullOrEmpty(destinationDirectory)) return (false, null);
            try { sourcePath = Path.TrimEndingDirectorySeparator(Path.GetFullPath(sourcePath)); }
            catch (ArgumentException) { return (false, null); }
            var operation = new FileTransferContext { OverwriteAll = overwrite };
            var result = await CopyItemWithResultAsync(sourcePath, Path.Combine(destinationDirectory, Path.GetFileName(Path.TrimEndingDirectorySeparator(sourcePath))), operation, recordHistory: true);
            return (result.Status is TransferStatus.Success or TransferStatus.PartialSuccess, result.History as CopyOperation);
        }

        internal Task<TransferItemResult> CopyItemWithResultAsync(string source, string destination, FileTransferContext operation,
            bool recordHistory = false, TransferItemResult? item = null, Action? validateDestination = null)
            => BackgroundFileWork.RunAsync(() => TransferItemCoreAsync(source, destination, TransferKind.Copy, operation, recordHistory, item, validateDestination));

        internal Task<TransferItemResult> MoveItemWithResultAsync(string source, string destinationDirectory, FileTransferContext operation,
            bool recordHistory = false, TransferItemResult? item = null, Action? validateDestination = null)
            => BackgroundFileWork.RunAsync(() => TransferItemCoreAsync(source,
                Path.Combine(destinationDirectory, Path.GetFileName(Path.TrimEndingDirectorySeparator(Path.GetFullPath(source)))),
                TransferKind.Move, operation, recordHistory, item, validateDestination));

        private Task<TransferItemResult> TransferItemCoreAsync(string source, string destination, TransferKind kind,
            FileTransferContext operation, bool recordHistory, TransferItemResult? item = null, Action? validateMerge = null)
        {
            item ??= operation.Plan(source, destination, kind);
            item.DestinationPath = destination;
            item.RequestedDestinationPath = destination;
            return operation.ExecuteAsync(item, async () =>
            {
                operation.ThrowIfCancellationRequested();
                operation.RecordHistory |= recordHistory;
                operation.DiscoverConflicts();
                validateMerge?.Invoke();
                if (string.IsNullOrEmpty(source) || string.IsNullOrEmpty(destination)) throw new IOException("操作元と保存先を指定してください。");
                source = Path.TrimEndingDirectorySeparator(Path.GetFullPath(source));
                destination = Path.TrimEndingDirectorySeparator(Path.GetFullPath(destination));
                // A queued comparison answer must not silently become a new-file copy when its target disappears.
                var choiceKey = FileTransferContext.ChoiceKey(source, destination);
                if (operation.Choices.TryGetValue(choiceKey, out var pendingChoice))
                {
                    // A skip authorizes no I/O, even if the target has since disappeared.
                    if (pendingChoice.Answer == "No")
                    {
                        operation.Choices.Remove(choiceKey);
                        throw new TransferSkippedException();
                    }
                    pendingChoice.Validate(source, destination);
                }
                if (string.IsNullOrEmpty(Path.GetFileName(source))) throw new IOException("操作元を指定してください。");
                if (source.Equals(destination, StringComparison.OrdinalIgnoreCase)) throw new TransferSkippedException();
                bool directory = Directory.Exists(source);
                if (!directory && !File.Exists(source)) throw new FileNotFoundException("操作元が存在しません。", source);
                if (directory && destination.StartsWith(source + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase))
                {
                    await ShowSubfolderTransferErrorAsync(source, destination);
                    throw new TransferIntoSubfolderException();
                }

                bool existed = File.Exists(destination) || Directory.Exists(destination);
                // Preserve the existing cross-drive move policy: copy, leaving the source intact.
                bool move = kind == TransferKind.Move && string.Equals(Path.GetPathRoot(source), Path.GetPathRoot(destination), StringComparison.OrdinalIgnoreCase);
                FileTransfer.EnsureNoReparseAncestors(destination);
                if (directory && Directory.Exists(destination)) FileTransfer.ValidateDirectoryMerge(source, destination, isMove: move);
                operation.ThrowIfCancellationRequested();
                validateMerge?.Invoke();
                Directory.CreateDirectory(Path.GetDirectoryName(destination)!);
                if (!directory)
                {
                    var sourceIdentity = move ? FileIdentity.Capture(source) ?? throw new IOException("移動元を識別できません。") : default;
                    FilePublication? publication = File.Exists(destination) ? new FilePublication(destination, overwrite: true) : null;
                    if (pendingChoice != null && publication?.ReplacesExisting != true)
                        throw new IOException("比較後に保存先が変更されたため、処理を中止しました。");
                    var answer = publication == null ? "Yes" : await ConfirmTransferOverwriteAsync(source, destination, operation);
                    if (answer == "No") throw new TransferSkippedException();
                    operation.ThrowIfCancellationRequested();
                    validateMerge?.Invoke();
                    if (answer == "KeepBoth")
                    {
                        // A no-overwrite publication is the final reservation. Exists is only a naming hint.
                        for (int suffix = 2; suffix <= 10000; suffix++)
                        {
                            operation.ThrowIfCancellationRequested();
                            var candidate = KeepBothName.Candidate(destination, suffix);
                            if (File.Exists(candidate) || Directory.Exists(candidate)) continue;
                            try
                            {
                                validateMerge?.Invoke();
                                if (move)
                                {
                                    var history = operation.RecordHistory ? MoveOperation.FromPending(source, candidate, false, this) : null;
                                    MoveFileSelected(source, candidate, null, sourceIdentity);
                                    item.History = history;
                                }
                                else if (operation.RecordHistory) item.History = FileTransfer.CopyFileWithHistory(source, candidate, false);
                                else FileTransfer.CopyFile(source, candidate, false);
                                item.DestinationPath = candidate;
                                return;
                            }
                            catch (FileRecoveryRequiredException) { throw; }
                            catch (IOException) when (File.Exists(candidate) || Directory.Exists(candidate)) { }
                        }
                        throw new IOException("両方保持の保存名を確保できませんでした。");
                    }
                    // Once a synchronous transfer/publication starts, finish its protection and rollback before observing cancellation again.
                    if (move)
                    {
                        var history = recordHistory && !existed ? MoveOperation.FromPending(source, destination, false, this) : null;
                        MoveFileSelected(source, destination, publication, sourceIdentity);
                        item.History = history;
                    }
                    else
                    {
                        item.History = publication != null
                            ? FileTransfer.CopyFileChecked(source, destination, publication, recordHistory)
                            : recordHistory ? FileTransfer.CopyFileWithHistory(source, destination, false) : null;
                        if (publication == null && !recordHistory) FileTransfer.CopyFile(source, destination, false);
                    }
                }
                else if (!Directory.Exists(destination))
                {
                    if (move)
                    {
                        var history = recordHistory && !existed ? MoveOperation.FromPending(source, destination, true, this) : null;
                        operation.ThrowIfCancellationRequested();
                        MoveDirectory(source, destination);
                        item.History = history;
                    }
                    else if (recordHistory)
                        item.History = FileTransfer.CopyNewDirectoryWithHistoryCancellable(source, destination, operation.ThrowIfCancellationRequested);
                    else FileTransfer.CopyNewDirectoryCancellable(source, destination, operation.ThrowIfCancellationRequested);
                }
                else if (move)
                {
                    using var change = new DirectoryPathChange(source);
                    await MoveDirectoryRecursiveAsync(source, destination, change, operation, item);
                }
                else await CopyDirectoryRecursiveAsync(source, destination, operation, item);
            });
        }

        private async Task<string> ConfirmTransferOverwriteAsync(string source, string destination, FileTransferContext operation)
        {
            operation.ThrowIfCancellationRequested();
            if (operation.Choices.Remove(FileTransferContext.ChoiceKey(source, destination), out var choice))
            {
                choice.Validate(source, destination);
                return choice.Answer;
            }
            if (operation.SkipAll) return "No";
            if (operation.OverwriteAll) return "Yes"; // Publication still checks the captured destination version and identity.
            operation.ObserveConflict(new(source, destination));
            var previous = _conflictPrompt.Value;
            string answer;
            try
            {
                _conflictPrompt.Value = new ConflictPrompt(operation, source, destination);
                answer = await ConfirmOriginalOverwriteAsync(source, destination);
            }
            finally { _conflictPrompt.Value = previous; }
            if (answer is not ("Yes" or "YesToAll" or "No" or "NoToAll" or "KeepBoth")) operation.RequestCancellation();
            operation.ThrowIfCancellationRequested();
            if (answer == "YesToAll") operation.OverwriteAll = true;
            if (answer == "NoToAll") operation.SkipAll = true;
            return answer switch { "YesToAll" => "Yes", "NoToAll" => "No", _ => answer };
        }

        private static async Task ShowSubfolderTransferErrorAsync(string source, string destination)
        {
            var dispatcher = Application.Current?.Dispatcher;
            if (dispatcher == null) return;
            await await dispatcher.InvokeAsync(async () =>
            {
                var owner = Application.Current?.MainWindow;
                if (owner == null) return;
                var dialog = new MessageBox
                {
                    Title = LocalizationHelper.GetString("Error"),
                    Content = LocalizationHelper.GetString("TransferIntoSubfolder", new object[] { source, destination }),
                    PrimaryButtonText = LocalizationHelper.GetString("OK", "OK"),
                    Owner = owner
                };
                await dialog.ShowCenteredAsync();
            });
        }

        private Task CopyDirectoryRecursiveAsync(string source, string destination, FileTransferContext operation, TransferItemResult parent)
            => TransferDirectoryChildrenAsync(source, destination, TransferKind.Copy, operation, parent, null);

        private Task MoveDirectoryRecursiveAsync(string source, string destination, DirectoryPathChange change, FileTransferContext operation, TransferItemResult parent)
            => TransferDirectoryChildrenAsync(source, destination, TransferKind.Move, operation, parent, change);

        private async Task TransferDirectoryChildrenAsync(string source, string destination, TransferKind kind,
            FileTransferContext operation, TransferItemResult parent, DirectoryPathChange? change)
        {
            operation.ThrowIfCancellationRequested();
            var identity = kind == TransferKind.Move ? FileIdentity.Capture(source) ?? throw new IOException("統合元を識別できません。") : default;
            FileTransfer.ValidateDirectoryMergeNode(source, destination, isMove: kind == TransferKind.Move);
            // Plan siblings before executing any of them, so pending siblings remain explicitly NotStarted.
            var children = Directory.GetFiles(source).Concat(Directory.GetDirectories(source))
                .Select(path => operation.Plan(path, Path.Combine(destination, Path.GetFileName(path)), kind)).ToArray();
            parent.Children.AddRange(children);
            foreach (var child in children)
            {
                operation.ThrowIfCancellationRequested();
                FileTransfer.ValidateDirectoryMergeNode(source, destination, isMove: kind == TransferKind.Move);
                await TransferItemCoreAsync(child.SourcePath, child.DestinationPath, kind, operation, recordHistory: false, child, () =>
                {
                    // A confirmation can add folder streams or replace a path with a link.
                    // Revalidate both the merge parent and the child after waiting, including YesToAll.
                    FileTransfer.ValidateDirectoryMergeNode(source, destination, isMove: kind == TransferKind.Move);
                    FileTransfer.ValidateDirectoryMergeNode(child.SourcePath, child.DestinationPath, isMove: kind == TransferKind.Move);
                });
                if (child.Error != null) throw child.Error;
                operation.ThrowIfCancellationRequested();
            }
            operation.ThrowIfCancellationRequested();
            if (kind == TransferKind.Move && !Directory.EnumerateFileSystemEntries(source).Any())
            {
                FileTransfer.ValidateDirectoryMergeNode(source, destination, isMove: true);
                FileTransfer.DeleteMergedDirectory(source, identity);
                change!.Complete(source, destination);
                _updateMovedTags(source, destination);
            }
        }

        #endregion

        #region リネーム操作

        /// <summary>
        /// ファイルまたはフォルダーをリネームします
        /// </summary>
        /// <param name="oldPath">リネーム前のパス</param>
        /// <param name="newName">新しい名前</param>
        /// <returns>リネームに成功した場合はtrue、それ以外の場合はfalse</returns>
        public bool RenameItem(string oldPath, string newName)
        {
            try { return RenameItemCore(oldPath, newName); }
            catch { return false; }
        }

        protected virtual bool RenameItemCore(string oldPath, string newName)
        {
            if (string.IsNullOrEmpty(oldPath) || string.IsNullOrEmpty(newName))
                return false;

            // 新しい名前が無効な文字を含んでいる場合はエラー
            if (!IsValidNewItemName(newName))
                return false;

            // 親ディレクトリのパスを取得
            var parentDirectory = Path.GetDirectoryName(oldPath);
            if (string.IsNullOrEmpty(parentDirectory))
                return false;

            // 新しいパスを構築
            var newPath = Path.Combine(parentDirectory, newName);

            // 同じパスの場合は何もしない
            if (string.Equals(oldPath, newPath, StringComparison.Ordinal))
                return false;

            ExecuteRename(CaptureRename(oldPath, newPath));
            return true;
        }

        #endregion

        #region 削除操作

        /// <summary>
        /// ファイルまたはフォルダーをゴミ箱に移動します
        /// </summary>
        /// <param name="path">削除するファイルまたはフォルダーのパス</param>
        /// <returns>削除に成功した場合はtrue、それ以外の場合はfalse</returns>
        public bool DeleteToRecycleBin(string path)
        {
            if (string.IsNullOrEmpty(path))
                return false;

            try
            {
                var target = new DeleteTarget(path, Path.GetFileName(path), Directory.Exists(path), FileIdentity.Capture(path));
                return DeleteToRecycleBin(target);
            }
            catch (Exception)
            {
                // エラーの詳細をログに記録
                // ログ出力は不要
                return false;
            }
        }

        internal bool DeleteToRecycleBin(DeleteTarget target, ICollection<string>? changedPaths = null)
        {
            try
            {
                if (!target.IsOriginalItem) return false;
                if (target.IsDirectory) return DeleteFolderToRecycleBinWithRetry(target, changedPaths);
                RecycleItem(target.FullPath, false, changedPaths);
                return IsPathAbsent(target.FullPath);
            }
            catch { return false; }
        }

        internal static bool IsPathAbsent(string path)
        {
            try { return FilePathProbe.ReadAttributes(path, out _) is 2 or 3; }
            catch { return false; }
        }

        internal List<DeleteTarget> DeletePermanently(DeleteTarget[] targets, ICollection<string> changedPaths)
        {
            var failed = new List<DeleteTarget>();
            // A directory listing usually selects numerous items in the same parent.
            // Keep that verified parent open once while deleting its selected entries.
            foreach (var group in targets.GroupBy(target => target.Location))
            {
                using var parents = group.Key?.TryPinParents();
                foreach (var target in group)
                    if (parents == null || !DeletePermanentTarget(target, changedPaths)) failed.Add(target);
            }
            return failed;
        }

        private static bool DeletePermanentTarget(DeleteTarget target, ICollection<string> changedPaths)
        {
            try
            {
                if (target.Identity is not { } identity) return false;
                using (var item = CopyDeletionLease.OpenForPermanentDeletion(target.FullPath))
                {
                    if (item.Entry is not { } entry || entry.Identity != identity ||
                        entry.Attributes.HasFlag(FileAttributes.Directory) != target.IsDirectory) return false;

                    // Reconcile the root even when only some of its children were removed.
                    changedPaths.Add(target.FullPath);
                    DeleteTree(target.FullPath, item, entry.Attributes);
                }
                return IsPathAbsent(target.FullPath);
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or System.ComponentModel.Win32Exception)
            {
                return false;
            }
        }

        private static void DeleteTree(string path, CopyDeletionLease item, FileAttributes attributes)
        {
            // The directory stays open without delete sharing while its children are visited.
            if (attributes.HasFlag(FileAttributes.Directory) && !attributes.HasFlag(FileAttributes.ReparsePoint))
            {
                bool failed = false;
                foreach (var childPath in Directory.EnumerateFileSystemEntries(path))
                {
                    try
                    {
                        using var child = CopyDeletionLease.OpenForPermanentDeletion(childPath);
                        var entry = child.Entry ?? throw new IOException();
                        DeleteTree(childPath, child, entry.Attributes);
                    }
                    catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or System.ComponentModel.Win32Exception)
                    {
                        failed = true;
                    }
                }
                if (failed) throw new IOException();
            }
            item.DeletePermanently();
        }

        /// <summary>
        /// フォルダーをゴミ箱に移動します（リトライ機能付き）
        /// </summary>
        /// <param name="target">削除開始前に識別したフォルダー</param>
        /// <param name="changedPaths">操作後に一覧と照合するパスの収集先</param>
        /// <returns>成功した場合はtrue、それ以外の場合はfalse</returns>
        private bool DeleteFolderToRecycleBinWithRetry(DeleteTarget target, ICollection<string>? changedPaths)
        {
            const int retry = 5;
            for (int i = 0; i < retry; i++)
            {
                try
                {
                    // リトライの間に作られた同名フォルダーや、差し替わった親に操作を引き継がない。
                    if (!target.IsOriginalItem) return false;
                    RecycleItem(target.FullPath, true, changedPaths);
                    return IsPathAbsent(target.FullPath);
                }
                catch (IOException ex) when ((uint)ex.HResult == 0x80070091) // Directory not empty
                {
                    // リトライ前に待機（80ms, 160ms, 240ms...）
                    Thread.Sleep(80 * (i + 1));
                    continue;
                }
                catch (Exception)
                {
                    return false;
                }
            }

            return false;
        }

        #endregion

        #region 新規作成操作

        /// <summary>
        /// 指定されたディレクトリに新しいフォルダーを作成します
        /// </summary>
        /// <param name="parentDirectory">親ディレクトリのパス</param>
        /// <param name="folderName">フォルダー名（nullの場合はデフォルト名を使用）</param>
        /// <returns>作成されたフォルダーのパス。作成に失敗した場合はnull</returns>
        public string? CreateFolder(string parentDirectory, string? folderName = null)
        {
            try
            {
                return CreateFolderInfo(parentDirectory, folderName).FullName;
            }
            catch
            {
                return null;
            }
        }

        internal DirectoryInfo CreateFolderInfo(string parentDirectory, string? folderName = null)
        {
            if (!Directory.Exists(parentDirectory))
                throw new DirectoryNotFoundException($"フォルダーへアクセスできません: {parentDirectory}");

            if (string.IsNullOrWhiteSpace(folderName))
                folderName = LocalizationHelper.GetString("NewFolder", "新しいフォルダー");
            else if (!IsValidNewItemName(folderName))
                throw new ArgumentException("フォルダー名が無効です。", nameof(folderName));

            var uniqueName = GetUniqueFolderName(parentDirectory, folderName);
            return Directory.CreateDirectory(Path.Combine(parentDirectory, uniqueName));
        }

        /// <summary>
        /// 指定されたディレクトリに新しいファイルを作成します
        /// </summary>
        /// <param name="parentDirectory">親ディレクトリのパス</param>
        /// <param name="fileName">ファイル名（nullの場合はデフォルト名を使用）</param>
        /// <returns>作成されたファイルのパス。作成に失敗した場合はnull</returns>
        public string? CreateFile(string parentDirectory, string? fileName = null)
        {
            if (string.IsNullOrEmpty(parentDirectory))
                return null;

            try
            {
                // 親ディレクトリが存在しない場合はエラー
                if (!Directory.Exists(parentDirectory))
                    return null;

                // ファイル名が指定されていない場合はデフォルト名を使用
                if (string.IsNullOrWhiteSpace(fileName))
                {
                    var newTextDocumentName = LocalizationHelper.GetString("NewTextDocument", "新しいテキスト ドキュメント.txt");
                    // .txt拡張子を除いた部分を取得
                    var baseName = newTextDocumentName.EndsWith(".txt", StringComparison.OrdinalIgnoreCase) 
                        ? newTextDocumentName.Substring(0, newTextDocumentName.Length - 4) 
                        : newTextDocumentName;
                    fileName = GetUniqueFileName(parentDirectory, baseName, ".txt");
                }
                else
                {
                    // ファイル名が無効な文字を含んでいる場合はエラー
                    if (!IsValidNewItemName(fileName))
                        return null;
                }

                // ファイルパスを構築
                var filePath = Path.Combine(parentDirectory, fileName);

                // 既に存在する場合は一意な名前を生成
                if (File.Exists(filePath) || Directory.Exists(filePath))
                {
                    var nameWithoutExtension = Path.GetFileNameWithoutExtension(fileName);
                    var extension = Path.GetExtension(fileName);
                    filePath = Path.Combine(parentDirectory, GetUniqueFileName(parentDirectory, nameWithoutExtension, extension));
                }

                // ファイルを作成（空のファイル）
                FileTransfer.CreateNewFile(filePath);

                return filePath;
            }
            catch
            {
                return null;
            }
        }

        /// <summary>
        /// Win32で別名へ正規化される名前や予約デバイス名を拒否します。
        /// </summary>
        internal static bool IsValidNewItemName(string name)
        {
            if (string.IsNullOrWhiteSpace(name) || name[^1] is '.' or ' ' ||
                name.IndexOfAny(Path.GetInvalidFileNameChars()) >= 0) return false;
            // Win32 device names remain reserved when followed by an extension.
            var stem = name.Split('.')[0].TrimEnd(' ');
            if (stem.Equals("CON", StringComparison.OrdinalIgnoreCase) || stem.Equals("PRN", StringComparison.OrdinalIgnoreCase) ||
                stem.Equals("AUX", StringComparison.OrdinalIgnoreCase) || stem.Equals("NUL", StringComparison.OrdinalIgnoreCase)) return false;
            return !(stem.Length == 4 && (stem.StartsWith("COM", StringComparison.OrdinalIgnoreCase) ||
                stem.StartsWith("LPT", StringComparison.OrdinalIgnoreCase)) && (stem[3] is >= '1' and <= '9' or '¹' or '²' or '³'));
        }

        /// <summary>一意なフォルダー名を生成します。</summary>
        private string GetUniqueFolderName(string parentDirectory, string baseName)
        {
            var folderName = baseName;
            var folderPath = Path.Combine(parentDirectory, folderName);
            int counter = 1;

            // 既に存在する場合は番号を付ける
            while (Directory.Exists(folderPath) || File.Exists(folderPath))
            {
                folderName = $"{baseName} ({counter})";
                folderPath = Path.Combine(parentDirectory, folderName);
                counter++;
            }

            return folderName;
        }

        /// <summary>
        /// 一意なファイル名を生成します
        /// </summary>
        /// <param name="parentDirectory">親ディレクトリのパス</param>
        /// <param name="baseName">ベース名（拡張子なし）</param>
        /// <param name="extension">拡張子</param>
        /// <returns>一意なファイル名</returns>
        private string GetUniqueFileName(string parentDirectory, string baseName, string extension)
        {
            var fileName = $"{baseName}{extension}";
            var filePath = Path.Combine(parentDirectory, fileName);
            int counter = 1;

            // 既に存在する場合は番号を付ける
            while (File.Exists(filePath) || Directory.Exists(filePath))
            {
                fileName = $"{baseName} ({counter}){extension}";
                filePath = Path.Combine(parentDirectory, fileName);
                counter++;
            }

            return fileName;
        }

        #endregion

        #region ダイアログ表示ヘルパーメソッド

        private async Task<string> ConfirmOriginalOverwriteAsync(string sourcePath, string destinationPath)
        {
            var (source, destination) = await Task.Run(() => (FileVersion.Capture(sourcePath), FileVersion.Capture(destinationPath)));
            var result = await ConfirmOverwriteAsync(sourcePath, destinationPath);
            if (result is "Yes" or "YesToAll" or "KeepBoth")
            {
                if (!await Task.Run(() => source.Matches(sourcePath) && destination.Matches(destinationPath)))
                    throw new IOException("確認中にファイルが変更されたため、上書きを中止しました。");
            }
            return result;
        }

        /// <summary>
        /// 上書き確認をUIスレッドで安全に実行します（DataGridの編集終了処理と競合しないように待機も含む）
        /// </summary>
        protected virtual async Task<string> ConfirmOverwriteAsync(string sourcePath, string destinationPath)
        {
            var dispatcher = Application.Current?.Dispatcher ?? throw new InvalidOperationException("確認画面を表示できません。");
            // Yield to pending edit, data binding and input work even for a caller already on the UI thread.
            return await await dispatcher.InvokeAsync(() => ShowOverwriteConfirmDialogAsync(sourcePath, destinationPath), DispatcherPriority.Background);
        }

        /// <summary>
        /// 上書き確認ダイアログを表示します
        /// </summary>
        private async Task<string> ShowOverwriteConfirmDialogAsync(string sourcePath, string destinationPath)
        {
            var mainWindow = Application.Current.MainWindow;
            if (mainWindow == null)
                throw new InvalidOperationException("確認画面の所有ウィンドウがありません。");

            if (FastExplorer.Views.Windows.MainWindow.GetContentDialogHost(mainWindow) is { } host)
            {
                try
                {
                    var dialog = new OverwriteContentDialog(host);
                    OverwriteConfirmation.Configure(dialog, _conflictPrompt.Value ?? new ConflictPrompt(new FileTransferContext(), sourcePath, destinationPath));
                    try { await dialog.ShowThemedAsync(); }
                    finally { dialog.Resolution?.StopLoading(); }
                    return dialog.Decision;
                }
                catch (Exception error) { System.Diagnostics.Trace.TraceWarning("確認画面をMessageBoxで表示します: " + error.Message); }
            }
            return await ShowOverwriteConfirmDialogFallbackAsync(sourcePath, destinationPath);
        }

        /// <summary>
        /// 上書き確認ダイアログを表示します（フォールバック版）
        /// </summary>
        private async Task<string> ShowOverwriteConfirmDialogFallbackAsync(string sourcePath, string destinationPath)
        {
            var mainWindow = Application.Current.MainWindow;
            if (mainWindow == null)
                throw new InvalidOperationException("確認画面の所有ウィンドウがありません。");

            var messageBox = new OverwriteMessageBox { Owner = mainWindow };
            OverwriteConfirmation.Configure(messageBox, _conflictPrompt.Value ?? new ConflictPrompt(new FileTransferContext(), sourcePath, destinationPath));
            try { await messageBox.ShowCenteredAsync(); }
            finally { messageBox.Resolution?.StopLoading(); }
            return messageBox.Decision;
        }

        #endregion

    }
}

