using System;
using System.IO;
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

        private void RecycleItem(string path, bool directory)
        {
            try
            {
                if (RecycleItemOverride is { } recycle) { recycle(path, directory); return; }
                if (directory) FileSystem.DeleteDirectory(path, UIOption.OnlyErrorDialogs, RecycleOption.SendToRecycleBin, UICancelOption.ThrowException);
                else FileSystem.DeleteFile(path, UIOption.OnlyErrorDialogs, RecycleOption.SendToRecycleBin, UICancelOption.ThrowException);
            }
            finally { FileOperationChanges.Notify(path); }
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

        internal FileIdentity MoveExpectedItem(string source, string destination, bool directory, FileIdentity expected)
        {
            var sourceLocation = FileLocation.CaptureParents(source);
            var destinationLocation = FileLocation.CaptureExistingParents(destination);
            using var change = directory ? new DirectoryPathChange(source) : null;
            if (sourceLocation is not { IsCurrent: true } || destinationLocation is not { IsCurrent: true })
                throw new IOException("移動元または保存先の親フォルダーが変更されました。");
            var moved = FileTransfer.MoveItemExpected(source, destination, expected, directory);
            change?.Complete(destination);
            _updateMovedTags(source, destination);
            return moved;
        }

        private ContentPresenter? _contentPresenter;
        private sealed class OverwriteState { public bool ApplyToAll; }
        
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
        {
            if (!Directory.Exists(path))
            {
                if (throwOnError) throw new DirectoryNotFoundException($"フォルダーへアクセスできません: {path}");
                return Enumerable.Empty<FileSystemItem>();
            }

            // リストの容量を事前に推定（平均的なディレクトリサイズを想定）
            // 実際の数がわからないため、初期容量を512に設定（必要に応じて拡張される）
            // 256から512に増やすことで、メモリ再割り当てをさらに削減（高速化）
            var items = new List<FileSystemItem>(512);

            try
            {
                // DirectoryInfoの作成を避けて、直接EnumerateFileSystemInfosを使用（高速化）
                // EnumerationOptionsを最適化：不要な属性取得をスキップ
                // AttributesToSkip: デフォルト(Hidden|System)だと隠しフォルダが表示されないため、Systemのみスキップして隠しフォルダをデフォルト表示
                var options = new EnumerationOptions
                {
                    IgnoreInaccessible = !throwOnError,
                    ReturnSpecialDirectories = false,
                    RecurseSubdirectories = false,
                    MatchType = MatchType.Simple,
                    MatchCasing = MatchCasing.CaseInsensitive,
                    AttributesToSkip = FileAttributes.System
                };
                
                // DirectoryInfoの作成を避けて、直接EnumerateFileSystemInfosを使用（高速化）
                foreach (var info in new DirectoryInfo(path).EnumerateFileSystemInfos("*", options))
                {
                    try
                    {
                        var attributes = info.Attributes;
                        var isDirectory = (attributes & FileAttributes.Directory) == FileAttributes.Directory;
                        
                        // プロパティアクセスをキャッシュ（高速化）
                        var name = info.Name;
                        var fullPath = info.FullName;
                        // 拡張子の取得を最適化（isDirectoryがtrueの場合はstring.Emptyを直接使用）
                        var extension = isDirectory ? string.Empty : info.Extension;
                        var lastModified = info.LastWriteTime;
                        
                        var item = new FileSystemItem
                        {
                            Name = name,
                            FullPath = fullPath,
                            Extension = extension,
                            LastModified = lastModified,
                            DateCreated = info.CreationTime,
                            IsDirectory = isDirectory,
                            Attributes = attributes
                        };

                        // 列挙で得たFileInfoの値をworker側で確定する。
                        item.Size = info is FileInfo file ? file.Length : 0;

                        items.Add(item);
                    }
                    catch (UnauthorizedAccessException)
                    {
                        // アクセス権限がない場合はスキップ
                        continue;
                    }
                    catch (FileNotFoundException)
                    {
                        // ファイルが削除された場合はスキップ
                        continue;
                    }
                }
            }
            catch (Exception) when (!throwOnError)
            {
                return Enumerable.Empty<FileSystemItem>();
            }

            // ディレクトリを先に、その後ファイルを名前順でソート
            // ソートを最適化：リストが空の場合は早期リターン
            if (items.Count == 0)
                return Enumerable.Empty<FileSystemItem>();

            // 超高速ソート：直接List.Sortを使用（ToArrayを削除してメモリ割り当てを削減）
            // 比較関数を最適化：インライン化を促進
            items.Sort((x, y) =>
            {
                // ディレクトリを先に（boolの比較を直接行うことで高速化）
                var xIsDir = x.IsDirectory;
                var yIsDir = y.IsDirectory;
                if (xIsDir != yIsDir)
                {
                    return xIsDir ? -1 : 1;
                }
                
                // 名前でソート（大文字小文字を区別しない）
                // string.Compareを使用して高速化（メモリ割り当てを削減）
                return string.Compare(x.Name, y.Name, StringComparison.OrdinalIgnoreCase);
            });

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
        public Task<bool> MoveItemAsync(string sourcePath, string destinationDirectory)
            => BackgroundFileWork.RunAsync(() => MoveItemCoreAsync(sourcePath, destinationDirectory));

        private async Task<bool> MoveItemCoreAsync(string sourcePath, string destinationDirectory)
        {
            var overwriteState = new OverwriteState();
            
            if (string.IsNullOrEmpty(sourcePath) || string.IsNullOrEmpty(destinationDirectory))
                return false;

            try
            {
                sourcePath = Path.TrimEndingDirectorySeparator(Path.GetFullPath(sourcePath));
                destinationDirectory = Path.TrimEndingDirectorySeparator(Path.GetFullPath(destinationDirectory));
                if (string.IsNullOrEmpty(Path.GetFileName(sourcePath)))
                    return false;

                if (!File.Exists(sourcePath) && !Directory.Exists(sourcePath)) return false;

                // 移動先のパスを構築
                var fileName = Path.GetFileName(sourcePath);
                var destinationPath = Path.Combine(destinationDirectory, fileName);

                // 同じパスの場合は何もしない
                if (string.Equals(sourcePath, destinationPath, StringComparison.OrdinalIgnoreCase))
                    return false;

                // 無限ループ防止: 移動先が移動元のサブディレクトリの場合はエラーダイアログを表示
                if (Directory.Exists(sourcePath))
                {
                    var sourcePathFull = Path.GetFullPath(sourcePath).TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
                    var destinationPathFull = Path.GetFullPath(destinationPath).TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
                    
                    // 移動先が移動元のサブディレクトリの場合はエラーダイアログを表示（無限ループ防止）
                    if (destinationPathFull.StartsWith(sourcePathFull + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase) || 
                        destinationPathFull.StartsWith(sourcePathFull + Path.AltDirectorySeparatorChar, StringComparison.OrdinalIgnoreCase))
                    {
                        // エラーダイアログを表示
                        await await Application.Current.Dispatcher.InvokeAsync(async () =>
                        {
                            var mainWindow = Application.Current.MainWindow;
                            if (mainWindow == null)
                                return;

                            var messageBox = new MessageBox
                            {
                                Title = LocalizationHelper.GetString("MoveErrorTitle", "移動エラー"),
                                Content = string.Format(
                                    LocalizationHelper.GetString("SubfolderMoveError", "受け側のフォルダーは、送り側フォルダーのサブフォルダーです。\n\n送り側: {0}\n受け側: {1}"),
                                    sourcePath, destinationPath),
                                PrimaryButtonText = LocalizationHelper.GetString("OK", "OK"),
                                Owner = mainWindow
                            };
                            await messageBox.ShowCenteredAsync();
                        });
                        
                        return false;
                    }
                }

                // 検証に失敗した操作で、移動先だけを作成しない。
                Directory.CreateDirectory(destinationDirectory);

                // ファイルまたはディレクトリを移動
                if (File.Exists(sourcePath))
                {
                    bool allowOverwrite = false;
                    var sourceIdentity = FileIdentity.Capture(sourcePath) ?? throw new IOException("移動元を識別できません。");
                    FilePublication? publication = null;
                    // ファイルの場合、移動先に同じ名前のファイルが存在する場合は上書き確認
                    if (File.Exists(destinationPath))
                    {
                        publication = new FilePublication(destinationPath, overwrite: true);
                        if (!overwriteState.ApplyToAll)
                        {
                            // 上書き確認メッセージを表示（UIスレッドで実行）
                            var result = await ConfirmOriginalOverwriteAsync(sourcePath, destinationPath);

                            // ユーザーが「いいえ」を選択した場合は処理を中断
                            if (result != "Yes" && result != "YesToAll")
                            {
                                return false;
                            }

                            // 「すべて『はい』」が選択された場合は、以降の上書きを許可
                            if (result == "YesToAll")
                            {
                                overwriteState.ApplyToAll = true;
                            }
                        }
                        allowOverwrite = true;
                    }
                    
                    // 移動前に元のファイルが存在することを確認
                    if (!File.Exists(sourcePath))
                    {
                        return false;
                    }
                    
                    // ドライブ間の移動の場合はコピーに変更（元のファイルは削除しない）
                    var sourceRoot = Path.GetPathRoot(sourcePath);
                    var destinationRoot = Path.GetPathRoot(destinationPath);
                    bool isDifferentDrive = !string.IsNullOrEmpty(sourceRoot) && !string.IsNullOrEmpty(destinationRoot) &&
                                           !sourceRoot.Equals(destinationRoot, StringComparison.OrdinalIgnoreCase);
                    
                    if (isDifferentDrive)
                    {
                        // 異なるドライブ間の場合はコピーのみ（元のファイルは削除しない）
                        try
                        {
                            if (publication != null) FileTransfer.CopyFileChecked(sourcePath, destinationPath, publication);
                            else FileTransfer.CopyFile(sourcePath, destinationPath, overwrite: allowOverwrite);
                        }
                        catch
                        {
                            // コピーに失敗した場合、元のファイルはそのまま残る
                            throw;
                        }
                    }
                    else
                    {
                        // 同じドライブ間の場合は通常の移動
                        try
                        {
                            MoveFileSelected(sourcePath, destinationPath, publication, sourceIdentity);
                        }
                        catch
                        {
                            // 移動に失敗した場合、元のファイルが削除されないようにする
                            // File.Moveが失敗した場合、元のファイルは通常削除されないが、
                            // 念のため元のファイルが存在することを確認
                            if (!File.Exists(sourcePath))
                            {
                                // 元のファイルが消えている場合は、コピーから復元を試みる
                                // ただし、これは通常発生しない
                                // ログ出力は不要
                            }
                            throw;
                        }
                    }
                }
                else if (Directory.Exists(sourcePath))
                {
                    // フォルダーの場合
                    // ドライブ間の移動の場合はコピーに変更（元のディレクトリは削除しない）
                    var sourceRoot = Path.GetPathRoot(sourcePath);
                    var destinationRoot = Path.GetPathRoot(destinationPath);
                    bool isDifferentDrive = !string.IsNullOrEmpty(sourceRoot) && !string.IsNullOrEmpty(destinationRoot) &&
                                           !sourceRoot.Equals(destinationRoot, StringComparison.OrdinalIgnoreCase);

                    if (Directory.Exists(destinationPath))
                        FileTransfer.ValidateDirectoryMerge(sourcePath, destinationPath, isMove: !isDifferentDrive);
                    
                    if (isDifferentDrive)
                    {
                        // 異なるドライブ間の場合はコピーのみ（元のディレクトリは削除しない）
                        // 移動先にフォルダーが存在する場合、Windows標準の動作に従って既存のフォルダーを削除せずに中身を統合（マージ）
                        // Windowsの標準動作では、フォルダーが存在する場合でも確認ダイアログを表示せずに自動的にマージする
                        // フォルダー内のファイルで同じ名前のものがある場合のみ、各ファイルについて確認ダイアログを表示する
                        // 再帰的にフォルダーをコピー（マージ）する
                        await CopyDirectoryRecursiveAsync(sourcePath, destinationPath, sourcePath, overwriteState, overwrite: false);
                    }
                    else
                    {
                        // 同じドライブ間の場合は通常の移動
                        if (Directory.Exists(destinationPath))
                        {
                            // 移動先にフォルダーが存在する場合、Windows標準の動作に従って既存のフォルダーを削除せずに中身を統合（マージ）
                            // Windowsの標準動作では、フォルダーが存在する場合でも確認ダイアログを表示せずに自動的にマージする
                            // フォルダー内のファイルで同じ名前のものがある場合のみ、各ファイルについて確認ダイアログを表示する
                            // 再帰的にフォルダーを移動（マージ）する
                            using var change = new DirectoryPathChange(sourcePath);
                            await MoveDirectoryRecursiveAsync(sourcePath, destinationPath, sourcePath, change, overwriteState);
                        }
                        else
                        {
                            // 移動先にフォルダーが存在しない場合、通常の移動
                            MoveDirectory(sourcePath, destinationPath);
                        }
                    }
                }
                else
                {
                    return false;
                }

                return true;
            }
            catch (Exception)
            {
                // エラーの詳細をログに記録
                // ログ出力は不要
                
                // 移動に失敗した場合、元のファイルが存在することを確認
                if (File.Exists(sourcePath) || Directory.Exists(sourcePath))
                {
                    // 元のファイルは存在するので、単に失敗を返す
                    return false;
                }
                else
                {
                    // 元のファイルが存在しない場合は警告をログに記録
                    // ログ出力は不要
                    return false;
                }
            }
        }

        /// <summary>
        /// ファイルまたはフォルダーを指定されたディレクトリにコピーします
        /// </summary>
        /// <param name="sourcePath">コピー元のパス</param>
        /// <param name="destinationDirectory">コピー先のディレクトリパス</param>
        /// <param name="overwrite">既存のファイル/フォルダーを上書きするかどうか</param>
        /// <returns>コピーに成功した場合はtrue、それ以外の場合はfalse</returns>
        public Task<bool> CopyItemAsync(string sourcePath, string destinationDirectory, bool overwrite = false)
            => BackgroundFileWork.RunAsync(() => CopyItemCoreAsync(sourcePath, destinationDirectory, overwrite, null));

        internal async Task<(bool Success, CopyOperation? History)> CopyItemWithHistoryAsync(string sourcePath, string destinationDirectory, bool overwrite = false)
        {
            CopyOperation? history = null;
            var success = await BackgroundFileWork.RunAsync(() => CopyItemCoreAsync(sourcePath, destinationDirectory, overwrite, operation => history = operation));
            return (success, history);
        }

        private async Task<bool> CopyItemCoreAsync(string sourcePath, string destinationDirectory, bool overwrite, Action<CopyOperation>? copied)
        {
            var overwriteState = new OverwriteState();
            
            if (string.IsNullOrEmpty(sourcePath) || string.IsNullOrEmpty(destinationDirectory))
                return false;

            try
            {
                sourcePath = Path.TrimEndingDirectorySeparator(Path.GetFullPath(sourcePath));
                destinationDirectory = Path.TrimEndingDirectorySeparator(Path.GetFullPath(destinationDirectory));
                if (string.IsNullOrEmpty(Path.GetFileName(sourcePath)))
                    return false;

                if (!File.Exists(sourcePath) && !Directory.Exists(sourcePath)) return false;

                // コピー先のパスを構築
                var fileName = Path.GetFileName(sourcePath);
                var destinationPath = Path.Combine(destinationDirectory, fileName);

                // 同じパスの場合は何もしない
                if (string.Equals(sourcePath, destinationPath, StringComparison.OrdinalIgnoreCase))
                    return false;

                // 無限ループ防止: コピー先がコピー元のサブディレクトリの場合はエラーダイアログを表示
                if (Directory.Exists(sourcePath))
                {
                    var sourcePathFull = Path.GetFullPath(sourcePath).TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
                    var destinationPathFull = Path.GetFullPath(destinationPath).TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
                    
                    // コピー先がコピー元のサブディレクトリの場合はエラーダイアログを表示（無限ループ防止）
                    // 例: sourcePath = "C:\Test\Folder1", destinationPath = "C:\Test\Folder1\SubFolder" の場合
                    if (destinationPathFull.StartsWith(sourcePathFull + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase) || 
                        destinationPathFull.StartsWith(sourcePathFull + Path.AltDirectorySeparatorChar, StringComparison.OrdinalIgnoreCase))
                    {
                        // エラーダイアログを表示
                        await await Application.Current.Dispatcher.InvokeAsync(async () =>
                        {
                            var mainWindow = Application.Current.MainWindow;
                            if (mainWindow == null)
                                return;

                            var messageBox = new MessageBox
                            {
                                Title = LocalizationHelper.GetString("CopyErrorTitle", "コピーエラー"),
                                Content = string.Format(
                                    LocalizationHelper.GetString("SubfolderCopyError", "受け側のフォルダーは、送り側フォルダーのサブフォルダーです。\n\n送り側: {0}\n受け側: {1}"),
                                    sourcePath, destinationPath),
                                PrimaryButtonText = LocalizationHelper.GetString("OK", "OK"),
                                Owner = mainWindow
                            };
                            await messageBox.ShowCenteredAsync();
                        });
                        
                        return false;
                    }
                }

                // 検証に失敗した操作で、コピー先だけを作成しない。
                Directory.CreateDirectory(destinationDirectory);

                // ファイルまたはディレクトリをコピー
                if (File.Exists(sourcePath))
                {
                    bool allowOverwrite = overwrite;
                    FilePublication? publication = null;
                    // ファイルの場合、既に存在する場合は上書き確認
                    if (File.Exists(destinationPath))
                    {
                        publication = new FilePublication(destinationPath, overwrite: true);
                        if (!overwrite)
                        {
                            // 上書き確認メッセージを表示（UIスレッドで実行）
                            var result = await ConfirmOriginalOverwriteAsync(sourcePath, destinationPath);

                            // ユーザーが「いいえ」を選択した場合は処理を中断
                            if (result != "Yes" && result != "YesToAll")
                            {
                                return false;
                            }

                            // 「すべて『はい』」が選択された場合は、以降の上書きを許可
                            if (result == "YesToAll")
                            {
                                overwriteState.ApplyToAll = true;
                            }
                        }
                        allowOverwrite = true;
                    }
                    
                    if (publication != null)
                    {
                        var history = FileTransfer.CopyFileChecked(sourcePath, destinationPath, publication, recordHistory: copied != null);
                        if (history != null) copied?.Invoke(history);
                    }
                    else if (copied == null) FileTransfer.CopyFile(sourcePath, destinationPath, overwrite: allowOverwrite);
                    else if (FileTransfer.CopyFileWithHistory(sourcePath, destinationPath, overwrite: allowOverwrite) is { } history) copied(history);
                }
                else if (Directory.Exists(sourcePath))
                {
                    // フォルダーの場合、OS標準の動作に従って既存のフォルダーを削除せずに中身を統合（マージ）
                    if (Directory.Exists(destinationPath))
                        FileTransfer.ValidateDirectoryMerge(sourcePath, destinationPath);
                    // Windowsの標準動作では、フォルダーが存在する場合でも確認ダイアログを表示せずに自動的にマージする
                    // フォルダー内のファイルで同じ名前のものがある場合のみ、各ファイルについて確認ダイアログを表示する
                    // 元のコピー元ディレクトリを保持して無限ループを防止
                    if (copied != null && !Directory.Exists(destinationPath))
                        copied(FileTransfer.CopyNewDirectoryWithHistory(sourcePath, destinationPath));
                    else await CopyDirectoryRecursiveAsync(sourcePath, destinationPath, sourcePath, overwriteState, overwrite || overwriteState.ApplyToAll);
                }
                else
                {
                    return false;
                }

                return true;
            }
            catch
            {
                return false;
            }
        }

        /// <summary>
        /// ディレクトリを再帰的にコピーします
        /// </summary>
        /// <param name="sourceDir">コピー元のディレクトリパス</param>
        /// <param name="destinationDir">コピー先のディレクトリパス</param>
        /// <param name="originalSourceDir">元のコピー元ディレクトリパス（無限ループ防止用）</param>
        /// <param name="overwrite">既存のファイル/フォルダーを上書きするかどうか</param>
        private async Task CopyDirectoryRecursiveAsync(string sourceDir, string destinationDir, string originalSourceDir, OverwriteState overwriteState, bool overwrite = false)
        {
            FileTransfer.ValidateDirectoryMergeNode(sourceDir, destinationDir);
            bool destinationExisted = Directory.Exists(destinationDir);
            // 無限ループ防止: コピー先が元のコピー元ディレクトリのサブディレクトリの場合はスキップ
            var originalSourceDirFullPath = Path.GetFullPath(originalSourceDir).TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
            var destinationDirFullPath = Path.GetFullPath(destinationDir).TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
            
            // コピー先が元のコピー元ディレクトリのサブディレクトリの場合はスキップ（無限ループ防止）
            // 例: originalSourceDir = "C:\Test\Folder1", destinationDir = "C:\Test\Folder1\SubFolder" の場合
            if (destinationDirFullPath.StartsWith(originalSourceDirFullPath + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase) || 
                destinationDirFullPath.StartsWith(originalSourceDirFullPath + Path.AltDirectorySeparatorChar, StringComparison.OrdinalIgnoreCase))
            {
                // コピー先が元のコピー元ディレクトリのサブディレクトリの場合はスキップ（無限ループ防止）
                return;
            }

            // 新規フォルダーはコピー完了後に配置する。既存先への統合でも新規の子は同様に保護する。
            if (!destinationExisted)
            {
                FileTransfer.CopyNewDirectory(sourceDir, destinationDir);
                return;
            }
            
            // コピー先ディレクトリを作成
            Directory.CreateDirectory(destinationDir);

            // ファイルをコピー
            foreach (var file in Directory.GetFiles(sourceDir))
            {
                var fileName = Path.GetFileName(file);
                var destFile = Path.Combine(destinationDir, fileName);
                
                if (File.Exists(destFile))
                {
                    bool shouldOverwrite = overwrite || overwriteState.ApplyToAll;
                    var publication = new FilePublication(destFile, overwrite: true);
                    
                    if (!shouldOverwrite)
                    {
                        var result = await ConfirmOriginalOverwriteAsync(file, destFile);
                        
                        if (result == "Yes")
                        {
                            shouldOverwrite = true;
                        }
                        else if (result == "YesToAll")
                        {
                            shouldOverwrite = true;
                            overwriteState.ApplyToAll = true;
                        }
                        else if (result == "No")
                        {
                            continue;
                        }
                    }
                    
                    if (shouldOverwrite)
                    {
                        FileTransfer.ValidateDirectoryMergeNode(file, destFile);
                        FileTransfer.CopyFileChecked(file, destFile, publication);
                    }
                }
                else
                {
                    FileTransfer.ValidateDirectoryMergeNode(file, destFile);
                    FileTransfer.CopyFile(file, destFile, overwrite: false);
                }
            }

            // サブディレクトリを再帰的にコピー
            foreach (var dir in Directory.GetDirectories(sourceDir))
            {
                var dirName = Path.GetFileName(dir);
                var destDir = Path.Combine(destinationDir, dirName);
                
                // 無限ループ防止: コピー先がコピー元のサブディレクトリの場合はスキップ
                var dirFullPath = Path.GetFullPath(dir).TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
                var destDirFullPath = Path.GetFullPath(destDir).TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
                
                // コピー先がコピー元のサブディレクトリの場合はスキップ（無限ループ防止）
                if (destDirFullPath.StartsWith(dirFullPath + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase) || 
                    destDirFullPath.StartsWith(dirFullPath + Path.AltDirectorySeparatorChar, StringComparison.OrdinalIgnoreCase))
                {
                    // コピー先がコピー元のサブディレクトリの場合はスキップ（無限ループ防止）
                    continue;
                }
                
                // 再帰呼び出しでもoverwriteState.ApplyToAllの状態を考慮してoverwriteパラメータを渡す
                // overwriteState.ApplyToAllがtrueの場合は、サブディレクトリ内のファイルに対しても確認をスキップ
                await CopyDirectoryRecursiveAsync(dir, destDir, originalSourceDir, overwriteState, overwrite || overwriteState.ApplyToAll);
            }
        }

        /// <summary>
        /// ディレクトリを再帰的に移動します（フォルダーマージ対応）
        /// </summary>
        /// <param name="sourceDir">移動元のディレクトリパス</param>
        /// <param name="destinationDir">移動先のディレクトリパス</param>
        /// <param name="originalSourceDir">元の移動元ディレクトリパス（無限ループ防止用）</param>
        private async Task MoveDirectoryRecursiveAsync(string sourceDir, string destinationDir, string originalSourceDir, DirectoryPathChange change, OverwriteState overwriteState)
        {
            var directoryIdentity = FileIdentity.Capture(sourceDir) ?? throw new IOException("統合元を識別できません。");
            FileTransfer.ValidateDirectoryMergeNode(sourceDir, destinationDir, isMove: true);
            // 無限ループ防止: 移動先が元の移動元ディレクトリのサブディレクトリの場合はスキップ
            var originalSourceDirFullPath = Path.GetFullPath(originalSourceDir).TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
            var destinationDirFullPath = Path.GetFullPath(destinationDir).TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
            
            // 移動先が元の移動元ディレクトリのサブディレクトリの場合はスキップ（無限ループ防止）
            if (destinationDirFullPath.StartsWith(originalSourceDirFullPath + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase) || 
                destinationDirFullPath.StartsWith(originalSourceDirFullPath + Path.AltDirectorySeparatorChar, StringComparison.OrdinalIgnoreCase))
            {
                return;
            }
            
            // 移動先ディレクトリを作成
            Directory.CreateDirectory(destinationDir);

            // ファイルを移動
            foreach (var file in Directory.GetFiles(sourceDir))
            {
                var fileName = Path.GetFileName(file);
                var destFile = Path.Combine(destinationDir, fileName);
                
                if (File.Exists(destFile))
                {
                    bool shouldOverwrite = overwriteState.ApplyToAll;
                    var sourceIdentity = FileIdentity.Capture(file) ?? throw new IOException("移動元を識別できません。");
                    var publication = new FilePublication(destFile, overwrite: true);
                    
                    if (!overwriteState.ApplyToAll)
                    {
                        var result = await ConfirmOriginalOverwriteAsync(file, destFile);
                        
                        if (result == "Yes")
                        {
                            shouldOverwrite = true;
                        }
                        else if (result == "YesToAll")
                        {
                            shouldOverwrite = true;
                            overwriteState.ApplyToAll = true;
                        }
                        else if (result == "No")
                        {
                            continue;
                        }
                    }
                    
                    if (shouldOverwrite)
                    {
                        // 移動前に元のファイルが存在することを確認
                        if (!File.Exists(file))
                        {
                            continue;
                        }
                        
                        try
                        {
                            // 移動を実行（失敗した場合は例外をスローして元のファイルを保護）
                            FileTransfer.ValidateDirectoryMergeNode(sourceDir, destinationDir, isMove: true);
                            FileTransfer.ValidateDirectoryMergeNode(file, destFile, isMove: true);
                            MoveFileSelected(file, destFile, publication, sourceIdentity);
                        }
                        catch
                        {
                            // 移動に失敗した場合、元のファイルが削除されないようにする
                            // File.Moveが失敗した場合、元のファイルは通常削除されないが、
                            // 念のため元のファイルが存在することを確認
                            if (!File.Exists(file))
                            {
                            // ログ出力は不要
                            }
                            // エラーを再スローして上位のエラーハンドリングに委ねる
                            throw;
                        }
                    }
                }
                else
                {
                    // 移動前に元のファイルが存在することを確認
                    if (!File.Exists(file))
                    {
                        continue;
                    }
                    
                    // 移動を実行（失敗した場合は例外をスローして元のファイルを保護）
                    try
                    {
                        FileTransfer.ValidateDirectoryMergeNode(sourceDir, destinationDir, isMove: true);
                        FileTransfer.ValidateDirectoryMergeNode(file, destFile, isMove: true);
                        MoveFile(file, destFile);
                    }
                    catch
                    {
                        // 移動に失敗した場合、元のファイルが削除されないようにする
                        // File.Moveが失敗した場合、元のファイルは通常削除されないが、
                        // 念のため元のファイルが存在することを確認
                        if (!File.Exists(file))
                        {
                            // ログ出力は不要
                        }
                        // エラーを再スローして上位のエラーハンドリングに委ねる
                        throw;
                    }
                }
            }

            // サブディレクトリを再帰的に移動
            foreach (var dir in Directory.GetDirectories(sourceDir))
            {
                var dirName = Path.GetFileName(dir);
                var destDir = Path.Combine(destinationDir, dirName);
                
                // 無限ループ防止: 移動先が移動元のサブディレクトリの場合はスキップ
                var dirFullPath = Path.GetFullPath(dir).TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
                var destDirFullPath = Path.GetFullPath(destDir).TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
                
                if (destDirFullPath.StartsWith(dirFullPath + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase) || 
                    destDirFullPath.StartsWith(dirFullPath + Path.AltDirectorySeparatorChar, StringComparison.OrdinalIgnoreCase))
                {
                    continue;
                }
                
                // 移動前に元のディレクトリが存在することを確認
                if (!Directory.Exists(dir))
                {
                    continue;
                }
                
                try
                {
                    await MoveDirectoryRecursiveAsync(dir, destDir, originalSourceDir, change, overwriteState);
                }
                catch (Exception)
                {
                    // 移動に失敗した場合、元のディレクトリが存在することを確認
                    if (!Directory.Exists(dir))
                    {
                        // ログ出力は不要
                    }
                    else
                    {
                        // ログ出力は不要
                    }
                    // エラーを再スローして上位のエラーハンドリングに委ねる
                    throw;
                }
            }

            // すべてのファイルとフォルダーを移動した後、元のディレクトリを削除（空でない場合は削除できない）
            if (Directory.GetFiles(sourceDir).Length == 0 && Directory.GetDirectories(sourceDir).Length == 0)
            {
                FileTransfer.ValidateDirectoryMergeNode(sourceDir, destinationDir, isMove: true);
                // 読み取り専用属性を扱い、削除失敗時は属性を戻して呼び出し元へ失敗を伝える。
                FileTransfer.DeleteMergedDirectory(sourceDir, directoryIdentity);
                change.Complete(sourceDir, destinationDir);
                _updateMovedTags(sourceDir, destinationDir);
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

            // 移動先に既に同じ名前のファイル/フォルダーが存在する場合はエラー
            if (!string.Equals(oldPath, newPath, StringComparison.OrdinalIgnoreCase) &&
                (File.Exists(newPath) || Directory.Exists(newPath)))
                return false;

            // ファイルまたはディレクトリをリネーム
            if (File.Exists(oldPath))
            {
                MoveFile(oldPath, newPath);
                // リネームが成功したことを確認
                if (!File.Exists(newPath))
                    return false;
            }
            else if (Directory.Exists(oldPath))
            {
                MoveDirectory(oldPath, newPath);
                // リネームが成功したことを確認
                if (!Directory.Exists(newPath))
                    return false;
            }
            else
            {
                return false;
            }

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

        internal bool DeleteToRecycleBin(DeleteTarget target)
        {
            try
            {
                if (!target.IsOriginalItem) return false;
                if (target.IsDirectory) return DeleteFolderToRecycleBinWithRetry(target);
                RecycleItem(target.FullPath, false);
                return IsPathAbsent(target.FullPath);
            }
            catch { return false; }
        }

        internal static bool IsPathAbsent(string path)
        {
            try { File.GetAttributes(path); return false; }
            catch (FileNotFoundException) { return true; }
            catch (DirectoryNotFoundException) { return true; }
            catch { return false; }
        }

        /// <summary>
        /// フォルダーをゴミ箱に移動します（リトライ機能付き）
        /// </summary>
        /// <param name="target">削除開始前に識別したフォルダー</param>
        /// <param name="retry">リトライ回数（デフォルト: 5回）</param>
        /// <returns>成功した場合はtrue、それ以外の場合はfalse</returns>
        private bool DeleteFolderToRecycleBinWithRetry(DeleteTarget target, int retry = 5)
        {
            for (int i = 0; i < retry; i++)
            {
                try
                {
                    // リトライの間に作られた同名フォルダーや、差し替わった親に操作を引き継がない。
                    if (!target.IsOriginalItem) return false;
                    RecycleItem(target.FullPath, true);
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
            if (string.IsNullOrEmpty(parentDirectory))
                return null;

            try
            {
                // 親ディレクトリが存在しない場合はエラー
                if (!Directory.Exists(parentDirectory))
                    return null;

                // フォルダー名が指定されていない場合はデフォルト名を使用
                if (string.IsNullOrWhiteSpace(folderName))
                {
                    folderName = GetUniqueFolderName(parentDirectory, LocalizationHelper.GetString("NewFolder", "新しいフォルダー"));
                }
                else
                {
                    // フォルダー名が無効な文字を含んでいる場合はエラー
                    if (!IsValidNewItemName(folderName))
                        return null;
                }

                // フォルダーパスを構築
                var folderPath = Path.Combine(parentDirectory, folderName);

                // 既に存在する場合は一意な名前を生成
                if (Directory.Exists(folderPath) || File.Exists(folderPath))
                {
                    folderPath = Path.Combine(parentDirectory, GetUniqueFolderName(parentDirectory, folderName));
                }

                // フォルダーを作成
                Directory.CreateDirectory(folderPath);

                return folderPath;
            }
            catch
            {
                return null;
            }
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
        private static bool IsValidNewItemName(string name)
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
            if (result is "Yes" or "YesToAll")
                return await Task.Run(() => source.Matches(sourcePath) && destination.Matches(destinationPath))
                    ? result : "No";
            return "No";
        }

        /// <summary>
        /// 上書き確認をUIスレッドで安全に実行します（DataGridの編集終了処理と競合しないように待機も含む）
        /// </summary>
        protected virtual async Task<string> ConfirmOverwriteAsync(string sourcePath, string destinationPath)
        {
            // UIスレッドが完全に解放されるまで待機（DataGridの編集終了処理を待つ）
            await Task.Delay(500);

            var dispatcher = Application.Current?.Dispatcher;
            if (dispatcher == null)
                return "No";

            try
            {
                if (dispatcher.CheckAccess())
                {
                    return await ShowOverwriteConfirmDialogAsync(sourcePath, destinationPath);
                }

                var op = dispatcher.InvokeAsync(
                    () => ShowOverwriteConfirmDialogAsync(sourcePath, destinationPath),
                    System.Windows.Threading.DispatcherPriority.SystemIdle);

                return await await op.Task;
            }
            catch
            {
                try
                {
                    return await ShowOverwriteConfirmDialogFallbackAsync(sourcePath, destinationPath);
                }
                catch
                {
                    return "No";
                }
            }
        }

        /// <summary>
        /// 上書き確認ダイアログを表示します
        /// </summary>
        private async Task<string> ShowOverwriteConfirmDialogAsync(string sourcePath, string destinationPath)
        {
            var mainWindow = Application.Current.MainWindow;
            if (mainWindow == null)
                return "No";

            // ContentDialogはDataGridの編集終了処理と競合するため、常にMessageBoxを使用
            // より安全で確実に動作する
            return await ShowOverwriteConfirmDialogFallbackAsync(sourcePath, destinationPath);
        }

        /// <summary>
        /// 上書き確認ダイアログを表示します（フォールバック版）
        /// </summary>
        private async Task<string> ShowOverwriteConfirmDialogFallbackAsync(string sourcePath, string destinationPath)
        {
            var mainWindow = Application.Current.MainWindow;
            if (mainWindow == null)
                return "No";

            var messageBox = new MessageBox
            {
                Title = LocalizationHelper.GetString("FileOverwriteConfirmTitle", "ファイルの上書き確認"),
                Content = string.Format(
                    LocalizationHelper.GetString("FileOverwriteConfirmMessageFallback", 
                        "同じ名前のファイルが既に存在します。\n\nコピー元: {0}\nコピー先: {1}\n\n上書きしますか？"),
                    sourcePath, destinationPath),
                Owner = mainWindow
            };
            OverwriteConfirmation.Configure(messageBox);
            var msgResult = await messageBox.ShowCenteredAsync();

            return OverwriteConfirmation.GetDecision(msgResult);
        }

        #endregion

    }
}

