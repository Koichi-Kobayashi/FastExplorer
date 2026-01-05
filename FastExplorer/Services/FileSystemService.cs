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
using MessageBoxResult = Wpf.Ui.Controls.MessageBoxResult;
using Microsoft.VisualBasic.FileIO;
using FileSystem = Microsoft.VisualBasic.FileIO.FileSystem;

namespace FastExplorer.Services
{
    /// <summary>
    /// ファイルシステム操作を提供するサービス
    /// </summary>
    public class FileSystemService
    {
        private ContentPresenter? _contentPresenter;
        private bool _applyToAll = false;
        
        /// <summary>
        /// ContentDialogを表示するためのContentPresenterを設定します
        /// </summary>
        public void SetContentPresenter(ContentPresenter contentPresenter)
        {
            _contentPresenter = contentPresenter;
        }
        #region ファイル・ディレクトリ取得

        /// <summary>
        /// 指定されたパスのディレクトリとファイルの一覧を取得します
        /// </summary>
        /// <param name="path">取得するパス</param>
        /// <returns>ディレクトリを先に、その後ファイルを名前順でソートしたアイテムのコレクション</returns>
        public IEnumerable<FileSystemItem> GetItems(string path)
        {
            if (!Directory.Exists(path))
                return Enumerable.Empty<FileSystemItem>();

            // リストの容量を事前に推定（平均的なディレクトリサイズを想定）
            // 実際の数がわからないため、初期容量を512に設定（必要に応じて拡張される）
            // 256から512に増やすことで、メモリ再割り当てをさらに削減（高速化）
            var items = new List<FileSystemItem>(512);

            try
            {
                // DirectoryInfoの作成を避けて、直接EnumerateFileSystemInfosを使用（高速化）
                // EnumerationOptionsを最適化：不要な属性取得をスキップ
                var options = new EnumerationOptions
                {
                    IgnoreInaccessible = true,
                    ReturnSpecialDirectories = false,
                    RecurseSubdirectories = false,
                    MatchType = MatchType.Simple,
                    MatchCasing = MatchCasing.CaseInsensitive
                };
                
                // DirectoryInfoの作成を避けて、直接EnumerateFileSystemInfosを使用（高速化）
                foreach (var info in new DirectoryInfo(path).EnumerateFileSystemInfos("*", options))
                {
                    try
                    {
                        var attributes = info.Attributes;
                        var isDirectory = (attributes & FileAttributes.Directory) == FileAttributes.Directory;
                        long size = 0;
                        
                        // 型チェックを最適化（パターンマッチングを使用して高速化）
                        if (!isDirectory && info is FileInfo fileInfo)
                        {
                            size = fileInfo.Length;
                        }
                        
                        // プロパティアクセスをキャッシュ（高速化）
                        var name = info.Name;
                        var fullPath = info.FullName;
                        // 拡張子の取得を最適化（isDirectoryがtrueの場合はstring.Emptyを直接使用）
                        var extension = isDirectory ? string.Empty : info.Extension;
                        var lastModified = info.LastWriteTime;
                        
                        items.Add(new FileSystemItem
                        {
                            Name = name,
                            FullPath = fullPath,
                            Extension = extension,
                            Size = size,
                            LastModified = lastModified,
                            IsDirectory = isDirectory,
                            Attributes = attributes
                        });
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
            catch (Exception)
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
                var parent = Directory.GetParent(path);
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
        /// ファイルまたはフォルダーを指定されたディレクトリに移動します
        /// </summary>
        /// <param name="sourcePath">移動元のパス</param>
        /// <param name="destinationDirectory">移動先のディレクトリパス</param>
        /// <returns>移動に成功した場合はtrue、それ以外の場合はfalse</returns>
        public bool MoveItem(string sourcePath, string destinationDirectory)
        {
            if (string.IsNullOrEmpty(sourcePath) || string.IsNullOrEmpty(destinationDirectory))
                return false;

            try
            {
                // 移動先のディレクトリが存在しない場合は作成
                if (!Directory.Exists(destinationDirectory))
                {
                    Directory.CreateDirectory(destinationDirectory);
                }

                // 移動先のパスを構築
                var fileName = Path.GetFileName(sourcePath);
                var destinationPath = Path.Combine(destinationDirectory, fileName);

                // 同じパスの場合は何もしない
                if (string.Equals(sourcePath, destinationPath, StringComparison.OrdinalIgnoreCase))
                    return false;

                // 移動先に既に同じ名前のファイル/フォルダーが存在する場合はエラー
                if (File.Exists(destinationPath) || Directory.Exists(destinationPath))
                    return false;

                // ファイルまたはディレクトリを移動
                if (File.Exists(sourcePath))
                {
                    File.Move(sourcePath, destinationPath);
                }
                else if (Directory.Exists(sourcePath))
                {
                    // 異なるドライブ間の移動の場合は、コピーしてから削除
                    var sourceRoot = Path.GetPathRoot(sourcePath);
                    var destinationRoot = Path.GetPathRoot(destinationPath);
                    
                    if (!string.IsNullOrEmpty(sourceRoot) && !string.IsNullOrEmpty(destinationRoot) &&
                        !sourceRoot.Equals(destinationRoot, StringComparison.OrdinalIgnoreCase))
                    {
                        // 異なるドライブ間の移動：コピーしてから削除
                        // 再帰的にディレクトリをコピー
                        CopyDirectoryRecursiveSync(sourcePath, destinationPath);
                        // コピー成功後、元のディレクトリを削除
                        Directory.Delete(sourcePath, recursive: true);
                    }
                    else
                    {
                        // 同じドライブ間の移動：通常の移動
                        Directory.Move(sourcePath, destinationPath);
                    }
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
        /// ディレクトリを再帰的にコピーします（同期版）
        /// </summary>
        /// <param name="sourceDir">コピー元のディレクトリパス</param>
        /// <param name="destinationDir">コピー先のディレクトリパス</param>
        private void CopyDirectoryRecursiveSync(string sourceDir, string destinationDir)
        {
            // コピー先ディレクトリを作成
            Directory.CreateDirectory(destinationDir);

            // ファイルをコピー
            foreach (var file in Directory.GetFiles(sourceDir))
            {
                var fileName = Path.GetFileName(file);
                var destFile = Path.Combine(destinationDir, fileName);
                File.Copy(file, destFile, overwrite: false);
            }

            // サブディレクトリを再帰的にコピー
            foreach (var dir in Directory.GetDirectories(sourceDir))
            {
                var dirName = Path.GetFileName(dir);
                var destDir = Path.Combine(destinationDir, dirName);
                CopyDirectoryRecursiveSync(dir, destDir);
            }
        }

        /// <summary>
        /// ファイルまたはフォルダーを指定されたディレクトリに移動します（非同期、上書き確認付き）
        /// </summary>
        /// <param name="sourcePath">移動元のパス</param>
        /// <param name="destinationDirectory">移動先のディレクトリパス</param>
        /// <returns>移動に成功した場合はtrue、それ以外の場合はfalse</returns>
        public async Task<bool> MoveItemAsync(string sourcePath, string destinationDirectory)
        {
            // 操作開始時に_applyToAllをリセット
            _applyToAll = false;
            
            if (string.IsNullOrEmpty(sourcePath) || string.IsNullOrEmpty(destinationDirectory))
                return false;

            try
            {
                // 移動先のディレクトリが存在しない場合は作成
                if (!Directory.Exists(destinationDirectory))
                {
                    Directory.CreateDirectory(destinationDirectory);
                }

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
                        await Application.Current.Dispatcher.InvokeAsync(async () =>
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
                            await messageBox.ShowDialogAsync();
                        });
                        
                        return false;
                    }
                }

                // ファイルまたはディレクトリを移動
                if (File.Exists(sourcePath))
                {
                    // ファイルの場合、移動先に同じ名前のファイルが存在する場合は上書き確認
                    if (File.Exists(destinationPath))
                    {
                        if (!_applyToAll)
                        {
                            // 上書き確認メッセージを表示（WPF-UIのContentDialogを使用）
                            var result = await await Application.Current.Dispatcher.InvokeAsync(async () =>
                            {
                                var mainWindow = Application.Current.MainWindow;
                                if (mainWindow == null)
                                    return "No";

                                // _contentPresenterが設定されている場合はそれを使用、なければMainWindowから取得
                                var contentPresenter = _contentPresenter;
                                if (contentPresenter == null)
                                {
                                    contentPresenter = mainWindow.FindName("RootContentDialog") as ContentPresenter;
                                }
                                
                                if (contentPresenter != null)
                                {
                                    try
                                    {
                                        if (!Application.Current.Dispatcher.CheckAccess() || contentPresenter.Parent == null)
                                            throw new InvalidOperationException();

                                        var dialogService = new ContentDialogService();
                                        dialogService.SetDialogHost(contentPresenter);

                                        var dialog = new ContentDialog
                                        {
                                            Title = LocalizationHelper.GetString("FileOverwriteConfirmTitle", "ファイルの上書き確認"),
                                            PrimaryButtonText = LocalizationHelper.GetString("Yes", "はい"),
                                            SecondaryButtonText = LocalizationHelper.GetString("No", "いいえ"),
                                            CloseButtonText = LocalizationHelper.GetString("YesToAll", "すべて『はい』"),
                                            DefaultButton = ContentDialogButton.Secondary,
                                            Content = new System.Windows.Controls.TextBlock
                                            {
                                                Text = string.Format(
                                                    LocalizationHelper.GetString("FileOverwriteConfirmMessage", "同じ名前のファイルが既に存在します。\n\nコピー元: {0}\nコピー先: {1}\n\n上書きしますか？"),
                                                    sourcePath, destinationPath),
                                                TextWrapping = System.Windows.TextWrapping.Wrap,
                                                Margin = new Thickness(10)
                                            }
                                        };

                                        var dialogResult = await dialogService.ShowAsync(dialog, System.Threading.CancellationToken.None);

                                        return dialogResult == ContentDialogResult.Primary ? "Yes" :
                                               dialogResult == ContentDialogResult.Secondary ? "No" : "YesToAll";
                                    }
                                    catch
                                    {
                                        // フォールバック: 標準のWPF MessageBoxを使用
                                    }
                                }

                                // フォールバック: WPF-UIのMessageBoxを使用
                                var messageBox = new MessageBox
                                {
                                    Title = LocalizationHelper.GetString("FileOverwriteConfirmTitle", "ファイルの上書き確認"),
                                    Content = string.Format(
                                        LocalizationHelper.GetString("FileOverwriteConfirmMessageFallback", 
                                            "同じ名前のファイルが既に存在します。\n\nコピー元: {0}\nコピー先: {1}\n\n上書きしますか？\n\n（すべて上書きする場合は「はい」を選択してください）"),
                                        sourcePath, destinationPath),
                                    PrimaryButtonText = LocalizationHelper.GetString("Yes", "はい"),
                                    CloseButtonText = LocalizationHelper.GetString("No", "いいえ"),
                                    Owner = mainWindow
                                };
                                var msgResult = await messageBox.ShowDialogAsync();

                                return msgResult == MessageBoxResult.Primary ? "Yes" : "No";
                            });

                            // ユーザーが「いいえ」を選択した場合は処理を中断
                            if (result == "No")
                            {
                                return false;
                            }

                            // 「すべて『はい』」が選択された場合は、以降の上書きを許可
                            if (result == "YesToAll")
                            {
                                _applyToAll = true;
                            }
                        }

                        // 既存のファイルを削除してから移動
                        try
                        {
                            File.Delete(destinationPath);
                        }
                        catch
                        {
                            // 削除に失敗した場合は処理を中断
                            return false;
                        }
                    }
                    
                    File.Move(sourcePath, destinationPath);
                }
                else if (Directory.Exists(sourcePath))
                {
                    // フォルダーの場合
                    if (Directory.Exists(destinationPath))
                    {
                        // 移動先にフォルダーが存在する場合、Windows標準の動作に従って既存のフォルダーを削除せずに中身を統合（マージ）
                        // Windowsの標準動作では、フォルダーが存在する場合でも確認ダイアログを表示せずに自動的にマージする
                        // フォルダー内のファイルで同じ名前のものがある場合のみ、各ファイルについて確認ダイアログを表示する
                        // 再帰的にフォルダーを移動（マージ）する
                        await MoveDirectoryRecursiveAsync(sourcePath, destinationPath, sourcePath);
                    }
                    else
                    {
                        // 移動先にフォルダーが存在しない場合、通常の移動処理を行う
                        // 異なるドライブ間の移動の場合は、コピーしてから削除
                        var sourceRoot = Path.GetPathRoot(sourcePath);
                        var destinationRoot = Path.GetPathRoot(destinationPath);
                        
                        if (!string.IsNullOrEmpty(sourceRoot) && !string.IsNullOrEmpty(destinationRoot) &&
                            !sourceRoot.Equals(destinationRoot, StringComparison.OrdinalIgnoreCase))
                        {
                            // 異なるドライブ間の移動：再帰的に移動してから削除
                            await MoveDirectoryRecursiveAsync(sourcePath, destinationPath, sourcePath);
                        }
                        else
                        {
                            // 同じドライブ間の移動：通常の移動
                            Directory.Move(sourcePath, destinationPath);
                        }
                    }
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
        /// ファイルまたはフォルダーを指定されたディレクトリにコピーします
        /// </summary>
        /// <param name="sourcePath">コピー元のパス</param>
        /// <param name="destinationDirectory">コピー先のディレクトリパス</param>
        /// <param name="overwrite">既存のファイル/フォルダーを上書きするかどうか</param>
        /// <returns>コピーに成功した場合はtrue、それ以外の場合はfalse</returns>
        public async Task<bool> CopyItemAsync(string sourcePath, string destinationDirectory, bool overwrite = false)
        {
            // 操作開始時に_applyToAllをリセット
            _applyToAll = false;
            
            if (string.IsNullOrEmpty(sourcePath) || string.IsNullOrEmpty(destinationDirectory))
                return false;

            try
            {
                // コピー先のディレクトリが存在しない場合は作成
                if (!Directory.Exists(destinationDirectory))
                {
                    Directory.CreateDirectory(destinationDirectory);
                }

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
                        await Application.Current.Dispatcher.InvokeAsync(async () =>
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
                            await messageBox.ShowDialogAsync();
                        });
                        
                        return false;
                    }
                }

                // ファイルまたはディレクトリをコピー
                if (File.Exists(sourcePath))
                {
                    // ファイルの場合、既に存在する場合は上書き確認
                    if (File.Exists(destinationPath))
                    {
                        if (!overwrite)
                        {
                            // 上書き確認メッセージを表示（WPF-UIのContentDialogを使用）
                            var result = await await Application.Current.Dispatcher.InvokeAsync(async () =>
                            {
                                var mainWindow = Application.Current.MainWindow;
                                if (mainWindow == null)
                                    return "No";

                                // _contentPresenterが設定されている場合はそれを使用、なければMainWindowから取得
                                var contentPresenter = _contentPresenter;
                                if (contentPresenter == null)
                                {
                                    contentPresenter = mainWindow.FindName("RootContentDialog") as ContentPresenter;
                                }
                                
                                if (contentPresenter != null)
                                {
                                    try
                                    {
                                        if (!Application.Current.Dispatcher.CheckAccess() || contentPresenter.Parent == null)
                                            throw new InvalidOperationException();

                                        var dialogService = new ContentDialogService();
                                        dialogService.SetDialogHost(contentPresenter);

                                        var dialog = new ContentDialog
                                        {
                                            Title = LocalizationHelper.GetString("FileOverwriteConfirmTitle", "ファイルの上書き確認"),
                                            PrimaryButtonText = LocalizationHelper.GetString("Yes", "はい"),
                                            SecondaryButtonText = LocalizationHelper.GetString("No", "いいえ"),
                                            CloseButtonText = LocalizationHelper.GetString("YesToAll", "すべて『はい』"),
                                            DefaultButton = ContentDialogButton.Secondary,
                                            Content = new System.Windows.Controls.TextBlock
                                            {
                                                Text = string.Format(
                                                    LocalizationHelper.GetString("FileOverwriteConfirmMessage", "同じ名前のファイルが既に存在します。\n\nコピー元: {0}\nコピー先: {1}\n\n上書きしますか？"),
                                                    sourcePath, destinationPath),
                                                TextWrapping = System.Windows.TextWrapping.Wrap,
                                                Margin = new Thickness(10)
                                            }
                                        };

                                        var dialogResult = await dialogService.ShowAsync(dialog, System.Threading.CancellationToken.None);

                                        return dialogResult == ContentDialogResult.Primary ? "Yes" :
                                               dialogResult == ContentDialogResult.Secondary ? "No" : "YesToAll";
                                    }
                                    catch
                                    {
                                        // フォールバック: 標準のWPF MessageBoxを使用
                                    }
                                }

                                // フォールバック: WPF-UIのMessageBoxを使用
                                var messageBox = new MessageBox
                                {
                                    Title = LocalizationHelper.GetString("FileOverwriteConfirmTitle", "ファイルの上書き確認"),
                                    Content = string.Format(
                                        LocalizationHelper.GetString("FileOverwriteConfirmMessageFallback", 
                                            "同じ名前のファイルが既に存在します。\n\nコピー元: {0}\nコピー先: {1}\n\n上書きしますか？\n\n（すべて上書きする場合は「はい」を選択してください）"),
                                        sourcePath, destinationPath),
                                    PrimaryButtonText = LocalizationHelper.GetString("Yes", "はい"),
                                    CloseButtonText = LocalizationHelper.GetString("No", "いいえ"),
                                    Owner = mainWindow
                                };
                                var msgResult = await messageBox.ShowDialogAsync();

                                return msgResult == MessageBoxResult.Primary ? "Yes" : "No";
                            });

                            // ユーザーが「いいえ」を選択した場合は処理を中断
                            if (result == "No")
                            {
                                return false;
                            }

                            // 「すべて『はい』」が選択された場合は、以降の上書きを許可
                            if (result == "YesToAll")
                            {
                                _applyToAll = true;
                            }
                        }
                        
                        // 上書きする場合は既存のファイルを削除
                        if (overwrite || _applyToAll)
                        {
                            File.Delete(destinationPath);
                        }
                    }
                    
                    File.Copy(sourcePath, destinationPath, overwrite: true);
                }
                else if (Directory.Exists(sourcePath))
                {
                    // フォルダーの場合、OS標準の動作に従って既存のフォルダーを削除せずに中身を統合（マージ）
                    // Windowsの標準動作では、フォルダーが存在する場合でも確認ダイアログを表示せずに自動的にマージする
                    // フォルダー内のファイルで同じ名前のものがある場合のみ、各ファイルについて確認ダイアログを表示する
                    // 元のコピー元ディレクトリを保持して無限ループを防止
                    await CopyDirectoryRecursiveAsync(sourcePath, destinationPath, sourcePath, overwrite || _applyToAll);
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
        private async Task CopyDirectoryRecursiveAsync(string sourceDir, string destinationDir, string originalSourceDir, bool overwrite = false)
        {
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
            
            // コピー先ディレクトリを作成
            Directory.CreateDirectory(destinationDir);

            // ファイルをコピー
            foreach (var file in Directory.GetFiles(sourceDir))
            {
                var fileName = Path.GetFileName(file);
                var destFile = Path.Combine(destinationDir, fileName);
                
                if (File.Exists(destFile))
                {
                    bool shouldOverwrite = _applyToAll;
                    
                    if (!_applyToAll)
                    {
                        var result = await await Application.Current.Dispatcher.InvokeAsync(async () =>
                        {
                            var mainWindow = Application.Current.MainWindow;
                            if (mainWindow == null)
                                return "No";
                            
                            if (_contentPresenter != null)
                            {
                                try
                                {
                                    if (!Application.Current.Dispatcher.CheckAccess() || _contentPresenter.Parent == null)
                                        throw new InvalidOperationException();
                                    
                                    var dialogService = new ContentDialogService();
                                    dialogService.SetDialogHost(_contentPresenter);
                                    
                                    var dialog = new ContentDialog
                                    {
                                        Title = LocalizationHelper.GetString("FileOverwriteConfirmTitle", "ファイルの上書き確認"),
                                        PrimaryButtonText = LocalizationHelper.GetString("Yes", "はい"),
                                        SecondaryButtonText = LocalizationHelper.GetString("No", "いいえ"),
                                        CloseButtonText = LocalizationHelper.GetString("YesToAll", "すべて『はい』"),
                                        DefaultButton = ContentDialogButton.Secondary,
                                        Content = new System.Windows.Controls.TextBlock
                                        {
                                            Text = string.Format(
                                                LocalizationHelper.GetString("FileOverwriteConfirmMessage", "同じ名前のファイルが既に存在します。\n\nコピー元: {0}\nコピー先: {1}\n\n上書きしますか？"),
                                                file, destFile),
                                            TextWrapping = System.Windows.TextWrapping.Wrap,
                                            Margin = new Thickness(10)
                                        }
                                    };
                                    
                                    var dialogResult = await dialogService.ShowAsync(dialog, System.Threading.CancellationToken.None);
                                    
                                    return dialogResult == ContentDialogResult.Primary ? "Yes" :
                                           dialogResult == ContentDialogResult.Secondary ? "No" : "YesToAll";
                                }
                                catch
                                {
                                    // フォールバック: 標準のWPF MessageBoxを使用
                                }
                            }
                            
                            var messageBox = new MessageBox
                            {
                                Title = LocalizationHelper.GetString("FileOverwriteConfirmTitle", "ファイルの上書き確認"),
                                Content = string.Format(
                                    LocalizationHelper.GetString("FileOverwriteConfirmMessageFallback", "同じ名前のファイルが既に存在します。\n\nコピー元: {0}\nコピー先: {1}\n\n上書きしますか？\n\n（すべて上書きする場合は「はい」を選択してください）"),
                                    file, destFile),
                                PrimaryButtonText = LocalizationHelper.GetString("Yes", "はい"),
                                CloseButtonText = LocalizationHelper.GetString("No", "いいえ"),
                                Owner = mainWindow
                            };
                            var msgResult = await messageBox.ShowDialogAsync();
                            
                            return msgResult == MessageBoxResult.Primary ? "Yes" : "No";
                        });
                        
                        if (result == "Yes")
                        {
                            shouldOverwrite = true;
                        }
                        else if (result == "YesToAll")
                        {
                            shouldOverwrite = true;
                            _applyToAll = true;
                        }
                        else if (result == "No")
                        {
                            continue;
                        }
                    }
                    
                    if (shouldOverwrite)
                    {
                        File.Copy(file, destFile, overwrite: true);
                    }
                }
                else
                {
                    File.Copy(file, destFile, overwrite: false);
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
                
                // 再帰呼び出しでも_applyToAllの状態を考慮してoverwriteパラメータを渡す
                // _applyToAllがtrueの場合は、サブディレクトリ内のファイルに対しても確認をスキップ
                await CopyDirectoryRecursiveAsync(dir, destDir, originalSourceDir, overwrite || _applyToAll);
            }
        }

        /// <summary>
        /// ディレクトリを再帰的に移動します（フォルダーマージ対応）
        /// </summary>
        /// <param name="sourceDir">移動元のディレクトリパス</param>
        /// <param name="destinationDir">移動先のディレクトリパス</param>
        /// <param name="originalSourceDir">元の移動元ディレクトリパス（無限ループ防止用）</param>
        private async Task MoveDirectoryRecursiveAsync(string sourceDir, string destinationDir, string originalSourceDir)
        {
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
                    bool shouldOverwrite = _applyToAll;
                    
                    if (!_applyToAll)
                    {
                        var result = await await Application.Current.Dispatcher.InvokeAsync(async () =>
                        {
                            var mainWindow = Application.Current.MainWindow;
                            if (mainWindow == null)
                                return "No";
                            
                            if (_contentPresenter != null)
                            {
                                try
                                {
                                    if (!Application.Current.Dispatcher.CheckAccess() || _contentPresenter.Parent == null)
                                        throw new InvalidOperationException();
                                    
                                    var dialogService = new ContentDialogService();
                                    dialogService.SetDialogHost(_contentPresenter);
                                    
                                    var dialog = new ContentDialog
                                    {
                                        Title = LocalizationHelper.GetString("FileOverwriteConfirmTitle", "ファイルの上書き確認"),
                                        PrimaryButtonText = LocalizationHelper.GetString("Yes", "はい"),
                                        SecondaryButtonText = LocalizationHelper.GetString("No", "いいえ"),
                                        CloseButtonText = LocalizationHelper.GetString("YesToAll", "すべて『はい』"),
                                        DefaultButton = ContentDialogButton.Secondary,
                                        Content = new System.Windows.Controls.TextBlock
                                        {
                                            Text = string.Format(
                                                LocalizationHelper.GetString("FileOverwriteConfirmMessage", "同じ名前のファイルが既に存在します。\n\nコピー元: {0}\nコピー先: {1}\n\n上書きしますか？"),
                                                file, destFile),
                                            TextWrapping = System.Windows.TextWrapping.Wrap,
                                            Margin = new Thickness(10)
                                        }
                                    };
                                    
                                    var dialogResult = await dialogService.ShowAsync(dialog, System.Threading.CancellationToken.None);
                                    
                                    return dialogResult == ContentDialogResult.Primary ? "Yes" :
                                           dialogResult == ContentDialogResult.Secondary ? "No" : "YesToAll";
                                }
                                catch
                                {
                                    // フォールバック
                                }
                            }
                            
                            var messageBox = new MessageBox
                            {
                                Title = LocalizationHelper.GetString("FileOverwriteConfirmTitle", "ファイルの上書き確認"),
                                Content = string.Format(
                                    LocalizationHelper.GetString("FileOverwriteConfirmMessageFallback", "同じ名前のファイルが既に存在します。\n\nコピー元: {0}\nコピー先: {1}\n\n上書きしますか？\n\n（すべて上書きする場合は「はい」を選択してください）"),
                                    file, destFile),
                                PrimaryButtonText = LocalizationHelper.GetString("Yes", "はい"),
                                CloseButtonText = LocalizationHelper.GetString("No", "いいえ"),
                                Owner = mainWindow
                            };
                            var msgResult = await messageBox.ShowDialogAsync();
                            
                            return msgResult == MessageBoxResult.Primary ? "Yes" : "No";
                        });
                        
                        if (result == "Yes")
                        {
                            shouldOverwrite = true;
                        }
                        else if (result == "YesToAll")
                        {
                            shouldOverwrite = true;
                            _applyToAll = true;
                        }
                        else if (result == "No")
                        {
                            continue;
                        }
                    }
                    
                    if (shouldOverwrite)
                    {
                        File.Delete(destFile);
                        File.Move(file, destFile);
                    }
                }
                else
                {
                    File.Move(file, destFile);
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
                
                await MoveDirectoryRecursiveAsync(dir, destDir, originalSourceDir);
            }

            // すべてのファイルとフォルダーを移動した後、元のディレクトリを削除（空でない場合は削除できない）
            try
            {
                if (Directory.GetFiles(sourceDir).Length == 0 && Directory.GetDirectories(sourceDir).Length == 0)
                {
                    Directory.Delete(sourceDir);
                }
            }
            catch
            {
                // 削除に失敗した場合は無視（すでに移動済みのファイルがあるため）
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
            if (string.IsNullOrEmpty(oldPath) || string.IsNullOrEmpty(newName))
                return false;

            try
            {
                // 新しい名前が無効な文字を含んでいる場合はエラー
                if (newName.IndexOfAny(Path.GetInvalidFileNameChars()) >= 0)
                    return false;

                // 親ディレクトリのパスを取得
                var parentDirectory = Path.GetDirectoryName(oldPath);
                if (string.IsNullOrEmpty(parentDirectory))
                    return false;

                // 新しいパスを構築
                var newPath = Path.Combine(parentDirectory, newName);

                // 同じパスの場合は何もしない
                if (string.Equals(oldPath, newPath, StringComparison.OrdinalIgnoreCase))
                    return false;

                // 移動先に既に同じ名前のファイル/フォルダーが存在する場合はエラー
                if (File.Exists(newPath) || Directory.Exists(newPath))
                    return false;

                // ファイルまたはディレクトリをリネーム
                if (File.Exists(oldPath))
                {
                    File.Move(oldPath, newPath);
                }
                else if (Directory.Exists(oldPath))
                {
                    Directory.Move(oldPath, newPath);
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
                // Microsoft.VisualBasic.FileIO.FileSystemを使用してゴミ箱に移動
                if (File.Exists(path))
                {
                    FileSystem.DeleteFile(
                        path,
                        UIOption.OnlyErrorDialogs,
                        RecycleOption.SendToRecycleBin);
                    return true;
                }
                else if (Directory.Exists(path))
                {
                    // フォルダーをゴミ箱に移動（リトライ機能付き）
                    return DeleteFolderToRecycleBinWithRetry(path);
                }
                else
                {
                    return false;
                }
            }
            catch (Exception ex)
            {
                // エラーの詳細をログに記録
                System.Diagnostics.Debug.WriteLine($"DeleteToRecycleBinエラー: {ex.Message}, パス: {path}");
                return false;
            }
        }

        /// <summary>
        /// フォルダーをゴミ箱に移動します（リトライ機能付き）
        /// </summary>
        /// <param name="folderPath">削除するフォルダーのパス</param>
        /// <param name="retry">リトライ回数（デフォルト: 5回）</param>
        /// <returns>成功した場合はtrue、それ以外の場合はfalse</returns>
        private bool DeleteFolderToRecycleBinWithRetry(string folderPath, int retry = 5)
        {
            for (int i = 0; i < retry; i++)
            {
                try
                {
                    if (!Directory.Exists(folderPath))
                        return true;

                    FileSystem.DeleteDirectory(
                        folderPath,
                        UIOption.OnlyErrorDialogs,
                        RecycleOption.SendToRecycleBin);

                    return true;
                }
                catch (IOException ex) when ((uint)ex.HResult == 0x80070091) // Directory not empty
                {
                    // リトライ前に待機（80ms, 160ms, 240ms...）
                    Thread.Sleep(80 * (i + 1));
                    continue;
                }
                catch (Exception ex)
                {
                    // その他のエラーの場合はログに記録して失敗を返す
                    System.Diagnostics.Debug.WriteLine($"DeleteFolderToRecycleBinWithRetryエラー: {ex.Message}, パス: {folderPath}, リトライ: {i + 1}/{retry}");
                    if (i == retry - 1)
                    {
                        // 最後までダメなら、残骸調査用に "今残ってるもの" をログに出す
                        try
                        {
                            var remains = Directory.EnumerateFileSystemEntries(folderPath, "*", System.IO.SearchOption.AllDirectories).Take(50).ToList();
                            System.Diagnostics.Debug.WriteLine($"Delete failed (0x80070091). Remains example: {string.Join(", ", remains)}");
                        }
                        catch
                        {
                            // 残骸の列挙に失敗した場合は無視
                        }
                    }
                    return false;
                }
            }

            // 最後までダメなら、残骸調査用に "今残ってるもの" をログに出す
            try
            {
                if (Directory.Exists(folderPath))
                {
                    var remains = Directory.EnumerateFileSystemEntries(folderPath, "*", System.IO.SearchOption.AllDirectories).Take(50).ToList();
                    System.Diagnostics.Debug.WriteLine($"Delete failed (0x80070091) after {retry} retries. Remains example: {string.Join(", ", remains)}");
                }
            }
            catch
            {
                // 残骸の列挙に失敗した場合は無視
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
                    if (folderName.IndexOfAny(Path.GetInvalidFileNameChars()) >= 0)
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
                    if (fileName.IndexOfAny(Path.GetInvalidFileNameChars()) >= 0)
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
                File.Create(filePath).Dispose();

                return filePath;
            }
            catch
            {
                return null;
            }
        }

        /// <summary>
        /// 一意なフォルダー名を生成します
        /// </summary>
        /// <param name="parentDirectory">親ディレクトリのパス</param>
        /// <param name="baseName">ベース名</param>
        /// <returns>一意なフォルダー名</returns>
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

    }
}

