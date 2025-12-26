using System.IO;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Threading;
using FastExplorer.Helpers;
using FastExplorer.Models;
using Wpf.Ui;
using Wpf.Ui.Controls;
using Wpf.Ui.Appearance;
using MessageBox = Wpf.Ui.Controls.MessageBox;
using MessageBoxResult = Wpf.Ui.Controls.MessageBoxResult;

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
                    Directory.Move(sourcePath, destinationPath);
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
        /// ファイルまたはフォルダーを指定されたディレクトリに移動します（非同期、上書き確認付き）
        /// </summary>
        /// <param name="sourcePath">移動元のパス</param>
        /// <param name="destinationDirectory">移動先のディレクトリパス</param>
        /// <returns>移動に成功した場合はtrue、それ以外の場合はfalse</returns>
        public async Task<bool> MoveItemAsync(string sourcePath, string destinationDirectory)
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

                // 移動先に同じ名前のファイル/フォルダーが既に存在する場合は上書き確認
                if (File.Exists(destinationPath) || Directory.Exists(destinationPath))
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

                        // フォールバック: 標準のWPF MessageBoxを使用
                        var msgResult = System.Windows.MessageBox.Show(
                            mainWindow,
                            string.Format(
                                LocalizationHelper.GetString("FileOverwriteConfirmMessageFallback", 
                                    "同じ名前のファイルが既に存在します。\n\nコピー元: {0}\nコピー先: {1}\n\n上書きしますか？\n\n（すべて上書きする場合は「はい」を選択してください）"),
                                sourcePath, destinationPath),
                            LocalizationHelper.GetString("FileOverwriteConfirmTitle", "ファイルの上書き確認"),
                            System.Windows.MessageBoxButton.YesNo,
                            System.Windows.MessageBoxImage.Question);

                        return msgResult == System.Windows.MessageBoxResult.Yes ? "Yes" : "No";
                    });

                    // ユーザーが「いいえ」を選択した場合は処理を中断
                    if (result == "No")
                    {
                        return false;
                    }

                    // 既存のファイル/フォルダーを削除
                    try
                    {
                        if (File.Exists(destinationPath))
                        {
                            File.Delete(destinationPath);
                        }
                        else if (Directory.Exists(destinationPath))
                        {
                            Directory.Delete(destinationPath, recursive: true);
                        }
                    }
                    catch
                    {
                        // 削除に失敗した場合は処理を中断
                        return false;
                    }
                }

                // ファイルまたはディレクトリを移動
                if (File.Exists(sourcePath))
                {
                    File.Move(sourcePath, destinationPath);
                }
                else if (Directory.Exists(sourcePath))
                {
                    Directory.Move(sourcePath, destinationPath);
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

                // ファイルまたはディレクトリをコピー
                if (File.Exists(sourcePath))
                {
                    // ファイルの場合、既に存在する場合は上書きフラグをチェック
                    if (!overwrite && File.Exists(destinationPath))
                        return false;
                    
                    File.Copy(sourcePath, destinationPath, overwrite: overwrite);
                }
                else if (Directory.Exists(sourcePath))
                {
                    // フォルダーの場合は、既存のフォルダーを削除せずに中身を統合（マージ）
                    // 既存のフォルダーがあっても、マージ処理を実行する
                    _applyToAll = false;
                    await CopyDirectoryRecursiveAsync(sourcePath, destinationPath, overwrite);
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
        /// <param name="overwrite">既存のファイル/フォルダーを上書きするかどうか</param>
        private async Task CopyDirectoryRecursiveAsync(string sourceDir, string destinationDir, bool overwrite = false)
        {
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
                            
                            var msgResult = System.Windows.MessageBox.Show(
                                mainWindow,
                                string.Format(
                                    LocalizationHelper.GetString("FileOverwriteConfirmMessageFallback", "同じ名前のファイルが既に存在します。\n\nコピー元: {0}\nコピー先: {1}\n\n上書きしますか？\n\n（すべて上書きする場合は「はい」を選択してください）"),
                                    file, destFile),
                                LocalizationHelper.GetString("FileOverwriteConfirmTitle", "ファイルの上書き確認"),
                                System.Windows.MessageBoxButton.YesNo,
                                System.Windows.MessageBoxImage.Question);
                            
                            return msgResult == System.Windows.MessageBoxResult.Yes ? "Yes" : "No";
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
                await CopyDirectoryRecursiveAsync(dir, destDir, overwrite);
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
                    Microsoft.VisualBasic.FileIO.FileSystem.DeleteFile(
                        path,
                        Microsoft.VisualBasic.FileIO.UIOption.OnlyErrorDialogs,
                        Microsoft.VisualBasic.FileIO.RecycleOption.SendToRecycleBin);
                }
                else if (Directory.Exists(path))
                {
                    Microsoft.VisualBasic.FileIO.FileSystem.DeleteDirectory(
                        path,
                        Microsoft.VisualBasic.FileIO.UIOption.OnlyErrorDialogs,
                        Microsoft.VisualBasic.FileIO.RecycleOption.SendToRecycleBin);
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

