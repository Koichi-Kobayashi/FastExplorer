using System.IO;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Threading;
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
            // 実際の数がわからないため、初期容量を256に設定（必要に応じて拡張される）
            // 32から256に増やすことで、メモリ再割り当てを削減（高速化）
            var items = new List<FileSystemItem>(256);

            try
            {
                var dirInfo = new DirectoryInfo(path);
                
                // EnumerateFileSystemInfosを使用してディレクトリとファイルを一度に取得
                // これにより、GetDirectories()とGetFiles()を別々に呼び出すよりも高速
                foreach (var info in dirInfo.EnumerateFileSystemInfos("*", new EnumerationOptions
                {
                    IgnoreInaccessible = true,
                    ReturnSpecialDirectories = false
                }))
                {
                    try
                    {
                        var isDirectory = (info.Attributes & FileAttributes.Directory) == FileAttributes.Directory;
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
                        var attributes = info.Attributes;
                        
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

            // ソートを最適化：Array.Sortを使用してメモリ割り当てを削減
            // 比較関数を最適化：ディレクトリの比較を高速化（boolの比較を直接行う）
            items.Sort((x, y) =>
            {
                // ディレクトリを先に（boolの比較を直接行うことで高速化）
                if (x.IsDirectory != y.IsDirectory)
                {
                    return y.IsDirectory ? 1 : -1;
                }
                
                // 名前でソート（大文字小文字を区別しない）
                // ReadOnlySpan<char>を使用してメモリ割り当てを削減
                var xNameSpan = x.Name.AsSpan();
                var yNameSpan = y.Name.AsSpan();
                return xNameSpan.CompareTo(yNameSpan, StringComparison.OrdinalIgnoreCase);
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

                // 既に存在する場合の処理
                if (!overwrite && (File.Exists(destinationPath) || Directory.Exists(destinationPath)))
                    return false;

                // ファイルまたはディレクトリをコピー
                if (File.Exists(sourcePath))
                {
                    File.Copy(sourcePath, destinationPath, overwrite: overwrite);
                }
                else if (Directory.Exists(sourcePath))
                {
                    // フォルダーの場合は、既存のフォルダーを削除せずに中身を統合（マージ）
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
        /// <param name="applyToAll">すべてのファイルに適用するかどうか（参照渡し）</param>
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
                    // 既存のファイルがある場合、常に上書きするか確認
                    bool shouldOverwrite = _applyToAll;
                    
#if DEBUG
                    System.Diagnostics.Debug.WriteLine($"CopyDirectoryRecursive: File exists - {destFile}, applyToAll: {_applyToAll}");
#endif
                    
                    if (!_applyToAll)
                    {
#if DEBUG
                        System.Diagnostics.Debug.WriteLine($"CopyDirectoryRecursive: Showing dialog for {file}");
#endif
                        
                        // UIスレッドで実行する必要がある
                        // InvokeAsyncにasyncラムダを渡すとTask<Task<string>>が返されるため、awaitを2回行う
                        var result = await await Application.Current.Dispatcher.InvokeAsync(async () =>
                        {
                            var mainWindow = Application.Current.MainWindow;
                            if (mainWindow == null)
                            {
#if DEBUG
                                System.Diagnostics.Debug.WriteLine("CopyDirectoryRecursive: MainWindow is null");
#endif
                                return "No"; // メインウィンドウがない場合はスキップ
                            }
                            
                            // WPFUIのContentDialogを使用
                            if (_contentPresenter != null)
                            {
                                try
                                {
                                    // UIスレッドで実行されていることを確認
                                    if (!Application.Current.Dispatcher.CheckAccess())
                                    {
                                        throw new InvalidOperationException("Must be called on UI thread");
                                    }
                                    
                                    // ContentPresenterが有効か確認
                                    if (_contentPresenter.Parent == null)
                                    {
                                        throw new InvalidOperationException("ContentPresenter is not in visual tree");
                                    }
                                    
                                    var dialogService = new ContentDialogService();
                                    dialogService.SetDialogHost(_contentPresenter);
                                    
                                    var dialog = new ContentDialog
                                    {
                                        Title = "ファイルの上書き確認",
                                        PrimaryButtonText = "はい",
                                        SecondaryButtonText = "いいえ",
                                        CloseButtonText = "すべて『はい』"
                                    };
                                    
                                    // ContentにTextBlockを設定
                                    var contentText = new System.Windows.Controls.TextBlock
                                    {
                                        Text = $"同じ名前のファイルが既に存在します。\n\n" +
                                               $"コピー元: {file}\n" +
                                               $"コピー先: {destFile}\n\n" +
                                               $"上書きしますか？",
                                        TextWrapping = System.Windows.TextWrapping.Wrap,
                                        Margin = new Thickness(10)
                                    };
                                    dialog.Content = contentText;
                                    
#if DEBUG
                                    System.Diagnostics.Debug.WriteLine("CopyDirectoryRecursive: Showing ContentDialog");
#endif
                                    
                                    // ShowAsyncを非同期に実行
                                    var dialogResult = await dialogService.ShowAsync(dialog, System.Threading.CancellationToken.None);
                                    
#if DEBUG
                                    System.Diagnostics.Debug.WriteLine($"CopyDirectoryRecursive: Dialog result: {dialogResult}");
#endif
                                    
                                    if (dialogResult == ContentDialogResult.Primary)
                                    {
                                        return "Yes";
                                    }
                                    else if (dialogResult == ContentDialogResult.Secondary)
                                    {
                                        return "No";
                                    }
                                    else
                                    {
                                        return "YesToAll";
                                    }
                                }
                                catch (Exception ex)
                                {
#if DEBUG
                                    System.Diagnostics.Debug.WriteLine($"CopyDirectoryRecursive: Error showing ContentDialog: {ex.GetType().Name}: {ex.Message}");
                                    System.Diagnostics.Debug.WriteLine($"CopyDirectoryRecursive: Stack trace: {ex.StackTrace}");
                                    if (ex.InnerException != null)
                                    {
                                        System.Diagnostics.Debug.WriteLine($"CopyDirectoryRecursive: Inner exception: {ex.InnerException.GetType().Name}: {ex.InnerException.Message}");
                                    }
#endif
                                    // フォールバック: 標準のWPF MessageBoxを使用
                                    // 例外が発生した場合は、フォールバック処理に進む
                                }
                            }
                            
                            // フォールバック: 標準のWPF MessageBoxを使用
                            // 注: WPFUIのContentDialogはContentPresenterが必要なため、ここでは標準のMessageBoxを使用
                            var message = $"同じ名前のファイルが既に存在します。\n\n" +
                                         $"コピー元: {file}\n" +
                                         $"コピー先: {destFile}\n\n" +
                                         $"上書きしますか？\n\n" +
                                         $"（すべて上書きする場合は「はい」を選択してください）";
                            
                            var msgResult = System.Windows.MessageBox.Show(
                                mainWindow,
                                message,
                                "ファイルの上書き確認",
                                System.Windows.MessageBoxButton.YesNo,
                                System.Windows.MessageBoxImage.Question);
                            
                            // 標準のMessageBoxには「すべて『はい』」オプションがないため、「はい」を選択した場合は上書き
                            return msgResult == System.Windows.MessageBoxResult.Yes ? "Yes" : "No";
                        });
                        
                        if (result == "Yes")
                        {
                            shouldOverwrite = true;
                        }
                        else if (result == "YesToAll")
                        {
                            shouldOverwrite = true;
                            _applyToAll = true; // 以降は確認なしで上書き
                        }
                        else if (result == "No")
                        {
                            continue; // スキップ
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
                    folderName = GetUniqueFolderName(parentDirectory, "新しいフォルダー");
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
                    fileName = GetUniqueFileName(parentDirectory, "新しいテキスト ドキュメント", ".txt");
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

