using System.IO;

namespace FastExplorer.Models
{
    /// <summary>
    /// ファイル/フォルダーのコピー操作を表すクラス
    /// </summary>
    public sealed class CopyOperation : IUndoableOperation
    {
        private readonly string _sourcePath;
        private readonly string _destinationPath;
        private readonly bool _isDirectory;

        /// <summary>
        /// 操作の説明
        /// </summary>
        public string Description => $"コピー: {Path.GetFileName(_sourcePath)}";

        /// <summary>
        /// <see cref="CopyOperation"/>クラスの新しいインスタンスを初期化します
        /// </summary>
        /// <param name="sourcePath">コピー元のパス</param>
        /// <param name="destinationPath">コピー先のパス</param>
        /// <param name="isDirectory">ディレクトリかどうか</param>
        public CopyOperation(string sourcePath, string destinationPath, bool isDirectory)
        {
            _sourcePath = sourcePath;
            _destinationPath = destinationPath;
            _isDirectory = isDirectory;
        }

        /// <summary>
        /// 操作をUndoします（コピー先を削除）
        /// </summary>
        /// <returns>Undoに成功した場合はtrue、それ以外の場合はfalse</returns>
        public bool Undo()
        {
            try
            {
                if (!File.Exists(_destinationPath) && !Directory.Exists(_destinationPath))
                    return false;

                if (_isDirectory)
                {
                    Directory.Delete(_destinationPath, recursive: true);
                }
                else
                {
                    File.Delete(_destinationPath);
                }

                return true;
            }
            catch
            {
                return false;
            }
        }

        /// <summary>
        /// 操作をRedoします（再度コピー）
        /// </summary>
        /// <returns>Redoに成功した場合はtrue、それ以外の場合はfalse</returns>
        public bool Redo()
        {
            try
            {
                if (!File.Exists(_sourcePath) && !Directory.Exists(_sourcePath))
                    return false;

                if (File.Exists(_destinationPath) || Directory.Exists(_destinationPath))
                    return false;

                if (_isDirectory)
                {
                    CopyDirectoryRecursive(_sourcePath, _destinationPath);
                }
                else
                {
                    File.Copy(_sourcePath, _destinationPath, overwrite: false);
                }

                return true;
            }
            catch
            {
                return false;
            }
        }

        private static void CopyDirectoryRecursive(string sourceDir, string destinationDir)
        {
            Directory.CreateDirectory(destinationDir);

            foreach (var file in Directory.GetFiles(sourceDir))
            {
                var fileName = Path.GetFileName(file);
                var destFile = Path.Combine(destinationDir, fileName);
                File.Copy(file, destFile, overwrite: false);
            }

            foreach (var dir in Directory.GetDirectories(sourceDir))
            {
                var dirName = Path.GetFileName(dir);
                var destDir = Path.Combine(destinationDir, dirName);
                CopyDirectoryRecursive(dir, destDir);
            }
        }
    }
}

