using System.IO;

namespace FastExplorer.Models
{
    /// <summary>
    /// ファイル/フォルダーのリネーム操作を表すクラス
    /// </summary>
    public class RenameOperation : IUndoableOperation
    {
        private readonly string _oldPath;
        private readonly string _newPath;
        private readonly bool _isDirectory;
        private FastExplorer.Services.FileIdentity? _identity;
        private readonly FastExplorer.Services.FileLocation? _oldLocation;
        private readonly FastExplorer.Services.FileLocation? _newLocation;
        private readonly FastExplorer.Services.FileSystemService _fileSystemService;

        /// <summary>
        /// 操作の説明
        /// </summary>
        public string Description => $"名前を変更: {Path.GetFileName(_oldPath)} → {Path.GetFileName(_newPath)}";

        /// <summary>
        /// <see cref="RenameOperation"/>クラスの新しいインスタンスを初期化します
        /// </summary>
        /// <param name="oldPath">変更前のパス</param>
        /// <param name="newPath">変更後のパス</param>
        /// <param name="isDirectory">ディレクトリかどうか</param>
        public RenameOperation(string oldPath, string newPath, bool isDirectory, FastExplorer.Services.FileSystemService? fileSystemService = null)
        {
            _fileSystemService = fileSystemService ?? new FastExplorer.Services.FileSystemService();
            _oldPath = Path.GetFullPath(oldPath);
            _newPath = Path.GetFullPath(newPath);
            _isDirectory = isDirectory;
            _oldLocation = FastExplorer.Services.FileLocation.CaptureParents(_oldPath);
            _newLocation = FastExplorer.Services.FileLocation.CaptureParents(_newPath);
            _identity = FastExplorer.Services.FileIdentity.Capture(_newPath);
        }

        /// <summary>
        /// 操作をUndoします（元の名前に戻す）
        /// </summary>
        /// <returns>Undoに成功した場合はtrue、それ以外の場合はfalse</returns>
        public bool Undo()
        {
            try
            {
                if (_oldLocation is not { IsCurrent: true } || _newLocation is not { IsCurrent: true } ||
                    _identity is not { } identity || !identity.Matches(_newPath)) return false;
                // 新しいパスが存在することを確認
                if (!File.Exists(_newPath) && !Directory.Exists(_newPath))
                    return false;

                // 古いパスが既に存在する場合は失敗
                if (!string.Equals(_oldPath, _newPath, StringComparison.OrdinalIgnoreCase) &&
                    (File.Exists(_oldPath) || Directory.Exists(_oldPath)))
                    return false;

                // リネームを実行
                if (_isDirectory)
                {
                    _fileSystemService.MoveDirectory(_newPath, _oldPath);
                }
                else
                {
                    _fileSystemService.MoveFile(_newPath, _oldPath);
                }

                _identity = FastExplorer.Services.FileIdentity.Capture(_oldPath);
                return true;
            }
            catch
            {
                return false;
            }
        }

        /// <summary>
        /// 操作をRedoします（新しい名前に戻す）
        /// </summary>
        /// <returns>Redoに成功した場合はtrue、それ以外の場合はfalse</returns>
        public bool Redo()
        {
            try
            {
                if (_oldLocation is not { IsCurrent: true } || _newLocation is not { IsCurrent: true } ||
                    _identity is not { } identity || !identity.Matches(_oldPath)) return false;
                // 古いパスが存在することを確認
                if (!File.Exists(_oldPath) && !Directory.Exists(_oldPath))
                    return false;

                // 新しいパスが既に存在する場合は失敗
                if (!string.Equals(_oldPath, _newPath, StringComparison.OrdinalIgnoreCase) &&
                    (File.Exists(_newPath) || Directory.Exists(_newPath)))
                    return false;

                // リネームを実行
                if (_isDirectory)
                {
                    _fileSystemService.MoveDirectory(_oldPath, _newPath);
                }
                else
                {
                    _fileSystemService.MoveFile(_oldPath, _newPath);
                }

                _identity = FastExplorer.Services.FileIdentity.Capture(_newPath);
                return true;
            }
            catch
            {
                return false;
            }
        }
    }
}

