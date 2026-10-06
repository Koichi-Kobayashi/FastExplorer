using System.IO;

namespace FastExplorer.Models
{
    /// <summary>
    /// ファイル/フォルダーの移動操作を表すクラス
    /// </summary>
    public sealed class MoveOperation : IUndoableOperation
    {
        private readonly FastExplorer.Services.FileSystemService _fileSystemService;
        private readonly string _sourcePath;
        private readonly string _destinationPath;
        private readonly bool _isDirectory;
        private FastExplorer.Services.FileIdentity? _identity;
        private readonly FastExplorer.Services.FileLocation? _sourceLocation;
        private readonly FastExplorer.Services.FileLocation? _destinationLocation;

        /// <summary>
        /// 操作の説明
        /// </summary>
        public string Description => $"移動: {Path.GetFileName(_sourcePath)}";

        /// <summary>
        /// <see cref="MoveOperation"/>クラスの新しいインスタンスを初期化します
        /// </summary>
        /// <param name="sourcePath">移動元のパス</param>
        /// <param name="destinationPath">移動先のパス</param>
        /// <param name="isDirectory">ディレクトリかどうか</param>
        public MoveOperation(string sourcePath, string destinationPath, bool isDirectory, FastExplorer.Services.FileSystemService? fileSystemService = null)
        {
            _fileSystemService = fileSystemService ?? new FastExplorer.Services.FileSystemService();
            _sourcePath = Path.GetFullPath(sourcePath);
            _destinationPath = Path.GetFullPath(destinationPath);
            _isDirectory = isDirectory;
            _sourceLocation = FastExplorer.Services.FileLocation.CaptureParents(_sourcePath);
            _destinationLocation = FastExplorer.Services.FileLocation.CaptureParents(_destinationPath);
            _identity = FastExplorer.Services.FileIdentity.Capture(_destinationPath);
        }

        /// <summary>
        /// 操作をUndoします（移動を戻す）
        /// </summary>
        /// <returns>Undoに成功した場合はtrue、それ以外の場合はfalse</returns>
        public bool Undo()
        {
            try
            {
                if (_sourceLocation is not { IsCurrent: true } || _destinationLocation is not { IsCurrent: true } ||
                    _identity is not { } identity || !identity.Matches(_destinationPath)) return false;
                // 移動先が存在しない場合は失敗
                if (!File.Exists(_destinationPath) && !Directory.Exists(_destinationPath))
                    return false;

                // 移動元が既に存在する場合は失敗
                if (File.Exists(_sourcePath) || Directory.Exists(_sourcePath))
                    return false;

                // 移動を実行（元に戻す）
                if (_isDirectory)
                {
                    _fileSystemService.MoveDirectory(_destinationPath, _sourcePath);
                }
                else
                {
                    _fileSystemService.MoveFile(_destinationPath, _sourcePath);
                }

                _identity = FastExplorer.Services.FileIdentity.Capture(_sourcePath);
                return true;
            }
            catch
            {
                return false;
            }
        }

        /// <summary>
        /// 操作をRedoします（再度移動）
        /// </summary>
        /// <returns>Redoに成功した場合はtrue、それ以外の場合はfalse</returns>
        public bool Redo()
        {
            try
            {
                if (_sourceLocation is not { IsCurrent: true } || _destinationLocation is not { IsCurrent: true } ||
                    _identity is not { } identity || !identity.Matches(_sourcePath)) return false;
                // 移動元が存在しない場合は失敗
                if (!File.Exists(_sourcePath) && !Directory.Exists(_sourcePath))
                    return false;

                // 移動先が既に存在する場合は失敗
                if (File.Exists(_destinationPath) || Directory.Exists(_destinationPath))
                    return false;

                // 移動を実行
                if (_isDirectory)
                {
                    _fileSystemService.MoveDirectory(_sourcePath, _destinationPath);
                }
                else
                {
                    _fileSystemService.MoveFile(_sourcePath, _destinationPath);
                }

                _identity = FastExplorer.Services.FileIdentity.Capture(_destinationPath);
                return true;
            }
            catch
            {
                return false;
            }
        }
    }
}

