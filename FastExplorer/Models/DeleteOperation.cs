using System.IO;
using FastExplorer.Services;

namespace FastExplorer.Models
{
    /// <summary>
    /// ファイル/フォルダーの削除操作を表すクラス
    /// </summary>
    public class DeleteOperation : IUndoableOperation
    {
        private readonly string _path;
        private readonly bool _isDirectory;
        private string? _restoredPath;
        private FileIdentity? _restoredIdentity;
        private FileLocation? _restoredLocation;
        private readonly RecycleBinService? _recycleBinService;
        private DateTime _deletedAt; // 削除時刻（Redo 時に更新）
        internal Func<string, bool>? RecycleItemOverride { get; set; }

        /// <summary>
        /// 操作の説明
        /// </summary>
        public string Description => $"削除: {Path.GetFileName(_path)}";

        /// <summary>
        /// <see cref="DeleteOperation"/>クラスの新しいインスタンスを初期化します
        /// </summary>
        /// <param name="path">削除されたファイル/フォルダーのパス</param>
        /// <param name="isDirectory">ディレクトリかどうか</param>
        /// <param name="recycleBinService">ゴミ箱サービス（オプション）</param>
        public DeleteOperation(string path, bool isDirectory, RecycleBinService? recycleBinService = null)
        {
            _path = path;
            _isDirectory = isDirectory;
            _recycleBinService = recycleBinService ?? new RecycleBinService();
            _deletedAt = DateTime.Now; // 削除時刻を記録
        }

        /// <summary>
        /// 操作をUndoします（ゴミ箱から復元）
        /// </summary>
        /// <returns>Undoに成功した場合はtrue、それ以外の場合はfalse</returns>
        public bool Undo()
        {
            try
            {
                // ゴミ箱から復元を試みる
                if (_recycleBinService != null)
                {
                    // Undo records the completion time, rather than the shell's exact deletion timestamp.
                    bool recorded = false;
                    return _recycleBinService.RestoreFromRecycleBinWithReceipt(_path, _deletedAt,
                        identity => recorded = RecordConfirmedRestoration(identity)) && recorded;
                }
                return false;
            }
            catch
            {
                return false;
            }
        }

        /// <summary>
        /// 操作をRedoします（再度削除）
        /// </summary>
        /// <returns>Redoに成功した場合はtrue、それ以外の場合はfalse</returns>
        public bool Redo()
        {
            try
            {
                // 復元されたパスが存在することを確認
                if (string.IsNullOrEmpty(_restoredPath))
                    return false;

                if (!IsRestoredTargetCurrent)
                    return false;

                if (!File.Exists(_restoredPath) && !Directory.Exists(_restoredPath))
                    return false;

                // 復元した実体・親の識別を再試行にも渡し、失敗時はRedo可能な履歴を保持する。
                var target = new DeleteTarget(_restoredPath, Path.GetFileName(_restoredPath), _isDirectory, _restoredIdentity, _restoredLocation);
                bool deleted = RecycleItemOverride is { } recycle ? recycle(_restoredPath) : new FileSystemService().DeleteToRecycleBin(target);
                if (!deleted || !FileSystemService.IsPathAbsent(_restoredPath)) return false;
                FileOperationChanges.Notify(_restoredPath);

                _deletedAt = DateTime.Now;
                _restoredIdentity = null;
                return true;
            }
            catch
            {
                return false;
            }
        }

        private bool IsRestoredTargetCurrent => _restoredPath != null && _restoredLocation is { IsCurrent: true } &&
            _restoredIdentity is { } identity && identity.Matches(_restoredPath);

        private bool RecordConfirmedRestoration(FileIdentity expected)
        {
            var location = FileLocation.CaptureParents(_path);
            if (location is not { IsCurrent: true } || !expected.Matches(_path)) return false;
            _restoredPath = _path;
            _restoredIdentity = expected;
            _restoredLocation = location;
            return true;
        }
    }
}

