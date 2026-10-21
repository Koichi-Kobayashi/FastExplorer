using System.Collections.Generic;
using System.Linq;
using FastExplorer.Services;

namespace FastExplorer.Models
{
    /// <summary>
    /// 複数のUndo操作をまとめて扱うクラス
    /// </summary>
    public sealed class BatchOperation : IUndoableOperation
    {
        private readonly IReadOnlyList<IUndoableOperation> _operations;
        private readonly string _description;
        // Preserve partial progress so retries do not repeat successful file operations.
        private readonly bool[] _undone;

        /// <summary>
        /// 操作の説明
        /// </summary>
        public string Description => _description;

        /// <summary>
        /// <see cref="BatchOperation"/>クラスの新しいインスタンスを初期化します
        /// </summary>
        /// <param name="operations">まとめる操作</param>
        /// <param name="description">操作の説明</param>
        public BatchOperation(IEnumerable<IUndoableOperation> operations, string description)
        {
            _operations = operations?.ToList() ?? new List<IUndoableOperation>();
            _description = description;
            _undone = new bool[_operations.Count];
        }

        /// <summary>
        /// 操作をUndoします（逆順でUndo）
        /// </summary>
        /// <returns>Undoに成功した場合はtrue、それ以外の場合はfalse</returns>
        public bool Undo()
        {
            using var publication = FileOperationChanges.BeginBatch();
            if (_operations.Count == 0)
                return false;

            bool allSucceeded = true;
            for (int i = _operations.Count - 1; i >= 0; i--)
            {
                if (_undone[i])
                    continue;
                try
                {
                    if (_operations[i].Undo())
                        _undone[i] = true;
                    else
                        allSucceeded = false;
                }
                catch { allSucceeded = false; }
            }

            return allSucceeded;
        }

        /// <summary>
        /// 操作をRedoします（順序通りにRedo）
        /// </summary>
        /// <returns>Redoに成功した場合はtrue、それ以外の場合はfalse</returns>
        public bool Redo()
        {
            using var publication = FileOperationChanges.BeginBatch();
            if (_operations.Count == 0)
                return false;

            bool allSucceeded = true;
            for (int i = 0; i < _operations.Count; i++)
            {
                if (!_undone[i])
                    continue;
                try
                {
                    if (_operations[i].Redo())
                        _undone[i] = false;
                    else
                        allSucceeded = false;
                }
                catch { allSucceeded = false; }
            }

            return allSucceeded;
        }
    }
}

