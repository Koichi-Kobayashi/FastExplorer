using System.Collections.Generic;
using System.Linq;

namespace FastExplorer.Models
{
    /// <summary>
    /// 複数のUndo操作をまとめて扱うクラス
    /// </summary>
    public sealed class BatchOperation : IUndoableOperation
    {
        private readonly IReadOnlyList<IUndoableOperation> _operations;
        private readonly string _description;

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
        }

        /// <summary>
        /// 操作をUndoします（逆順でUndo）
        /// </summary>
        /// <returns>Undoに成功した場合はtrue、それ以外の場合はfalse</returns>
        public bool Undo()
        {
            if (_operations.Count == 0)
                return false;

            bool allSucceeded = true;
            for (int i = _operations.Count - 1; i >= 0; i--)
            {
                if (!_operations[i].Undo())
                {
                    allSucceeded = false;
                }
            }

            return allSucceeded;
        }

        /// <summary>
        /// 操作をRedoします（順序通りにRedo）
        /// </summary>
        /// <returns>Redoに成功した場合はtrue、それ以外の場合はfalse</returns>
        public bool Redo()
        {
            if (_operations.Count == 0)
                return false;

            bool allSucceeded = true;
            foreach (var operation in _operations)
            {
                if (!operation.Redo())
                {
                    allSucceeded = false;
                }
            }

            return allSucceeded;
        }
    }
}

