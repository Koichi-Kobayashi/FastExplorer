using System;
using System.Collections.Generic;

namespace FastExplorer.Models
{
    /// <summary>
    /// コマンドのカテゴリを表す列挙型
    /// </summary>
    public enum CommandCategory
    {
        /// <summary>ナビゲーション系</summary>
        Navigation,
        /// <summary>ファイル操作系</summary>
        FileOperation,
        /// <summary>検索・フィルタ系</summary>
        SearchFilter,
        /// <summary>表示系</summary>
        View,
        /// <summary>外部連携系</summary>
        External,
        /// <summary>選択・タブ操作系</summary>
        SelectionTab
    }

    /// <summary>
    /// コマンドの定義を表すクラス
    /// </summary>
    public class CommandDefinition
    {
        /// <summary>
        /// コマンド名（例: mkdir, cd, find）
        /// </summary>
        public string Name { get; set; } = string.Empty;

        /// <summary>
        /// コマンドのエイリアス（例: rm の代わりに del）
        /// </summary>
        public List<string> Aliases { get; set; } = new();

        /// <summary>
        /// コマンドの説明
        /// </summary>
        public string Description { get; set; } = string.Empty;

        /// <summary>
        /// コマンドの使用例（例: mkdir &lt;name&gt;）
        /// </summary>
        public string Usage { get; set; } = string.Empty;

        /// <summary>
        /// コマンドのカテゴリ
        /// </summary>
        public CommandCategory Category { get; set; }

        /// <summary>
        /// 引数が必要かどうか
        /// </summary>
        public bool RequiresArgument { get; set; }

        /// <summary>
        /// 最小引数数
        /// </summary>
        public int MinArguments { get; set; }

        /// <summary>
        /// 最大引数数（-1は無制限）
        /// </summary>
        public int MaxArguments { get; set; } = -1;

        /// <summary>
        /// コマンドを実行するデリゲート
        /// </summary>
        public Func<CommandExecutionContext, CommandResult>? Execute { get; set; }

        /// <summary>
        /// コマンドを非同期で実行するデリゲート
        /// </summary>
        public Func<CommandExecutionContext, System.Threading.Tasks.Task<CommandResult>>? ExecuteAsync { get; set; }
    }

    /// <summary>
    /// コマンド実行時のコンテキスト情報
    /// </summary>
    public class CommandExecutionContext
    {
        /// <summary>
        /// コマンド名
        /// </summary>
        public string CommandName { get; set; } = string.Empty;

        /// <summary>
        /// コマンドの引数リスト
        /// </summary>
        public List<string> Arguments { get; set; } = new();

        /// <summary>
        /// 元の入力文字列
        /// </summary>
        public string RawInput { get; set; } = string.Empty;

        public string? ParseError { get; set; }

        /// <summary>
        /// ターゲットペイン（0=左、2=右）
        /// </summary>
        public int TargetPane { get; set; } = 0;

        /// <summary>
        /// 現在のパス
        /// </summary>
        public string CurrentPath { get; set; } = string.Empty;

        /// <summary>
        /// 分割ペインが有効かどうか
        /// </summary>
        public bool IsSplitPaneEnabled { get; set; }
    }

    /// <summary>
    /// コマンド実行結果
    /// </summary>
    public class CommandResult
    {
        /// <summary>
        /// 実行が成功したかどうか
        /// </summary>
        public bool Success { get; set; }

        /// <summary>
        /// 結果メッセージ
        /// </summary>
        public string Message { get; set; } = string.Empty;

        /// <summary>
        /// エラーメッセージ（失敗時）
        /// </summary>
        public string? ErrorMessage { get; set; }

        /// <summary>
        /// 成功結果を作成
        /// </summary>
        public static CommandResult Ok(string message = "") => new() { Success = true, Message = message };

        /// <summary>
        /// 失敗結果を作成
        /// </summary>
        public static CommandResult Fail(string error) => new() { Success = false, ErrorMessage = error };
    }

    /// <summary>
    /// オートコンプリートの候補を表すクラス
    /// </summary>
    public class CommandSuggestion
    {
        /// <summary>
        /// 表示テキスト
        /// </summary>
        public string DisplayText { get; set; } = string.Empty;

        /// <summary>
        /// 補完後のテキスト
        /// </summary>
        public string CompletionText { get; set; } = string.Empty;

        /// <summary>
        /// 説明
        /// </summary>
        public string Description { get; set; } = string.Empty;

        /// <summary>
        /// カテゴリ
        /// </summary>
        public CommandCategory Category { get; set; }

        /// <summary>
        /// アイコン（FluentIconのシンボル名）
        /// </summary>
        public string? IconSymbol { get; set; }
    }
}
