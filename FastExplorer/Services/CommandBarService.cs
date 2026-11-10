using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using FastExplorer.Helpers;
using FastExplorer.Models;

namespace FastExplorer.Services
{
    /// <summary>
    /// コマンドバーの機能を提供するサービス。
    /// 意図：ExplorerPage のアドレスバーに入力されたコマンド（cd, .., refresh 等）を解析し、イベントで ExplorerPageViewModel に要求を伝える。
    /// 必要性：コマンドの構文解析・エラー表示・イベント発火を一箇所にまとめ、View からロジックを切り離す。
    /// </summary>
    public class CommandBarService
    {
        #region フィールド

        private readonly Dictionary<string, CommandDefinition> _commands = new(StringComparer.OrdinalIgnoreCase);
        private readonly FileSystemService _fileSystemService;
        private static readonly StaWorkScheduler ExternalCommandWorker = new(2);
        internal Action? BeforeFileOperation { get; set; }
        internal Action<ProcessStartInfo>? ProcessLauncherOverride { get; set; }

        private void StartProcess(ProcessStartInfo info)
        {
            if (ProcessLauncherOverride is { } launch) launch(info);
            else Process.Start(info);
        }

        /// <summary>
        /// コマンド実行時に呼び出されるイベント
        /// </summary>
        public event Action<CommandExecutionContext, CommandResult>? CommandExecuted;

        /// <summary>
        /// ナビゲーション要求時に呼び出されるイベント
        /// </summary>
        public event Func<string, int, Task>? NavigationRequested;

        /// <summary>
        /// 新しいタブを開く要求時に呼び出されるイベント
        /// </summary>
        public event Action<string, int>? NewTabRequested;

        /// <summary>
        /// 表示モード変更要求時に呼び出されるイベント
        /// </summary>
        public event Action<string, int>? ViewModeChangeRequested;

        /// <summary>
        /// ソート変更要求時に呼び出されるイベント
        /// </summary>
        public event Action<string, int>? SortChangeRequested;

        /// <summary>
        /// 更新要求時に呼び出されるイベント
        /// </summary>
        public event Action<int>? RefreshRequested;

        /// <summary>
        /// フィルター適用要求時に呼び出されるイベント
        /// </summary>
        public event Action<string, int>? FilterRequested;

        /// <summary>
        /// 選択要求時に呼び出されるイベント
        /// </summary>
        public event Action<string, int>? SelectionRequested;

        /// <summary>
        /// 隠しファイル表示トグル要求時に呼び出されるイベント
        /// </summary>
        public event Action<int>? ToggleHiddenRequested;

        /// <summary>
        /// 設定画面を開く要求時に呼び出されるイベント
        /// </summary>
        public event Action? SettingsRequested;

        #endregion

        #region コンストラクタ

        /// <summary>
        /// <see cref="CommandBarService"/>クラスの新しいインスタンスを初期化します。
        /// 意図：FileSystemService を受け取り、cd 等のパス解決に利用する。RegisterCommands で cd, .., refresh 等を登録する。
        /// 必要性：ExplorerPage のコンストラクタから CommandBarService を生成し、CommandBar に SetCommandBarService で渡す。
        /// </summary>
        /// <param name="fileSystemService">ファイルシステムサービス</param>
        public CommandBarService(FileSystemService fileSystemService)
        {
            _fileSystemService = fileSystemService;
            RegisterCommands();
        }

        #endregion

        #region コマンド登録

        /// <summary>
        /// すべてのコマンドを登録します
        /// </summary>
        private void RegisterCommands()
        {
            // ナビゲーション系
            RegisterCommand(new CommandDefinition
            {
                Name = "cd",
                Aliases = new List<string> { "chdir", "goto" },
                Description = LocalizationHelper.GetString("CmdDesc_Cd"),
                Usage = "cd <path>",
                Category = CommandCategory.Navigation,
                RequiresArgument = true,
                MinArguments = 1,
                MaxArguments = 1
            });

            RegisterCommand(new CommandDefinition
            {
                Name = "..",
                Aliases = new List<string> { "up", "parent" },
                Description = LocalizationHelper.GetString("CmdDesc_Parent"),
                Usage = "..",
                Category = CommandCategory.Navigation,
                RequiresArgument = false,
                MinArguments = 0,
                MaxArguments = 0
            });

            RegisterCommand(new CommandDefinition
            {
                Name = "~",
                Aliases = new List<string> { "home" },
                Description = LocalizationHelper.GetString("CmdDesc_Home"),
                Usage = "~",
                Category = CommandCategory.Navigation,
                RequiresArgument = false,
                MinArguments = 0,
                MaxArguments = 0
            });

            // ファイル操作系
            RegisterCommand(new CommandDefinition
            {
                Name = "mkdir",
                Aliases = new List<string> { "md", "newfolder" },
                Description = LocalizationHelper.GetString("CmdDesc_Mkdir"),
                Usage = "mkdir <name>",
                Category = CommandCategory.FileOperation,
                RequiresArgument = true,
                MinArguments = 1,
                MaxArguments = 1
            });

            RegisterCommand(new CommandDefinition
            {
                Name = "touch",
                Aliases = new List<string> { "new", "newfile" },
                Description = LocalizationHelper.GetString("CmdDesc_Touch"),
                Usage = "touch <name>",
                Category = CommandCategory.FileOperation,
                RequiresArgument = true,
                MinArguments = 1,
                MaxArguments = 1
            });

            RegisterCommand(new CommandDefinition
            {
                Name = "del",
                Aliases = new List<string> { "rm", "delete", "remove" },
                Description = LocalizationHelper.GetString("CmdDesc_Del"),
                Usage = "del <name>",
                Category = CommandCategory.FileOperation,
                RequiresArgument = true,
                MinArguments = 1,
                // 複数の引数を先頭の名前だけに切り詰めて削除しない。空白を含む名前は引用符で指定する。
                MaxArguments = 1
            });

            RegisterCommand(new CommandDefinition
            {
                Name = "ren",
                Aliases = new List<string> { "rename", "mv" },
                Description = LocalizationHelper.GetString("CmdDesc_Ren"),
                Usage = "ren <old> <new>",
                Category = CommandCategory.FileOperation,
                RequiresArgument = true,
                MinArguments = 2,
                MaxArguments = 2
            });

            RegisterCommand(new CommandDefinition
            {
                Name = "copy",
                Aliases = new List<string> { "cp" },
                Description = LocalizationHelper.GetString("CmdDesc_Copy"),
                Usage = "copy <src> <dest>",
                Category = CommandCategory.FileOperation,
                RequiresArgument = true,
                MinArguments = 2,
                MaxArguments = 2
            });

            RegisterCommand(new CommandDefinition
            {
                Name = "move",
                Aliases = new List<string> { },
                Description = LocalizationHelper.GetString("CmdDesc_Move"),
                Usage = "move <src> <dest>",
                Category = CommandCategory.FileOperation,
                RequiresArgument = true,
                MinArguments = 2,
                MaxArguments = 2
            });

            // 検索・フィルタ系
            RegisterCommand(new CommandDefinition
            {
                Name = "find",
                Aliases = new List<string> { "search" },
                Description = LocalizationHelper.GetString("CmdDesc_Find"),
                Usage = "find <pattern>",
                Category = CommandCategory.SearchFilter,
                RequiresArgument = true,
                MinArguments = 1,
                MaxArguments = 1
            });

            RegisterCommand(new CommandDefinition
            {
                Name = "filter",
                Aliases = new List<string> { "f" },
                Description = LocalizationHelper.GetString("CmdDesc_Filter"),
                Usage = "filter <pattern>",
                Category = CommandCategory.SearchFilter,
                RequiresArgument = true,
                MinArguments = 1,
                MaxArguments = 1
            });

            RegisterCommand(new CommandDefinition
            {
                Name = "grep",
                Aliases = new List<string> { "findstr" },
                Description = LocalizationHelper.GetString("CmdDesc_Grep"),
                Usage = "grep <text>",
                Category = CommandCategory.SearchFilter,
                RequiresArgument = true,
                MinArguments = 1,
                MaxArguments = 1
            });

            // 表示系
            RegisterCommand(new CommandDefinition
            {
                Name = "sort",
                Aliases = new List<string> { },
                Description = LocalizationHelper.GetString("CmdDesc_Sort"),
                Usage = "sort <name|date|size|type>",
                Category = CommandCategory.View,
                RequiresArgument = true,
                MinArguments = 1,
                MaxArguments = 1
            });

            RegisterCommand(new CommandDefinition
            {
                Name = "view",
                Aliases = new List<string> { },
                Description = LocalizationHelper.GetString("CmdDesc_View"),
                Usage = "view <list|details|tiles|icons>",
                Category = CommandCategory.View,
                RequiresArgument = true,
                MinArguments = 1,
                MaxArguments = 1
            });

            RegisterCommand(new CommandDefinition
            {
                Name = "hidden",
                Aliases = new List<string> { "showhidden" },
                Description = LocalizationHelper.GetString("CmdDesc_Hidden"),
                Usage = "hidden",
                Category = CommandCategory.View,
                RequiresArgument = false,
                MinArguments = 0,
                MaxArguments = 0
            });

            // 外部連携系
            RegisterCommand(new CommandDefinition
            {
                Name = "cmd",
                Aliases = new List<string> { },
                Description = LocalizationHelper.GetString("CmdDesc_Cmd"),
                Usage = "cmd",
                Category = CommandCategory.External,
                RequiresArgument = false,
                MinArguments = 0,
                MaxArguments = 0
            });

            RegisterCommand(new CommandDefinition
            {
                Name = "powershell",
                Aliases = new List<string> { "ps" },
                Description = LocalizationHelper.GetString("CmdDesc_Powershell"),
                Usage = "powershell",
                Category = CommandCategory.External,
                RequiresArgument = false,
                MinArguments = 0,
                MaxArguments = 0
            });

            RegisterCommand(new CommandDefinition
            {
                Name = "terminal",
                Aliases = new List<string> { "wt" },
                Description = LocalizationHelper.GetString("CmdDesc_Terminal"),
                Usage = "terminal",
                Category = CommandCategory.External,
                RequiresArgument = false,
                MinArguments = 0,
                MaxArguments = 0
            });

            RegisterCommand(new CommandDefinition
            {
                Name = "code",
                Aliases = new List<string> { "vscode" },
                Description = LocalizationHelper.GetString("CmdDesc_Code"),
                Usage = "code [path]",
                Category = CommandCategory.External,
                RequiresArgument = false,
                MinArguments = 0,
                MaxArguments = 1
            });

            RegisterCommand(new CommandDefinition
            {
                Name = "explorer",
                Aliases = new List<string> { "open" },
                Description = LocalizationHelper.GetString("CmdDesc_Explorer"),
                Usage = "explorer [path]",
                Category = CommandCategory.External,
                RequiresArgument = false,
                MinArguments = 0,
                MaxArguments = 1
            });

            // 選択・タブ操作系
            RegisterCommand(new CommandDefinition
            {
                Name = "select",
                Aliases = new List<string> { "sel" },
                Description = LocalizationHelper.GetString("CmdDesc_Select"),
                Usage = "select <pattern|*>",
                Category = CommandCategory.SelectionTab,
                RequiresArgument = true,
                MinArguments = 1,
                MaxArguments = 1
            });

            RegisterCommand(new CommandDefinition
            {
                Name = "newtab",
                Aliases = new List<string> { "nt" },
                Description = LocalizationHelper.GetString("CmdDesc_Newtab"),
                Usage = "newtab [path]",
                Category = CommandCategory.SelectionTab,
                RequiresArgument = false,
                MinArguments = 0,
                MaxArguments = 1
            });

            RegisterCommand(new CommandDefinition
            {
                Name = "refresh",
                Aliases = new List<string> { "r", "reload" },
                Description = LocalizationHelper.GetString("CmdDesc_Refresh"),
                Usage = "refresh",
                Category = CommandCategory.SelectionTab,
                RequiresArgument = false,
                MinArguments = 0,
                MaxArguments = 0
            });

            RegisterCommand(new CommandDefinition
            {
                Name = "help",
                Aliases = new List<string> { "?" },
                Description = LocalizationHelper.GetString("CmdDesc_Help"),
                Usage = "help [command]",
                Category = CommandCategory.SelectionTab,
                RequiresArgument = false,
                MinArguments = 0,
                MaxArguments = 1
            });

            // システム系
            RegisterCommand(new CommandDefinition
            {
                Name = "settings",
                Aliases = new List<string> { "config", "preferences" },
                Description = LocalizationHelper.GetString("CmdDesc_Settings"),
                Usage = "settings",
                Category = CommandCategory.SelectionTab,
                RequiresArgument = false,
                MinArguments = 0,
                MaxArguments = 0
            });
        }

        /// <summary>
        /// コマンドを登録します
        /// </summary>
        private void RegisterCommand(CommandDefinition command)
        {
            _commands[command.Name] = command;
            foreach (var alias in command.Aliases)
            {
                _commands[alias] = command;
            }
        }

        #endregion

        #region コマンド解析

        /// <summary>
        /// 入力文字列をパースしてコマンドコンテキストを生成します
        /// </summary>
        /// <param name="input">入力文字列</param>
        /// <param name="targetPane">ターゲットペイン</param>
        /// <param name="currentPath">現在のパス</param>
        /// <param name="isSplitPaneEnabled">分割ペインが有効かどうか</param>
        /// <returns>コマンド実行コンテキスト</returns>
        public CommandExecutionContext ParseInput(string input, int targetPane, string currentPath, bool isSplitPaneEnabled)
        {
            var context = new CommandExecutionContext
            {
                RawInput = input,
                TargetPane = targetPane,
                CurrentPath = currentPath,
                IsSplitPaneEnabled = isSplitPaneEnabled
            };

            if (string.IsNullOrWhiteSpace(input))
            {
                return context;
            }

            var trimmedInput = input.TrimStart();

            // /L または /R オプションを検出してターゲットペインを設定
            trimmedInput = ExtractPaneOption(trimmedInput, context, isSplitPaneEnabled).Trim();

            if (string.IsNullOrWhiteSpace(trimmedInput))
            {
                return context;
            }

            // パスとして直接認識できる場合
            var directPath = GetDirectPath(trimmedInput);
            if (IsPathInput(directPath))
            {
                // A direct path is one value: apostrophes within directory names
                // are literal, even after spaces. Only its outer quote must close.
                if ((trimmedInput[0] == '"' || trimmedInput[0] == '\'') &&
                    trimmedInput[^1] != trimmedInput[0])
                    context.ParseError = "引用符が閉じられていません。";
                context.CommandName = "cd";
                context.Arguments = new List<string> { directPath };
                return context;
            }

            var parts = ParseCommandLine(trimmedInput, out _, out bool unclosedQuote);
            if (unclosedQuote)
            {
                context.ParseError = "引用符が閉じられていません。";
            }

            // コマンドと引数を分離
            if (parts.Count > 0)
            {
                context.CommandName = parts[0];
                context.Arguments = parts.Skip(1).ToList();
            }

            return context;
        }

        /// <summary>
        /// 入力文字列から /L または /R オプションを抽出し、ターゲットペインを設定します
        /// </summary>
        /// <param name="input">入力文字列</param>
        /// <param name="context">コマンド実行コンテキスト</param>
        /// <param name="isSplitPaneEnabled">分割ペインが有効かどうか</param>
        /// <returns>オプションを除去した入力文字列</returns>
        private string ExtractPaneOption(string input, CommandExecutionContext context, bool isSplitPaneEnabled)
        {
            // A leading standalone L/R token selects a pane without changing UI state.
            // In Single mode the prefix is accepted and targets the only available pane.
            if (TryGetLeadingPanePrefix(input, out int pane, out int prefixLength))
            {
                context.TargetPane = isSplitPaneEnabled ? pane : 0;
                return input.Substring(prefixLength).TrimStart();
            }
            // 入力の先頭に /L または /R がある場合
            if (input.StartsWith("/L ", StringComparison.OrdinalIgnoreCase) ||
                input.StartsWith("/L\t", StringComparison.OrdinalIgnoreCase))
            {
                context.TargetPane = 0;
                return input.Substring(3).TrimStart();
            }
            if (input.StartsWith("/R ", StringComparison.OrdinalIgnoreCase) ||
                input.StartsWith("/R\t", StringComparison.OrdinalIgnoreCase))
            {
                context.TargetPane = isSplitPaneEnabled ? 2 : 0;
                return input.Substring(3).TrimStart();
            }
            // /L または /R のみの場合
            if (input.Equals("/L", StringComparison.OrdinalIgnoreCase))
            {
                context.TargetPane = 0;
                return string.Empty;
            }
            if (input.Equals("/R", StringComparison.OrdinalIgnoreCase))
            {
                context.TargetPane = isSplitPaneEnabled ? 2 : 0;
                return string.Empty;
            }

            // コマンドの後に /L または /R がある場合を検索
            var lowerInput = input.ToLowerInvariant();
            int lIndex = FindPaneOptionIndex(lowerInput, "/l");
            int rIndex = FindPaneOptionIndex(lowerInput, "/r");

            if (lIndex >= 0)
            {
                context.TargetPane = 0;
                return RemovePaneOption(input, lIndex, 2);
            }
            if (rIndex >= 0)
            {
                context.TargetPane = isSplitPaneEnabled ? 2 : 0;
                return RemovePaneOption(input, rIndex, 2);
            }

            return input;
        }

        private static bool TryGetLeadingPanePrefix(string input, out int pane, out int length)
        {
            pane = 0;
            length = 0;
            if (input.Length < 2 || !char.IsWhiteSpace(input[1]))
                return false;
            char prefix = char.ToLowerInvariant(input[0]);
            if (prefix != 'l' && prefix != 'r') return false;
            pane = prefix == 'r' ? 2 : 0;
            length = 1;
            return true;
        }

        /// <summary>
        /// 入力文字列内でペインオプションの位置を検索します
        /// </summary>
        private int FindPaneOptionIndex(string lowerInput, string option)
        {
            char quote = '\0';
            for (int index = 0; index < lowerInput.Length; index++)
            {
                char c = lowerInput[index];
                if (quote != '\0')
                {
                    if (c == quote) quote = '\0';
                    continue;
                }
                if (c == '"' || (c == '\'' && (index == 0 || char.IsWhiteSpace(lowerInput[index - 1]))))
                {
                    quote = c;
                    continue;
                }
                if (!lowerInput.AsSpan(index).StartsWith(option, StringComparison.Ordinal)) continue;
                // 前に空白またはタブがあるか確認
                bool hasPrecedingSpace = index == 0 || char.IsWhiteSpace(lowerInput[index - 1]);
                // 後に空白、タブ、または文字列終端があるか確認
                int afterIndex = index + option.Length;
                bool hasFollowingSpace = afterIndex >= lowerInput.Length || char.IsWhiteSpace(lowerInput[afterIndex]);

                if (hasPrecedingSpace && hasFollowingSpace)
                {
                    return index;
                }
            }
            return -1;
        }

        /// <summary>
        /// 入力文字列からペインオプションを除去します
        /// </summary>
        private string RemovePaneOption(string input, int index, int length)
        {
            var before = input.Substring(0, index).TrimEnd();
            var after = (index + length < input.Length) ? input.Substring(index + length).TrimStart() : string.Empty;

            if (string.IsNullOrEmpty(before))
            {
                return after;
            }
            if (string.IsNullOrEmpty(after))
            {
                return before;
            }
            return before + " " + after;
        }

        /// <summary>
        /// 入力がパス形式かどうかを判定します
        /// </summary>
        private bool IsPathInput(string input)
        {
            // ドライブレター形式 (C:\, D:\)
            if (input.Length >= 2 && char.IsLetter(input[0]) && input[1] == ':')
            {
                return true;
            }

            // 相対パス形式 (.\, ..\)
            if (input.StartsWith(".\\") || input.StartsWith("..\\") || input.StartsWith("./") || input.StartsWith("../"))
            {
                return true;
            }

            // UNCパス形式 (\\server\share)
            if (input.StartsWith("\\\\"))
            {
                return true;
            }

            // ルート相対パス形式 (\folder, /folder)
            if (input.StartsWith("\\") || input.StartsWith("/"))
            {
                return true;
            }

            // 環境変数形式 (%AppData%, %ProgramFiles%, %USERPROFILE% など)
            if (input.StartsWith("%", StringComparison.Ordinal))
            {
                return true;
            }

            if (IsVirtualNavigationPath(input)) return true;

            return false;
        }

        private static string GetDirectPath(string input)
        {
            // Keep spaces within a directly entered path. An unfinished opening
            // quote may be completed by a candidate; ParseError still blocks execution.
            if (input.Length == 0 || (input[0] != '"' && input[0] != '\'')) return input;
            return input.Length > 1 && input[^1] == input[0]
                ? input.Substring(1, input.Length - 2) : input.Substring(1);
        }

        /// <summary>
        /// コマンドラインを解析してトークンリストを返します
        /// </summary>
        private List<string> ParseCommandLine(string input) => ParseCommandLine(input, out _);

        private List<string> ParseCommandLine(string input, out bool endsInSeparator) =>
            ParseCommandLine(input, out endsInSeparator, out _);

        private List<string> ParseCommandLine(string input, out bool endsInSeparator, out bool unclosedQuote)
        {
            endsInSeparator = false;
            var tokens = new List<string>();
            var current = new System.Text.StringBuilder();
            bool inQuotes = false;
            bool tokenStarted = false;
            char quoteChar = '"';

            for (int i = 0; i < input.Length; i++)
            {
                char c = input[i];
                endsInSeparator = !inQuotes && char.IsWhiteSpace(c);

                if ((c == '"' || (c == '\'' && current.Length == 0)) && !inQuotes)
                {
                    inQuotes = true;
                    tokenStarted = true;
                    quoteChar = c;
                }
                else if (c == quoteChar && inQuotes)
                {
                    inQuotes = false;
                }
                else if (char.IsWhiteSpace(c) && !inQuotes)
                {
                    if (tokenStarted)
                    {
                        tokens.Add(current.ToString());
                        current.Clear();
                        tokenStarted = false;
                    }
                }
                else
                {
                    current.Append(c);
                    tokenStarted = true;
                }
            }

            unclosedQuote = inQuotes;
            if (tokenStarted)
            {
                tokens.Add(current.ToString());
            }

            return tokens;
        }

        #endregion

        #region オートコンプリート

        /// <summary>
        /// 入力に基づいてオートコンプリート候補を取得します
        /// </summary>
        /// <param name="input">入力文字列</param>
        /// <param name="currentPath">現在のパス</param>
        /// <returns>候補リスト</returns>
        public List<CommandSuggestion> GetSuggestions(string input, string currentPath)
        {
            var suggestions = new List<CommandSuggestion>();

            if (string.IsNullOrEmpty(input))
            {
                // 空の場合は全コマンドを表示
                return GetAllCommandSuggestions();
            }

            // ペイン指定は実行時と同じ引用符の規則で除去して解析する。
            var context = new CommandExecutionContext();
            var parsedInput = ExtractPaneOption(input.TrimStart(), context, true);
            var parts = ParseCommandLine(parsedInput, out var trailingSpace);
            var lowerInput = input.ToLowerInvariant();
            var panePrefix = TryGetLeadingPanePrefix(input.TrimStart(), out _, out _) ? input.TrimStart()[0] + " " :
                FindPaneOptionIndex(lowerInput, "/l") >= 0 ? "/L " :
                FindPaneOptionIndex(lowerInput, "/r") >= 0 ? "/R " : string.Empty;
            List<CommandSuggestion> PreservePane(List<CommandSuggestion> candidates)
            {
                foreach (var candidate in candidates)
                    candidate.CompletionText = panePrefix + candidate.CompletionText;
                return candidates;
            }
            if (parts.Count == 0) return PreservePane(GetAllCommandSuggestions());
            var firstPart = parts[0].ToLowerInvariant();
            var isCommand = _commands.TryGetValue(firstPart, out var knownCommand);

            if (parts.Count == 1 && !trailingSpace)
                suggestions.AddRange(GetCommandSuggestions(firstPart));

            var pathCommands = new[] { "cd", "copy", "move", "ren", "mkdir", "touch", "del", "newtab" };
            // 最大引数数に達している場合、末尾の空白は新しい引数を開始せず最後の引数を補完する。
            var startsNewArgument = trailingSpace && (!isCommand || knownCommand!.MaxArguments < 0 || parts.Count - 1 < knownCommand.MaxArguments);
            if ((!isCommand && IsPathInput(parts[0])) ||
                (isCommand && pathCommands.Contains(knownCommand!.Name) && (parts.Count > 1 || trailingSpace) &&
                 (knownCommand.MaxArguments < 0 || parts.Count - 1 <= knownCommand.MaxArguments)))
            {
                var pathPart = !isCommand ? GetDirectPath(parsedInput.Trim())
                    : startsNewArgument ? string.Empty : parts.Last();
                var prefix = isCommand
                    ? parts.Take(startsNewArgument ? parts.Count : parts.Count - 1).Select(QuoteArgument).ToList()
                    : new List<string>();
                foreach (var suggestion in GetPathSuggestions(pathPart, currentPath,
                    isCommand && knownCommand!.Name != "cd" && knownCommand.Name != "newtab"))
                {
                    var completion = string.Join(" ", prefix.Append(QuoteArgument(suggestion.CompletionText)));
                    suggestion.CompletionText = completion;
                    suggestions.Add(suggestion);
                }
            }

            // コマンド固有の補完
            if (_commands.TryGetValue(firstPart, out var command))
            {
                suggestions.AddRange(GetCommandSpecificSuggestions(command, parts, currentPath));
            }

            return PreservePane(suggestions.Take(10).ToList());
        }

        /// <summary>
        /// すべてのコマンド候補を取得します
        /// </summary>
        private List<CommandSuggestion> GetAllCommandSuggestions()
        {
            return _commands.Values
                .GroupBy(c => c.Name)  // 重複を排除
                .Select(g => g.First())
                .OrderBy(c => c.Category)
                .ThenBy(c => c.Name)
                .Select(c => new CommandSuggestion
                {
                    DisplayText = c.Usage,
                    CompletionText = c.Name + " ",
                    Description = c.Description,
                    Category = c.Category,
                    IconSymbol = GetIconForCategory(c.Category)
                })
                .ToList();
        }

        /// <summary>
        /// コマンド名候補を取得します
        /// </summary>
        private List<CommandSuggestion> GetCommandSuggestions(string partial)
        {
            return _commands.Values
                .Where(c => c.Name.StartsWith(partial, StringComparison.OrdinalIgnoreCase) ||
                           c.Aliases.Any(a => a.StartsWith(partial, StringComparison.OrdinalIgnoreCase)))
                .GroupBy(c => c.Name)  // 重複を排除
                .Select(g => g.First())
                .OrderBy(c => c.Name)
                .Select(c => new CommandSuggestion
                {
                    DisplayText = c.Usage,
                    CompletionText = c.Name + " ",
                    Description = c.Description,
                    Category = c.Category,
                    IconSymbol = GetIconForCategory(c.Category)
                })
                .ToList();
        }

        /// <summary>
        /// パス候補を取得します
        /// </summary>
        private static string QuoteArgument(string argument) =>
            argument.Length == 0 || argument.Any(char.IsWhiteSpace) || argument.Contains('\'')
                ? "\"" + argument + "\"" : argument;

        private List<CommandSuggestion> GetPathSuggestions(string partial, string currentPath, bool includeFiles)
        {
            var suggestions = new List<CommandSuggestion>();

            try
            {
                partial = Environment.ExpandEnvironmentVariables(partial);
                var separator = partial.LastIndexOfAny(new[] { Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar });
                var folderPart = separator >= 0 ? partial.Substring(0, separator + 1) : string.Empty;
                var searchPattern = separator >= 0 ? partial.Substring(separator + 1) : partial;
                if (separator < 0 && partial.Length >= 2 && char.IsLetter(partial[0]) && partial[1] == ':')
                {
                    // C:name is relative to the pane's directory on that drive,
                    // not a filename containing a colon in the current directory.
                    folderPart = partial.Substring(0, 2);
                    searchPattern = partial.Substring(2);
                }
                var basePath = string.IsNullOrEmpty(folderPart)
                    ? currentPath : ResolveFileSystemPath(folderPart, currentPath);

                if (Directory.Exists(basePath))
                {
                    var entries = includeFiles
                        ? Directory.EnumerateFileSystemEntries(basePath, searchPattern + "*")
                        : Directory.EnumerateDirectories(basePath, searchPattern + "*");
                    foreach (var entry in entries.OrderBy(p => p, StringComparer.OrdinalIgnoreCase).Take(10))
                    {
                        bool directory = Directory.Exists(entry);
                        suggestions.Add(new CommandSuggestion
                        {
                            DisplayText = Path.GetFileName(entry),
                            CompletionText = directory ? entry + "\\" : entry,
                            Description = directory ? "フォルダ" : "ファイル",
                            Category = directory ? CommandCategory.Navigation : CommandCategory.FileOperation,
                            IconSymbol = directory ? "Folder" : "Document"
                        });
                    }
                }
            }
            catch
            {
                // パス取得エラーは無視
            }

            return suggestions;
        }

        /// <summary>
        /// コマンド固有の候補を取得します
        /// </summary>
        private List<CommandSuggestion> GetCommandSpecificSuggestions(CommandDefinition command, List<string> parts, string currentPath)
        {
            var suggestions = new List<CommandSuggestion>();

            switch (command.Name)
            {
                case "sort":
                    if (parts.Count == 1 || (parts.Count == 2 && !parts[1].Contains(" ")))
                    {
                        var partial = parts.Count > 1 ? parts[1] : "";
                        var sortOptions = new[] { "name", "date", "size", "type" };
                        suggestions.AddRange(sortOptions
                            .Where(o => o.StartsWith(partial, StringComparison.OrdinalIgnoreCase))
                            .Select(o => new CommandSuggestion
                            {
                                DisplayText = $"sort {o}",
                                CompletionText = $"sort {o}",
                                Description = $"{o}でソート",
                                Category = CommandCategory.View
                            }));
                    }
                    break;

                case "view":
                    if (parts.Count == 1 || (parts.Count == 2 && !parts[1].Contains(" ")))
                    {
                        var partial = parts.Count > 1 ? parts[1] : "";
                        var viewOptions = new[] { "list", "details", "tiles", "icons", "large", "medium", "small" };
                        suggestions.AddRange(viewOptions
                            .Where(o => o.StartsWith(partial, StringComparison.OrdinalIgnoreCase))
                            .Select(o => new CommandSuggestion
                            {
                                DisplayText = $"view {o}",
                                CompletionText = $"view {o}",
                                Description = $"{o}表示",
                                Category = CommandCategory.View
                            }));
                    }
                    break;
            }

            return suggestions;
        }

        /// <summary>
        /// カテゴリに応じたアイコンを取得します
        /// </summary>
        private string GetIconForCategory(CommandCategory category)
        {
            return category switch
            {
                CommandCategory.Navigation => "FolderArrowRight",
                CommandCategory.FileOperation => "Document",
                CommandCategory.SearchFilter => "Search",
                CommandCategory.View => "Grid",
                CommandCategory.External => "Open",
                CommandCategory.SelectionTab => "CheckboxChecked",
                _ => "Command"
            };
        }

        #endregion

        #region コマンド実行

        /// <summary>
        /// コマンドを実行します
        /// </summary>
        /// <param name="context">実行コンテキスト</param>
        /// <returns>実行結果</returns>
        public async Task<CommandResult> ExecuteCommandAsync(CommandExecutionContext context)
        {
            if (context.ParseError != null) return CommandResult.Fail(context.ParseError);
            if (string.IsNullOrEmpty(context.CommandName))
            {
                return CommandResult.Fail("コマンドが指定されていません");
            }

            // コマンドを検索
            if (!_commands.TryGetValue(context.CommandName, out var command))
            {
                return CommandResult.Fail($"不明なコマンド: {context.CommandName}");
            }

            // 引数の検証
            if (command.RequiresArgument && context.Arguments.Count < command.MinArguments)
            {
                return CommandResult.Fail($"引数が不足しています。使用方法: {command.Usage}");
            }

            if (command.MaxArguments >= 0 && context.Arguments.Count > command.MaxArguments)
            {
                return CommandResult.Fail($"引数が多すぎます。使用方法: {command.Usage}");
            }

            // コマンドを実行
            var result = await ExecuteBuiltInCommandAsync(command, context);

            // イベントを発火
            CommandExecuted?.Invoke(context, result);

            return result;
        }

        /// <summary>
        /// 組み込みコマンドを実行します
        /// </summary>
        private async Task<CommandResult> ExecuteBuiltInCommandAsync(CommandDefinition command, CommandExecutionContext context)
        {
            try
            {
                switch (command.Name)
                {
                    // ナビゲーション系
                    case "cd":
                        return await ExecuteNavigateAsync(context);

                    case "..":
                        return await ExecuteNavigateParentAsync(context);

                    case "~":
                        return await ExecuteNavigateHomeAsync(context);

                    // ファイル操作系
                    case "mkdir":
                        return await ExecuteMkdirAsync(context);

                    case "touch":
                        return await ExecuteTouchAsync(context);

                    case "del":
                        return await ExecuteDeleteAsync(context);

                    case "ren":
                        return await ExecuteRenameAsync(context);

                    case "copy":
                        return await ExecuteCopyAsync(context);

                    case "move":
                        return await ExecuteMoveAsync(context);

                    // 検索・フィルタ系
                    case "find":
                    case "filter":
                        return ExecuteFilter(context);

                    case "grep":
                        return CommandResult.Fail("grep コマンドは未実装です");

                    // 表示系
                    case "sort":
                        return ExecuteSort(context);

                    case "view":
                        return ExecuteView(context);

                    case "hidden":
                        return ExecuteToggleHidden(context);

                    // 外部連携系
                    case "cmd":
                        return await RunExternalCommandAsync(context, ExecuteCmd);

                    case "powershell":
                        return await RunExternalCommandAsync(context, ExecutePowerShell);

                    case "terminal":
                        return await RunExternalCommandAsync(context, ExecuteTerminal);

                    case "code":
                        return await RunExternalCommandAsync(context, ExecuteVSCode);

                    case "explorer":
                        return await RunExternalCommandAsync(context, ExecuteExplorer);

                    // 選択・タブ操作系
                    case "select":
                        return ExecuteSelect(context);

                    case "newtab":
                        return ExecuteNewTab(context);

                    case "refresh":
                        return ExecuteRefresh(context);

                    case "help":
                        return ExecuteHelp(context);

                    case "settings":
                        return ExecuteSettings(context);

                    default:
                        return CommandResult.Fail($"コマンド '{command.Name}' は未実装です");
                }
            }
            catch (Exception ex)
            {
                return CommandResult.Fail($"コマンド実行エラー: {ex.Message}");
            }
        }

        #endregion

        #region コマンド実装 - ナビゲーション

        internal static string ResolveFileSystemPath(string path, string currentPath)
        {
            path = Environment.ExpandEnvironmentVariables(path);
            if (Path.IsPathFullyQualified(path)) return Path.GetFullPath(path);
            if (!Path.IsPathFullyQualified(currentPath))
                throw new IOException("相対パスを使用するにはフォルダーを開いてください。");
            return Path.GetFullPath(path, Path.GetFullPath(currentPath));
        }

        private async Task RequestNavigationAsync(string path, int targetPane)
        {
            var handlers = NavigationRequested;
            if (handlers == null) return;
            foreach (Func<string, int, Task> handler in handlers.GetInvocationList())
                await handler(path, targetPane);
        }

        private async Task<CommandResult> ExecuteNavigateAsync(CommandExecutionContext context)
        {
            var path = NavigationPathIdentity.ExpandNavigationVariables(context.Arguments.FirstOrDefault() ?? string.Empty);
            if (IsVirtualNavigationPath(path))
            {
                await RequestNavigationAsync(path, context.TargetPane);
                return CommandResult.Ok($"移動: {path}");
            }

            path = ResolveFileSystemPath(path, context.CurrentPath);

            if (!Directory.Exists(path))
            {
                return CommandResult.Fail($"パスが見つかりません: {path}");
            }

            path = Path.TrimEndingDirectorySeparator(Path.GetFullPath(path));
            await RequestNavigationAsync(path, context.TargetPane);
            return CommandResult.Ok($"移動: {path}");
        }

        private async Task<CommandResult> ExecuteNavigateParentAsync(CommandExecutionContext context)
        {
            if (NetworkBrowserService.GetParent(context.CurrentPath) is { } networkParent)
            {
                await RequestNavigationAsync(networkParent, context.TargetPane);
                return CommandResult.Ok($"移動: {networkParent}");
            }
            var parent = Directory.GetParent(Path.TrimEndingDirectorySeparator(context.CurrentPath));
            if (parent == null)
            {
                return CommandResult.Fail("親ディレクトリがありません");
            }

            await RequestNavigationAsync(parent.FullName, context.TargetPane);
            return CommandResult.Ok($"移動: {parent.FullName}");
        }

        private async Task<CommandResult> ExecuteNavigateHomeAsync(CommandExecutionContext context)
        {
            var home = Environment.GetFolderPath(Environment.SpecialFolder.UserProfile);
            await RequestNavigationAsync(home, context.TargetPane);
            return CommandResult.Ok($"移動: {home}");
        }

        #endregion

        #region コマンド実装 - ファイル操作

        private async Task<CommandResult> ExecuteMkdirAsync(CommandExecutionContext context)
        {
            var name = context.Arguments.FirstOrDefault();
            if (string.IsNullOrEmpty(name))
            {
                return CommandResult.Fail("フォルダ名を指定してください");
            }

            var path = ResolveFileSystemPath(name, context.CurrentPath);
            
            if (Directory.Exists(path))
            {
                return CommandResult.Fail($"フォルダが既に存在します: {name}");
            }

            await Task.Run(() => Directory.CreateDirectory(path));
            RefreshRequested?.Invoke(context.TargetPane);
            return CommandResult.Ok($"フォルダを作成しました: {name}");
        }

        private async Task<CommandResult> ExecuteTouchAsync(CommandExecutionContext context)
        {
            var name = context.Arguments.FirstOrDefault();
            if (string.IsNullOrEmpty(name))
            {
                return CommandResult.Fail("ファイル名を指定してください");
            }

            var path = ResolveFileSystemPath(name, context.CurrentPath);
            
            if (File.Exists(path))
            {
                return CommandResult.Fail($"ファイルが既に存在します: {name}");
            }

            await Task.Run(() => FileTransfer.CreateNewFile(path));
            RefreshRequested?.Invoke(context.TargetPane);
            return CommandResult.Ok($"ファイルを作成しました: {name}");
        }

        private async Task<CommandResult> ExecuteDeleteAsync(CommandExecutionContext context)
        {
            var name = context.Arguments.FirstOrDefault();
            if (string.IsNullOrEmpty(name))
            {
                return CommandResult.Fail("ファイル/フォルダ名を指定してください");
            }

            var path = ResolveFileSystemPath(name, context.CurrentPath);
            var deletion = DeletionPlan.Capture(path);

            await Task.Run(() =>
            {
                BeforeFileOperation?.Invoke();
                deletion.Delete();
            });

            RefreshRequested?.Invoke(context.TargetPane);
            return CommandResult.Ok($"削除しました: {name}");
        }

        private async Task<CommandResult> ExecuteRenameAsync(CommandExecutionContext context)
        {
            if (context.Arguments.Count < 2)
            {
                return CommandResult.Fail("旧名と新名を指定してください");
            }

            var oldName = context.Arguments[0];
            var newName = Environment.ExpandEnvironmentVariables(context.Arguments[1]);
            var oldPath = ResolveFileSystemPath(oldName, context.CurrentPath);
            var renameParent = !Path.IsPathRooted(newName) && Path.GetFileName(newName) == newName
                ? Path.GetDirectoryName(oldPath)! : context.CurrentPath;
            var newPath = ResolveFileSystemPath(newName, renameParent);
            try
            {
                await BackgroundFileWork.Run(() =>
                {
#if DEBUG
                    using var operation = RenameDiagnostics.BeginOperation();
#endif
                    var identity = FileIdentity.CaptureRequired(oldPath);
                    var sourceLocation = FileLocation.CaptureParents(oldPath);
                    var destinationLocation = FileLocation.CaptureExistingParents(newPath);
                    bool directory = File.GetAttributes(oldPath).HasFlag(FileAttributes.Directory);
                    BeforeFileOperation?.Invoke();
                    if (sourceLocation is not { IsCurrent: true } || !identity.Matches(oldPath) || destinationLocation is not { IsCurrent: true })
                        throw new IOException("名前変更の対象または保存先が変更されました。");
                    return _fileSystemService.RenameExpectedItem(oldPath, newPath, directory, identity);
                });
            }
            catch (Exception error) { return CommandResult.Fail(RenameErrors.Describe(error, directory: false).Message); }

            RefreshRequested?.Invoke(context.TargetPane);
            return CommandResult.Ok($"名前を変更しました: {oldName} → {newName}");
        }

        private async Task<CommandResult> ExecuteCopyAsync(CommandExecutionContext context)
        {
            if (context.Arguments.Count < 2)
            {
                return CommandResult.Fail("コピー元とコピー先を指定してください");
            }

            var src = context.Arguments[0];
            var dest = context.Arguments[1];
            var srcPath = ResolveFileSystemPath(src, context.CurrentPath);
            var destPath = ResolveFileSystemPath(dest, context.CurrentPath);
            var selected = TransferSource.Capture([srcPath]).Single();
            var destinationLocation = FileLocation.CaptureExistingParents(destPath);
            var publications = new Dictionary<string, FilePublication>(StringComparer.OrdinalIgnoreCase);
            void Prepare(string source, string destination)
            {
                if (Directory.Exists(source))
                {
                    if (File.GetAttributes(source).HasFlag(FileAttributes.ReparsePoint)) throw new IOException("リンクを含むフォルダーはコピーできません。");
                    foreach (var child in Directory.EnumerateFileSystemEntries(source))
                        Prepare(child, Path.Combine(destination, Path.GetFileName(child)));
                }
                else publications.Add(Path.GetFullPath(destination), new FilePublication(destination, overwrite: true));
            }
            // 内容の照合はUIを止めずに準備する。選択した実体と親は待機前に記録する。
            await Task.Run(() =>
            {
                if (!selected.IsOriginal || destinationLocation is not { IsCurrent: true }) throw new IOException("コピー対象が変更されました。");
                if (Directory.Exists(srcPath)) FileTransfer.ValidateDirectoryMerge(srcPath, destPath);
                Prepare(srcPath, destPath);
            });

            await Task.Run(() =>
            {
                BeforeFileOperation?.Invoke();
                if (!selected.IsOriginal || destinationLocation is not { IsCurrent: true }) throw new IOException("コピー元または保存先が変更されました。");
                foreach (var publication in publications.Values) publication.EnsureUnchanged();
                if (Directory.Exists(srcPath))
                {
                    if (Directory.Exists(destPath))
                        FileTransfer.ValidateDirectoryMerge(srcPath, destPath);
                    CopyDirectory(srcPath, destPath, publications);
                }
                else if (File.Exists(srcPath))
                {
                    FileTransfer.CopyFileChecked(srcPath, destPath, publications[Path.GetFullPath(destPath)]);
                }
                else
                {
                    throw new FileNotFoundException($"コピー元が見つかりません: {src}");
                }
            });

            RefreshRequested?.Invoke(context.TargetPane);
            return CommandResult.Ok($"コピーしました: {src} → {dest}");
        }

        private static void CopyDirectory(string sourceDir, string destDir, Dictionary<string, FilePublication> publications)
        {
            FileTransfer.ValidateDirectoryMergeNode(sourceDir, destDir);
            sourceDir = Path.TrimEndingDirectorySeparator(Path.GetFullPath(sourceDir));
            destDir = Path.TrimEndingDirectorySeparator(Path.GetFullPath(destDir));
            var sourcePrefix = Path.EndsInDirectorySeparator(sourceDir) ? sourceDir : sourceDir + Path.DirectorySeparatorChar;
            if (destDir.Equals(sourceDir, StringComparison.OrdinalIgnoreCase) ||
                destDir.StartsWith(sourcePrefix, StringComparison.OrdinalIgnoreCase))
                throw new IOException("コピー先にはコピー元自身やその配下を指定できません。");
            if (!Directory.Exists(destDir))
            {
                FileTransfer.CopyNewDirectory(sourceDir, destDir);
                return;
            }

            foreach (var file in Directory.GetFiles(sourceDir))
            {
                var destFile = Path.Combine(destDir, Path.GetFileName(file));
                FileTransfer.ValidateDirectoryMergeNode(file, destFile);
                if (!publications.TryGetValue(Path.GetFullPath(destFile), out var publication)) throw new IOException("コピー元の項目が追加されました。");
                FileTransfer.CopyFileChecked(file, destFile, publication);
            }

            foreach (var dir in Directory.GetDirectories(sourceDir))
            {
                var destSubDir = Path.Combine(destDir, Path.GetFileName(dir));
                CopyDirectory(dir, destSubDir, publications);
            }
        }

        private async Task<CommandResult> ExecuteMoveAsync(CommandExecutionContext context)
        {
            if (context.Arguments.Count < 2)
            {
                return CommandResult.Fail("移動元と移動先を指定してください");
            }

            var src = context.Arguments[0];
            var dest = context.Arguments[1];
            var srcPath = ResolveFileSystemPath(src, context.CurrentPath);
            var destPath = ResolveFileSystemPath(dest, context.CurrentPath);
            var selected = TransferSource.Capture([srcPath]).Single();
            var destinationLocation = FileLocation.CaptureExistingParents(destPath);
            bool directory = Directory.Exists(srcPath);

            await Task.Run(() =>
            {
                BeforeFileOperation?.Invoke();
                if (!selected.IsOriginal || destinationLocation is not { IsCurrent: true } || selected.Identity is not { } identity)
                    throw new IOException("移動元または保存先が変更されました。");
                _fileSystemService.MoveExpectedItem(srcPath, destPath, directory, identity);
            });

            RefreshRequested?.Invoke(context.TargetPane);
            return CommandResult.Ok($"移動しました: {src} → {dest}");
        }

        #endregion

        #region コマンド実装 - 検索・フィルタ

        private CommandResult ExecuteFilter(CommandExecutionContext context)
        {
            var pattern = context.Arguments.FirstOrDefault() ?? string.Empty;
            FilterRequested?.Invoke(pattern, context.TargetPane);
            return CommandResult.Ok($"フィルタを適用: {pattern}");
        }

        #endregion

        #region コマンド実装 - 表示

        private CommandResult ExecuteSort(CommandExecutionContext context)
        {
            var sortBy = context.Arguments.FirstOrDefault()?.ToLowerInvariant() ?? "name";
            if (!new[] { "name", "date", "size", "type" }.Contains(sortBy))
                return CommandResult.Fail("ソート指定は name/date/size/type を使用してください。");
            SortChangeRequested?.Invoke(sortBy, context.TargetPane);
            return CommandResult.Ok($"ソート: {sortBy}");
        }

        private CommandResult ExecuteView(CommandExecutionContext context)
        {
            var viewMode = context.Arguments.FirstOrDefault()?.ToLowerInvariant() ?? "details";
            if (!new[] { "list", "details", "tiles", "icons", "large", "medium", "small" }.Contains(viewMode))
                return CommandResult.Fail("表示指定は list/details/tiles/icons/large/medium/small を使用してください。");
            ViewModeChangeRequested?.Invoke(viewMode, context.TargetPane);
            return CommandResult.Ok($"表示モード: {viewMode}");
        }

        private CommandResult ExecuteToggleHidden(CommandExecutionContext context)
        {
            ToggleHiddenRequested?.Invoke(context.TargetPane);
            return CommandResult.Ok("隠しファイル表示を切り替えました");
        }

        #endregion

        #region コマンド実装 - 外部連携

        private static Task<CommandResult> RunExternalCommandAsync(CommandExecutionContext context,
            Func<CommandExecutionContext, CommandResult> execute)
        {
            // 待機中に入力やペインが変わっても、起動先は実行要求時の値を使う。
            var request = new CommandExecutionContext
            {
                CurrentPath = context.CurrentPath,
                Arguments = new List<string>(context.Arguments)
            };
            return ExternalCommandWorker.RunAsync(() => execute(request));
        }

        private static string GetExternalWorkingDirectory(CommandExecutionContext context)
        {
            var path = ResolveFileSystemPath(context.CurrentPath, context.CurrentPath);
            if (!Directory.Exists(path)) throw new DirectoryNotFoundException("フォルダーを開いてから実行してください。");
            return path;
        }

        private CommandResult ExecuteCmd(CommandExecutionContext context)
        {
            StartProcess(TerminalLauncher.CreateCmdStartInfo(GetExternalWorkingDirectory(context)));
            return CommandResult.Ok("コマンドプロンプトを開きました");
        }

        private CommandResult ExecutePowerShell(CommandExecutionContext context)
        {
            var workingDirectory = GetExternalWorkingDirectory(context);
            var executable = PowerShellPathHelper.GetPowerShellPath();
            if (executable == null) return CommandResult.Fail("PowerShellが見つかりません");
            StartProcess(new ProcessStartInfo
            {
                FileName = executable,
                WorkingDirectory = workingDirectory,
                UseShellExecute = true
            });
            return CommandResult.Ok("PowerShellを開きました");
        }

        private CommandResult ExecuteTerminal(CommandExecutionContext context)
        {
            try
            {
                StartProcess(new ProcessStartInfo
                {
                    FileName = "wt.exe",
                    ArgumentList = { "-d", GetExternalWorkingDirectory(context) },
                    UseShellExecute = true
                });
                return CommandResult.Ok("Windows Terminalを開きました");
            }
            catch
            {
                return CommandResult.Fail("Windows Terminalが見つかりません");
            }
        }

        private CommandResult ExecuteVSCode(CommandExecutionContext context)
        {
            var path = ResolveFileSystemPath(context.Arguments.FirstOrDefault() ?? context.CurrentPath, context.CurrentPath);

            try
            {
                StartProcess(new ProcessStartInfo
                {
                    FileName = "code",
                    ArgumentList = { path },
                    UseShellExecute = true
                });
                return CommandResult.Ok($"VS Codeで開きました: {path}");
            }
            catch
            {
                return CommandResult.Fail("VS Codeが見つかりません");
            }
        }

        private CommandResult ExecuteExplorer(CommandExecutionContext context)
        {
            var path = ResolveFileSystemPath(context.Arguments.FirstOrDefault() ?? context.CurrentPath, context.CurrentPath);

            StartProcess(new ProcessStartInfo
            {
                FileName = "explorer.exe",
                ArgumentList = { path },
                UseShellExecute = true
            });
            return CommandResult.Ok($"エクスプローラーで開きました: {path}");
        }

        #endregion

        #region コマンド実装 - 選択・タブ操作

        private CommandResult ExecuteSelect(CommandExecutionContext context)
        {
            var pattern = context.Arguments.FirstOrDefault() ?? "*";
            SelectionRequested?.Invoke(pattern, context.TargetPane);
            return CommandResult.Ok($"選択: {pattern}");
        }

        private CommandResult ExecuteNewTab(CommandExecutionContext context)
        {
            var path = NavigationPathIdentity.ExpandNavigationVariables(context.Arguments.FirstOrDefault() ?? context.CurrentPath);
            bool virtualPath = IsVirtualNavigationPath(path);
            if (!string.IsNullOrEmpty(path) && !virtualPath)
            {
                path = ResolveFileSystemPath(path, context.CurrentPath);
                if (!Directory.Exists(path)) return CommandResult.Fail($"パスが見つかりません: {path}");
                path = Path.TrimEndingDirectorySeparator(path);
            }

            NewTabRequested?.Invoke(path, context.TargetPane);
            return CommandResult.Ok($"新しいタブで開きました: {path}");
        }

        private static bool IsVirtualNavigationPath(string path) =>
            path.StartsWith("shell:", StringComparison.OrdinalIgnoreCase) ||
            path.StartsWith("tag:", StringComparison.OrdinalIgnoreCase) || NetworkBrowserService.IsServer(path);

        private CommandResult ExecuteRefresh(CommandExecutionContext context)
        {
            RefreshRequested?.Invoke(context.TargetPane);
            return CommandResult.Ok("更新しました");
        }

        private CommandResult ExecuteHelp(CommandExecutionContext context)
        {
            var commandName = context.Arguments.FirstOrDefault();

            if (string.IsNullOrEmpty(commandName))
            {
                // 全コマンド一覧（重複を排除）
                var helpText = string.Join("\n", _commands.Values
                    .GroupBy(c => c.Name)
                    .Select(g => g.First())
                    .OrderBy(c => c.Category)
                    .ThenBy(c => c.Name)
                    .Select(c => $"{c.Usage,-25} - {c.Description}"));
                return CommandResult.Ok(helpText);
            }
            else
            {
                // 特定コマンドのヘルプ
                if (_commands.TryGetValue(commandName, out var command))
                {
                    return CommandResult.Ok($"{command.Usage}\n{command.Description}");
                }
                return CommandResult.Fail($"不明なコマンド: {commandName}");
            }
        }

        private CommandResult ExecuteSettings(CommandExecutionContext context)
        {
            SettingsRequested?.Invoke();
            return CommandResult.Ok(LocalizationHelper.GetString("CmdDesc_Settings"));
        }

        #endregion
    }
}
