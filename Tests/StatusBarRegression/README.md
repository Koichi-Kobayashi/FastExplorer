# ステータス表示の回帰確認

Windows / .NET 10 SDK とアプリの参照DLLが必要です。

```powershell
dotnet run --project Tests/StatusBarRegression/StatusBarRegression.csproj
```

実際のタブ用ViewModelと共通XAMLテンプレートを使い、未選択、ファイル・フォルダー単独、
複数・混合選択、選択解除、削除・一覧差し替え、サイズ・パス更新、左右ペインとタブの独立性、
遅延サイズ取得、8言語、Light/Darkの狭い幅とTooltip・ContextMenuのCommand参照を確認します。
コピー処理の出力先だけを差し替え、完全なパスが渡されることを検証します。
クリップボードとユーザーの設定・DBは変更しません。テストファイルと設定は専用Temp領域に作成します。

任意の出力ディレクトリを引数に渡すと表示をPNGに保存します。
アプリ全体のマウス操作は別途確認が必要です。
