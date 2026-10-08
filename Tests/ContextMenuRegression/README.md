# ContextMenu regression

Windows上でWPFメニューを実際に開いて検証します。設定保存用のファイル移動権限が必要です。Clipboard出力はテスト用の出力先へ置き換えるため、他のアプリのClipboardを変更しません。設定は専用のGUID付き一時フォルダーへ保存し、ユーザー設定の保存先を変更しません。

```powershell
dotnet restore Tests/ContextMenuRegression/ContextMenuRegression.csproj --ignore-failed-sources -p:NuGetAudit=false
dotnet build Tests/ContextMenuRegression/ContextMenuRegression.csproj --no-restore -m:1 -nodeReuse:false
dotnet Tests/ContextMenuRegression/bin/Debug/net10.0-windows10.0.22621.0/ContextMenuRegression.dll
```

検証対象：Light/DarkのWPF表示、4文脈の操作、Selection順の複数パスコピー、お気に入り追加/削除/JSON順序復元、利用不可のお気に入り、旧メニューの表示設定、Shell列挙開始タイミング、遅延取得中の標準操作、途中終了、取得例外。

Shell列挙は制御可能な遅延/失敗に置き換えています。パスコピーは出力文字列と既存Commandへの接続を検証します。実際の第三者Shell Extensionの互換性やOwner Drawはこの検証の対象に含みません。表示時間はWPFレイアウトと初回JIT等を含む参考値です。
