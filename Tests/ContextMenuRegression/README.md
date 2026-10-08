# ContextMenu regression

Windows上でWPFメニューを実際に開いて検証します。設定保存用のファイル移動権限が必要です。Clipboard出力はテスト用の出力先へ置き換えるため、他のアプリのClipboardを変更しません。設定は専用のGUID付き一時フォルダーへ保存し、ユーザー設定の保存先を変更しません。

```powershell
dotnet restore Tests/ContextMenuRegression/ContextMenuRegression.csproj --ignore-failed-sources -p:NuGetAudit=false
dotnet build Tests/ContextMenuRegression/ContextMenuRegression.csproj --no-restore -m:1 -nodeReuse:false
dotnet Tests/ContextMenuRegression/bin/Debug/net10.0-windows10.0.22621.0/ContextMenuRegression.dll
```

検証対象：Light/DarkのWPF表示、4文脈の操作、Selection順の複数パスコピー、お気に入り追加/削除/JSON順序復元、利用不可のお気に入り、旧メニューの表示設定、Shell列挙開始タイミング、遅延取得中の標準操作、途中終了、取得例外。

お気に入りは実際のSettingsWindowを開き、全般設定ページの「追加」ボタンから、ウィンドウ自身に定義されたContentDialogHostでContentDialogを開いて検証します。テスト用のホストを後付けしません。追加の有効状態、Light/Dark描画、キャンセル、確定、登録済みチェックと選択不可状態、二重追加の防止、保存済みの未知IDと順序の維持、旧右クリック登録メニューの不存在を確認します。`FASTEXPLORER_PICKER_PREVIEW_DIR` に出力先を指定するとダイアログのPNGを保存します。

Shell列挙は制御可能な遅延/失敗に置き換えています。パスコピーは出力文字列と既存Commandへの接続を検証します。実際の第三者Shell Extensionの互換性やOwner Drawはこの検証の対象に含みません。表示時間はWPFレイアウトと初回JIT等を含む参考値です。

Windowsの共有ハンドラーを使う確認は、実行時に `--sharing` を指定します。「アクセスを許可する」を開いた時だけ空の背景サブメニューをフォルダー自身のメニューから補い、「アクセスを削除する」「特定のユーザー…」の表示、再表示でのセッション再利用、メニュー終了時の両セッションの解放を確認します。共有操作自体は実行しません。この確認にはWindowsの共有ハンドラーが利用できる通常のデスクトップ環境が必要です。

同じオプションで従来のWindowsメニューも検証します。実際の背景HMENUへの共有子メニューの補完、背景項目の維持、共有コマンドIDの分離、初期化メッセージの転送、既存の共有子メニューの維持、HMENUの所有権を確認します。
