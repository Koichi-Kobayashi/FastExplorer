# 右クリックメニュー・設定画面・テーマとレイアウトの回帰テスト

`--open-with-only` は `.htm/.slnx` も対象です。未推奨候補のネストしたメニューからの起動、CommandParameterのハンドラーID、メニューを破棄する前のClick、起動失敗の詳細、失敗時に選択画面へ進まないこと、明示的な選択画面の呼び出し、複数選択の非表示を検証します。DebugとReleaseの両構成で実行してください。調査と実GUI検証の範囲は [OpenWithInvocation.md](../../docs/OpenWithInvocation.md) を参照してください。

登録コマンドのオプション、ファイルプレースホルダー、日本語・空白・UNC・パーセント記号、未インストール、同名の別インストールの非代用、未知のShellマクロの保持も検証します。`--open-with-invoke <ファイルパス> <表示名>` は診断用の明示的な実起動モードです。表示名が一意でない場合はエラーとなり、推測で選択しません。通常の回帰テストでは実アプリは起動しません。

`--right-click-selection-only` は、アイコン一覧と詳細一覧で、未選択のファイル・フォルダーへの右クリックが選択表示とメニュー対象を切り替えること、選択済み項目への右クリックが複数選択を保持することをLight／Darkで確認します。実際のメニューから「パスのコピー」を実行し、テスト用の出力先で対象を確認するため、実クリップボードは変更しません。

`--settings-layout-only` は、設定画面の区切り線について、全20色のプリセットとDarkの背景に対するコントラスト、画素境界に揃えた描画も確認します。

`--settings-layout-only` は設定の分類と通常のClickイベントによるページ移動を確認します。移動した日付・ホーム設定の保存、ページ再表示時の値、各項目の共通区切り、アニメーション警告の有無をLight／Darkで検証します。`FASTEXPLORER_SETTINGS_PREVIEW_DIR` を指定すると各ページのPNGを保存します。タグ一覧の実DBはこのモードでは開きません。

Windows上でWPFメニューを実際に開いて検証します。設定保存用のファイル移動権限が必要です。Clipboard出力はテスト用の出力先へ置き換えるため、他のアプリのClipboardを変更しません。設定は専用のGUID付き一時フォルダーへ保存し、ユーザー設定の保存先を変更しません。

```powershell
dotnet restore Tests/ContextMenuRegression/ContextMenuRegression.csproj --ignore-failed-sources -p:NuGetAudit=false
dotnet build Tests/ContextMenuRegression/ContextMenuRegression.csproj --no-restore -m:1 -nodeReuse:false
dotnet Tests/ContextMenuRegression/bin/Debug/net10.0-windows10.0.22621.0/ContextMenuRegression.dll
```

検証対象：Light/DarkのWPF表示、4文脈の操作、Selection順の複数パスコピー、お気に入り追加/削除/JSON順序復元、利用不可のお気に入り、旧メニューの表示設定、Shell列挙開始タイミング、遅延取得中の標準操作、途中終了、取得例外。

お気に入りは実際のSettingsWindowを開き、全般設定ページの「追加」ボタンから、ウィンドウ自身に定義されたContentDialogHostでContentDialogを開いて検証します。テスト用のホストを後付けしません。追加の有効状態、Light/Dark描画、キャンセル、確定、登録済みチェックと選択不可状態、二重追加の防止、保存済みの未知IDと順序の維持、旧右クリック登録メニューの不存在を確認します。`FASTEXPLORER_PICKER_PREVIEW_DIR` に出力先を指定するとダイアログのPNGを保存します。

Shell列挙は制御可能な遅延/失敗に置き換えています。パスコピーは出力文字列と既存Commandへの接続を検証します。実際の第三者Shell Extensionの互換性やOwner Drawはこの検証の対象に含みません。表示時間はWPFレイアウトと初回JIT等を含む参考値です。

Light/Darkでお気に入り一覧の選択色がテーマカラーの変更に追従することと、ダイアログの追加・キャンセルボタンを押した状態のバインド診断も確認します。WPF-UIのButtonテンプレートでは、ボタン自身のForegroundを変更する押下トリガーのPressedForeground参照にRelativeSource Selfが必要です。ローカルのwpfui側を修正・再ビルドしてから本テストを実行してください。

Windowsの共有ハンドラーを使う確認は、実行時に `--sharing` を指定します。「アクセスを許可する」を開いた時だけ空の背景サブメニューをフォルダー自身のメニューから補い、「アクセスを削除する」「特定のユーザー…」の表示、再表示でのセッション再利用、メニュー終了時の両セッションの解放を確認します。共有操作自体は実行しません。この確認にはWindowsの共有ハンドラーが利用できる通常のデスクトップ環境が必要です。

同じオプションで従来のWindowsメニューも検証します。実際の背景HMENUへの共有子メニューの補完、背景項目の維持、共有コマンドIDの分離、初期化メッセージの転送、既存の共有子メニューの維持、HMENUの所有権を確認します。

「プログラムから開く」の確認は `--open-with-only` を指定します。このPCの実際の関連付けを使い、.txt／.md／.csvと未知の拡張子の候補、推奨順、同じ表示名の別ハンドラー、遅延取得中の終了と再表示、Light／Dark、アイコン、WPFのクリックから起動処理までを検証します。日本語と空白を含むテストファイルをShellの選択データへ変換し、各候補へ渡すパスとハンドラーの同一性・STAを確認します。外部アプリの起動部分だけを差し替えるため、実アプリは起動しません。

`--menu-theme-only` はLight／Darkに独自の背景・文字・枠色を指定し、ネットワーク機器の右クリックメニューと、Open With／Shell extensionsの読み込み中Popupを確認します。取得を意図的に待たせ、結果が届く前のPopupの実際の背景・枠がテーマと一致することを検証します。機器やアプリは起動しません。

`--open-with-probe <出力JSONパス>` はNONE／RECOMMENDEDの実機候補、表示名、アイコン場所・復号結果・画素ハッシュを保存します。設定・既定アプリ・クリップボードは変更しません。旧候補取得メソッドが存在する版では旧実装も比較でき、削除後の版ではLegacyはnullになります。置き換え前の実測結果は `docs/open-with-comparison.json` に保存済みです。再調査時は別の出力パスを指定してください。

```powershell
dotnet Tests/ContextMenuRegression/bin/Debug/net10.0-windows10.0.22621.0/ContextMenuRegression.dll --open-with-only
dotnet Tests/ContextMenuRegression/bin/Debug/net10.0-windows10.0.22621.0/ContextMenuRegression.dll --open-with-probe Tests/bin/open-with-current.json
```
