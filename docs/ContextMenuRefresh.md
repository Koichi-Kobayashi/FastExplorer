# ContextMenu刷新

## 調査した既存構造

- 空白領域は `ListViewEmptyAreaContextMenu.xaml` とコードビハインドで構築。レイアウト・並べ替え・グループ・更新・新規作成・貼り付けショートカット・ピン留め・ターミナル・プロパティを保持した。
- 選択項目は `FilesContextMenuWrapper.ShowCustomContextMenu` が共通で生成。既定アプリ名・アプリ候補・タグ・ZIP圧縮/展開・削除・プロパティの既存処理を再利用した。
- コピー・切り取りは `ExplorerViewModel.CopyItemsCommand` / `CutItemsCommand`。FileDropと切り取り用の既存Clipboard処理を再利用。
- リネーム開始は `ExplorerPage.StartRename`、実際の変更は既存 `RenameItemCommand`。フォルダー移動は既存 `NavigateToPathCommand`。
- タブ生成は `CreateTabInternal`、新ウィンドウは既存の実行ファイル検索・引数生成・プロセス起動を再利用。Top/Side別の処理は追加していない。
- Shellは `FilesContextMenu` と `ThreadWithMessageQueue` に既存実装がある。対象項目は `GetUIObjectOf`、背景は `CreateViewObject`、列挙は `QueryContextMenu`、実行は `InvokeCommand`。
- 旧Windowsメニューは既存 `ShellContextMenuService` と背景用ネイティブ処理を再利用。
- WPF-UI MenuItem、テーマBrush、既存サブメニュースタイル処理を保持。設定保存は既存 `WindowSettingsService` のJSONと原子的書き込みを利用。

## 表示ルール

| 文脈 | 表示する操作 | 非表示にした操作 |
|---|---|---|
| 空白領域 | レイアウト、並べ替え、グループ、更新、新規作成、貼り付け、ショートカット貼り付け、サイドバー/スタートへの登録、ターミナル、プロパティ | 開く、アプリを指定して開く |
| 単一ファイル | 既定アプリで開く、候補がある場合のアプリ指定、切り取り、コピー、パスコピー、名前変更、タグ、圧縮、ZIP展開、削除、プロパティ | 新規作成、ターミナル |
| 単一フォルダー | 開く、新タブ、新ウィンドウ、切り取り、コピー、パスコピー、名前変更、ターミナル、タグ、圧縮、削除、プロパティ | 新規作成、アプリ指定 |
| 複数選択 | 切り取り、コピー、全パスコピー、一括タグ、まとめて圧縮、削除、複数対象のShellプロパティ | 開く、アプリ指定、新規作成、ターミナル、単一リネーム |

複数選択の一括起動は同じ拡張子でも表示しない。ファイルに対する旧ターミナル操作は親フォルダーを開いていたため、背景と単一フォルダーに集約した。ZIPの展開は単一ZIPに限定し、複数項目で最初のZIPだけを処理しないようにした。ZIPも圧縮対象にできる。

## 共通化とお気に入り

`FilesContextMenuWrapper.Modern.cs` が標準操作の追加、固定IDの付与、お気に入り、Shellサブメニュー、旧メニューへの導線を共通で扱う。4種類のメニューをコピーして増やしてはいない。

全般設定の「よく使う操作」にある「追加」から、ContentDialogのチェック式一覧で操作を選んで登録する。メニュー項目の右クリックによる登録は廃止し、項目への登録用ContextMenuの付与とお気に入りへのコピーを削除した。登録された操作は「★ よく使う操作」のサブメニューに表示する。表示条件・有効状態・Command.CanExecuteを満たす現在のメニュー項目から生成し、利用不可の操作や空のセクションは表示しない。タグのお気に入りは既存のタグメニュー生成関数を再利用し、候補取得・一括付与を共有する。

`BuiltIn.CopyPath`、`BuiltIn.Open`、`BuiltIn.Rename` などの固定IDを `WindowSettings.ContextMenuFavorites` に順序付きリストとして保存する。表示文字列は識別キーに使わない。全般設定の「よく使う操作」で上下ボタンによる順序変更と削除ができる。JSONに順序を保存して再起動後も復元する。D&D並べ替えは追加していない。

パスコピーは引用符を付けないフルパス。複数選択は既存Selection順で1行1件。コピー/切り取りのファイル操作とは別のテキストコピーである。

### 設定画面からの登録

調査結果：保存形式は `WindowSettings.ContextMenuFavorites: List<string>`。FavoriteContextCommandという永続化モデルは存在しない。従来の登録は `CompleteModernMenu` が各MenuItemに副ContextMenuを付ける方式であり、これを削除した。既存の `RootContentDialog` と `ContentDialog.ShowAsync` に追加画面を載せる。

設定は独立したSettingsWindowで開くため、このウィンドウにも専用の `RootContentDialog` を配置する。メインウィンドウのホストだけでは設定ページのボタンから表示できない。回帰テストはSettingsWindowそのものを開き、実際のホストと全般ページの接続を検証する。

候補は `ContextCommandCatalog` の既存組み込みID19件を使い、表示名もこの定義から取得する。ダイアログの候補モデルは保存モデルではなく、その表示に必要なID・表示名・登録済み状態・チェック状態だけを持つ。登録済みはチェック済み・選択不可で「登録済み」と表示し、未登録の操作を選ぶまで追加を無効化する。複数選択を追加でき、キャンセルでは保存しない。上へ・下へ・削除は既存処理を維持する。

追加確定時に保存済みリストを再取得し、既知の組み込みIDのみ、HashSetによる重複判定を通過した操作を末尾へ追加する。保存形式・既存ID・順序は変更せず、候補にない旧IDも消さない。Shellのcanonical verbは取得可能だがhandler CLSIDとの安定した組み合わせと復元処理がないため、Shell拡張は登録候補にしない。数値command IDや表示名だけで登録する処理は追加しない。

今回の変更ファイル（リポジトリ相対パス）：

- `FastExplorer/Models/ContextCommandCatalog.cs`
- `FastExplorer/ShellContextMenu/FilesContextMenuWrapper.Modern.cs`
- `FastExplorer/ViewModels/Pages/ContextCommandPickerViewModel.cs`
- `FastExplorer/ViewModels/Pages/SettingsViewModel.ContextMenu.cs`
- `FastExplorer/Views/Pages/SettingsPage/ContextCommandLabelConverter.cs`
- `FastExplorer/Views/Pages/SettingsPage/ContextCommandPicker.xaml`
- `FastExplorer/Views/Pages/SettingsPage/ContextCommandPicker.xaml.cs`
- `FastExplorer/Views/Pages/SettingsPage/GeneralSettingsPage.xaml`
- `FastExplorer/Views/Pages/SettingsPage/GeneralSettingsPage.xaml.cs`
- `Tests/ContextMenuRegression/ContextCommandPickerRegression.cs`
- `Tests/ContextMenuRegression/ContextMenuRegression.csproj`
- `Tests/ContextMenuRegression/Program.cs`
- `Tests/ContextMenuRegression/README.md`
- `docs/ContextMenuRefresh.md`

検証：通常のContextMenuRegressionで設定ページからの追加ダイアログ表示、Light/Dark描画、キャンセル、確定、登録済み状態、重複登録防止、旧ID・順序の維持、並べ替え・削除、旧登録メニューの不存在、既存メニュー操作を確認する。`FASTEXPLORER_PICKER_PREVIEW_DIR` を指定すればプレビューPNGを保存する。

## Shellの遅延ロード

最初のメニュー生成時にはShellセッションを作らない。「Shell extensions」を開いた時だけ `ShellMenuLoader` を呼ぶ。ロード中は「読み込み中...」を表示し、既存のメッセージループ付きSTAスレッドでCOM処理を実行する。外側のメニューをShell列挙完了まで待たせない。

ネストしたShellサブメニューも、そのサブメニューを開いた時に `WM_INITMENUPOPUP` を `IContextMenu3` / `IContextMenu2` へ転送して列挙する。標準Shell verbの重複、空ラベル、Owner Draw項目を独自メニューから除外し、Shellが返す無効・チェック状態を反映する。

空白領域の `Windows.Share`（「アクセスを許可する」）を開いても子項目が空の場合だけ、現在のフォルダー自身のShellメニューを追加取得して共有サブメニューを補う。表示した子項目のロードと実行には追加セッションを使い、既存の背景メニューと同様に閉じた後、実行完了を待って解放する。`ContextMenuRegression --sharing` ではWindowsの実ハンドラーを使って2つの子項目の表示、遅延取得、再表示、解放を確認し、共有設定を変更するコマンドは実行しない。

従来のWindowsメニューでも `NativeBackgroundSharingMenu` が空または空ラベルの仮項目だけの共有サブメニューを補う。親フォルダーの `IShellFolder` と相対PIDLからフォルダー自身のメニューを取得し、共有サブメニューのHMENUを背景メニューへ移す。操作番号は背景を `1..0x3FFF`、追加分を `0x4000..0x7FFF` に分け、共有の描画・初期化メッセージと実行を追加セッションへ転送する。従来メニューは既存の同梱 `ContextMenuLibrary` を使用し、独自メニューのVanara側とは独立した経路である。

メニューを閉じた後に取得が完了したセッションは破棄する。コマンド実行開始を記録してからメニューを閉じ、実行完了後に解放する。COM解放とHMENU破棄は所有STAへ戻し、WPFスレッドで遅い拡張の終了を待たない。取得失敗時のSTAも終了する。

読み込み結果の置換中もプレースホルダーを残し、サブメニューが一瞬空になってWPFが閉じることを避ける。失敗時は説明を表示し、標準操作を維持する。

## Shell識別と互換性の範囲

実行用の数値command IDは取得したShellセッションの寿命内だけで使用し、保存しない。既存APIからcanonical verbを得られても、ハンドラーCLSIDとの安定した組み合わせを取得できないため、Shellコマンドのお気に入り登録・復元は今回は対応していない。別コマンドを誤実行する識別方法は採用していない。

Owner Draw、独自描画、すべてのネイティブWindow Messageを必要とする拡張の完全互換、ハンドラー単位の障害隔離、ShellHost別プロセス化は未対応。通常のCOM例外を扱っても、ネイティブDLLによるプロセスクラッシュを隔離できるものではない。インストール済み第三者拡張ごとの互換性は別途実機確認が必要。

「従来のWindowsメニューを表示」を末尾に追加し、既存ネイティブメニューを呼び出す。全般設定でこの項目を非表示にできる。メインメニューは常に独自メニューとし、旧設定のメニュー種類も読み込み時にCustomへ移行する。

## 検証

- 本体と検証プロジェクトのビルド：警告0、エラー0。
- `ContextMenuRegression`：66項目成功。実際のWPFメニュー、Light/Dark、4文脈、複数フルパスのClipboard出力形式、お気に入り登録/解除/順序のJSON復元、不適用お気に入り、旧メニュー表示設定、遅いShellの模擬、読み込み途中の終了、Shell例外を確認。
- `TabDisplayRegression`：1634項目成功。Top/Side、Single/Split、セッション、Command、Light/DarkのWPF表示を確認。
- `FileOperationsRegression`：`CheckUiSynchronization` の「Split disable retained removed right-tab handler」で失敗。HEADの変更前タブViewModelを使った比較ビルドでも同じ箇所が失敗したため、今回の対象外として維持した。全項目成功とは扱っていない。
- 実表示を含む測定例：Light初回657ms、Dark260ms。どちらも標準メニュー表示までのShell列挙0回。JIT、関連付け検索、WPFレイアウトを含む検証環境の参考値で、刷新前との速度比較ではない。遅いShell取得は未完了のまま標準操作が有効になることを別途検証した。
- Clipboardの実出力は最初の62項目の実動作テストでも確認。最終回帰テストは他のアプリとの干渉を避けるため出力先を検証用に置換する。
- 旧Windowsメニューは呼び出し経路を再利用。第三者拡張のコマンド実行やネイティブ描画の完全互換を自動テストで保証したものではない。

## 変更したファイル

- `FastExplorer/ShellContextMenu/FilesContextMenuWrapper.cs`
- `FastExplorer/ShellContextMenu/FilesContextMenuWrapper.Modern.cs`（追加）
- `FastExplorer/ShellContextMenu/ListViewEmptyAreaContextMenu.xaml.cs`（XAML本体は維持）
- `FastExplorer/ShellContextMenu/FilesContextMenu.cs`
- `FastExplorer/ShellContextMenu/Win32ContextMenu.cs`
- `FastExplorer/ViewModels/Pages/ExplorerPageViewModel.cs`
- `FastExplorer/ViewModels/Pages/ExplorerPageViewModel.ContextMenu.cs`（追加）
- `FastExplorer/ViewModels/Pages/SettingsViewModel.cs`
- `FastExplorer/ViewModels/Pages/SettingsViewModel.ContextMenu.cs`（追加）
- `FastExplorer/Services/WindowSettingsService.cs`
- `FastExplorer/Views/Pages/ExplorerPage.xaml.cs`
- `FastExplorer/Views/Pages/SettingsPage/GeneralSettingsPage.xaml`
- `FastExplorer/Views/Pages/SettingsPage/GeneralSettingsPage.xaml.cs`
- `FastExplorer/Views/Pages/SettingsPage/ContextCommandLabelConverter.cs`（追加）
- `Tests/ContextMenuRegression/ContextMenuRegression.csproj`（追加）
- `Tests/ContextMenuRegression/Program.cs`（追加）
- `Tests/ContextMenuRegression/README.md`（追加）
- `docs/ContextMenuRefresh.md`（追加）
