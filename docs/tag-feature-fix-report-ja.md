# タグ機能の調査・修正報告（2026-10-14）

## 現状調査と再利用した実装

タグ定義はSQLiteの `tag_keys`、共通タグは `tags`、パスとの関連付けは `tag_assignments` に保存されている。検索用仮想パスは `tag:{key}`。表示名の変更ではキーを変更しない。保存形式やスキーマは変更していない。

`TagKeysRepository`、`TagAssignmentsRepository`、`TagLookupRepository` が定義・付与・照会を担当する。`TagDatabaseService` はSQLite処理をバックグラウンドで実行し、`TagCollectionLoader` は古い非同期読込による表示の上書きを防ぐ。パス照合には既存の `WINDOWS_PATH` コレーションを使用する。

実装済みだった新規タグ作成、作成後の自動付与、親ウィンドウ中央表示、Light／Dark・アクセント適用、メッセージボックス中央表示、色選択画面、タグ管理行のレイアウト、設定／子ダイアログのEsc処理は再実装していない。新規作成は `TagCreationFlow` を再利用した。

ファイル一覧ではタグ付与メニューが既にあったが、チェック表示がなく、複数選択では対象ごとに反転していた。Top／Sideタブにフォルダータグの操作メニュー・ラベルはなく、Tooltipは `ParentPath` を表示していた。

## 今回の変更と不具合の原因

| 対象 | 変更・原因 |
|---|---|
| チェック付きメニュー | WPF-UIの既存 `MenuItem.IsCheckable`／`IsChecked` と既存テンプレートを使用。サブメニューを開くたびに定義・付与状態をDBから読む。 |
| 複数選択 | 全対象に付与済みだけチェックする。MenuItemのチェック値はboolのため、混在は未チェック表示。クリック時に最新状態をトランザクション内で判定し、全付与なら全解除、それ以外は全付与する。 |
| 二重実行防止 | DB変更は従来のClickハンドラーだけで実行する。Checked／Uncheckedイベントに保存処理を追加せず、WPFがクリック時に反転したIsCheckedを再反転判定に使わない。単一対象の付与・解除は既存Repositoryをそのまま使う。 |
| Top／Sideタブのメニュー | ファイル一覧の同じメニュー生成処理を再利用。右クリックしたタブのCurrentPathをスナップショットする。作成・管理の両方を追加する。 |
| 非アクティブタブ | 両表示方式にあった「右クリックで選択を切り替える」既存処理を変更。メニューのPlacementTarget／Tagに対象タブを保持し、選択を維持する。 |
| ロック／グループ／Split | ロックはナビゲーション・閉じる動作の既存制約を維持し、タグ操作を妨げない。Single／Splitのタブコレクションを同じ通知で扱う。グループの色・開閉状態をタグ処理では変更しない。 |
| 仮想フォルダー | ホーム、shell:、tag:、ネットワークルート／サーバーではタブのタグメニューを非表示。通常の絶対フォルダーパス（UNC共有を含む）は対象とする。 |
| ラベル | DBの既存sort_order・display_name順を使用し、同順位・同名のキーを最終比較に追加。代表名の先頭3書記素を `[個人開]`、複数は `[個人開 +2]` と表示する。StringInfoで絵文字・結合文字を分割しない。 |
| レイアウト | ラベルはテーマの中性色。グループ色を転用しない。Topの自動幅ではラベルを表示し、固定幅／Sideの幅が狭い場合はラベルを隠す。既存の操作列とタイトル列を維持する。 |
| Tooltip | `TagToolTip` を両表示方式に使用。フルパス＋すべてのタグ名を表示し、タグなしならパスだけ。ラベル非表示でも情報を残す。言語切替時も見出しを再通知する。 |
| 通知 | 既存の2種類の通知に変更キー・対象パスを追加。定義の作成・編集・削除、メニューの付与・解除、ダイアログ保存・自動付与の成功後に通知する。割当編集の通知欠落も補った。 |
| 同期・キャッシュ | 同じパスの複数タブのラベル／Tooltip、関連する一覧のバッジ、表示中のタグ管理一覧を更新する。タグ情報をセッションへ保存せず、パスから取得する。タブの初期読込をまとめ、世代番号で古い結果を破棄する。一覧バッジも古い更新を破棄する。 |
| F5の根本原因 | DBから検索結果を生成する処理自体は既にあった。SingleモードのF5ハンドラーの更新呼出しがコメントアウトされ、一方のハンドラーはキーを処理済みにして終了していた。 |
| F5修正 | キーボードとツールバーを同じRefresh処理へ接続。Splitではアクティブペインを対象にする。更新はタグキーから関連パスを再取得し、既存の一覧差分更新でソート・残存項目の選択／スクロールを維持する。更新時に検索フィルターをクリアしない。 |
| タグ検索の自動更新 | 通知されたキーに一致する開いている検索結果だけを再取得する。無関係の検索を更新しない。従来の引数なし通知との互換性は維持した。 |
| 多言語 | 新規 `ManageTags` キーをRESWの全8言語（ja、en、de、es、fr、hi、ko、zh-Hans）へ追加。それ以外は既存キーを再利用した。 |

## 変更ファイル

- `FastExplorer/Controls/SideTabStrip.xaml`
- `FastExplorer/Controls/SideTabStrip.xaml.cs`
- `FastExplorer/Data/TagLookupRepository.cs`
- `FastExplorer/Helpers/Converter/TabTagWidthConverter.cs`
- `FastExplorer/Models/ExplorerTab.cs`
- `FastExplorer/Services/TabTagPresentation.cs`
- `FastExplorer/Services/TagChangeEventArgs.cs`
- `FastExplorer/Services/TagAssignmentsChangeNotifier.cs`
- `FastExplorer/Services/TagChangeNotifier.cs`
- `FastExplorer/Services/TagDatabaseService.cs`
- `FastExplorer/ShellContextMenu/FilesContextMenuWrapper.cs`
- `FastExplorer/Strings/{de-DE,en-US,es-ES,fr-FR,hi-IN,ja-JP,ko-KR,zh-Hans}/Resources.resw`（8ファイル）
- `FastExplorer/ViewModels/Pages/ExplorerViewModel.cs`
- `FastExplorer/ViewModels/Pages/TagsSettingsViewModel.cs`
- `FastExplorer/ViewModels/Windows/TagCreateDialogViewModel.cs`
- `FastExplorer/ViewModels/Windows/TagEditDialogViewModel.cs`
- `FastExplorer/ViewModels/Windows/TagKeyEditDialogViewModel.cs`
- `FastExplorer/Views/Pages/ExplorerPage.xaml`
- `FastExplorer/Views/Pages/ExplorerPage.xaml.cs`
- `FastExplorer/Views/Pages/SettingsPage/TagsSettingsPage.xaml.cs`
- `FastExplorer/Views/Windows/SettingsWindow.xaml.cs`
- `FastExplorer/Views/Windows/TagManagementFlow.cs`
- `Tests/ContextMenuRegression/Program.cs`
- `Tests/TabDisplayRegression/Program.cs`
- `Tests/TabDisplayRegression/TabDisplayRegression.csproj`（設定画面の実アイコンをテストへ組み込む）
- `Tests/TabDisplayRegression/FolderTagChecks.cs`
- `Tests/TabDisplayRegression/TabGroupChecks.cs`
- `Tests/TabDisplayRegression/TabLockChecks.cs`
- 本報告書

## 検証

SQLiteと設定ファイルは一時領域のfixtureを使い、ユーザーの実タグデータへ書き込んでいない。タブ回帰テストでは実設定ファイルの内容・更新時刻が変わらないことも検査する。テストの一時領域は必要に応じてリポジトリ内の専用ディレクトリへ移した。

ビルドは `dotnet build ... --no-restore -m:1 -nr:false` で実行する。並列MSBuildノードの環境上の失敗と、実行中テストDLLをコピーしようとしたロック失敗の後、ビルド・テストを順番に実行した。

- FastExplorer／ContextMenuLibrary：ビルド成功、警告・エラー0。
- TabDisplayRegressionの既存全体：4,661チェック成功。
- TabDisplayRegression `--folder-tags-only`：Light／Dark、145チェック成功。混在／全付与、メニュー再表示、対象スナップショット、Unicode、キー不変の改名、ゼロ件、連続更新、関連検索だけの自動更新、非アクティブ／ロック／グループ、同じフォルダーの複数タブ、Split左右、通常F5、狭幅、管理メニューから既存タグ設定画面への遷移を検証。
- タグ付きTop／Sideの描画画像を生成し、Light-Top／Dark-Sideの見た目を確認した。
既存の回帰プロジェクト20個をビルド・実行した。全体実行は19個成功、ContextMenuRegressionだけ既存のお気に入り欄の描画待ちで停止した。変更前コミット `69a1ba7` を検証用コピーでビルドし、同じ `Picker UI did not settle`（CheckFavoriteColors）を再現した。タグに無関係な本体変更は追加していない。

| スイート | 結果 |
|---|---|
| TabDisplayRegression | 全体4,661チェック成功、タグ追加ケースは別途実行 |
| TagUiWorkRegression | 14 audits／50 assertions、成功 |
| ContextMenuRegression | 全体は上記の既存停止。タグ関連実行と所有者・テーマ・中央表示48、タグ行402、色選択92、お気に入りダイアログ436チェックは成功 |
| UiWorkRegression | 10 audits／18 assertions、成功 |
| FolderLoadRegression | 5 checks／10 assertions、成功 |
| DragDropRegression | パス・WPFルーティング・ヘッダー・ドラッグ保護、成功 |
| PersistenceRegression | 10 audits／46 assertions、成功 |
| ExplorerStateRegression | 10 audits／49 assertions、成功 |
| RuntimeWarningsRegression | ソート189ケース、キー・選択・描画・独立ペイン、成功 |
| StartupResponsivenessRegression | 16 audits／297 assertions、成功 |
| CommandBarRegression | 732チェック、成功 |
| StatusBarRegression | 181チェック、成功 |
| MetadataRegression | 10 audits／24 assertions、成功 |
| BreadcrumbRegression | 306チェック、成功 |
| PathFavoritesShellRegression | 10 audits／55 assertions、成功 |
| FailureRecoveryRegression | 10 audits／70 assertions、成功 |
| FileIoResponsivenessRegression | 11 audits／34 assertions、成功 |
| FileOperationsRegression | 1,061 assertions、成功。一時fixture内のジャンクション作成はサンドボックス制約を外して再実行した |
| OneDriveRegression | 25チェック、成功 |
| NetworkRegression | 28チェック、成功 |

ContextMenuRegressionのビルドではNuGet脆弱性情報の取得先に接続できないNU1900が1件出た（コンパイルエラー0）。パッケージの追加・バージョン変更はしていない。全8言語のRESWキーの存在・重複・非空値も検証済み。

## 回帰・制約

作成ダイアログの所有者・中央表示・テーマ・Esc、タグ管理行、子ダイアログ優先順位などは既存回帰テストを使用する。関連ダイアログ本体やWPF-UI本体は変更していない。

既存仕様として、パスに付与中のタグ定義は削除できない。この保護を維持し、削除検証では解除後に定義を削除した。

物理マウスによるすべてのD&D組合せ、実モニターの異なるDPI、実アプリを完全終了・再起動しての手動確認、全8言語での画面操作は未実施。自動テストはWPFイベント・描画、既存のセッション／永続化fixture、各RESWの整合性を対象とする。選択・スクロールの保持は、残存項目を同じオブジェクトで維持する既存差分更新の範囲で行う。
