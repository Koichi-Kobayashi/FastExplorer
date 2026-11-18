# 回帰テスト一覧

各プロジェクト名は検証対象を表します。Regressionは、修正した不具合の再発や既存機能の破損がないことを確認する「回帰テスト」の意味です。プロジェクト名をクリックすると、日本語の説明と個別の実行手順を確認できます。

## プロジェクトと検証対象

| プロジェクト | 何をテストするか |
| --- | --- |
| [ArchiveExtractionRegression](ArchiveExtractionRegression/README.md) | 展開サブメニュー・4種類の展開・パスワード・キャンセル・更新後のフォルダー選択 |
| [BreadcrumbRegression](BreadcrumbRegression/README.md) | パンくずリストの表示・パス入力・移動 |
| [CloudStatusRegression](CloudStatusRegression/README.md) | クラウド同期状態の表示・キャッシュ・アイコン更新 |
| [ColorDateNavigationRegression](ColorDateNavigationRegression/README.md) | 色の変換・日時表示・パス移動・キャッシュと保存の再試行 |
| [CommandBarRegression](CommandBarRegression/README.md) | コマンドバーの解析・実行・入力保持・候補表示 |
| [ContextMenuRegression](ContextMenuRegression/README.md) | 右クリックメニュー・設定画面・テーマとレイアウト |
| [DragDropRegression](DragDropRegression/README.md) | ドラッグ＆ドロップ・複数選択・イベント処理 |
| [ExplorerStateRegression](ExplorerStateRegression/README.md) | 最近使った項目・クイックアクセス・プレビュー・属性の更新 |
| [FailureRecoveryRegression](FailureRecoveryRegression/README.md) | 例外からの復旧・エラーログ・言語変更・タグ移動 |
| [FileIoResponsivenessRegression](FileIoResponsivenessRegression/README.md) | コピー・移動・新規作成などのファイル操作中のUI応答性 |
| [FileNameDateWindowRegression](FileNameDateWindowRegression/README.md) | ファイル名検証・日時と作成日時順・ウィンドウ復元・常駐再表示 |
| [FileOperationsRegression](FileOperationsRegression/README.md) | コピー・移動・削除・圧縮展開・元に戻す／やり直しのデータ保全 |
| [FolderLoadRegression](FolderLoadRegression/README.md) | フォルダー読み込み・一覧切り替え・大量項目の表示と更新 |
| [GroupingTabTransferRegression](GroupingTabTransferRegression/README.md) | 種類・名前・日時のグループ表示と別ウィンドウへのタブ移動 |
| [GuiE2E](GuiE2E/README.md) | 専用ホストと実キー・マウスによる基本ファイル操作の対話式検証（通常回帰テストとは別実行） |
| [MetadataRegression](MetadataRegression/README.md) | 日時・属性・サイズ・色・タグなどのメタデータと表示更新 |
| [NetworkRegression](NetworkRegression/README.md) | ネットワーク探索・UNC移動・キャッシュ・タイムアウトとキャンセル |
| [OneDriveRegression](OneDriveRegression/README.md) | OneDriveアカウントと保存先の検出・重複排除・アクセス失敗 |
| [PathFavoritesShellRegression](PathFavoritesShellRegression/README.md) | パス補完・仮想フォルダー移動・お気に入り保存・外部シェル起動 |
| [PersistenceRegression](PersistenceRegression/README.md) | タグDBの整合性・設定保存と読み込み・破損データの保全 |
| [ResidentRegression](ResidentRegression/README.md) | 常駐・プロセス間通信・再表示・終了と設定の復元 |
| [RuntimeWarningsRegression](RuntimeWarningsRegression/README.md) | WPFのバインドや一覧操作に伴う実行時警告 |
| [ShellOverlayRegression](ShellOverlayRegression/README.md) | Windows Shellのオーバーレイアイコン・キャッシュ・変更通知 |
| [SortingTagHistoryRegression](SortingTagHistoryRegression/README.md) | 列の並べ替え・タグの識別・移動履歴・ドロップと新規作成 |
| [StartupResponsivenessRegression](StartupResponsivenessRegression/README.md) | 起動時のフォルダー・タグ・アイコン処理とUI応答性 |
| [StatusBarRegression](StatusBarRegression/README.md) | 項目数・選択数・サイズ・読み込み状態のステータス表示 |
| [StorageTransferPreviewRegression](StorageTransferPreviewRegression/README.md) | 設定とタグの保存・ファイル転送・シェル起動・画像プレビュー |
| [TabActivityRegression](TabActivityRegression/README.md) | 非表示タブの自動更新・保留条件・分割ペインでのタブ数判定 |
| [TabDisplayRegression](TabDisplayRegression/README.md) | タブ表示・分割ペイン・グループ・復元・一覧の列と表示密度 |
| [TagUiWorkRegression](TagUiWorkRegression/README.md) | タグ画面のDB処理・キャンセル・要求の競合とUI応答性 |
| [UiWorkRegression](UiWorkRegression/README.md) | 大量一覧の並べ替え・ホーム読み込み・履歴操作とUI応答性 |

## 実行方法

リポジトリ直下から、対象プロジェクトを指定して実行します。Windows / .NET 10 SDKと、各プロジェクトが参照するローカルDLLが必要です。これらはコンソール形式の検証プログラムなので、dotnet testではなくdotnet runで実行します。

~~~powershell
./scripts/Invoke-LoggedCommand.ps1 -Name path-favorites-shell-build -Command @('dotnet', 'build', 'Tests/PathFavoritesShellRegression/PathFavoritesShellRegression.csproj', '-m:1', '-nr:false', '-p:UseSharedCompilation=false')
./scripts/Invoke-LoggedCommand.ps1 -Name path-favorites-shell-tests -Command @('dotnet', 'run', '--no-build', '--no-restore', '--project', 'Tests/PathFavoritesShellRegression/PathFavoritesShellRegression.csproj')
~~~

出力ログはリポジトリ直下の logs/ に保存されます。成功・失敗はコンソール出力と終了コードで確認できます。個別実行オプション、テストデータの保存先、Windows機能や通信の実行条件は、各プロジェクトのREADMEを参照してください。

## プロジェクト名の対応

追加した順番を表す名前を、検証対象に基づく名前へ変更しました。下記6プロジェクトのREADMEには各ケースの日本語一覧があり、実行結果にも同じ日本語名を表示します。

| 以前の名前 | 現在の名前 |
| --- | --- |
| AdditionalBugRegression | PathFavoritesShellRegression |
| BugFixRegression | ColorDateNavigationRegression |
| MoreBugFixRegression | StorageTransferPreviewRegression |
| ThirdBugFixRegression | GroupingTabTransferRegression |
| FourthBugFixRegression | SortingTagHistoryRegression |
| FifthBugFixRegression | FileNameDateWindowRegression |
