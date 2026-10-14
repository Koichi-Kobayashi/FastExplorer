# タブのフォルダータグ対応・追加確認（2026-10-14）

## 1. 変更ファイル

今回の依頼に重なる機能は、直前のコミット `69412cb` で実装済みだった。共通処理を調査し、重複実装せず次の不足だけを補った。

- `FastExplorer/Controls/SideTabStrip.xaml`：ラベルを12 DIP・テーマの副次テキスト色へ変更。
- `FastExplorer/Views/Pages/ExplorerPage.xaml`：Topも同じ小さな中性色に統一。WidthとMaxWidthから表示可否を判定。
- `FastExplorer/Views/Pages/ExplorerPage.xaml.cs`：SplitのSideタブ右クリックで親ペインがアクティブになる入力処理を抑止。
- `FastExplorer/Helpers/Converter/TabTagWidthConverter.cs`：自動幅にMaxWidthの制限がある場合も考慮。
- `FastExplorer/ShellContextMenu/FilesContextMenuWrapper.cs`：新規作成にも、一覧照会・付与解除と同じタグサービスを渡す。
- `Tests/TabDisplayRegression/FolderTagChecks.cs`：中性色・文字サイズ・MaxWidth制限の検査を追加。
- `Tests/TabDisplayRegression/TabTagFlowChecks.cs`：Split左右・Top／Sideでの実ダイアログ作成／キャンセル・自動付与とセッション復元を追加検証。
- 本報告書。

## 2. 既存処理の再利用

定義・関連付け・保存は既存の `TagKeysRepository`、`TagAssignmentsRepository`、`TagLookupRepository`、`TagDatabaseService` を使用する。作成は `TagCreationFlow` と `TagCreateDialog`、管理は `TagManagementFlow` から既存の `SettingsWindow`／`TagsSettingsPage` を開く。保存形式、スキーマ、ダイアログ本体、WPF-UI本体は変更していない。

今回、新規作成に明示的に同じ `TagDatabaseService` を渡すようにした。通常アプリでは従来と同じDBを使用し、検証では作成から自動付与まで一時DB内で完結する。

## 3. タブ右クリックメニュー

Top／Sideとも `TabContextMenu_Opened` で右クリックしたタブを取得し、ファイル一覧と同じ `CreateTagAssignMenuItem` を使用する。CurrentPathを対象として固定し、左右の選択タブやアクティブペインへ置き換えない。付与状態はサブメニューを開くたびに取得する。WPF-UIの既存チェック表示を使用し、保存はClickだけで実行する。

追加検証で、Sideタブ自身は選択を維持しても、親の `SplitPaneContent_PreviewMouseDown` が先にアクティブペインを変更することを確認した。Sideタブ／グループの右クリックを親ペインの切替処理から除外し、両ペインの選択とアクティブペインを維持する。

ロック・グループ所属はタグ編集を制限しない。ホーム、shell:、tag:、ネットワークルート／サーバーは対象外とし、通常の絶対フォルダーパス・UNC共有を対象にする。

## 4. 最大3文字の省略

`TabTagPresentation.Label` は `StringInfo.ParseCombiningCharacters` で先頭3書記素を取り出す。日本語の結合文字、サロゲートペア、旗・家族絵文字を途中で分割しない。4書記素以上のタグ名は末尾を省略する。

## 5. 代表タグの順序

既存の `sort_order`、`display_name` 順を使用し、同順位・同名の場合はキーで安定させる。タグなしは空、1個は `[個人開]`、複数は `[個人開 +2]` のように代表名と残りの件数を表示する。

## 6. Tooltip

両表示方式で `TagToolTip` を使い、CurrentPathのフルパスとすべてのタグ名を表示する。タグなしはフルパスのみ。以前のParentPathは他の既存用途のため残し、タブTooltipのバインディングを置き換えている。ラベルを隠してもTooltipを維持し、言語切替時は見出しを再通知する。

## 7. 同一フォルダー間の同期

既存のタグ定義変更／割当変更通知に含まれるキー・対象パスから関連するタブを更新する。Single／Splitの全タブコレクションを対象にし、同じフォルダーの複数タブにも反映する。DBの関連付けが正であり、タブにはラベル・Tooltip用の表示値だけを保持する。タブ固有のタグ割当をセッションに保存しない。

初期表示・セッション復元時もパスから読み込み、読込をまとめて実行する。世代番号で古い結果の上書きを防ぐ。ファイル一覧・タグ管理画面からの変更にも同じ通知を使用する。

## 8. Top／Sideのレイアウト

ラベルは12 DIP、`TextFillColorSecondaryBrush` に統一した。フォルダー名と既存の24 DIP操作列を維持する。Sideでは実幅、TopではWidthとMaxWidthの小さい方に基づき、160 DIP未満ではラベルを非表示にする。Topの自動幅は通常表示するが、MaxWidthで96 DIP等に制限されている場合は隠す。

直前の実装ではTopのWidthだけを見ていたため、Width=AutoかつMaxWidthが小さいケースでもラベルが残っていた。今回、この制約を判定へ加えた。ラベルの有無でロック・閉じるボタンの列を変えない。

## 9. タブグループとの共存

タグの色をヘッダー背景・ライン・ラベルへ適用しない。グループのカラーラインと色・開閉状態を維持する。左右で異なるグループに所属するロック済みタブでも、タグ操作の対象はそのフォルダーのまま。

## 10. 多言語・テーマ

Tags、CreateNewTag、ManageTags等の既存RESWキーを使用する。新規文言は追加していない。ManageTagsは直前の修正で全8言語へ追加済み。ラベル色は既存のLight／Darkテーマリソースを参照し、タグ色・アクセント色から独立している。

## 11. 検証結果

- FastExplorer／ContextMenuLibrary／TabDisplayRegression：ビルド成功、警告・エラー0。
- `TabDisplayRegression --folder-tags-only`：Light／Darkで255チェック成功。既存145チェックに、制限幅・中性色・アクセント変更・Split左右の新規作成／キャンセル・付与解除・反対フォルダーの保護・セッション再読込を追加した。
- TabDisplayRegression既存全体：4,661チェック成功。D&D、グループ、閉じる、ロック、Single／Split、表示密度、キーボード操作、選択・スクロールを含む。
- 全8言語のTags／CreateNewTag／ManageTagsについて、キーの存在・重複・非空値を確認した。
- Light-Top／Dark-Sideの描画画像を確認した。
- TagUiWorkRegression：14 audits／50 assertions、失敗0。作成・自動付与・保存・キャンセル・SQLiteロック時の応答性などを確認。
- ContextMenuRegressionの限定実行：タグダイアログ48、タグ管理行402、色選択92チェック成功。
- ContextMenuRegressionのビルドは成功（コンパイルエラー0）。NuGet脆弱性情報取得先へ接続できない既知のNU1900が1件出た。
- `git diff --check` 成功。

一時SQLite／一時設定ファイルを使用する。新規作成では表示名からキーを再生成せず、実ダイアログが返した `CreatedTagKey` を検証する。キャンセル時に定義・関連付けが作成されないこと、反対ペインのフォルダーを変更しないことも検査する。セッションは一時JSONへ保存して再読込し、ロック済み・同一パスの複数タブの表示を確認する。

検証途中でグローバルの.NET 10 SDKが見つからず.NET 9 SDKが選ばれる状態になったため、[Microsoft公式インストールスクリプト](https://dotnet.microsoft.com/en-us/download/dotnet/scripts)を使い、`Tests/bin/tab-tag-sdk/dotnet` にSDK 10.0.401を用意した。グローバル設定は変更していない。再実行時はこのディレクトリの `dotnet.exe` を使用する（検証用SDKはGitの対象外）。

## 12. 制約

付与中のタグ定義を削除できない既存の保護は維持する。全8言語での実画面操作、物理マウスによるすべてのD&D組合せ、実モニターの異なるDPIは手動未検証。WPFイベント・描画、既存のD&D／閉じる／ロック回帰テストで確認する。

ContextMenuRegression全体には既存のお気に入り欄の描画待ちによる停止があり、直前の検証で変更前コミットでも再現済み。タグ関連の限定実行を別途行う。詳細は [前回の調査報告](tag-feature-fix-report-ja.md) に記載した。
