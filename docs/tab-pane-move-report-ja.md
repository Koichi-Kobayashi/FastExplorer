# タブのペイン間移動改善（2026-10-14）

## 1. 原因

SideTabStripはドラッグ元のタブが移動先コレクションに存在することを条件にしていたため、別ペインのタブを拒否していた。グループ付きSideタブも同じ条件だった。Topのペイン間移動は画面側に独立実装され、グループ所属を常に解除していた。

## 2. 変更ファイル

- `FastExplorer/ViewModels/Pages/ExplorerPageViewModel.PaneTabs.cs`：移動可否・同一タブの移動・失敗復元・選択・保存情報の共通処理。
- `FastExplorer/Controls/PaneTabDrop.cs`：Top／Sideの位置判定、データ形式、移動先の表示。
- `FastExplorer/Controls/SideTabStrip.xaml`、`SideTabStrip.xaml.cs`：Sideから共通移動処理を呼び出し、離脱・キャンセル時の表示を解除。
- `FastExplorer/Views/Pages/ExplorerPage.xaml`、`ExplorerPage.xaml.cs`：共通メニュー、Topの移動処理統合、画面キャッシュ更新。
- `FastExplorer/Strings/{ja-JP,en-US,de-DE,es-ES,fr-FR,hi-IN,ko-KR,zh-Hans}/Resources.resw`：8言語の新規文言。
- `Tests/TabDisplayRegression/PaneTabMoveChecks.cs`、`Program.cs`：ペイン移動・状態保持・失敗復元などの回帰検査。
- `Tests/TabDisplayRegression/TabDragBoundaryChecks.cs`、`TabLockChecks.cs`、`TabGroupChecks.cs`：Topの新しいデータ形式と、移動先グループを明示した場合の仕様へ既存検査を更新。
- 本報告書。

## 3. 共通の移動処理

ExplorerPageViewModel.MoveTabToPaneは、Split状態、移動元・移動先の所有権、対象グループとアンカーを変更前に検査する。同じExplorerTabを移動し、ExplorerViewModelを再作成・終了しない。コレクション変更中の一時的な選択によるペイン切替を抑止し、移動先を選択・アクティブにする。

失敗時は両ペインの順序、グループ所属、選択、アクティブペイン、展開状態を復元する。移動元の最後のタブを移動した場合は、従来のCreateHomeTabForPaneを使用する。保存情報は既存のSaveTabSessionへ渡し、従来の設定保存で永続化する。保存形式は変更していない。

## 4. ドロップ位置

表示中のタブとグループ見出しを対象に、Topでは横方向、Sideでは縦方向で近い位置を探す。タブの前半／後半で前／後を判定し、タブ間の隙間にも対応する。末尾を越えた空白はグループ外の末尾追加となる。グループ見出しはそのグループの末尾への追加となる。

Topはヘッダー領域だけを対象とし、一覧の内容領域はタブ移動先にしない。既存のTopの分割バー経由の移動も共通処理を使う。

## 5. グループ

メニューや分割バーなど、グループを明示しない移動では移動先に同じGroupIdがあれば所属を引き継ぐ。なければ所属を解除する。同じ表示名だけでは一致としない。

グループ内のタブ・見出しへのドロップは移動先グループを設定し、明示的なグループ外へのドロップは解除する。グループ内の挿入範囲に位置を合わせ、移動先の折りたたまれたグループを展開する。既存の同一ペインのグループ移動APIは引き続き使用し、WPF-UI本体は変更していない。

## 6. ロック

既存のロックは閉じる・別ウィンドウへの移動を制限するが、並べ替えを許可している。ペイン間移動も同じExplorerTabのIsLockedを保持して許可する。

TabOrderRules.NormalizeLocksを再利用して、各グループ内のロック済みタブを先頭にする。既存のTopの境界規則を保持し、ロック済みタブを通常タブの位置へ直接挿入するドロップは拒否する。通常タブをロック領域にドロップした場合は通常領域の先頭へ入れる。グループ見出しやメニューからの移動では、所属先のロック優先順へ配置する。

## 7. 右クリックメニュー

「反対側のペインへ移動」を既存の別ウィンドウへの移動の直前に追加した。Top／Sideで同じContextMenuを使い、開いた時点の対象タブをMenuItem.Tagに保持する。クリック時に選択タブへ置き換えない。右クリックだけではアクティブタブを切り替えず、Splitで対象が左右ペインに所属する場合に有効となる。Singleでは無効表示。

既存の複製、別ウィンドウへの移動・複製のコマンドとロック制限は維持した。Topドラッグでは、EscapeなどのキャンセルをDragDropEffects.Noneによるデスクトップ移動へ誤判定しないよう、キャンセルを明示的に記録する。

## 8. Top／Sideの共通化

両表示は同じモデルコレクション、共通の位置判定、ExplorerPage.MoveTabToPane、ExplorerPageViewModel.MoveTabToPaneを使う。移動後は一覧・ペイン判定のキャッシュを無効化し、背景とコマンドバーの対象を更新する。履歴、パス、表示設定、タグ表示、監視・購読は元のViewModel／ExplorerTabに残る。

## 9. D&Dの区別と表示

ペイン移動はFastExplorer.PaneTabMove、Sideの既存並べ替えはFastExplorer.SideTabReorderを使用する。グループ移動は既存の専用形式を維持する。ファイルの形式をタブ移動として処理せず、所属しないタブ・アンカー、未定義グループ、重複挿入を拒否する。

ペイン移動の表示は共通Adornerを使う。通常の挿入は線、グループ内は枠、無効は破線で表示する。既存テーマのテキスト色を使い、タグ色やグループ色を変更しない。Drop／DragLeave／ドラッグ終了のfinallyで解除し、表示部品は入力を受け取らない。

## 10. 多言語

MoveTabToOppositePaneを8言語すべてのRESWへ追加した。既存のLocalizationHelperExtensionを使用する。検査では各言語に重複せず、空でない文言が存在することを確認する。

## 11. ビルド・回帰テスト

| 検査 | 結果 |
| --- | --- |
| TabDisplayRegressionビルド | 成功、警告0・エラー0 |
| ペイン移動専用（--pane-moves-only） | 297項目成功。Light／Darkの既存レイアウト検査を含む |
| TabDisplayRegression全体 | 最終コードで4,881項目成功。専用検査を含む |
| フォルダータグ（--folder-tags-only） | 最終コードで255項目成功 |
| DragDropRegressionビルド | 成功、警告0・エラー0 |
| DragDropRegression | パス10ケース、WPFドロップ経路4ケース、ドラッグ元選択保持、ドロップ入力・効果、ヘッダー・リサイズ・行選択の検査成功 |
| git diff --check | 成功 |

検証はワークスペース内の.NET 10.0.401 SDKを使用した。初回の全体検査は既存の表示密度テストがシステム一時フォルダー内の設定ファイルを置換する際、実行環境のアクセス制限で停止した。プロセス内だけTEMP／TMPとテスト保存先をTests/bin/pane-move-tempへ変更し、最終コードで全体を再実行して成功した。実ユーザー設定の内容・更新日時を保持する既存の検査も通っている。タグ検査には一時DBを使用した。

専用検査はLight／Dark、Top／Side、左右両方向、タブ前後、空白、グループ見出し・グループ内・グループ外、同一ID・同名別ID、ロック、非アクティブ対象、Single無効、キャンセル、未対応形式、ファイル形式、外部タブ、挿入失敗、最後のタブ移動を扱う。

状態保持は同じExplorerTab／ViewModel／Id、パス、戻る・進む履歴、表示形式、表示密度、一時ズーム、ソート列・方向、タグラベル・Tooltip、稼働中のFileSystemWatcherを検査する。

## 12. 制約

検査は実際のWPF画面部品とルーティングイベントを使う自動検査である。実マウスによるWindowsのOLEドラッグ操作、別プロセスへのドラッグ、異なる物理DPI環境での手動操作は実施していない。

失敗復元は通常のコレクション変更と一度の挿入拒否を検証している。復元自体を繰り返し拒否する外部イベントハンドラーは対象外。

今回の指示に従い、コミット・プッシュは実施しない。
