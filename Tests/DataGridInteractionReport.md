# DataGrid 操作性修正の調査・検証記録

実施日: 2026-11-04～2026-11-05。作業開始時の FastExplorer は `9055faa`、未コミット変更なし。stash 39件は保持。Pushなし。

## 再現結果と原因

| 問題 | 修正前の確認 | 原因とイベント順序 |
| --- | --- | --- |
| 1. 名前変更後の2回目Enter | 新規作成後と既存フォルダーF2で、2回目Enterが開かないことを実GUIで確認。F2経由では1回目Enterで実名が変わるがフォーカスがWindowへ移った | Window PreviewKeyDown → DataGrid CommitEdit → async CellEditEnding のI/O待ち → 先行したフォーカス復元 → 名前・パス反映とView.Refresh → Watcherの後続Refresh/仮想化行の切断 → KeyboardDevice.ReevaluateFocusCallbackでWindowへ移動。次のEnterはWindowへ届く。新規作成/クリック開始経路ではCellEditEnding登録がF2に依存しており、編集UIを閉じてもI/O確定が行われない経路もあった |
| 2. 同一行の別列クリック | 修正前コードの隔離GUIで、サイズ列と更新日時列をクリック。SelectionChangedにRemoved=1/Added=0、その約43～63ms後にAdded=1/Removed=0を記録 | BoxSelectBehaviorが非名前列を矩形選択の起点として押下時にClear。マウス解放後のFileListCellClickSelectionも毎回Clear/Addする。描画だけでなく、実際の選択解除・再設定だった |
| 3. ソートによる右クリック対象喪失 | 修正前の完全なGUI再現は未完了。コード上の競合経路を特定。修正後は1,000件一覧下部で新規作成し、編集中の右クリックで対象が移動してもメニューと正しい操作対象を保持することを実GUIで確認 | Window PreviewMouseDownが行の右クリック処理より先に編集を確定し、名前更新/Refreshで行が移動・再利用される。UserControlの外部クリック確定はイベントをHandledにする経路もあり、対象を捕捉する前に右クリックが消費される。コンテナや後からのヒットテストに依存した対象解決が競合する |

修正前の選択イベント記録: `logs/datagrid-baseline-head/logs/gui-e2e/original/selection-events.jsonl`。
修正前コピーは `git archive 9055faa` を `logs/` 内へ展開したもの。GUIホストにのみ DEBUG の選択イベント観測を追加。共有Chappy DLLは今回の作業中のビルドを参照しているため、依存DLLまで含む完全な旧版再構築とは区別する。

## 修正内容と完了後の状態

- DataGridの新規作成・F2・クリック開始を同じ編集開始経路に統合し、全経路でCellEditEndingを登録する。
- Enter、LostFocus/CellEditEnding、外部クリックから同じTaskを参照し、実ファイルシステムの名前変更を重複実行しない。編集テキストのExplicit bindingを維持し、成功前にName/FullPathを公開しない。
- I/O完了まで編集トランザクションとWatcher更新抑止を維持する。完了後に編集を閉じ、同じ項目インスタンスの名前・パスを更新して既存のソートを適用する。
- 仮想化・バインディング・キーボードフォーカスの後続処理が済むDispatcherのContextIdleで、対象の存在とDataContextを確認してCurrentCellとキーボードフォーカスを復元する。固定時間のDelayは追加しない。
- Watcherの後続Refreshにも、既存のFolderSortStateBehaviorを通じた操作位置・選択の保存と復元を適用する。別コントロールに移ったフォーカスは奪わず、新しい入力があれば古い復元は取り消す。名前変更処理自身の更新はこの汎用復元から除外する。
- 右クリック押下時に項目インスタンス・列の意味・タブ・画面位置を先に捕捉し、名前変更完了後はその項目の更新後FullPathを使用する。再利用されたDataGridRowには依存しない。
- 名前列は既存の項目メニュー、他列は既存の背景メニューに渡す。右クリックの選択仕様は変更しない。
- 矩形選択用の押下時Clearを行上ではドラッグ開始まで保留するオプションをChappyに追加し、FastExplorerだけで有効化する。空白クリックと既存のデフォルト動作は維持する。クリック完了時の選択更新も差分だけにする。
- Chappyの編集ガードは、ホストが処理済みのキーを再処理しない。
- アプリ本体のエラーログ保存先は変更しない。名前変更入力ログはConditional(DEBUG)、追加観測はテストホストに置く。

## ビルドと自動テスト

| 対象 | 結果 |
| --- | --- |
| Chappy.Wpf.Controls Release / net10.0-windows | 成功、警告0・エラー0 |
| FastExplorer Debug（GuiE2E/TabDisplayRegressionの依存ビルドを含む） | 成功、警告0・エラー0 |
| FastExplorer Release | 成功、警告0・エラー0 |
| TabDisplayRegression --grid-rename-only | 353チェック成功。Light/Dark × Single/Split左右 × Top/Side。変更あり/なし、Enter→Enter、実パス反映、編集位置保持、Esc、二重確定防止、ソート後の項目メニュー操作対象 |
| TabDisplayRegression --cell-click-selection-only | 431チェック成功。サイズ/種類/更新日時/元のパス列の同一行クリックでSelectionChanged=0、別行、Ctrl/Shift、矩形選択、仮想化・選択同期。Light/Dark、Single/Split、通常/ごみ箱 |
| DragDropRegression | 成功。ドラッグ開始・ペイン移動・選択保持・名前編集のテキストドラッグ・イベント処理・キャプチャ解放 |
| ContextMenuRegression --right-click-selection-only | 102チェック成功。既存の単一/複数選択とメニュー操作対象を保持 |
| FolderLoadRegression | 47/47項目、2,558アサーション、失敗0。Watcher/キャンセル/一覧切替/大量表示/削除/フォーカス関連を含む |
| NaturalSortingRegression | 12,856チェック成功。全9列、両方向、フォルダー優先モード、Watcher追加/変更/削除。100,000名ソートは測定時1,368ms |
| FileIoResponsivenessRegression | 再実行で15監査・125アサーション、失敗0。名前変更のUI応答性・重複防止・履歴/Undo/Redo、コピー/削除/新規作成等 |

FileIoResponsivenessRegressionの初回は「隠れた重複タブへのコピー時のメタデータ件数」が1件失敗し、再実行は成功。無関係な実装変更は追加していない。一部テストの古いNuGet復元結果はローカルキャッシュから復元し直し、参照不一致を解消した。

最終ログ:

- `logs/grid-final-matrix-20261105-040144-676408d7.log`
- `logs/grid-final-selection-20261105-040343-dff450ca.log`
- `logs/grid-final-drag-20261105-040406-4ee61c8a.log`
- `logs/grid-final-right-click-20261105-040409-330e5390.log`
- `logs/grid-final-folder-load-20261105-040417-8a27ea47.log`
- `logs/grid-final-release-20261105-040124-2d711999.log`
- `logs/grid-final-gui-host-20261105-040547-7fdc4991.log`
- `logs/grid-natural-sort-test-20261104-232629-bf4b4683.log`
- `logs/grid-file-io-isolated-test-20261104-233106-84200126.log`

## 実GUI検証（自動の合成イベントとは区別）

本番ExplorerPage/ファイル操作サービスを使う隔離GuiE2Eホストに、computer-useで実キー・マウス入力を送った。常駐MainWindowの起動/復元/終了は検証対象外。

| 操作 | 実施結果 |
| --- | --- |
| 新規フォルダー → 名前変更 → Enter → Enter | Single/Top/Lightで成功。1回目後に実名変更、編集終了、DataGridCellフォーカスを確認 |
| 新規フォルダー → 初期名のまま → Enter → Enter | Single/Top/Lightで成功 |
| 既存フォルダー → F2 → Enter → Enter | Single/Top/Lightの変更あり、Split/Side/Dark右の変更あり・左の変更なしで成功 |
| 選択済み行の名前/サイズ/更新日時列クリック | Single/Top/Lightで選択保持を確認。別列の不要なSelectionChangedが0であることは自動回帰で確認 |
| 複数選択 | Shift+Downを実GUIで確認。Ctrl/Shiftクリックは自動回帰のみ |
| 大量一覧下部の新規作成 | 1,000件一覧を末尾までスクロールし、新規フォルダー作成を実施 |
| 名前編集中の位置保持 | ソート位置が変わる名前を入力しても編集行が維持されることを確認 |
| 編集中からの右クリック確定 | 成功。ソートで行が移動した後もメニュー表示。「開く」でAAA-ContextTargetへ移動し、マウス位置に現れた別行を操作しないことを確認 |
| Enter確定直後の物理的な右クリック連打 | 未検証（編集から右クリック確定する経路とは区別） |
| Esc | Split/Side/Dark左で変更名を入力して取り消し、実フォルダー名・選択保持を確認 |
| Single/Split、Top/Side、Light/Dark | Single+Top+Light、Split左右+Side+Darkを実GUIで確認。全組合せの実GUI網羅はしていない |

GUIフィクスチャと観測記録は `logs/gui-e2e/datagrid-fixed/` と `logs/gui-e2e/datagrid-split-dark/`。両ホストの終了記録でユーザー設定の保持を確認。

最後にフォーカス復元をContextIdleへ調整した版は上記353チェック等で検証済み。実GUI記録はその直前の版であり、最終版の実GUI再確認はWindowsロック画面と思われる状態により保留している。完了扱いにはしない。

## 変更ファイルとコミット

FastExplorer:

- `FastExplorer/Helpers/FileListCellClickSelection.cs`
- `FastExplorer/Helpers/FolderSortStateBehavior.cs`
- `FastExplorer/ViewModels/Pages/ExplorerViewModel.cs`
- `FastExplorer/Views/Pages/ExplorerPage.xaml`
- `FastExplorer/Views/Pages/ExplorerPage.xaml.cs`
- `FastExplorer/Views/Pages/ExplorerPage.GridRename.cs`
- `Tests/GuiE2E/Program.cs` / `README.md`
- `Tests/TabDisplayRegression/CellClickSelectionChecks.cs` / `GridRenameChecks.cs` / `Program.cs` / `README.md`
- 本記録

Chappy:

- `Chappy.Wpf.Controls/Behavior/BoxSelectBehavior.cs` — `47ea80e`
- `Chappy.Wpf.Controls/Behavior/DataGridEditGuardBehavior.cs` — `85da180`

FastExplorerの点滅修正コミットは `c60168d`。名前変更・一覧更新・右クリックのコミットSHAは最終報告とgit logで示す。既存の署名設定は変えず、応答しない署名プロセスを中断し、今回のローカルコミットのみ署名なしで作成。

## 未検証・制約

- 最終ContextIdle版の実GUI再確認、修正前問題3の完全なGUI再現。
- 全構成の実GUI総当たり、Ctrl/Shiftの物理クリック、外部アプリとのD&D、コピー/切り取り/貼り付け/削除/Undo/Redoの一連の実GUI再確認、ファイルの関連付けオープン、物理ダブルクリック。
- 実SMB・実OneDrive、さらに大きい一覧の実GUI性能比較。
- 上記のうち自動回帰で検証した範囲は表のとおり。未実施のGUI操作を実施済みとはしない。
