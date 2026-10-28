# 削除後の方向キーナビゲーション修正（2026-10-28）

## 原因と状態遷移

`FileListDirectionalNavigation` は、実フォーカス、保存したFullPath、CurrentCell、SelectedItemの順に操作基準を解決していた。削除時のコレクション変更を監視しておらず、削除済みFullPathを後継項目へ更新する処理がなかった。

削除確認の `FileListDialogFocus.RestoreAsync` は、間もなく削除されるセルへのフォーカスを避けるためDataGrid本体に戻す。この既存処理自体は必要だが、その後の行削除により保存パスとCurrentCellが無効になると、方向キー処理は「操作基準なし」と判断し、Downで先頭、Upで末尾を選んでいた。

実際のExplorerPage/DataGridによる修正前の記録（`logs/deleted-directional-before-20261028-221453-c60ea612.log`）：

| 時点 | SelectedItem / SelectedItems | CurrentCell / CurrentItem | ICollectionView.CurrentItem | Keyboard.FocusedElement |
|---|---|---|---|---|
| 削除前 | 003.txt / 003.txt | 003.txt / 003.txt | 003.txt | DataGridCell |
| ダイアログ復帰後、行削除後 | null / 空 | 003.txt / 003.txt | null | DataGrid |
| 最初のDown | 001.txt / 001.txt | 001.txt / 001.txt | 001.txt | DataGridCell |

この経路では、見た目の行位置の維持と実際の選択・セル・操作基準が一致しない。青い表示だけからSelectedItemが有効と判断してはいけない。自動選択がすでに成立している経路も修正対象とし、その選択項目を優先する。

また、PreviewKeyDown中にセルへフォーカスを戻しても、進行中のキーイベントの配送先は元のDataGridに残る。復元後の最初の方向キーを失わないよう、その場合だけ復元セルへKeyDownを1回配送する。

## 修正

- 一覧ごとの状態に実際のFileSystemItem参照、FullPath、タブのDataContext、削除された表示位置を保持する。
- SelectionChangedで監視を初期化し、元のItemsから消えた選択項目の参照をRemove通知まで保持する。Ctrlナビゲーションで操作基準だけが別の生存行にあっても、削除後の選択を基準にできる。通常の選択変更で操作基準を上書きしない。CurrentCellChangedにも選択を一律同期する処理を追加していない。
- 表示用ItemCollectionのRemove通知を監視し、元のItemsからも操作項目が消えた場合だけ削除後の修復を予約する。フィルターだけで隠れた項目には削除後選択を適用しない。
- 有効なSelectedItemがすでにあればそれを優先する。なければ削除前の表示位置に残る項目、末尾なら直前の項目を選ぶ。複数削除では後続のRemove通知で位置を補正する。
- 削除済み参照・パスを破棄して後継項目を操作基準とCurrentCellへ反映する。セル内の入力コントロールにフォーカスがある場合は、その編集中のCurrentCellを維持し、一覧入力が再開した際に復元する。空一覧では無効なCurrentCellと操作基準をクリアする。
- DispatcherPriority.Inputの予約は、WPFのRemove処理と選択・通貨・コンテナー更新が完了した後に修復するために使用する。固定時間のDelayは追加していない。最初の方向キーが予約処理より先に届いた場合は、PreviewKeyDownで同期的に同じ修復を行う。
- 操作基準は行オブジェクトの同一性を優先する。パスによる再解決は表示中で一意な場合に限る。ごみ箱で同じ名前・元パスを持つ項目を取り違えない。クリック・ソート復元も実オブジェクトを優先する。
- 既存のマウス／ソート復元予約はRevisionで無効化する。タブのDataContextが変わった場合は古い状態を破棄する。

## フォーカスと更新経路

Deleteキーと通常のコンテキストメニューは最終的にDeleteItemsCommandへ到達する。通常フォルダーでは操作通知のReplaceItemsInPlaceAsync／ReplaceItemsInPlaceとFileSystemWatcherのRefreshが一覧へ反映する。ごみ箱の即時削除はRemoveItemsFromView経由。削除呼び出し元ではなく、実際に公開された表示コレクションの削除を処理するため、同じ修復が適用される。

既存の削除確認ダイアログのフォーカス復帰条件は変更していない。修復側も、対象一覧内にキーボードフォーカスがある場合だけ物理フォーカスを戻す。検索・アドレス入力・名前編集・別ペイン・別ダイアログへ移った場合にはフォーカスを奪わない。CurrentCellと操作基準の更新は対象一覧だけに限定する。

Undo/Redoの履歴生成・削除対象確定・ファイル操作本体は変更していない。復元による行追加で、有効な後継操作基準を上書きしない。

## 検証方法と範囲

新規 `DeletedDirectionalChecks.cs` は本物のExplorerPageとWPF DataGridをSTAウィンドウに表示し、選択、SelectedItems、CurrentCell、CurrentItem、ビューのCurrentItem、操作基準、実フォーカスを記録・検証する。PreviewKeyDownとKeyDownでは入力元を保持し、最初の矢印の配送問題を隠さない。通常MainWindowではないテストホストでフォーカスがWindowへ落ちた場合は、製品と同じRecoverFromWindowを呼ぶ。

対象：Single／Split左右、Top／Side、中間・先頭・末尾・2件中1件・最後の1件、複数・連続削除、直後のUp/Down、上下の反復、既存自動選択の優先、名前昇降順・サイズ・日時、フィルター、1,007件と仮想行、重複パスのごみ箱、検索入力／反対ペインのフォーカス保護、実ファイル移動によるWatcher＋操作通知＋後続再読込。

既存のDirectionalFocus、CellClickSelection、DialogFocus、SelectAll、DeletedRefreshも実行し、名前以外の列・矩形選択・修飾キー・ソート・空一覧・ダイアログ復帰の互換性を確認する。

## 実行結果

| 検証 | 結果 | ログ（リポジトリのlogs/） |
|---|---|---|
| 方向キー・クリック・ソート互換性 | 909チェック成功 | directional-focus-20261028-223729-29ab01b5.log |
| セルクリック・矩形選択・Ctrl/Shift | 192チェック成功 | cell-click-selection-20261028-223925-3f08d38e.log |
| ダイアログ後フォーカス・入力欄保護 | 183チェック成功 | dialog-focus-20261028-223950-9fef551c.log |
| Ctrl+A、全表示モード、1,005件、ソート | 900チェック成功 | select-all-20261028-224011-a04ccb5d.log |
| 削除更新／復元、キャンセル・欠損例外 | 再実行8チェック成功（missing=0, cancellations=0） | deleted-refresh-final-20261028-225223-a4f79d67.log |
| ごみ箱・仮想フォルダーのメニュー | 113チェック成功 | virtual-folder-menus-final-20261028-225231-7005594e.log |
| 複数削除・履歴・Undo/Redo | 171チェック成功 | grouped-delete-20261028-223747-1f5aa103.log |
| ごみ箱削除・失敗・キャンセル・世代照合 | 162チェック成功 | recycle-delete-20261028-223757-80ed0bda.log |

削除更新の既存テストは初回、ホームの最近使ったファイル読込のキャンセルを全体のFirstChanceException監視が捕捉して失敗した。ナビゲーション修正とは別のReadRecentFiles／StaWorkSchedulerに由来する記録があり、再実行は0件で成功した。テストの条件緩和や対象外のホーム処理変更は行っていない。削除・履歴テストは初回のサンドボックス内ではShellのごみ箱操作が失敗し、サンドボックス外での実行は成功した。

ビルドは `dotnet build Tests/TabDisplayRegression --no-restore -m:1 -nr:false -p:UseSharedCompilation=false -v:minimal` を使用。アプリとテストをビルドできた。NU1900はNuGetの脆弱性情報へ接続できない警告で、コードのコンパイルエラーは0件。

削除後ナビゲーションの最終テストは4,825チェック成功（`deleted-directional-final-20261028-225528-9f3253cf.log`）。別々の操作基準と選択対象、確認なしのセル削除、キャンセル／失敗相当の一覧不変、実タブ切替も含む。続けてアプリ本体の最終ビルド成功、エラー0・NU1900警告1（`deleted-directional-app-build-20261028-225711-102a9673.log`）。

## 実GUI検証と未検証範囲

Computer Useによる通常起動のFast Explorerで、Sideタブ・Split左ペイン、名前昇順、logs/delete-gui-fixtureの001.txt〜005.txtを使って以下をマウス・キーボードで確認した。

1. 003.txtをクリックして青く選択。
2. Deleteキーを押し、削除確認の「はい」をマウスでクリック。
3. Watcherの一覧更新後に004.txtが青く選択。
4. Downで005.txtへ移動。
5. Upで004.txtへ戻る。
6. さらにUpで002.txtへ移動。
7. 反対ペインの一覧・選択は変化せず、先頭・末尾への意図しないジャンプなし。

このGUI確認は基本修正をビルドした時点で実施した。その後、入力欄保護、選択対象とカーソルが異なる場合の削除検知などを補強し、上記の最終自動テストとビルドを完了した。最終版を再起動してGUI検証を継続する際、ユーザーの物理EscapeキーによりComputer Useが停止されたため、それ以後のGUI操作は行っていない。

したがって、最終版のSingle、Split右、先頭／末尾削除、Topタブ、ごみ箱・検索結果、右クリック削除、Shift+Delete、Undo/Redoの実GUI検証は未検証。Single／Split左右、Top／Side、先頭／末尾、重複パスのごみ箱、検索フィルター、タブ切替はWPF自動テストで検証した。Undo/Redo・失敗・キャンセル・ごみ箱の世代照合は既存の削除／履歴自動テストで検証した。Shift+Delete固有の完全削除動作は今回変更しておらず、実GUIでの確認もできていない。

実GUIでは青い表示・キーの移動先・一覧更新・入力継続を確認し、SelectedItem／SelectedItems／CurrentCell／CurrentItem／独自操作基準の内部値はWPF自動テストで直接記録した。通常起動の別プロセスの内部プロパティまで取得したとは扱わない。

残る確認事項は上記の未実施GUIケースと、既存の削除更新例外テストの初回のみの失敗（再実行成功）。今回の不具合を再現する自動テストと最終修正の回帰テストは成功している。

## 変更ファイル

- FastExplorer/Helpers/FileListDirectionalNavigation.cs
- FastExplorer/Views/Pages/ExplorerPage.xaml.cs
- Tests/TabDisplayRegression/DeletedDirectionalChecks.cs
- Tests/TabDisplayRegression/Program.cs
- docs/deleted-directional-navigation-2026-10-28-ja.md
