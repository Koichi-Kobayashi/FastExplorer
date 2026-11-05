# 作成・編集終了後の右クリックメニューと一覧更新

最初の3件の調査・修正は [DataGridInteractionReport.md](DataGridInteractionReport.md) を参照。本レポートは、その後に報告された編集終了後のメニュー消失と、大量一覧で残っていた名前変更後の状態不整合を扱う。別列クリック時の選択処理は今回変更せず、回帰テストで維持を確認した。

## 対象と再現状況

- 報告手順は、大量ファイルの一覧下部で新規作成し、名前の編集を終えてから右クリックする操作。
- ユーザー環境では、その後のソートでメニューが消え、プロパティを開く前に操作が失われる。プロパティ表示後に操作不能・終了した事象も一度報告された。
- 修正前の専用GUIホスト（1000ファイル、Single / Top / Light）では、編集中の右クリックで名前変更とソートが発生し、対象が上へ移動することを確認。この手順は編集終了後の右クリックとは区別する。
- 上記GUIで実際のShellプロパティを開き、詳細タブ・OK・一覧の再選択は成功した。報告されたクラッシュはこの確認では再現せず、原因を特定したとは扱わない。
- ユーザーの再試行も、ソートによってメニューが消え、プロパティまで到達しなかったため、クラッシュの非再現確認には含めない。

## 原因と変更

- 通常のDataGrid右クリックは `ShowFileContextMenu` に行コンテナを渡していた。作成・名前変更後に保留されていた一覧更新が公開されると、行の仮想化・再生成によりメニューの表示先が失われる可能性がある。編集終了後の通常メニューには更新の保護がなかった。
- メニューの表示先をDataGridに統一し、行コンテナの寿命から切り離した。メニューのパスは既存どおり選択項目から取得したスナップショットを使う。
- `UpdateRenamedItem` はView.Refreshだけを呼んでいたが、この一覧は元のItems自体をソートする設計だった。名前変更完了時にはまだ旧位置に残り、後続WatcherのItems.Moveで復元済みの行フォーカスを失っていた。名前変更のキー変更を記録し、View更新前に元コレクション内の正しい位置へ移す。単一項目は二分探索と1回のMoveで処理し、全件の再ソートを避ける。
- 更新前の選択を復元するContextIdle予約も、予約後にインライン編集が開始されたかを確認していなかった。新規フォルダー編集中に以前のファイルが再選択され、確定後のEnterが古いファイルを開くことを実GUIで確認した。復元実行時にも編集・確定状態を検査し、古い選択を適用しない。
- DataGridの項目・背景メニュー表示中は、対象ViewModelの一覧更新と明示的なView.Refreshを保留する。`Closed` で解放し、メニューコマンドが対象を取得した後のDispatcher処理で再ソートする。固定時間の待機は追加していない。
- 編集中の右クリック経路にも同じ保留を適用し、コミット開始からメニュー終了まで保護を継続する。Enter確定時のソートは維持する。
- 大量項目を分割して公開する `ReplaceItemsInPlaceAsync` は、編集開始を検知して中断しても `finally` からRefreshを要求していた。名前変更確定中、編集トランザクションを閉じた後のフォーカス復元へ割り込めるため、中断時の後処理も編集・メニュー状態を確認して保留する。
- 選択規則、名前列以外の右クリックによる背景メニュー、複数選択の扱いは変更していない。
- GUI診断ホストにはDEBUG限定のInvalidOperationException / TargetInvocationException記録を追加。例外本体（InnerExceptionを含む）・スレッド・STA状態・スロー時スタックを専用fixture内へ最大40件保存する。アプリ本体のログ保存先は変更していない。

## 回帰テスト

`Tests/TabDisplayRegression/GridRenameChecks.cs` に以下を追加。

- メニュー表示前に実ファイルの名前変更が完了していること。
- 編集中の右クリックから開いたメニューの表示中、更新要求が来ても項目の位置が維持されること。
- メニュー終了後に保留したソートが適用され、対象の選択が維持されること。
- 編集状態ではない通常の右クリックでも、表示先がDataGridであること。
- 通常メニュー表示中の複数の更新要求でCollectionView.Resetが発生せず、メニューと選択が保持されること。
- 通常メニュー終了後に更新が再開し、選択が保持されること。
- 編集開始のため中断した非同期一覧更新が、後処理からCollectionView.Resetを発生させないこと。
- 名前変更完了時、Watcherを待たずに元コレクションのソート位置が確定していること。
- 更新の復元予約後に編集を開始しても、以前の選択を編集対象へ上書きしないこと。

`Tests/NaturalSortingRegression/RenameSortChecks.cs` には、全9列・昇降順・両フォルダー順で、単一リネームの即時整列と、メニュー保留中の複数リネーム・保留終了後の整列を確認する252件を追加した。

これらはWPFホスト上の自動回帰テストであり、通常メニューの呼び出しと更新要求を直接実行する。物理マウス入力による実GUI検証とは区別する。

## 実GUIで確認した操作

- 専用fixture `logs/gui-e2e/postedit-fixed`（Single / Top / Light、1000ファイル）で、下部の背景メニューからテキストファイルを作成し、`AAA-PostEdit.txt` と入力してEnter確定。
- 名前変更・ソート後、一覧先頭へ再移動して作成ファイルを右クリック。編集状態ではないことを観測した。
- メニュー表示中に外部からfixtureへ `000-Watcher.txt` を作成し、実際のFileSystemWatcher通知を発生させた。メニュー表示中は一覧が1001件のままで、新しいファイルの公開は保留された。メニューと選択は維持された。
- 保持されたメニューのプロパティを選択すると、更新が再開して1002件となり、`AAA-PostEdit.txt` の選択を維持したまま同ファイルのShellプロパティを表示した。
- プロパティの詳細タブ・OK・終了後の別行選択が成功。報告された例外・操作不能・終了は再現しなかった。
- このGUI確認時点では、新規テキストファイルのEnter確定後にWindowへフォーカスが戻る場面も観測した。非同期更新のfinally修正だけでは残ったため、元コレクションのソート確定まで修正した。
- 元コレクションのソート確定後は、Split / Side / Darkの1012件一覧で既存ファイルをF2で `ZZZ-SourceOrder.txt` へ変更し、確定時に末尾へ移動してDataGridCellのフォーカスと選択が維持された。後続Watcher更新後も維持された。
- 続けて下部で新規ファイルを作成し `AAA-Verified.txt` と入力してEnter確定。対象がソート位置へ移動し、再スクロール・再選択を挟まず、そのまま右クリックできた。メニュー中に `001-Watcher-Final.txt` を外部作成しても通知は保留され、同名ファイルのプロパティを正しく開いてOKで終了できた。
- その後の新規フォルダー作成では、古い選択の予約復元が編集中に割り込む問題を再現した。復元時の編集ガード追加後、同じfixtureで以前のファイルを選択した状態から新規フォルダーを作成して `BBB-FinalFolder` へ変更。Enter確定後の選択が同フォルダー1件だけで、DataGridCellのフォーカスを維持し、2回目のEnterで同フォルダーへ移動した。
- 最終版で右ペインの既存フォルダーをF2で `Right-Final` へ変更し、Enter・Enterで中へ移動。さらに新規フォルダーを作成し、初期名のままEnter・Enterでも中へ移動した。
- 検証ホスト終了時の `host-exit.json` でユーザー設定の内容が保持されていることを確認。

## ビルド・自動テスト結果

実行ログはリポジトリ直下の `logs/` に保存。

| 確認 | 結果 |
| --- | --- |
| アプリDebugビルド | 成功、警告0・エラー0。`rename-selection-debug-20261105-073139-f57b5796.log` |
| アプリReleaseビルド | 成功、警告0・エラー0。`rename-selection-release-20261105-073139-c1631207.log` |
| 名前変更・編集終了後のメニュー・更新中断・古い選択復元 | 497件成功。Light/Dark、Single/Split左右、Top/Side。`rename-selection-final-matrix-20261105-073636-bbe6ac62.log` |
| 自然順ソート・即時/保留リネームソート | 13,108件成功。10万件の名前は1466ms。`verified-natural-20261105-073804-ba1c02ec.log` |
| プロパティ | 250件成功。`verified-properties-20261105-090653-ddea05ff.log`。実Shellバインドまで実行し、最終InvokeCommandはテストで差し替えるため、実ダイアログ操作は上のGUI確認を参照。 |
| 既存の右クリック選択仕様 | 102件成功。`verified-rightclick-20261105-090704-5d1c4141.log` |
| 別列クリック・複数選択 | 431件成功。`verified-cell-selection-20261105-090714-5bfd4092.log` |
| ドラッグ＆ドロップ | 全項目成功。`verified-drag-20261105-090711-1ea16620.log` |

今回のGUI検証は専用fixtureと本番ページを使用したホストで行った。MSIX版・ユーザーの実フォルダーでのクラッシュ再現を実施済みとはしない。

今回の最終選択ガード導入後の物理入力検証はSplit / Side / Darkで実施した。Single / Top / Lightのメニュー保持・プロパティ操作は導入途中の版で確認した。残りの画面構成はWPF自動回帰テストで確認する。今回、コピー・切り取り・貼り付け・削除・Undo/Redo・OS標準メニュー・全表示モードの実GUI再検証は行っていない。

## 変更ファイル

- `FastExplorer/Helpers/FolderSortStateBehavior.cs`
- `FastExplorer/ViewModels/Pages/ExplorerViewModel.cs`
- `FastExplorer/ViewModels/Pages/ExplorerViewModel.Responsiveness.cs`
- `FastExplorer/Views/Pages/ExplorerPage.GridRename.cs`
- `FastExplorer/Views/Pages/ExplorerPage.xaml.cs`
- `Tests/GuiE2E/Program.cs`
- `Tests/NaturalSortingRegression/Program.cs`
- `Tests/NaturalSortingRegression/RenameSortChecks.cs`
- `Tests/TabDisplayRegression/GridRenameChecks.cs`
- `Tests/TabDisplayRegression/README.md`
- `Tests/ContextMenuSortFollowupReport.md`

## 未解決事項

- WinRT.Runtime.dllのInvalidOperationExceptionおよびTargetInvocationExceptionによる操作不能・終了は未再現。例外名だけでは原因を特定できず、クラッシュ修正済みとは扱わない。
- 古い選択が戻ることを調査した際、誤ったEnter対象としてfixtureの `AAA-Verified.txt` がEmEditorで開かれた。EmEditorの操作許可がタイムアウトしたため、この検証用ウィンドウは閉じていない。Fast Explorerの専用GUIホストは終了し、ユーザー設定の保存内容が保持されたことを確認した。
