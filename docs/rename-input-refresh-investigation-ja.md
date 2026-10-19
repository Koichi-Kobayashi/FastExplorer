# 名前変更・入力停止・F5の統合調査（2026-10-19）

## 再現条件の訂正

ユーザー確認済みの条件は「マウスで名前編集開始 → 変更しない → 直後に一覧余白クリック → 操作不能」のみ。
F2開始、Enter/Esc終了、実際の名前変更は比較対象であり、ユーザー確認済みの再現条件ではない。

開始時: main、HEAD f378314aa0c0f5f080f1b982f763800e1fd59c32。
既存のProgram/ShellOverlay関連の未コミット変更を保持。作業中にも別変更が増えており、それらは本調査の修正に含めない。

## コードから確認した事実

- マウス編集開始ではページが `_isRenaming`、対象項目、編集TextBoxを保持する。
- ページのPreviewMouseDownは編集欄以外のクリックでCommitRenameを呼び、Handledを設定する。
- 変更なしのCommitRenameはCancelRename/EndRenameへ進み、RenameItemを呼ばない。
- 別経路でDataGridのCellEditEndingへ到達すると、従来は対象項目・元の名前だけを消し、`_isRenaming` と編集TextBoxを残していた。
- この状態では次のクリックがCommitRenameへ送られ、対象項目nullにより即returnする一方、Handledは設定される。入力が遮断され続ける状態不整合である。
- CellEditEndingの変更なし判定もRenameItemより前にある。ファイル名が同一なら実ファイル操作は不要。
- TextBox.LostFocusはDispatcherへ遅延処理を投入していた。DataGrid内の編集は共有BehaviorのLostKeyboardFocusにも処理がある。
- F2はページPreviewKeyDown → 共有DataGridEditGuardBehavior.RequestRename → BeginEditという経路。共有BehaviorはhandledEventsTooでもキーを購読している。実際の二重開始回数は未測定。

## 修正

- CellEditEndingの変更なし・キャンセル・通常終了でページの編集状態を一括解除する。
- この終了経路からCommitEditを再度呼ばず、フォーカス復元も予約しない。DataGrid自身の終了処理に任せる。
- DataGridのTextBox.LostFocusからページ側の遅延確定を予約しない。ListViewの遅延処理も元のTextBoxと一致する場合だけ確定する。
- RenameInputカテゴリで終了イベント、クリック時の編集状態・フォーカス型・キャプチャ型を既存のアプリログに記録する。

これはコード上の不整合の修正であり、ユーザーの実機再現と同一原因であることの確定ではない。
OneDrive/Shell処理、トレイ、タブグループ、列幅保存との因果関係は未確認。これらを推測で変更していない。

## 長時間起動後の入力停止

同様の編集状態残留は原因候補だが、長時間放置・Sleep/復帰による再現は未実施。
別フォルダーへの移動ではPublishNavigationItemsAsyncがIEditableCollectionViewの編集を終了して一覧を差し替える。
これが親移動後の復旧に寄与する可能性はあるが、ページの状態残留との関係は未確定である。
再現時は `%LOCALAPPDATA%/FastExplorer/logs` のRenameInputを確認する。キャプチャは所有者未確定のため強制解放しない。

## F5

従来からアクティブタブのRefreshへ送られ、Shellオーバーレイ失効、クラウド状態更新、forceRefreshによる一覧再取得が行われる。
既存の同一パス差分更新は行オブジェクトを再利用し、列やItemsSourceを再生成しない。非同期列挙のキャンセル・世代管理も既存処理を使用。
今回、同じフォルダーの進行中Refreshを共有し、連打による再起動を抑える。別フォルダーでは新しい更新を許可する。
終了時にRefreshDateDisplayを通知し、タイムスタンプが同じ行も相対日時を現在時刻で再評価する。Timerや実日時の書き換えは追加しない。
Splitの対象判定は既存のSelectedLeftPaneTab/SelectedRightPaneTabとActivePaneを維持。
検証でCollectionView更新が複数選択を解除することを確認したため、ページの明示更新で対象一覧の選択・縦横スクロールを保存し、同じItemsSource・同じパス・表示中の一覧へ復元する。

## 検証範囲

UiWorkRegressionに、変更なし・キャンセルのCellEditEnding後にページの編集状態が解除されるテストを追加。
FolderLoadRegressionに、進行中F5の共有、同じ行・タイムスタンプ・複数選択の維持、日時通知のテストを追加。
これらはイベント/モデル単位のテストであり、実マウス入力の再現試験ではない。
実マウスでの即時余白クリック、実際の名前変更、F2連打、Enter/Esc、Split/Top/Side、スクロール、ネットワーク/OneDrive、長時間放置、Sleep/トレイ復帰は実機で未検証。
ビルドはNuGetAudit=false（この実行のみ）で成功。通常の実行ではNuGet監査データ取得失敗が出た。
UiWorkRegressionは追加テストを含む11/12監査成功、コピーRedoの既存テスト項目が失敗（今回の変更との因果関係は未調査）。
FolderLoadRegression最終結果は37/38成功。追加したF5要求共有・日時再通知・複数選択復元テストは成功し、残る1件は一時フォルダーのrename権限エラー。
最終ビルド: logs/verified-refresh-build-20261019-153250-5bd9399d.log（警告0・エラー0）。
実行ログ: logs/rename-ui-execution-20261019-152915-c02df20e.log、logs/verified-refresh-tests-20261019-153305-2ff4600a.log。
コマンド出力はリポジトリのlogs/へ保存。追加のユーザー指示により今回の変更をコミットする。Pushは行わない。
