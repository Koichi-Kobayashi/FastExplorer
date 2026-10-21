# Undo・フォーカス修正と追加調査（2026-10-21〜22）

## 作業条件

- 開始ブランチ `main`、HEAD `9fa8c148acc41e4bc142c263c61dfddcd002f718`。開始時の作業ツリーはクリーン。
- 参考資料は `docs/gui-e2e-results-2026-10-21.md`、`docs/quality-audit-2026-10-21.md`、`Tests/GuiE2E/README.md` に実在することを確認した。
- VS更新中は起動・ビルドを待機し、完了連絡後に再開した。後の中断後も作業を継続した。
- 保存したコマンド出力・診断・専用データはすべて `logs/` 配下。アプリ既定の `%LOCALAPPDATA%/FastExplorer/logs` は変更していない。
- ユーザーのDownloads内のCSVは削除・復元していない。実ごみ箱の試験も新規生成した専用対象だけに限定した。Pushなし。

## 原因・再現・修正

| 対象 | 原因と修正 | 通常起動の実GUI | 隔離ホストの実GUI |
| --- | --- | --- | --- |
| 複数削除のUndo | 成功項目ごとに履歴登録していた。成功した対象だけを収集し、複数なら既存のBatchOperationで1履歴にまとめる。単一はDeleteOperation、全失敗／キャンセルは履歴なし。 | 修正後、Split左で6件を1回のCtrl+Zで復元、Ctrl+Yで全件再削除、再復元とハッシュ一致。修正前の通常起動は今回再実行していない。 | 修正後Singleの7件、Split右の6件でUndo／Redo／再Undoと内容一致。 |
| 削除確認後のCtrl+Z | ダイアログから削除対象セルへ戻った後、行消滅でWindowへフォーカスが落ち得る。一覧を記憶し、ダイアログ後は安定した一覧コントロールへ戻す。別の入力欄・ペイン・ウィンドウや変更済みタブからは奪わない。 | 修正前のSplit／Sideではクリックし直さずUndoが成功し、同条件では再現しなかった。 | 修正前にFocus=Window、直後Ctrl+Zで0件復元を再現。修正後は一覧フォーカスを維持し、クリックなしで一括Undo成功。 |
| ソート後のCtrl+A | 並べ替えによる行／セルの再配置でフォーカスを失う。操作対象一覧内にフォーカスがあるか、その一覧のヘッダーを操作した場合に、並べ替え前に一覧へキーボードフォーカスを設定する。Ctrl+A自体の既存実装は変更しない。 | 修正前にヘッダー後のCtrl+Aで全件にならない状態を確認。修正後に7件全選択を確認。 | 修正前にFocus=WindowとCtrl+A失敗。修正後にSingleおよびSplit右で成功、反対ペインの選択保持。 |
| アドレス編集 | 今回は通常起動・隔離ホストとも再現せず。本体の推測修正は行っていない。UIAのfocused_elementが以前の入力欄を返す例があるため、診断にWPFの要素名・テキスト・選択文字数を追加した。以前の失敗原因がこれだけとは断定しない。 | ボタンからTextBoxへ移動し、選択済みパスを入力してEnterで専用フォルダーへ移動。 | TextBox名と全文選択を直接観測。Ctrl+Aはパスだけを選択し、Escで取消、ファイル選択不変。 |
| 7件削除時のFileNotFoundException | 削除済みパスをFile.GetAttributesで調べ、正常な不存在を例外で処理していた。削除成功判定と一覧反映の2経路。GetFileAttributesWの戻り値を用い、FILE_NOT_FOUND／PATH_NOT_FOUNDだけを不存在とする。アクセス拒否などは成功扱いにしない。 | ユーザーデータでは再試験していない。 | 修正後7件の削除・Undo・Redo・再Undoで不存在例外0件。API試験では修正前7件×2回と追加の親不存在1回、修正後0回。 |
| 削除・Undo後のキャンセル例外 | 211件中7件の削除・復元後、遅延Watcher更新まで待つと、古いReplaceItemsInPlaceAsyncの中断1回がOCEと複数のTaskCanceledExceptionとして伝播することを再現。通常の取消／世代失効を戻り値で扱い、入力待機にも既存の非例外型ゲートを使う。 | 元のDownloads・ユーザータグDBの条件での再試験はしていない。 | 小規模な実GUI操作列は0件。211件のWPF更新競合試験では修正前4件の通知を記録した。 |
| 赤枠のサイズ・種類・更新日時本文 | 名前列のみ選択の設定では矩形選択用に既定のクリック処理を消費するため、ページ側がキーボードフォーカスを保証する必要がある。Focus()頼みをKeyboard.Focus(対象一覧)へ変更した。 | 専用タブのサイズ列クリック後にCtrl+Aで全件選択を確認。元の画像と同じ失敗は今回の安定した再試行では再現せず、防御的な明示化である。 | Split左の検索欄→サイズ本文→Ctrl+Aで左6件のみ選択。右ソート・削除・Undo時も左選択とデータを維持。 |

BatchOperationは成功済みの子操作を記憶し、途中失敗後の再試行で繰り返さない。UndoRedoServiceも失敗時に元のスタックへ戻すため、今回その実装を変更せず再利用した。同名衝突時は既存ファイルとごみ箱側の元データを保持し、衝突解消後に残りだけ復元することを検証した。

## 変更ファイル

- 本体：`ViewModels/Pages/ExplorerViewModel.cs`、`ExplorerViewModel.OperationChanges.cs`、`ExplorerViewModel.Responsiveness.cs`、`Views/Pages/ExplorerPage.xaml.cs`、`Helpers/FileListDialogFocus.cs`、`Services/FileSystemService.cs`、`Services/FilePathProbe.cs`。
- FileOperationsRegression：`GroupedDeletionChecks.cs`、`DeletedFileProbeChecks.cs`、`RecycleUndoShellChecks.cs`、`Program.cs`、`README.md`。
- TabDisplayRegression：`DialogFocusChecks.cs`、`NonNameFocusChecks.cs`、`DeletedRefreshChecks.cs`、`SelectAllChecks.cs`、`Program.cs`、`README.md`。
- GuiE2E：`Program.cs`、`README.md`。観測情報を増やし、`FirstColumnOnly`構成を追加した。入力を直接呼ぶ受信口は追加していない。

## 回帰テスト・ビルド

件数は各ランナーのチェック／アサーション数。独立シナリオ数として合算しない。

| 検証 | 結果・主なログ |
| --- | --- |
| 複数削除／Batch／復元安全性 | 147チェック成功。`logs/grouped-delete-tests-local-20261021-235716-da3c4952.log` |
| 実ごみ箱 | 246チェック成功。6件混在＋単一ファイル／フォルダーのUndo→Redo→Undo。`logs/grouped-delete-real-shell-unrestricted-20261021-235828-d69f4765.log` |
| ファイル操作の全回帰 | 1,307アサーション成功。コピー・移動・改名・上書き・履歴・リンク等の既存安全性を含む。`logs/file-operations-full-final-20261022-021339-8c974950.log` |
| ダイアログ後のフォーカス | 183チェック成功。Single／Split左右、Top／Side、Details／List、消えた行、別入力欄・別ペインへの移動、タブ変更。`logs/dialog-focus-final-tests-20261022-001906-5392e748.log` |
| Ctrl+A | 900チェック成功。全7表示モード、1,005件の名前／サイズ／種類／更新日時の昇降順、検索／フィルター、ペイン分離、テキスト入力。`logs/sort-select-all-final-20261022-020745-d6c3f573.log` |
| 本文列クリック | 675チェック成功。Single／Split左右、Top／Side、名前列のみ選択オン／オフ、コマンド入力・検索・パンくずからの遷移。`logs/non-name-focus-final-20261022-022639-5279ae65.log` |
| アドレス編集 | 343チェック成功。既存の入力・Enter・Esc・ショートカット・競合・Light／Dark検証。`logs/breadcrumb-edit-final-20261022-022730-4a155e6e.log` |
| 7件の不存在判定 | 24チェック成功、first-chance通知0件。`logs/seven-csv-probe-after-20261022-021230-27519724.log` |
| 211件中7件の削除／復元・取消 | 8チェック成功、正常取消／不存在例外とも0件。監視更新完了まで待ち、事前取消と入力待機中の取消も検証。`logs/seven-csv-cancellation-fixed-20261022-023650-37017fab.log`。修正前4件の伝播スタックは `logs/seven-csv-refresh-settled-final-20261022-023156-2f6c5149.log`。 |
| 一覧公開・読み込みの回帰 | FolderLoadRegression 47/47項目、2,558アサーション成功。取消・再移動・再入・600件の削除と選択保持を含む。`logs/folder-load-final-tests-20261022-023718-64f156b9.log` |
| 応答性・履歴の回帰 | UiWorkRegression 12/12項目、28アサーション成功。4,000件ソート、最新ソート優先、一覧差し替え、実コピーUndo／Redo、STA履歴実行と追加順序。`logs/ui-work-final-tests-20261022-023805-c1a19180.log` |
| ビルド | 本体／FileOperationsRegression／GuiE2Eは警告0・エラー0の成功を確認。TabDisplayRegressionも成功、NuGet監査サーバーへ接続できないNU1900が1件（ソースのコンパイル警告ではない）。 |

最初のTemp領域での試験は実体確認が失敗したため、専用の`logs/test-temp`へ変更した。実ごみ箱のサンドボックス実行は復元に失敗し、明示した専用対象だけで制限外実行して成功した。実行中の本番アプリによるビルド出力ロックと、追加テストの準備不備による失敗も記録を残し、修正後に再実行した。失敗ログを成功に書き換えていない。

## 実GUIの証拠と検証範囲

- 修正前隔離ホスト：`logs/gui-e2e/39423948-9605-4bec-9c46-209e1aec35e2/`。ソート後全選択と削除直後UndoのFAILを保持。
- 修正版Single／Top／Details／7件：`logs/gui-e2e/6dd9269b-0961-4ea0-a51f-35ce79aaea20/`。7件Undo、Redo、再Undo、内容一致、アドレスフォーカス／Ctrl+A／Esc、不存在・取消例外0件を記録。
- 修正版Split左右／Side／Details／6件、FirstColumnOnly=true：`logs/gui-e2e/1ff765aa-c394-4b4d-a4f9-1645c6fafbb6/`。左本文クリックと左だけのCtrl+A、右ソート直後Ctrl+A、右削除直後Undo、Redo、再Undo、ハッシュ一致、左の選択保持、例外0件を記録。
- 取消修正まで含めた最終ビルドの再検証：`logs/gui-e2e/d3bf015c-b7c0-43a7-af24-9d03ddae4ad6/`。Single／Top／7件で削除直後Undo、Redo、再Undo、全件ハッシュ一致、監視更新後の不存在・取消例外0件を再確認。最終GuiE2Eビルドは警告0・エラー0（`logs/gui-cancellation-final-build-20261022-023821-dd8390b7.log`）。
- 終了した隔離ホストの`host-exit.json`でユーザー設定保持を確認した。通常起動の検証では追加した専用タブを閉じた。
- 通常アプリと隔離ホストが同じ専用フォルダーを表示した試験で、削除／復元が両一覧へ自動反映することも確認した。
- 実GUIは`@oai/sky`によるWindows入力。WPF回帰テストの直接イベント・フォーカス設定、API／模擬Shell試験、実Shell試験とは区別した。

## 未検証・制限

- 元のユーザーCSV・ユーザータグDBを含む条件、実SMB／OneDriveは今回の専用データ検証に含めない。
- 実GUIでの全表示モード・全構成の直積、1,000件以上のソート、改名・検索・アドレス入力の全組合せは未実施。1,005件・全表示モードと入力欄の回帰はWPF直接入力で実施した。
- 同一フォルダーを複数タブで同時表示する全構成の実入力試験は未実施。同一フォルダーを通常アプリと隔離ホストで同時表示した自動更新は確認した。
- アドレス編集の以前の失敗と、ユーザー画像にある本文クリックの失敗は、今回と完全に同じ条件で原因を断定できていない。成功した現在の試験と区別する。
- 本番アプリ全体／常駐起動・終了まで、隔離ホストのPASSだけで保証しない。
- 修正した一覧更新の正常取消以外にも、ネットワークやタグ等の別処理で正当なキャンセル例外が通知される可能性はある。全種類の例外を一括抑止する設定変更は行っていない。

## コミット

| SHA | 内容 |
| --- | --- |
| `b054cc1b4e5e09cdb8f1ae8c7932fbd05d58dc80` | 複数削除を単一のUndo履歴として管理 |
| `6190096fd54092dd6f114bf17e9c719510fc5887` | 削除確認後のキーボード操作 |
| `dad10dabe19bd29b36146a7acbc0344d7b632a08` | ソート後のCtrl+A |
| `76711b6f081a2b71d2564fcc7c03955cdfcfaa58` | 削除済みファイルの不存在判定 |
| `4a0e3781f2171902fd00082194d7290be2045501` | 本文列クリックのキーボードフォーカス |
| `867bfd99ba11f619a979f072decb240badcaf226` | 一覧更新の正常なキャンセルを例外なしで処理 |

最終検証記録は別コミットで記録する。Pushは行わない。
