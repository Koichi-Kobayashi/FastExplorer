# コピーUndo後のRedoでフォルダーが未復元となる現象の調査

調査日: 2026-10-30。対象: `1694bde` 後、作業中の利用者コミット `731ae0e` を保持。

## 結論と切り分け

前回のSingle表示での一度の失敗は、専用フォルダーの実ファイル確認でフォルダーが存在しなかった。したがって、その観測は表示更新だけの問題ではない。ただし、当時は失敗段階・例外の記録がなく、根本原因は未特定。

今回、通常条件の自動テストは各構成の全体実行内で50回、実GUIは6回とも成功した（ビルド途中の単独テスト等でも反復したが、下表は1回の全体実行あたりの回数）。GUIの一覧と実ファイルに持続的な不一致はなかった。自然発生の再現は0回。以下の制御された障害は同じ外見の状態を作れるが、前回の原因を証明するものではない。

| 条件 | 各構成の試行 | 結果・実ファイル |
|---|---:|---|
| コピー元のフォルダー内ファイルを排他ロック | 1 | Redo失敗。先行2ファイルのみ復元、フォルダーは存在しない。解除後の再試行で復元 |
| コピー先ディレクトリの外部ハンドルをUndo後まで保持 | 1 | 削除保留の対象を既存として検出しRedo拒否。ハンドル解放後に復元 |
| 実行中のRedoへ重複コマンド | 1 | 後続要求は拒否、受付済み処理だけ成功 |
| 単一ファイル、空フォルダー、非空フォルダー、複数ファイル、複数フォルダー | 各10、計50 | 毎回Undo完了待機後に実体削除、Redo完了待機後に件数・内容・履歴を検証して成功 |

排他ロックでは `copy.contents` 段階で `0x80070020`。スタックは `FileTransfer.CopyFileCore` → `CopyDirectory` → `CopyOperation.Redo`。削除保留は今回の環境で `copy.redo.rejected.exists` となった。固定Delayを使わずハンドルの寿命で条件を制御した。

## 履歴と呼び出し経路

- コピー成功分の `CopyOperation` は単独または `BatchOperation` として共有 `UndoRedoService` に登録される。
- `Reserve` は実行開始時に履歴を予約して取り出し、実行中フラグを立てる。同期・非同期とも重複受付を防ぐ。
- `Complete` は成功時に反対側、失敗時に同じ側へ**同じ操作オブジェクト**を戻す。Redo失敗後に新しい履歴を作る仕組みではない。
- `BatchOperation` は子操作の成功状態を保持する。部分Redoの再試行では既に復元した2ファイルを再コピーせず、失敗したフォルダーだけを処理することを実ファイルと診断イベントで検証した。
- Ctrl+Yは `ExplorerPage` のキー処理と `MainWindow` のフォールバックから同じ `RedoAsync` を待機する。今回確認したコードに独立したRedoメニュー経路は見つからなかった。テキスト入力中は処理対象外。
- 非同期処理は単一の作業スケジューラーで実行し、予約は完了まで維持する。受付ごとに完了Taskを作成しており、キャンセル済みTaskの再利用は確認されなかった。
- CopyOperationはコピー先・親の同一性と非存在を確認し、ステージングへコピー、スナップショット取得後に公開する。Single/Splitによる処理分岐はない。

## Single/Splitと一覧更新

Single/Splitでファイル復元エンジンと履歴サービスは共通。相違はアクティブなタブと表示先である。

成功したCopyOperationは `FileOperationChanges.Notify` を通知する。BatchOperationは `BeginBatch` で明示通知とWatcher由来の更新を同じ境界まで保留し、部分成功でも成功分を公開する。各ViewModelは通知を受けてDispatcher上で一覧を反映する。Watcherの作成・削除・変更通知も更新を要求するが、バッチ中・編集中等は保留する。Single専用の通知欠落や、今回の自然発生失敗の原因となる順序競合は確認できなかった。

前回の実体不在はWatcherだけでは説明できない。UI更新競合があらゆる状況で存在しないと証明したわけではない。今回の診断追加は実体復元の失敗段階の特定を優先し、Watcher/Dispatcherの全イベントを記録するものではない。

## 今回追加したもの

復元動作の修正は行っていない。未特定の原因に対するDelay、強制コピー、安全性検証の緩和、無条件の再読み込みは追加しない。

- `HistoryDiagnostics`: EventSourceによる受付ID、履歴オブジェクトID、開始・完了、履歴件数、拒否理由、例外/HRESULT/スタックの記録。
- `CopyOperation`: Redoの親検証・既存対象拒否・コピー・スナップショット・公開の段階を記録。従来の失敗時falseと後始末を維持。
- `UndoRedoService`: 同期/非同期の受付・拒否・履歴完了を記録。履歴管理そのものは変更しない。
- `ExplorerPage`: Ctrl+Z/Y到達時のアクティブパス、Split状態、実行中/Redo可否を診断有効時のみ記録。
- `RedoInvestigationChecks`: 実ファイルで障害・再試行・多重実行・50回の正常往復を検証。`--redo-investigation-only` と全体テストに組み込み。
- `CheckCopiedDirectoryAttributes`: 全体Release実行中、マージ前のパス属性 `0x10000010` と後の `0x00000010` を比較して失敗した。これはRedo調査テストに到達する前の属性テスト。`1694bde` で調査済みの取得方法差を残していたため、本体と同じ `CaptureEntry` に比較元を揃えた。属性全体の完全一致を維持し、IDの完全一致も加えた。子フォルダーの属性・既存内容の保持確認も残す。失敗ログ: `logs/redo-investigation-full-release-20261030-075932-52b7891d.log`。このテスト修正を以前のGUIのRedo失敗の修正とは扱わない。

診断は通常無効。**追記: 診断機能と呼び出しは `#if DEBUG` で制限し、Releaseから除外した。** DebugでのみEventListener接続、または起動時の環境変数 `FASTEXPLORER_HISTORY_DIAGNOSTICS=1` で有効になる。後者だけJSONLを `%LOCALAPPDATA%/FastExplorer/logs/History-diagnostics-日時-PID.jsonl` に出力する。上限2000イベント/プロセス、ファイル内容を読み取らない。パスと例外を含むため必要な調査起動だけで使用する。試験起動で変数を設定しただけで、利用者/システムの永続環境変数は変更していない。Releaseには診断クラス、受付スコープ、診断用ID・段階情報、UI診断呼び出しを含まないため、環境変数やEventListenerで有効化できない。従来の名前変更の処理時間診断もDebug限定とした。以下の実行結果は制限追加前の調査時点の記録。

既存の属性取得、ハッシュ・日時・ファイルID・親の同一性、リンク等の保護、ステージング、失敗時の復旧を維持。上書きUndo機能を追加したものでもない。

## 実GUI検証

通常のDebug実行ファイルを診断有効で起動し、Computer UseでマウスとCtrl+C/V/Z/Yを操作。専用データのみ: `logs/redo-gui-20261030/source` → `destination`。

ルート項目: `01-a.txt`, `02-b.txt`, `03-empty`, `04-data`。非空フォルダーは日本語名のファイルと入れ子を含む。コピー1回後に同じ履歴のUndo/Redoを繰り返した。

| 表示・入力位置 | Undo/Redo往復 | 結果 |
|---|---:|---|
| Split / Side / 左ペイン入力 | 1 | 一覧0→4件、実体・内容一致 |
| Single / Side | 1 | 同上 |
| Single / Top | 3 | 同上 |
| Split / Top / 右ペイン入力 | 1 | 左にあるコピー先が0→4件、実体・内容一致 |

右ペインからのキー入力は確認したが、今回右ペイン自体をコピー先とする新規コピーは未実施。各Undoでコピー先0件、各Redoでルート4件・再帰ファイル3件のSHA256と空フォルダー、コピー元保持を検証。各段階のチェックは `logs/redo-gui-*.log`、診断の控えは `logs/redo-gui-20261030/history-diagnostics.jsonl`。

診断ではキー到達Undo6/Redo6、受付12、正常完了12、子CopyOperation開始/成功各24、失敗/拒否0。Undo後 `undoCount=0; redoCount=1`、Redo後 `undoCount=1; redoCount=0` を毎回確認。Single Topの3回目は入力直後のキャプチャが旧表示だったが、その後の観測で4件となり、F5なしで一致した。入力直後の画像を処理完了とみなしていない。

検証用アプリは終了し、Split/Side設定に戻した。テストタブは専用パスのまま。業務データの操作は行っていない。

## ビルド・回帰テスト

- Debug最終ビルド: 警告0・エラー0。`logs/redo-final-debug-build-20261030-080256-c2030d8e.log`
- Release最終ビルド: 警告0・エラー0。`logs/redo-final-release-build-20261030-080214-e91835c3.log`
- Debug最終全体: 2072項目合格。`logs/redo-final-full-debug-20261030-080545-2db87aa2.log`
- Release追加テスト: 209項目合格。`logs/redo-investigation-release-cases-20261030-031855-a11f4a4b.log`
- Release最終全体: 2072項目合格。`logs/redo-final-full-release-20261030-080255-1c398ce5.log`

追加209項目は失敗後の履歴保持、再試行、部分成功、多重実行、実ファイル復元を含む。全体テストでは既存の変更済みファイル保護、キャンセル後の履歴、一覧通知等も実行する。

## 変更ファイルと残る課題

変更は `FastExplorer/Models/CopyOperation.cs`, `FastExplorer/Services/UndoRedoService.cs`, `FastExplorer/Services/HistoryDiagnostics.cs`, `FastExplorer/Views/Pages/ExplorerPage.xaml.cs`, `Tests/FileOperationsRegression/Program.cs`, `Tests/FileOperationsRegression/RedoInvestigationChecks.cs`, 本書。

根本原因は未特定。診断有効化による観測の影響もあるため、自然発生0回をもって修正完了とはしない。Release実GUI、右ペインをコピー先にした今回のGUI往復、GUIで処理中に続けてキーを送る条件、各項目種別の単独GUI検証は未検証（種別と多重受付は自動テストで確認）。再発した場合は実体確認と同時に対象の `copy.redo.failed` / `copy.redo.rejected.*`、同一受付IDの完了・履歴状態を確認する。

Gitでは利用者の既存コミットとスタッシュを保持する。診断・テスト・調査記録として独立コミットにまとめ、`fix` や復元問題が解決したと誤解させる名称は使用しない。コミットSHAは最終報告に記載。Pushは行わない。

## 追記: 診断機能のDebug限定化

利用者の指定により、History/RenameのEventSource本体と全呼び出し、診断用ID・段階・スコープ・計時を `#if DEBUG` で囲んだ。ネットワーク探索の診断用Stopwatchと時間出力も同様に除外した。UI処理の時間配分やタイムアウトに使うStopwatch、通常の障害・復旧用エラーログは機能上必要なため維持する。スタッシュ内の診断コードは変更していない。

構成別テストはDebugで両診断クラスの存在、Releaseで両診断クラスとコピー単位の診断IDフィールドの不在を確認する。Releaseでも通常のRedo成功・失敗・再試行・実ファイル状態の検証は実行し、イベント内容の確認とイベントで待機を注入するテストだけDebug限定とした。テスト専用実行ファイルの例外観測機能は本体に含まれないため維持する。

- Debug/Releaseビルド（ファイル操作・応答性テスト双方）: 警告0・エラー0。
- Debugファイル操作全体: 2073項目合格。`logs/debug-only-file-tests-debug-20261030-082401-ef47eded.log`
- Releaseファイル操作全体: 2069項目合格。環境変数 `FASTEXPLORER_HISTORY_DIAGNOSTICS=1` を設定したプロセスで実行しても診断クラス・IDは不在。`logs/debug-only-file-tests-release-20261030-082737-073369ee.log`。Debugとの差4項目はイベント内容・受付ID等の診断限定の検証。
- Debug応答性全体: 15監査・125項目、失敗0。`logs/debug-only-io-tests-debug-20261030-082642-08f60c34.log`
- Release応答性全体: 14監査・114項目、失敗0。`logs/debug-only-io-tests-release-20261030-082708-d9097d0c.log`
