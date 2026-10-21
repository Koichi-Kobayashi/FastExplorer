# Fast Explorer 品質監査報告書（2026-10-21）

## 結論

ローカルの作成・コピー・移動・名前変更・削除・履歴と、実WPFの一覧/タブ/ペイン操作には多数の成功結果がある。専用データのコピー・移動・上書きではサイズ/SHA-256が一致し、実ごみ箱の復元と完全削除でも対象外ファイルの保持を確認した。

ただし、**Windowsエクスプローラーの代替として全環境の日常利用に耐える、と無条件には判定できない**。一括一覧更新通知中に変更した検索条件が反映されない不具合を再現した。実SMB、実OneDrive、別ボリューム転送、外部アプリとのOSのD&D、物理キーから完了までの全経路は未検証である。テストの旧前提による失敗も複数あり、成功件数だけでは品質を判断できない。

本監査では本体を追加修正していない。監査用テストのコピーとデータは`logs/`だけに置き、報告書は未コミットで保存した。Pushなし。

## 1. 対象・環境・作業区分

- リポジトリ：`C:\Users\kobayashi\source\repos\FastExplorer`
- ブランチ：`main`
- 修正前HEAD：`5f455d284b9c157749081c71734a48fd186a3e58`
- 監査対象HEAD：`057cdc28643c8101168731c2576b31de3b5a82c5`
- 作業開始時git status：クリーン。既存の未コミット変更なし。
- Windows：`10.0.28000.0`、.NET SDK `10.0.402`、Windows Desktop runtime `10.0.13`、x64。
- 構成：Debug、`net10.0-windows10.0.22621.0`。OneDriveRegressionは`net10.0-windows`。
- 依存：リポジトリで指定するChappy Release DLLとWpf.Ui Debug DLL。今回これらの本体ソースは変更していない。
- 実行方式：コンソール形式の既存回帰テスト（`dotnet test`ではない）、WPF Dispatcher、実ページ/コントロールへのイベントとコマンド、隔離ファイルによるサービス検証。
- ネイティブのマウス/キーボードを使うアプリ全体のE2Eは実施していない。WPFイベント再生、ショートカット処理の直接呼出、実OSのShellファイル操作は区別した。
- ログ/調査出力：すべて`logs/`。テストTEMPも`logs/test-temp`へ隔離。アプリの既定エラーログ仕様（LOCALAPPDATA/FastExplorer/logs）は変更なし。

監査に先立つ承認済みの修正は次の2コミット。当初は利用者の明示指示で署名なしで作成し、その後、利用者がPC前で署名できる状態になったため署名付きに作り直した。両コミットのGPG署名は検証成功。作り直し前後のファイルツリーは一致し、監査結果に影響はない。Git設定は変更していない。

| コミット | 変更 |
| --- | --- |
| `164b463feb364c2fa8e0f3ed1fe5c3c0aef12d13` | ファイル一覧のCtrl+A全件選択 |
| `057cdc28643c8101168731c2576b31de3b5a82c5` | ごみ箱の新規作成メニュー/作成操作の抑止 |

## 2. 件数の数え方

添付依頼の第3〜10節に列挙された各項目と、追加の横断項目を、下表の1行=1ケースとして集計した。同じ不具合の関連テスト失敗数や、繰り返された共通レイアウトアサーション数を不具合件数に加算していない。

| 状態 | 件数 |
| --- | ---: |
| PASS | 113 |
| FAIL | 1 |
| BLOCKED | 19 |
| NOT RUN | 23 |
| 合計 | 156 |

PASSは備考に記した層/条件で実行して成功したという意味であり、物理操作のE2Eまで成功した意味ではない。BLOCKEDは安全な実保存先などの環境条件不足。NOT RUNは未実施またはテストが途中停止した後続経路。コードが存在するだけではPASSにしていない。

## 3. 不具合・失敗の切り分けと優先順位

### P2 / 確認済み：一括公開通知中の検索条件変更が表示へ反映されない

- 再現：専用フォルダーに1,001件を作成。`Items.CollectionChanged`のReset通知中に`SearchText`を`item-0000`へ変更してから一覧公開を完了させる。
- 実測：`edited=True, query=item-0000, visible=1001, items=1001`。期待値は表示対象1件。
- 同じ原因を、現行のReset通知に対応させたStartupテストの監査用コピーでも再現。コピー/移動元の内容・ハッシュには影響なし。
- 範囲：通知中の再入を使う限定条件。通常のユーザーの手入力から同じタイミングへ入れることは未確認。通常のフィルターとCtrl+Aのフィルター対象選択は成功している。
- 根拠：`ExplorerViewModel.Responsiveness.cs`の`PublishNavigationItemsAsync`は`_isBulkUpdatingItems=true`で`ReplaceSnapshot`を実行する。条件変更は`InvalidateItemsFilter`で`_initialAppendFilterDirty`を立てるが、この公開経路にはAppend経路にある条件の再適用がない。
- 推奨：公開完了時の世代/取消確認後に保留条件を適用する。Reset中の検索/隠し項目/ファイル種別変更、条件変更直後のCtrl+A、さらに再移動するケースを回帰テストに追加する。本監査では修正していない。

### P2 / テスト保守：旧前提で既存テストが失敗する

1. `StartupResponsivenessRegression`のShell画像取得が内部4引数メソッドへ3引数でreflection呼出し。`TargetParameterCountException`で実画像検証に入れない。
2. 同テストのフィルター/再移動がAdd通知だけを前提とし、現在のReset公開ではテスト入力が発火しない。
3. 同テストの移動中待機が`_isBulkUpdatingItems`の早期設定を前提とする。現行経路は移動ゲートの後で設定するため60秒待ってタイムアウトする。
4. `TabDisplayRegression --network-devices-only`は`Image`を探すが、現行テンプレートは`ShellIconImage : FrameworkElement`で描画するため失敗する。

リポジトリの既存テストは監査中に変更していない。`logs/StartupAudit`でテスト前提だけを調整したコピーは**15/16項目・296アサーション、残る失敗は上記の検索条件再入**。`logs/NetworkAudit`のコピーは画像判定の先へ進むが、Splitで模擬5件に対し2件/1グループとなり後続で停止した。新規右ペインの自動読み込みがローダー注入前に開始される可能性があり、**テスト準備の競合か本体の問題か未確定**。これを実ネットワークの不具合と断定しない。

### P3 / 要観察：クラウド表示テストの非再現タイムアウト

`CloudStatusRegression`の模擬バッジからのフォールバック待機が最初の実行でタイムアウト（499チェック、1失敗）。単独再実行は559チェック、0失敗。実OneDriveの障害とは判定できない。要求の世代と画像更新時刻を記録する診断が不足している。

### 未実装候補・未検証

実行中コピーを取消すUI/トークン経路はコード調査では確認できなかった。上書きダイアログの拒否や公開時の障害注入による保全とは別の要件であり、コピーのキャンセルをPASSにしない。正式な仕様確認と実画面での確認が必要。

P0に相当するデータ損失は今回の隔離試験では再現していない。未検証の実SMBまで安全と保証する意味ではない。

## 4. 先行した2件の修正内容

### Ctrl+A

原因はページのCtrl+A処理がキャッシュされたListViewだけを選び、フィルター前のViewModel.Itemsを1件ずつSelectedItemsへ追加していたこと。DataGrid、フォーカスとキャッシュが違う場合、フィルターされた一覧に対応できていなかった。

フォーカスからこのページ内のDataGrid/ListViewを探し、その標準`SelectAll()`を呼ぶよう変更。TextBoxBase/PasswordBox/ComboBoxの祖先と名前変更中は処理しない。元の列/行仮想化、Extended/FullRow設定と、SelectionChangedからViewModel.SelectedItemsへの一括同期を維持した。全選択は選択通知1回で完了し、未生成の画面外行も選択した。

調査結果：独自の全体InputBindingやApplicationCommands.SelectAllの上書きは見当たらず、主因はページのPreviewKeyDown処理。DataGrid設定はExtended/FullRowで適切。既存の文字入力欄のSelectAllは標準コマンドへ渡す。Splitの選択対象はActivePane/キャッシュから推測せず実フォーカスで決める。CollectionViewに載る対象だけを選択し、並べ替え順に依存しない。

変更：`FastExplorer/Views/Pages/ExplorerPage.xaml.cs`、`Tests/TabDisplayRegression/SelectAllChecks.cs`、同`Program.cs`/`README.md`。

確認：1,005件のファイル/フォルダー混在、選択なし/一部/再選択、全7表示モード、Single/Split左右、Top/Side、フィルター、ソート、0/1件、件数同期、Esc、通常の単一選択、入力欄と別ウィンドウ分離。752チェック成功。StatusBar既存181チェック成功。コピー/切取/削除/メニューは選択集合を参照するコードと関連APIテストを確認したが、物理キーからの一連E2Eは未実施。

### ごみ箱の新規作成とネットワークのメニュー

ごみ箱の空白メニューが実フォルダー用経路へ進んでいた。ネットワーク/サーバー一覧と同じ更新だけの仮想一覧メニューへ分岐し、ファイル/フォルダー/テキスト/ショートカット作成の5入口にもごみ箱ガードを追加した。実共有フォルダー以下は通常のフォルダーメニューを維持。

変更：`FastExplorer/ViewModels/Pages/ExplorerViewModel.cs`、`FastExplorer/Views/Pages/ExplorerPage.xaml.cs`、`Tests/TabDisplayRegression/VirtualFolderMenuChecks.cs`、同`Program.cs`/`README.md`。

Single/Split左右、Top/Side、Details/Listのごみ箱・ネットワークルート・サーバー一覧で113チェック成功。メニューを閉じた状態解除と、作成APIが何も作らないことを含む。ネットワーク機器メニューのLight/Dark/独自色は別の74チェックで成功。実SMB共有内のOSシェル拡張メニューは未検証。

## 5. 実データ・データ保全・SMB既知問題

補助実ファイル試験は`logs/quality-fixtures-b47e654b914848eb8e729f2cd299527a`へ隔離。日本語、Unicode/絵文字/結合文字、160文字の名前、空ファイル、PNG、読み取り専用、16MiBバイナリ、空フォルダーと入れ子を作成した。9ファイルのマニフェストを`before.json`へ記録し、コピーと同一ボリューム移動でサイズ/全内容のSHA-256を照合。上書き、名前変更、名前変更Undo/Redo、元データ不変も成功。全55項目中54成功、1失敗はファイル破損ではなく検索条件再入。結果/元データ/移動後データを証跡として保持した。

実ごみ箱試験は別のGUID付きテスト領域だけを対象にし、既存のユーザー項目や「ごみ箱を空にする」は操作していない。

既知の`.fastexplorer-replaced-*`問題は`SmbPublicationRecoveryChecks`で、名前変更拒否・ACK消失・ハンドル切断・取消を安全なローカル障害注入で確認し成功した。原状回復先に別アプリの新データができた場合は、元内容を退避ファイルに保持し、両パスを含む復旧エラーを出す。これは安全な衝突回避であり、退避ファイルが必ず消えるという仕様ではない。**実SMBでの修正完了判定は保留**。

名前変更のフリーズ問題は、遅いI/Oと共有違反を注入して、UI入力が処理されること・重複要求を拒否すること・失敗時に元/履歴を保護することを確認。実切断NASでの実測は未実施。

Undo/RedoはCopyOperation、MoveOperation、RenameOperation、DeleteOperation（ごみ箱復元）、BatchOperationを実装。実ファイルと模擬/実Shellの両方で確認した。上書きで置き換えられた既存内容やShift+Deleteを万能に復元できるという意味ではない。履歴操作中は予約して二重実行を防ぎ、失敗した操作は再試行可能な状態に残す。

## 6. 要求項目の全結果

### 作成・コピー・移動・削除・名前変更・履歴

| ID | 対象 | 状態 | 証拠・範囲 |
| --- | --- | --- | --- |
| R001 | 作成 / 新しいフォルダーの作成 | PASS | 実ファイル/API：FileOperationsRegression（1,230アサーション）、補助のサイズ・SHA-256照合。キー入力経路は別欄。 |
| R002 | 作成 / 新しいファイルの作成 | PASS | 実ファイル/API：FileOperationsRegression（1,230アサーション）、補助のサイズ・SHA-256照合。キー入力経路は別欄。 |
| R003 | 作成 / 同名が存在する場合 | PASS | 実ファイル/API：FileOperationsRegression（1,230アサーション）、補助のサイズ・SHA-256照合。キー入力経路は別欄。 |
| R004 | 作成 / 無効な名前を指定した場合 | PASS | 実ファイル/API：FileOperationsRegression（1,230アサーション）、補助のサイズ・SHA-256照合。キー入力経路は別欄。 |
| R005 | コピー / ファイル1件のコピー | PASS | 実ファイル/API：FileOperationsRegression（1,230アサーション）、補助のサイズ・SHA-256照合。キー入力経路は別欄。 |
| R006 | コピー / ファイル複数件のコピー | PASS | 実ファイル/API：FileOperationsRegression（1,230アサーション）、補助のサイズ・SHA-256照合。キー入力経路は別欄。 |
| R007 | コピー / フォルダーのコピー | PASS | 実ファイル/API：FileOperationsRegression（1,230アサーション）、補助のサイズ・SHA-256照合。キー入力経路は別欄。 |
| R008 | コピー / サブフォルダーを含むコピー | PASS | 実ファイル/API：FileOperationsRegression（1,230アサーション）、補助のサイズ・SHA-256照合。キー入力経路は別欄。 |
| R009 | コピー / 同名ファイルへの上書き | PASS | 実ファイル/API：FileOperationsRegression（1,230アサーション）、補助のサイズ・SHA-256照合。キー入力経路は別欄。 |
| R010 | コピー / コピーのキャンセル | NOT RUN | 実行中コピーのキャンセルUI/トークン経路は確認できず。上書き拒否・障害後の保全は別途PASS。未実装候補。 |
| R011 | コピー / コピー失敗時のデータ保護 | PASS | 実ファイル/API：FileOperationsRegression（1,230アサーション）、補助のサイズ・SHA-256照合。キー入力経路は別欄。 |
| R012 | コピー / コピー後の一覧自動更新 | PASS | 実ファイル/API：FileOperationsRegression（1,230アサーション）、補助のサイズ・SHA-256照合。キー入力経路は別欄。 |
| R013 | 移動 / Ctrl+X / Ctrl+V | PASS | VM貼り付けAPIへFileDrop/Cutデータを渡す実ファイル検証はPASS。OSクリップボードと実キーの一連操作は未実施。 |
| R014 | 移動 / 同一ドライブ内の移動 | PASS | 実ファイル/API：FileOperationsRegression（1,230アサーション）、補助のサイズ・SHA-256照合。キー入力経路は別欄。 |
| R015 | 移動 / 別ドライブへの移動 | BLOCKED | 安全な別ボリュームのテスト用保存先を未確保。パス判定テストだけでは実移動のPASSにしない。 |
| R016 | 移動 / 複数ファイルの移動 | PASS | 実ファイル/API：FileOperationsRegression（1,230アサーション）、補助のサイズ・SHA-256照合。キー入力経路は別欄。 |
| R017 | 移動 / フォルダーの移動 | PASS | 実ファイル/API：FileOperationsRegression（1,230アサーション）、補助のサイズ・SHA-256照合。キー入力経路は別欄。 |
| R018 | 移動 / 同名ファイルがある場合 | PASS | 実ファイル/API：FileOperationsRegression（1,230アサーション）、補助のサイズ・SHA-256照合。キー入力経路は別欄。 |
| R019 | 移動 / 移動失敗時の整合性 | PASS | 実ファイル/API：FileOperationsRegression（1,230アサーション）、補助のサイズ・SHA-256照合。キー入力経路は別欄。 |
| R020 | 削除 / Delete | PASS | 本番削除計画・選択対象固定・完了通知を隔離ファイルで検証。Delete/Shift+Deleteの実キーは未実施。 |
| R021 | 削除 / Shift+Delete | PASS | 本番削除計画・選択対象固定・完了通知を隔離ファイルで検証。Delete/Shift+Deleteの実キーは未実施。 |
| R022 | 削除 / 複数ファイルの削除 | PASS | 本番削除計画・選択対象固定・完了通知を隔離ファイルで検証。Delete/Shift+Deleteの実キーは未実施。 |
| R023 | 削除 / フォルダーの削除 | PASS | 本番削除計画・選択対象固定・完了通知を隔離ファイルで検証。Delete/Shift+Deleteの実キーは未実施。 |
| R024 | 削除 / ごみ箱への移動 | PASS | Windowsの実ごみ箱で専用ファイル/フォルダーを削除→Undo→Redo→Undo。内容保持を確認（177アサーション）。 |
| R025 | 削除 / ごみ箱からの復元 | PASS | Windowsの実ごみ箱で専用ファイル/フォルダーを削除→Undo→Redo→Undo。内容保持を確認（177アサーション）。 |
| R026 | 削除 / 削除後の一覧自動更新 | PASS | 本番削除計画・選択対象固定・完了通知を隔離ファイルで検証。Delete/Shift+Deleteの実キーは未実施。 |
| R027 | 名前変更 / F2 | PASS | 実WPFページにF2/Enter/Escをルーティング。名前変更開始・確定・取消を確認（file-double-click-only）。 |
| R028 | 名前変更 / 名前変更の確定 | PASS | 実WPFページにF2/Enter/Escをルーティング。名前変更開始・確定・取消を確認（file-double-click-only）。 |
| R029 | 名前変更 / Escによるキャンセル | PASS | 実WPFページにF2/Enter/Escをルーティング。名前変更開始・確定・取消を確認（file-double-click-only）。 |
| R030 | 名前変更 / 同名への変更 | PASS | 実ファイル/API：FileOperationsRegression（1,230アサーション）、補助のサイズ・SHA-256照合。キー入力経路は別欄。 |
| R031 | 名前変更 / 無効な名前への変更 | PASS | 実ファイル/API：FileOperationsRegression（1,230アサーション）、補助のサイズ・SHA-256照合。キー入力経路は別欄。 |
| R032 | 名前変更 / ファイル拡張子の扱い | PASS | 拡張子変更の親フォルダー保持、表示Binding更新と実ファイルの名前変更を既存テストで確認。 |
| R033 | 名前変更 / 名前変更後の一覧更新 | PASS | 実ファイル/API：FileOperationsRegression（1,230アサーション）、補助のサイズ・SHA-256照合。キー入力経路は別欄。 |
| R034 | Undo / Redo / コピーの取り消し | PASS | 実ファイル/API：FileOperationsRegression（1,230アサーション）、補助のサイズ・SHA-256照合。キー入力経路は別欄。 |
| R035 | Undo / Redo / 移動の取り消し | PASS | 実ファイル/API：FileOperationsRegression（1,230アサーション）、補助のサイズ・SHA-256照合。キー入力経路は別欄。 |
| R036 | Undo / Redo / 名前変更の取り消し | PASS | 実ファイル/API：FileOperationsRegression（1,230アサーション）、補助のサイズ・SHA-256照合。キー入力経路は別欄。 |
| R037 | Undo / Redo / 削除の取り消し | PASS | Windowsの実ごみ箱で専用ファイル/フォルダーを削除→Undo→Redo→Undo。内容保持を確認（177アサーション）。 |
| R038 | Undo / Redo / Redo | PASS | 実ファイル/API：FileOperationsRegression（1,230アサーション）、補助のサイズ・SHA-256照合。キー入力経路は別欄。 |
| R039 | Undo / Redo / 連続したUndo / Redo | PASS | 実ファイル/API：FileOperationsRegression（1,230アサーション）、補助のサイズ・SHA-256照合。キー入力経路は別欄。 |

### マウス・キーボード

| ID | 対象 | 状態 | 証拠・範囲 |
| --- | --- | --- | --- |
| R040 | シングルクリック | PASS | 実WPFコントロールへのイベント/ハンドラー入力。物理キー・マウスを使うOS全体のE2Eとは区別。 |
| R041 | ダブルクリック | PASS | 実WPFコントロールへのイベント/ハンドラー入力。物理キー・マウスを使うOS全体のE2Eとは区別。 |
| R042 | Ctrl+クリック | NOT RUN | 対応するファイル操作/履歴APIは検証済みのものがあるが、この修飾キー・クリックから完了までのUI経路は未実施。 |
| R043 | Shift+クリック | NOT RUN | 対応するファイル操作/履歴APIは検証済みのものがあるが、この修飾キー・クリックから完了までのUI経路は未実施。 |
| R044 | Ctrl+A | PASS | 実ページのフォーカス＋ショートカット処理へKey/Modifierを明示。1,005件、全7表示、Single/Split左右、Top/Side、フィルター、Esc（752チェック）。 |
| R045 | Enter | PASS | 実WPFコントロールへのイベント/ハンドラー入力。物理キー・マウスを使うOS全体のE2Eとは区別。 |
| R046 | Esc | PASS | 実WPFコントロールへのイベント/ハンドラー入力。物理キー・マウスを使うOS全体のE2Eとは区別。 |
| R047 | F2 | PASS | 実WPFコントロールへのイベント/ハンドラー入力。物理キー・マウスを使うOS全体のE2Eとは区別。 |
| R048 | F5 | PASS | 実WPFコントロールへのイベント/ハンドラー入力。物理キー・マウスを使うOS全体のE2Eとは区別。 |
| R049 | Delete | NOT RUN | 対応するファイル操作/履歴APIは検証済みのものがあるが、この修飾キー・クリックから完了までのUI経路は未実施。 |
| R050 | Shift+Delete | NOT RUN | 対応するファイル操作/履歴APIは検証済みのものがあるが、この修飾キー・クリックから完了までのUI経路は未実施。 |
| R051 | Ctrl+C | NOT RUN | 対応するファイル操作/履歴APIは検証済みのものがあるが、この修飾キー・クリックから完了までのUI経路は未実施。 |
| R052 | Ctrl+X | NOT RUN | 対応するファイル操作/履歴APIは検証済みのものがあるが、この修飾キー・クリックから完了までのUI経路は未実施。 |
| R053 | Ctrl+V | NOT RUN | 対応するファイル操作/履歴APIは検証済みのものがあるが、この修飾キー・クリックから完了までのUI経路は未実施。 |
| R054 | Ctrl+Z | NOT RUN | 対応するファイル操作/履歴APIは検証済みのものがあるが、この修飾キー・クリックから完了までのUI経路は未実施。 |
| R055 | Ctrl+Y | NOT RUN | 対応するファイル操作/履歴APIは検証済みのものがあるが、この修飾キー・クリックから完了までのUI経路は未実施。 |
| R056 | Home / End | PASS | 実WPFコントロールへのイベント/ハンドラー入力。物理キー・マウスを使うOS全体のE2Eとは区別。 |
| R057 | Ctrl+Home / Ctrl+End | PASS | 実WPFコントロールへのイベント/ハンドラー入力。物理キー・マウスを使うOS全体のE2Eとは区別。 |
| R058 | Backspace | NOT RUN | 対応するファイル操作/履歴APIは検証済みのものがあるが、この修飾キー・クリックから完了までのUI経路は未実施。 |
| R059 | Alt+Left / Alt+Right | NOT RUN | 対応するファイル操作/履歴APIは検証済みのものがあるが、この修飾キー・クリックから完了までのUI経路は未実施。 |

### ドラッグ＆ドロップ

| ID | 対象 | 状態 | 証拠・範囲 |
| --- | --- | --- | --- |
| R060 | ファイルのD&D | NOT RUN | 操作完了までの実画面検証は未実施。後述の手動手順を使用。 |
| R061 | 複数ファイルのD&D | NOT RUN | 操作完了までの実画面検証は未実施。後述の手動手順を使用。 |
| R062 | フォルダーのD&D | NOT RUN | 操作完了までの実画面検証は未実施。後述の手動手順を使用。 |
| R063 | 同一ドライブ内の移動 | NOT RUN | 操作完了までの実画面検証は未実施。後述の手動手順を使用。 |
| R064 | 別ドライブへのコピー | BLOCKED | 安全な第2ボリューム未確保。ドライブ別Effect判定はPASS。 |
| R065 | Ctrlを押しながらのD&D | PASS | WPFドロップの修飾状態と許可Effectを注入して判定を検証。物理ドラッグセッションは未実施。 |
| R066 | Shiftを押しながらのD&D | PASS | WPFドロップの修飾状態と許可Effectを注入して判定を検証。物理ドラッグセッションは未実施。 |
| R067 | 外部アプリからFast Explorer | NOT RUN | 操作完了までの実画面検証は未実施。後述の手動手順を使用。 |
| R068 | Fast Explorerから外部アプリ | NOT RUN | 操作完了までの実画面検証は未実施。後述の手動手順を使用。 |
| R069 | Single / Splitの左右間 | NOT RUN | 操作完了までの実画面検証は未実施。後述の手動手順を使用。 |
| R070 | コピー・移動後の一覧更新 | PASS | ファイル操作完了通知→複数VMへの差分反映は実ファイルで確認。OSのD&D開始からの一連操作は未実施。 |

### ナビゲーション

| ID | 対象 | 状態 | 証拠・範囲 |
| --- | --- | --- | --- |
| R071 | フォルダーを開く | PASS | VM/実WPF部品：Breadcrumb、PathFavoritesShell、FolderLoad、TabDisplayの履歴・直接入力・取消/再移動。 |
| R072 | 親フォルダーへ戻る | PASS | VM/実WPF部品：Breadcrumb、PathFavoritesShell、FolderLoad、TabDisplayの履歴・直接入力・取消/再移動。 |
| R073 | 戻る | PASS | VM/実WPF部品：Breadcrumb、PathFavoritesShell、FolderLoad、TabDisplayの履歴・直接入力・取消/再移動。 |
| R074 | 進む | PASS | VM/実WPF部品：Breadcrumb、PathFavoritesShell、FolderLoad、TabDisplayの履歴・直接入力・取消/再移動。 |
| R075 | 履歴からの移動 | PASS | VM/実WPF部品：Breadcrumb、PathFavoritesShell、FolderLoad、TabDisplayの履歴・直接入力・取消/再移動。 |
| R076 | アドレスバーへの直接入力 | PASS | VM/実WPF部品：Breadcrumb、PathFavoritesShell、FolderLoad、TabDisplayの履歴・直接入力・取消/再移動。 |
| R077 | パンくずリスト | PASS | VM/実WPF部品：Breadcrumb、PathFavoritesShell、FolderLoad、TabDisplayの履歴・直接入力・取消/再移動。 |
| R078 | ドライブ一覧 | NOT RUN | 実ドライブ一覧からのクリック操作は未実施。ルートパス・ドライブ相対パスの処理はテスト済み。 |
| R079 | ネットワークパス | PASS | 模擬列挙とUNC正規化/履歴/パンくずの検証はPASS。実SMBへの接続は別欄BLOCKED。 |
| R080 | UNCパス | PASS | 模擬列挙とUNC正規化/履歴/パンくずの検証はPASS。実SMBへの接続は別欄BLOCKED。 |
| R081 | 存在しないパス | PASS | VM/実WPF部品：Breadcrumb、PathFavoritesShell、FolderLoad、TabDisplayの履歴・直接入力・取消/再移動。 |
| R082 | アクセス拒否されたパス | NOT RUN | 実ACLによる拒否フォルダーのUI操作は未実施。注入した列挙失敗や共有違反の保全は検証済み。 |
| R083 | F5更新 | PASS | VM/実WPF部品：Breadcrumb、PathFavoritesShell、FolderLoad、TabDisplayの履歴・直接入力・取消/再移動。 |
| R084 | フォルダー移動中のキャンセルや再移動 | PASS | VM/実WPF部品：Breadcrumb、PathFavoritesShell、FolderLoad、TabDisplayの履歴・直接入力・取消/再移動。 |

### 一覧表示

| ID | 対象 | 状態 | 証拠・範囲 |
| --- | --- | --- | --- |
| R085 | 名前ソート | PASS | RuntimeWarnings（189ソート確認）、UiWork、Metadata、StatusBar、TabDisplay、実ファイル補助検証。 |
| R086 | 更新日時ソート | PASS | RuntimeWarnings（189ソート確認）、UiWork、Metadata、StatusBar、TabDisplay、実ファイル補助検証。 |
| R087 | サイズソート | PASS | RuntimeWarnings（189ソート確認）、UiWork、Metadata、StatusBar、TabDisplay、実ファイル補助検証。 |
| R088 | 種類ソート | PASS | RuntimeWarnings（189ソート確認）、UiWork、Metadata、StatusBar、TabDisplay、実ファイル補助検証。 |
| R089 | 昇順・降順 | PASS | RuntimeWarnings（189ソート確認）、UiWork、Metadata、StatusBar、TabDisplay、実ファイル補助検証。 |
| R090 | フォルダー優先 | PASS | RuntimeWarnings（189ソート確認）、UiWork、Metadata、StatusBar、TabDisplay、実ファイル補助検証。 |
| R091 | フィルター | PASS | 通常の条件変更・フィルター対象選択はPASS。一括更新通知中の再入変更は追加項目A01でFAIL。 |
| R092 | 検索 | PASS | 通常の条件変更・フィルター対象選択はPASS。一括更新通知中の再入変更は追加項目A01でFAIL。 |
| R093 | 詳細表示 | PASS | RuntimeWarnings（189ソート確認）、UiWork、Metadata、StatusBar、TabDisplay、実ファイル補助検証。 |
| R094 | 列幅変更 | PASS | 実ページの列設定/再表示/フォルダー別保存をdetails-columns-only、folder-column-widths-onlyで確認。 |
| R095 | 列順変更 | PASS | 実ページの列設定/再表示/フォルダー別保存をdetails-columns-only、folder-column-widths-onlyで確認。 |
| R096 | 列表示・非表示 | PASS | 実ページの列設定/再表示/フォルダー別保存をdetails-columns-only、folder-column-widths-onlyで確認。 |
| R097 | フォルダーごとの列幅保存 | PASS | 実ページの列設定/再表示/フォルダー別保存をdetails-columns-only、folder-column-widths-onlyで確認。 |
| R098 | 選択ファイル数 | PASS | RuntimeWarnings（189ソート確認）、UiWork、Metadata、StatusBar、TabDisplay、実ファイル補助検証。 |
| R099 | 空フォルダー | PASS | RuntimeWarnings（189ソート確認）、UiWork、Metadata、StatusBar、TabDisplay、実ファイル補助検証。 |
| R100 | 大量ファイル | PASS | RuntimeWarnings（189ソート確認）、UiWork、Metadata、StatusBar、TabDisplay、実ファイル補助検証。 |
| R101 | 隠しファイル | PASS | RuntimeWarnings（189ソート確認）、UiWork、Metadata、StatusBar、TabDisplay、実ファイル補助検証。 |
| R102 | 読み取り専用ファイル | PASS | RuntimeWarnings（189ソート確認）、UiWork、Metadata、StatusBar、TabDisplay、実ファイル補助検証。 |

### タブ・ペイン・ウィンドウ

| ID | 対象 | 状態 | 証拠・範囲 |
| --- | --- | --- | --- |
| R103 | 新規タブ | PASS | 実WPFページ/モデル：タブ作成・切替・移動・ロック・グループ・履歴。物理OSドラッグは未実施。 |
| R104 | タブを閉じる | PASS | 実WPFページ/モデル：タブ作成・切替・移動・ロック・グループ・履歴。物理OSドラッグは未実施。 |
| R105 | タブ切り替え | PASS | 実WPFページ/モデル：タブ作成・切替・移動・ロック・グループ・履歴。物理OSドラッグは未実施。 |
| R106 | Top / Side切り替え | PASS | 実WPFページ/モデル：タブ作成・切替・移動・ロック・グループ・履歴。物理OSドラッグは未実施。 |
| R107 | タブグループ | PASS | 実WPFページ/モデル：タブ作成・切替・移動・ロック・グループ・履歴。物理OSドラッグは未実施。 |
| R108 | タブロック | PASS | 実WPFページ/モデル：タブ作成・切替・移動・ロック・グループ・履歴。物理OSドラッグは未実施。 |
| R109 | タブの並べ替え | PASS | 実WPFページ/モデル：タブ作成・切替・移動・ロック・グループ・履歴。物理OSドラッグは未実施。 |
| R110 | タブD&D | PASS | 実WPFページ/モデル：タブ作成・切替・移動・ロック・グループ・履歴。物理OSドラッグは未実施。 |
| R111 | Single / Split | PASS | 実WPFページ/モデル：タブ作成・切替・移動・ロック・グループ・履歴。物理OSドラッグは未実施。 |
| R112 | 左右ペインの独立性 | PASS | 実WPFページ/モデル：タブ作成・切替・移動・ロック・グループ・履歴。物理OSドラッグは未実施。 |
| R113 | 複数ウィンドウ | PASS | テストEXEによる別プロセスのタブ転送・受領を80チェックで確認。dotnet DLL起動ではテスト子プロセス起動失敗。 |
| R114 | セッション復元 | PASS | 保存設定/タブ復元のモデル・レイアウトテスト。実アプリ終了→起動を含むE2Eは未実施。 |

### 一覧更新・競合

| ID | 対象 | 状態 | 証拠・範囲 |
| --- | --- | --- | --- |
| R115 | アプリ自身 / コピー | PASS | FileOperationsの実Watcher、FileIoResponsivenessのWatcher無効時の完了通知、複数VM・途中移動・部分失敗を検証。 |
| R116 | アプリ自身 / 移動 | PASS | FileOperationsの実Watcher、FileIoResponsivenessのWatcher無効時の完了通知、複数VM・途中移動・部分失敗を検証。 |
| R117 | アプリ自身 / 削除 | PASS | FileOperationsの実Watcher、FileIoResponsivenessのWatcher無効時の完了通知、複数VM・途中移動・部分失敗を検証。 |
| R118 | アプリ自身 / 名前変更 | PASS | FileOperationsの実Watcher、FileIoResponsivenessのWatcher無効時の完了通知、複数VM・途中移動・部分失敗を検証。 |
| R119 | アプリ自身 / 上書き | PASS | FileOperationsの実Watcher、FileIoResponsivenessのWatcher無効時の完了通知、複数VM・途中移動・部分失敗を検証。 |
| R120 | アプリ自身 / Undo / Redo | PASS | FileOperationsの実Watcher、FileIoResponsivenessのWatcher無効時の完了通知、複数VM・途中移動・部分失敗を検証。 |
| R121 | 外部操作 / ファイル作成 | PASS | FileOperationsの実Watcher、FileIoResponsivenessのWatcher無効時の完了通知、複数VM・途中移動・部分失敗を検証。 |
| R122 | 外部操作 / ファイル削除 | PASS | FileOperationsの実Watcher、FileIoResponsivenessのWatcher無効時の完了通知、複数VM・途中移動・部分失敗を検証。 |
| R123 | 外部操作 / ファイル名変更 | PASS | FileOperationsの実Watcher、FileIoResponsivenessのWatcher無効時の完了通知、複数VM・途中移動・部分失敗を検証。 |
| R124 | 外部操作 / ファイル内容変更 | PASS | FileOperationsの実Watcher、FileIoResponsivenessのWatcher無効時の完了通知、複数VM・途中移動・部分失敗を検証。 |
| R125 | 競合 / 操作中に別フォルダーへ移動 | PASS | FileOperationsの実Watcher、FileIoResponsivenessのWatcher無効時の完了通知、複数VM・途中移動・部分失敗を検証。 |
| R126 | 競合 / 操作中にタブ切り替え | PASS | 非表示タブを含むVMへの反映・表示ポリシーはPASS。実転送中のマウスによるタブ切替は未実施。 |
| R127 | 競合 / Split左右で同じフォルダーを表示 | PASS | 同一パスの複数VMへの完了通知はPASS。左右の実画面での同時操作は手動手順に残す。 |
| R128 | 競合 / 更新通知の連続発生 | PASS | FileOperationsの実Watcher、FileIoResponsivenessのWatcher無効時の完了通知、複数VM・途中移動・部分失敗を検証。 |
| R129 | 競合 / ソート中の更新 | PASS | 実WPF選択保持と追加/削除/名前変更後の並び順更新をRuntimeWarningsで確認。 |
| R130 | 競合 / フィルター中の更新 | PASS | FileOperationsの実Watcher、FileIoResponsivenessのWatcher無効時の完了通知、複数VM・途中移動・部分失敗を検証。 |

### 実OneDrive/SMB

| ID | 対象 | 状態 | 証拠・範囲 |
| --- | --- | --- | --- |
| R131 | OneDrive / フォルダー表示 | BLOCKED | 実OneDrive/SMBの安全な検証対象を指定していないため未実施。模擬プロバイダー/障害注入の成功と混同しない。 |
| R132 | OneDrive / 状態アイコン | BLOCKED | 実OneDrive/SMBの安全な検証対象を指定していないため未実施。模擬プロバイダー/障害注入の成功と混同しない。 |
| R133 | OneDrive / 共有アイコン | BLOCKED | 実OneDrive/SMBの安全な検証対象を指定していないため未実施。模擬プロバイダー/障害注入の成功と混同しない。 |
| R134 | OneDrive / ファイル操作後の状態更新 | BLOCKED | 実OneDrive/SMBの安全な検証対象を指定していないため未実施。模擬プロバイダー/障害注入の成功と混同しない。 |
| R135 | OneDrive / オンライン専用ファイルの扱い | BLOCKED | 実OneDrive/SMBの安全な検証対象を指定していないため未実施。模擬プロバイダー/障害注入の成功と混同しない。 |
| R136 | SMBネットワーク共有 / フォルダー表示 | BLOCKED | 実OneDrive/SMBの安全な検証対象を指定していないため未実施。模擬プロバイダー/障害注入の成功と混同しない。 |
| R137 | SMBネットワーク共有 / コピー | BLOCKED | 実OneDrive/SMBの安全な検証対象を指定していないため未実施。模擬プロバイダー/障害注入の成功と混同しない。 |
| R138 | SMBネットワーク共有 / 上書きコピー | BLOCKED | 実OneDrive/SMBの安全な検証対象を指定していないため未実施。模擬プロバイダー/障害注入の成功と混同しない。 |
| R139 | SMBネットワーク共有 / 移動 | BLOCKED | 実OneDrive/SMBの安全な検証対象を指定していないため未実施。模擬プロバイダー/障害注入の成功と混同しない。 |
| R140 | SMBネットワーク共有 / 削除 | BLOCKED | 実OneDrive/SMBの安全な検証対象を指定していないため未実施。模擬プロバイダー/障害注入の成功と混同しない。 |
| R141 | SMBネットワーク共有 / 名前変更 | BLOCKED | 実OneDrive/SMBの安全な検証対象を指定していないため未実施。模擬プロバイダー/障害注入の成功と混同しない。 |
| R142 | SMBネットワーク共有 / 一覧更新 | BLOCKED | 実OneDrive/SMBの安全な検証対象を指定していないため未実施。模擬プロバイダー/障害注入の成功と混同しない。 |
| R143 | SMBネットワーク共有 / 操作中のUI応答性 | BLOCKED | 実OneDrive/SMBの安全な検証対象を指定していないため未実施。模擬プロバイダー/障害注入の成功と混同しない。 |
| R144 | SMBネットワーク共有 / 共有違反 | BLOCKED | 実OneDrive/SMBの安全な検証対象を指定していないため未実施。模擬プロバイダー/障害注入の成功と混同しない。 |
| R145 | SMBネットワーク共有 / アクセス拒否 | BLOCKED | 実OneDrive/SMBの安全な検証対象を指定していないため未実施。模擬プロバイダー/障害注入の成功と混同しない。 |
| R146 | SMBネットワーク共有 / ネットワーク遅延 | BLOCKED | 実OneDrive/SMBの安全な検証対象を指定していないため未実施。模擬プロバイダー/障害注入の成功と混同しない。 |
| R147 | SMBネットワーク共有 / ネットワーク切断 | BLOCKED | 実OneDrive/SMBの安全な検証対象を指定していないため未実施。模擬プロバイダー/障害注入の成功と混同しない。 |

### 追加・横断確認

| ID | 対象 | 状態 | 証拠・範囲 |
| --- | --- | --- | --- |
| A01 | 追加・横断 / 一括一覧更新通知中の検索条件変更 | FAIL | 補助プローブ：SearchText=item-0000に変わっても表示対象が1,001件のまま。通常手入力からの再現は未確認。 |
| A02 | 追加・横断 / ごみ箱・ネットワーク/サーバー空白メニュー | PASS | Single/Split左右、Top/Side、Details/Listで更新だけ。113チェック。 |
| A03 | 追加・横断 / 入力欄のCtrl+Aと別ウィンドウの分離 | PASS | TextBoxのApplicationCommands.SelectAllとファイル選択の独立、別ウィンドウのフォーカスを実WPFで確認。 |
| A04 | 追加・横断 / SMB上書き時のACK消失/復旧失敗（注入） | PASS | 拒否、ACK消失、ハンドル切断、取消で元の名前・内容・ストリームを復旧。別アプリの保存と衝突時は両内容保持と復旧パスを報告。実SMBではない。 |
| A05 | 追加・横断 / SMB名前変更待機中の応答性（注入） | PASS | 入力ゲートと別ワーカー、重複拒否、失敗時の元保持・履歴なし、成功時Undo/Redoを検証。 |
| A06 | 追加・横断 / ウィンドウ移動中の一覧公開・最新要求優先 | PASS | 監査用コピーで待機条件を現行経路へ合わせて成功。元テストは古い内部フラグ待ちで失敗。 |
| A07 | 追加・横断 / ネットワーク機器表示のSplit統合 | NOT RUN | 元テストは旧Image型で停止。型だけ合わせたコピーでも右ペインが5件でなく2件のため停止。模擬ローダー注入前の自動読み込みとの競合を疑うが、本体不具合とは未確定。 |
| A08 | 追加・横断 / 実ごみ箱内の完全削除で元パスの別ファイルを保護 | PASS | 専用ファイル/フォルダーだけで本番Shell削除を検証。144アサーション。 |
| A09 | 追加・横断 / 全選択→実キーでCtrl+C/Ctrl+X/Delete/Shift+Deleteの一連操作 | NOT RUN | 全選択からVM選択への同期と各操作APIは別々に検証済み。物理キーから完了までの一連E2Eは未実施。 |

## 7. 実行したテストとログ

26プロジェクトを実行した。最終的に24プロジェクトの実施範囲は成功、2プロジェクト（StartupResponsiveness/TabDisplay）には既存テストの失敗が残る。TabDisplayは実行したモードのうち13モード成功、ネットワーク機器モードが旧前提で停止。これは第2節の156ケースとは異なる集計である。

| テスト | 結果 | 証拠 |
| --- | --- | --- |
| FileOperationsRegression | PASS、1,230アサーション | [ログ](../logs/file-operations-tests-20261021-162500-a4397f91.log) |
| StatusBarRegression | PASS、181チェック | [ログ](../logs/selection-related-20261021-161833-63a041b7.log) |
| TabDisplay / Ctrl+A | PASS、752チェック | [ログ](../logs/select-all-tests-20261021-161353-742030f9.log) |
| TabDisplay / 仮想一覧メニュー | PASS、113チェック | [ログ](../logs/virtual-menu-tests-20261021-162144-4222d1f9.log) |
| TabDisplay / F5・ごみ箱F2 | PASS、60チェック | [UI結果一覧](../logs/audit-ui-20261021-163408-results.json) |
| TabDisplay / ペインクリック・境界移動 | PASS、173チェック | 同上 |
| TabDisplay / ダブルクリック・名前変更 | PASS、183チェック | 同上 |
| TabDisplay / アドレス編集 | PASS、343チェック | 同上 |
| TabDisplay / ペイン間移動 | PASS、1,059チェック | 同上 |
| TabDisplay / ウィンドウ間転送 | PASS、EXE起動で80チェック | [再実行](../logs/audit-window-transfer-apphost-20261021-164007-a100ac90.log) |
| TabDisplay / 列設定 | PASS、556チェック | [UI結果一覧](../logs/audit-ui-20261021-163408-results.json) |
| TabDisplay / フォルダー別列幅 | PASS、130チェック | 同上 |
| TabDisplay / 閉じたタブ | PASS、193チェック | 同上 |
| TabDisplay / グループ | PASS、2,255チェック | 同上 |
| TabDisplay / マウス履歴 | PASS、225チェック | 同上 |
| TabDisplay / ネットワーク機器 | FAIL、旧Image型の検査で停止。監査用コピーもSplit件数で停止 | [元ログ](../logs/audit-20261021-163408-ui-network-devices-only.txt)、[診断](../logs/audit-network-supplement-diagnostic-20261021-164831-8b3ddafe.log) |
| ContextMenuRegression | PASS、254チェック | [ログ](../logs/audit-20261021-162514-ContextMenuRegression-run.txt) |
| ContextMenu / ネットワーク・初期Popupテーマ | PASS、74チェック | [ログ](../logs/audit-20261021-163408-ui-network-menu-theme.txt) |
| DragDropRegression | PASS、パス10ケース、WPF経路4ケース、選択・捕捉・Effect等 | [ログ](../logs/audit-20261021-162514-DragDropRegression-run.txt) |
| NetworkRegression | PASS、59チェック（模擬プロバイダー） | [ログ](../logs/audit-20261021-162514-NetworkRegression-run.txt) |
| FileIoResponsivenessRegression | PASS、13項目・80アサーション | [ログ](../logs/audit-20261021-162514-FileIoResponsivenessRegression-run.txt) |
| FolderLoadRegression | PASS、39項目・2,537アサーション | [ログ](../logs/audit-20261021-162514-FolderLoadRegression-run.txt) |
| ExplorerStateRegression | PASS、10項目・49アサーション | [ログ](../logs/audit-20261021-162514-ExplorerStateRegression-run.txt) |
| SortingTagHistoryRegression | PASS、10項目・50アサーション | [ログ](../logs/audit-20261021-162514-SortingTagHistoryRegression-run.txt) |
| FileNameDateWindowRegression | PASS、10項目・21アサーション | [ログ](../logs/audit-20261021-162514-FileNameDateWindowRegression-run.txt) |
| MetadataRegression | PASS、10項目・24アサーション | [ログ](../logs/audit-20261021-162514-MetadataRegression-run.txt) |
| BreadcrumbRegression | PASS、306チェック | [ログ](../logs/audit-20261021-162514-BreadcrumbRegression-run.txt) |
| PathFavoritesShellRegression | PASS、10項目・55アサーション | [ログ](../logs/audit-20261021-162514-PathFavoritesShellRegression-run.txt) |
| StorageTransferPreviewRegression | PASS、10項目・27アサーション | [ログ](../logs/audit-20261021-162514-StorageTransferPreviewRegression-run.txt) |
| OneDriveRegression | PASS、25チェック（検出ロジック、実クラウド未使用） | [正しいTFMからの再実行](../logs/audit-onedrive-tests-20261021-163112-a375d37e.log) |
| CommandBarRegression | PASS、785チェック | [ログ](../logs/audit-20261021-162514-CommandBarRegression-run.txt) |
| TabActivityRegression | PASS、60チェック | [ログ](../logs/audit-20261021-162514-TabActivityRegression-run.txt) |
| GroupingTabTransferRegression | PASS、10項目・19アサーション | [ログ](../logs/audit-20261021-162514-GroupingTabTransferRegression-run.txt) |
| UiWorkRegression | PASS、12項目・28アサーション | [ログ](../logs/audit-20261021-162514-UiWorkRegression-run.txt) |
| PersistenceRegression | PASS、10項目・46アサーション | [ログ](../logs/audit-20261021-162514-PersistenceRegression-run.txt) |
| FailureRecoveryRegression | PASS、10項目・70アサーション | [ログ](../logs/audit-20261021-162514-FailureRecoveryRegression-run.txt) |
| StartupResponsivenessRegression | FAIL、12/16項目成功・4失敗。監査用コピーは15/16・296アサーション・1失敗 | [元ログ](../logs/audit-20261021-162514-StartupResponsivenessRegression-run.txt)、[切り分け](../logs/audit-startup-supplement-20261021-164659-cac497a5.log) |
| ShellOverlayRegression | PASS、151アサーション | [ログ](../logs/audit-20261021-164031-ShellOverlayRegression-run.txt) |
| CloudStatusRegression | 初回FAIL、単独再実行PASS、559チェック | [初回](../logs/audit-20261021-164031-CloudStatusRegression-run.txt)、[再実行](../logs/audit-cloud-status-recheck-20261021-164409-3bd32e79.log) |
| RuntimeWarningsRegression | PASS、189ソート確認と一覧/仮想化/入力/Binding確認 | [ログ](../logs/audit-20261021-164031-RuntimeWarningsRegression-run.txt) |
| 実ごみ箱 Undo/Redo | PASS、177アサーション（関連模擬確認を含む） | [ログ](../logs/audit-real-recycle-undo-20261021-164228-a47904eb.log) |
| 実ごみ箱内完全削除 | PASS、144アサーション（関連模擬確認を含む） | [ログ](../logs/audit-real-recycle-delete-20261021-164330-79c0d562.log) |
| 実ファイル/SHA-256＋追加ナビゲーション | 54/55成功、検索条件再入で1失敗 | [ログ](../logs/quality-real-file-probe-20261021-163930-cdfd345a.log)、[マニフェスト](../logs/quality-fixtures-b47e654b914848eb8e729f2cd299527a/before.json)、[結果](../logs/quality-fixtures-b47e654b914848eb8e729f2cd299527a/result.json) |

繰り返し実行した共通チェックが含まれるので、これらのアサーション数を足して独立した受入ケース数とはしない。

### ビルドと実行条件の切り分け

- `dotnet run`による暗黙ビルドは詳細なしに失敗した。明示的な`dotnet build --no-restore -m:1 -nr:false -p:UseSharedCompilation=false`は成功。
- 初期のNuGet監査通信警告（NU1900）と古い復元結果によるSharpCompress/Sqliteバージョン競合を確認。キャッシュ済みパッケージから復元し直した後、本体/対象テストの明示ビルドは警告0・エラー0。ZIP試験の初回失敗もこの更新後の1,230アサーション実行では再現しなかった。NuGet監査設定はリポジトリへ書き換えていない。
- ジャンクション試験はサンドボックス内では作成失敗。専用テスト領域に限定して制限外で再実行し成功。
- OneDriveテストの初回起動パスはTFMを誤って指定した実行側の問題。正しいTFMで25チェック成功。
- ウィンドウ間転送テストは`Environment.ProcessPath`で自分を再起動するため、dotnet DLL起動では子へDLL名が渡らない。生成済みEXEから再実行して成功。本体のプロセス起動障害とは区別。
- 一部の子プロセスログでは日本語ラベルの文字コードが崩れた。成功/失敗、英語のアサーション、終了コード、ソース上の日本語名で照合した。

[主要実行の機械可読結果](../logs/audit-20261021-162514-results.json)、[追加実行結果](../logs/audit-20261021-164031-results.json)、[156ケースの状態](../logs/quality-audit-scenario-results.json)。いずれも初回失敗と再実行の区別はこの報告書を優先して読む。

## 8. 再現手順と未実施E2Eの手動手順

### 確認済みの検索条件再入

監査用プローブは`logs/QualityProbe/Program.cs`。次の手順で再現できる。既存ユーザーファイルは触らず、新しいGUID付き領域にデータを作る。

```powershell
./scripts/Invoke-LoggedCommand.ps1 -Name audit-filter-repro -Command @('dotnet','logs/QualityProbe/bin/Debug/net10.0-windows10.0.22621.0/QualityProbe.dll')
```

期待：検索条件変更後の表示対象が1件。実測：条件が変わっても1,001件。終了コード1。プローブは不具合を隠すために成功へ変更していない。

### 実アプリで追加実施する手順

前提：新しい`logs/manual-e2e-<GUID>`配下にsource/target/anotherを作る。元の業務フォルダー、既存ごみ箱、実クラウドファイルを材料にしない。各試行のsourceは複製して用意する。

1. **選択と実キーの一連操作**：Singleでsourceを開きCtrl+A、ステータス件数を照合。Ctrl+C→targetでCtrl+V。全ファイルの件数/サイズ/SHA-256を比較。同様にCtrl+X→Ctrl+Vで元だけが消えることを確認。
2. **削除と確認ダイアログ**：複製データでCtrl+A→Delete。確認の件数とごみ箱の対象を照合しUndo。別の複製でShift+Deleteを実行し、確認後に指定項目だけ消えることを確認。全ごみ箱を空にしない。
3. **選択変更**：未選択、一部選択、Ctrl+クリック、Shift+クリック、Ctrl+A、Esc、通常クリックを順に実行。1件・混在・1,000件以上、並び替え/検索/フィルター中でも件数と操作対象を照合する。
4. **文字入力欄**：F2で名前変更中、アドレス、検索、その他入力欄でCtrl+A。テキストだけ全選択され、ファイル一覧の選択集合が変わらないことを確認。EnterとEscも試す。
5. **ペイン/タブ/窓**：Top/Side、Single/Split左右、別ウィンドウで1〜4を反復。右で操作したとき左の選択/データが変わらないことを確認。同じフォルダーを左右/複数タブへ開き、操作結果をF5なしで照合。
6. **D&D**：専用source/target間で1件・複数・入れ子フォルダー、Ctrl/Shift、左右間をドラッグ。外部エクスプローラーとの両方向も実施。操作後のハッシュと元の存在を照合。別ボリュームは専用保存先を確保してから行う。
7. **監視**：専用フォルダーを2タブで表示し、別アプリ/別プロセスで作成・削除・改名・内容変更。F5なしで両方へ反映され、フィルター・ソート・選択が保持されることを確認。ファイル操作中の再移動/タブ変更も試す。
8. **ネットワークの右クリック**：ネットワークルートとサーバー一覧の空白では新規作成/貼付/削除が出ないこと、項目では開く/パスコピーの対象が正しいことを確認。実共有内部の空白は通常フォルダー用、ファイル行はそのファイル用のメニューとなることを確認。左右で別の場所を開き対象の取り違えを調べる。
9. **実SMB**：テスト専用共有を確保し、上書き前後のハッシュと元名を記録。切断/共有違反は隔離環境でのみ実施。退避ファイルが残った場合は復旧メッセージの元/退避パスを保存し、業務共有で危険な再現をしない。
10. **実OneDrive**：所有者が明示したテスト領域だけでフォルダー表示/状態/共有表示を確認。オンライン専用項目の内容を開かず、意図しない実体化がないことを確認。模擬状態アイコンのテスト成功を実環境成功の代用にしない。

この手順はまだ実施していない項目をPASSにするものではない。

## 9. テスト不足、推奨順序、仕様差

推奨順序：

1. 確認済みの検索条件再入を通常の回帰プロジェクトへ取り込み、世代/取消を保護した最小修正を判断する。通知中に再ナビゲーションするケースと合わせる。
2. Startup/ネットワーク表示テストの古い内部前提を更新する。後続ケースが実行される状態を整え、非再現タイムアウトには要求/世代/時刻の診断を加える。
3. Ctrl+A→コピー/切取/削除と、入力欄を含む実アプリE2Eを追加する。現在は選択同期とファイル操作APIの間に、物理キー/OSクリップボードを含む検証の空白がある。
4. 同じフォルダーを複数実タブ/左右/窓で開くWatcher検証、OSのD&Dと別ボリュームの実データ保全を追加する。
5. 専用SMB/OneDrive領域で環境依存を検証する。SMB既知問題の修正済み判定と、実クラウドの表示/オンライン専用ファイル扱いはそれまで保留。

既存テストが検索条件再入を検出しにくかった理由は、通常の検索条件変更と一覧公開を別々に検証していたこと、Add通知だけで条件変更を仕込む古いテストがReset経路では実際には条件を変えていなかったこと。この監査では通知を現行経路へ合わせた補助試験で本体の再現を確認した。

Windows標準の確認基準は[Microsoftのキーボードショートカット](https://support.microsoft.com/en-us/accessibility/windows/keyboard-shortcuts-in-windows)と[File Explorerのメニュー説明](https://support.microsoft.com/en-us/windows/experience/fileexplorer/file-explorer-in-windows)を参照した。全選択、コピー/切取、削除、改名、更新などの基本操作を比較対象とし、Fast Explorer独自のSplit、Sideタブ、タブロック、グループ、独自メニュー/表示モードは意図的な仕様差として扱う。ネットワーク仮想一覧に作成系メニューを出さないことと、実共有フォルダー内に適切な操作を出すことも区別する。

## 10. 最終状態

- 本体の追加修正：監査中はなし。
- 監査によるコミット/Push：なし。
- 先行修正コミット：`164b463`、`057cdc2`。いずれもGPG署名の検証成功。Pushなし。
- 監査レポート作成前のgit status：クリーン。
- 最終git status：`?? docs/quality-audit-2026-10-21.md`（この報告書のみ未追跡）。`logs/`の診断コード・結果・テストデータは既存ignore対象で、ステージしていない。
- ユーザーの既存ファイル/既存ごみ箱項目は変更していない。テストごみ箱操作は新規GUID領域で今回作成した対象だけに限定した。

**評価：ローカルの基本操作には具体的な成功根拠があるが、残る再現不具合とE2E/実SMB/実OneDriveの検証不足があるため、Windowsエクスプローラー相当の全面的な日常利用品質という判定は保留する。**
