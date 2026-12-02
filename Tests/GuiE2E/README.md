# 基本ファイル操作の実入力テスト

本番の `ExplorerPage` とファイル操作サービスを使う隔離GUIホストです。WPFイベントやコマンドをテストから直接呼ぶ方式ではなく、`computer-use` の `@oai/sky` によるWindows入力を使います。操作要素を観察してから次の操作を決める対話式ドライバーであり、18操作を無人で一括実行するランナーではありません。

本番の常駐起動・MainWindowの初期化／復元／終了、ユーザーのタグDBは対象外です。ホスト固有の問題と本体の問題は切り分けてください。実SMB・実OneDriveは、専用領域が用意されるまでBLOCKEDです。

## 実行

Windows / .NET 10 SDKで、リポジトリ直下からビルドします。

```powershell
./scripts/Invoke-LoggedCommand.ps1 -Name gui-e2e-build -Command @('dotnet', 'build', 'Tests/GuiE2E', '-m:1', '-nr:false', '-p:UseSharedCompilation=false')
```

Computer UseのSKILL.mdに従って `node_repl` で `sky` を初期化した後、次を実行します。通常のNodeだけでは実入力クライアントを利用できません。

```javascript
globalThis.gui = await import((await import('node:url')).pathToFileURL(nodeRepl.cwd + '/Tests/GuiE2E/driver.mjs').href);
globalThis.run = new gui.GuiRun(sky, nodeRepl.cwd,
  { Split: false, Tabs: 'Top', View: 'Details' });
nodeRepl.write(await run.prepare());
await sky.launch_app({ app: 'process:' + run.exe });
```

次のセルで `await run.selectWindow()` を呼び、`run.observation.accessibility?.tree` を表示して実際の要素を確認します。初回取得でnullになる場合は再観察し、操作を推測しないでください。スクリーンショットは `await run.observe(true)` で確認できます。画像データ自体をテキスト出力しません。

観察と操作を別セルに分けます。例えば、観察したファイル行の番号を使って `await run.act('click', { element_index: 番号 })`、次のセルで `await run.act('key', 'Control_L+a')` と操作します。各操作の直後に状態を取り直します。TextBoxへの文字入力は、直前の観察と `run.snapshot().Focus` で実際の入力先を確認してから `run.act('type', '文字列')` を使ってください。

アクセシビリティの番号・スクリーンショット座標は観察のたびに確認します。モーダルの情報が取得できない場合は、返されたスクリーンショットIDと確認した座標を `run.act('click', { screenshotId, x, y })` に渡します。入力の結果が不明なら再観察し、同じ操作を無条件に再実行しません。物理EscでComputer Useが停止した場合は、その時点で入力を中断します。

## 検証する操作

各実行は `logs/gui-e2e/<ID>/` に専用ファイルと設定を生成します。テキスト・画像・日本語名・Unicode名・空ファイル・サブフォルダー・同名上書き対象を含みます。ユーザーファイルをこの場所に追加しないでください。

| 手順 | 期待結果・検証方法 |
| --- | --- |
| sourceの行をクリックしCtrl+A | snapshotのSelectedがRows全件と一致する |
| Ctrl+C、targetタブまたは右ペインへ移動、Ctrl+V | 完了後 `verifyCopies('copy-hashes')` がPASS。Rowsも6件になる |
| target全件を選びDelete、確認する | targetのmanifestとRowsが空になる。sourceは保持する |
| 一覧にフォーカスしてCtrl+Zを1回 | target全件が復元されSHA-256とRowsが一致する。部分復元はFAIL |
| ファイルを1件選びF2、Ctrl+A、名前入力、Enter | 新名が実ファイルとRowsに反映される |
| ファイル／フォルダーをダブルクリック | 関連付け先の専用ファイル起動／CurrentPathとRowsの遷移を確認する |
| Shift+矢印、Ctrl+Space、Esc | 範囲・個別選択と解除を確認する。Ctrl+クリックは別途手動確認する |
| Ctrl+X、別タブ／ペインでCtrl+V | 元が消え、先のSHA-256が元の記録と一致し、両一覧が更新される |
| overwriteの同名ファイルへコピーし上書きを選ぶ | 保存前の元manifestと上書き後の内容が一致する |
| 検索・ソート後にCtrl+A | FilteredItemsViewのRowsだけを選び、反対ペインの選択は維持する |
| 名前変更・検索・アドレスの各TextBox内でCtrl+A | テキスト全選択。ファイル選択は変更しない |

`verify(name, expected, actual)` はPASS/FAILを記録し、`verify(name, expected, actual, 'BLOCKED')` で環境上の制約を明示できます。未実施の項目はNOT RUNのまま残します。ファイル転送完了は、実ファイルと一覧の両方が安定してから確認します。Shellによるごみ箱の復元には通常コピーより時間がかかることがあります。

結果は `results.json` にテスト名、実行条件、期待値／実測値、操作列、実行開始からの経過時間、状態を保存します。診断は各操作のエラーとフォーカス／アクセシビリティ、`ui-state.json`、`host-failure.txt`、終了時の `host-exit.json` を使います。正常終了時はユーザー設定が保持されたかも記録します。既定エラーログの保存先は変更していません。

`ui-state.json` はWPFの実フォーカス名・入力テキスト・選択文字数と、ready後のfirst-chance例外数も記録します。キャンセル例外と専用領域の不存在例外は最大40件のスタックを `exception-diagnostics.txt` に保存します。UI Automationのfocused_elementが前の入力欄を返す場合があるため、アドレス編集の判定は画面とWPF状態も照合してください。名前列のみを選択対象とする構成は `FirstColumnOnly: true` を追加します。

Single / Split左右 × Top / Side × Details / List / Tiles / LargeIcons等を構成ごとに繰り返してください。`prepare()` は次回起動用launch.jsonを書き換えるので、複数ホストは順番に起動し、IDに一致するウィンドウが1つだけ返されたことを確認します。複数ウィンドウ試験では、対象外ウィンドウの選択を事前スナップショットと比較します。

大量一覧では構成に `ExtraFiles: 1001` を追加すると、既定6項目に加えて1,001ファイルを生成します。貼り付け直後の照合を避けるため、例えば `await run.waitForState(state => state.Tabs[1].Rows.length === 1007)` で一覧の完了条件を待ち、その後manifestを照合してください。30秒で完了しなければ状態を確認して待機を続け、同じ貼り付け入力を再送しないでください。

2026-10-21の結果と未解決事項は [実施記録](../../docs/gui-e2e-results-2026-10-21.md) を参照してください。ビルド成功だけで実GUIのPASSにはしません。

名前変更調査では launch.json の `Theme` に `Light` / `Dark` を指定できます。`ui-state.json` に編集中・確定中の状態を出力し、`input-events.jsonl` にキーとフォーカスの順序を記録します。記録先は隔離フィクスチャ配下です。本体のエラーログ保存先には変更を加えません。

### 名前変更確定後のEnter

`GuiRun` の設定に `{ GroupBy: 'Name', Filter: 'folder' }` を指定します。`06-folder` を選択してF2で編集し、`zzz-folder` と入力してEnterを押します。名前の先頭が変わるので別のグループに移動します。`directory` は `run.snapshot()` で取得した変更前の `Tabs[0].CurrentPath` です。

1. 実ファイル名が反映され、`CommittingRename` が `false` になった時点で `run.verifyRenameCommitted('rename-enter-commit', directory, '06-folder', 'zzz-folder')` を実行します。親フォルダーにとどまり、選択・現在行・現在セル・キーボードフォーカスが同じ項目を指し、DataGridの編集も閉じていることを確認します。
2. 隔離フィクスチャの `directory` に `watch-folder.txt` を作成し、`waitForState` で `Rows` に現れるまで待ちます。`run.verifyRenameCommitted('rename-enter-after-watcher', directory, '06-folder', 'zzz-folder')` で更新後の状態を確認します。
3. 実際にEnterをもう一度押し、移動完了後に `run.verifyRenamedFolderOpened(directory, 'zzz-folder')` で遷移先を確認します。

通常のファイル一覧では、先頭付近の `01-text.txt` を末尾へ移る名前に変更して手順1を繰り返します。2回目のEnterを押した後、`run.verifyRenamedFileOpened(directory, newName)` で Windows Shell が開いたパスを確認します。名前を変更しない場合は `oldName` と `newName` に同じ値を渡します。`input-events.jsonl` には PreviewKeyDown・KeyDown、セルと行の編集終了、一覧更新時に観測した状態が残ります。
