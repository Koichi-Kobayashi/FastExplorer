# コピーUndoの属性誤判定（2026-10-30）

## 結論

テストの期待値ではなく、CopyOperationの属性取得方法に起因する誤判定。
属性の比較を削除せず、記録時と検証時にファイルIDと属性を同じハンドル情報から取得する。
ハッシュ・更新日時・ID・親フォルダーの検証、既存の削除用ハンドル保護は維持する。

## 修正前の失敗と実ファイル

失敗箇所は `CheckCopyHistory` の `Unchanged copy could not be undone`。
コピー先へ後から追加したファイル/フォルダーと編集データを拒否する確認の後、
内容と更新日時を元に戻したコピーに対し、Undo=trueかつコピー先消失を期待していた。
実際はUndo=falseで、`a.txt`（original）と空フォルダーが残った。
元ファイルやコピー先が削除された失敗ではない。

保存済みスナップショットと再取得値を比較した結果:

| 項目 | 比較結果 |
| --- | --- |
| a.txtの内容ハッシュ・更新日時・属性 | 一致 |
| ルート・a.txt・空フォルダーのファイルID | 一致 |
| 親フォルダーの識別 | 有効 |
| ルートと空フォルダーの名前付きストリームのハッシュ | 一致 |
| 空フォルダーの属性 | 記録時0x10000010、再取得時0x00000010 |

この比較でUndoがfalseを返すため、当該失敗にWin32エラー/HRESULTはない。
未処理として見えるInvalidOperationExceptionは、falseを受けたテストのAssertが投げたもの。

`File.GetAttributes` の値と `GetFileInformationByHandle` の値も比較した。
作成した空フォルダーに書き込みを行わなくても、パス取得は0x10000010、
ハンドル情報は0x00000010を返した。
0x10000000の意味や、その値を返す下位コンポーネントまでは特定していない。
ただし、同じ対象の取得方法による差を属性編集として比較したことが誤判定の直接原因。
当該値をマスクして無視する修正は採用しない。

既存Release DLLを専用プローブへコピーして保持し、同じUndo=falseと属性差を再現した。
直近のキャンセル検証追加・Shell IPC終了修正による回帰ではない。

主な修正前の記録:

- `logs/undo-snapshot-diagnostic-20261030-022021-955cda0e.log`
- `logs/undo-native-attributes-20261030-022410-73006f16.log`
- `logs/undo-debug-before-single-20261030-022447-5da81275.log`
  （修正前バイナリの全体実行。旧バイナリは追加した単独実行フラグを認識せず全体を実行した。）

## 実装と安全性

- FileIdentityに、IDと属性をGetFileInformationByHandleからまとめて返すCaptureEntryを追加。
- CopyOperationの初期記録にも同じ情報源を使用。
- Undo検証ではCopyDeletionLeaseが保持する削除対象自身のハンドルから取得。
- ハンドル情報が返す属性は全ビット比較する。ReadOnly/Hidden/System/Archive/
  NotContentIndexed等の実際の属性変更は拒否する。
- ID・ハッシュ・日時・ADS・リンク・親フォルダー検証は削除/緩和しない。
- すべての削除用ハンドル確保と全件検証が完了してから削除する順序を維持。
- Undo失敗を強制削除に変更せず、失敗後の履歴保持と再試行も維持。

[MicrosoftのBY_HANDLE_FILE_INFORMATION仕様](https://learn.microsoft.com/windows/win32/api/fileapi/ns-fileapi-by_handle_file_information)
では、同じハンドル情報にファイル属性・ボリューム番号・ファイルインデックスが含まれる。
新しいAPIやOSバージョン要件は追加していない。

## 関連機能

UndoRedoServiceは成功時だけ反対側のスタックへ移し、失敗時は元の履歴を保持する。
BatchOperationは成功した子を記録し、再試行時に完了した子を繰り返さない。
転送キャンセル/スキップを履歴に登録せず、Undo可能な成功分だけを残す設計は維持。
FileOperationChangesによる一覧更新とWatcherの処理も変更していない。

MoveOperationは移動先ID・元/先の親・衝突を検証して同じ実体を戻す。
移動後に編集された同じファイル/フォルダーのUndo/Redoでは編集内容を保持することを追加検証した。
コピー後の編集は削除を伴うため拒否し、移動後の編集とは意味を区別する。
上書き済みの旧内容を復元するUndoは従来どおり対象外。
Shellアイコン用パイプの修正は変更していない。

## 検証方法

- 新規空フォルダーを含む12ケースで、属性照会/列挙/ID取得の順序を変えてUndo/Redoを確認。
- 各属性変更の拒否と、属性を元に戻した後の再試行を確認。
- コピー/移動、内容・日時・ID・ADS変更、ロック、親リンク置換、readonly、Batchの安全性を確認。
- --copy-history-only: 元の失敗テストを単独で3回連続実行。
- --undo-safety-only: 10種類の検証を専用フォルダーで各3回実行。
- --reverse: 同じ検証の実行順序を逆転。
- 失敗時だけ保存済み/現在のメタデータ差を表示し、元の期待値は維持。

検証結果:

- Debugビルド・Releaseビルド: 警告0、エラー0。
- Debug単独: 3回連続、36 assertions合格。
- Debug安全性: 各3回、624 assertions合格。
- Debug全体: 1863 assertions、失敗0。
- Release安全性（逆順）: 各3回、624 assertions合格。
- Release全体: 1863 assertions、失敗0。

ログ:

- `logs/undo-fixed-debug-single-20261030-023312-dd8c1a13.log`
- `logs/undo-fixed-debug-focused-20261030-022828-069b81da.log`
- `logs/undo-fixed-debug-full-20261030-023032-e30741e1.log`
- `logs/undo-fixed-release-reverse-20261030-023317-255fbd69.log`
- `logs/undo-fixed-release-full-20261030-023505-27d45fc9.log`

## 通常起動の実GUI検証

専用領域 `logs/undo-gui-20261030` を用い、修正済みDebugアプリを通常起動して
マウスとCtrl+C/V/Z/Yで確認した。単なるテストホストからのメソッド呼び出しではない。
コピー後の実ファイルの件数・ハッシュ・空フォルダーの存在と、元ファイルの保持も確認。
手動更新を押さずに一覧が追従した。

| 構成 | 確認 |
| --- | --- |
| Split / Side / 右ペインに貼り付け | 日本語名の単一ファイルのコピー→Undo→Redo成功 |
| Split / Top / 左ペインに貼り付け | 2ファイル＋空フォルダーを含むフォルダーの一括コピー→1回のUndo→Redo成功 |
| Single / Top | 同じ3項目のコピー→Undo成功。Redoは下記の制限を確認 |
| Split / Top / 部分成功後キャンセル | 先頭1件だけ成功後、2件の競合でキャンセル。成功分を保持し、既存2件は未変更 |
| キャンセル後のCtrl+Z | 成功した1件だけ消え、既存2件の内容を保持 |

Singleの最初のRedoでは、ファイル2件だけが復元され、フォルダー1件が未復元の状態が残った。
完了待ちを挟んだ再観測でも2件だったため、単に画面描画が遅かったとは扱わない。
Ctrl+Yの再試行で未完了のフォルダーだけが復元され、全内容・空フォルダーが一致した。
その後のUndo/Redoは3項目とも成功した。
最初のRedoが拒否された具体的な例外/HRESULTは取得できておらず、原因未特定として残す。
既存の部分進捗管理による安全な再試行は成立し、フォルダーを強制的に上書きする変更はしない。

この事象は、今回根本原因を特定した属性比較によるUndo拒否とは区別する。
GUI全ケースが初回から無条件に合格したとは報告しない。

主な実GUI記録:

- `logs/undo-gui-split-side-right-copy-verified-20261030-023933-7d77748a.log`
- `logs/undo-gui-split-side-right-undo-20261030-023949-5159e7ce.log`
- `logs/undo-gui-split-side-right-redo-20261030-024005-1e25da21.log`
- `logs/undo-gui-split-top-left-copy-20261030-024249-81060b27.log`
- `logs/undo-gui-split-top-left-undo-20261030-024303-b59b1fcd.log`
- `logs/undo-gui-split-top-left-redo-20261030-024319-e849dfce.log`
- `logs/undo-gui-single-top-redo-20261030-024435-0389dc85.log`（未復元1件を検出）
- `logs/undo-gui-single-top-redo-retry-20261030-024558-ad63d021.log`
- `logs/undo-gui-single-top-redo-repeat-20261030-024709-a558c7f5.log`
- `logs/undo-gui-partial-cancel-verified.txt`
- `logs/undo-gui-partial-undo-verified.txt`

終了時は表示設定をLight / Split / Sideへ戻した。
実GUIでの移動Undo/Redo、SMB/OneDrive上の実データは検証していない。
移動は自動回帰テストで検証し、実ユーザーデータには操作を行わない。

## 変更ファイルとGit

- `FastExplorer/Models/CopyOperation.cs`
- `FastExplorer/Services/FileIdentity.cs`
- `FastExplorer/Services/CopyDeletionLease.cs`
- `Tests/FileOperationsRegression/Program.cs`
- `Tests/FileOperationsRegression/CopySnapshotConsistencyChecks.cs`
- `Tests/FileOperationsRegression/UndoSnapshotDiagnostics.cs`
- 本調査記録

診断コードのstashは変更せず保持する。Pushは行わない。
