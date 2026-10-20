# Store更新後の再起動

## 原因と実装

従来はStore更新前に共有の設定ファイルへタブだけを保存し、プロセスの再起動登録をしていなかった。
Storeが更新のためプロセスを終了しても、更新後の起動要求がなかった。
複数ウィンドウは別プロセスなので、共有設定だけでは最後に保存されたウィンドウのセッションへ混ざる。

- MSIX起動時とアプリ内の更新開始直前に `RegisterApplicationRestart` を呼ぶ。
  引数はプロセス固有のチケット、フラグは `RESTART_NO_CRASH | RESTART_NO_HANG | RESTART_NO_REBOOT` (`0x0B`)。
  `RESTART_NO_PATCH` は指定しない。通常終了時にアプリ自身が再起動プロセスを生成する処理はない。
- `%LOCALAPPDATA%/FastExplorer/restart` にウィンドウごとのセッションを原子的に保存する。
  起動後・15秒間隔・更新直前・終了通知で保存し、同一データの再書き込みは省く。
  Top/Side、グループ・開閉状態・所属、ロック、Splitと左右タブ、選択、アクティブペイン、
  通常時の位置・サイズ、最大化、ナビゲーションペイン、トレイ常駐状態を含む。
  強制終了で残った未使用データは7日経過後の起動時に回収する（稼働中と復元対象は除外）。
- 復元時は既存の設定読み込み・タブ復元を使い、共有設定より専用の保存データを優先する。
  `--single-tab` 起動だったウィンドウも、更新後は保存したウィンドウ全体を復元する。
  常駐プロセスへの通常起動転送を避け、チケットの排他リースで同じ再起動要求の重複を拒否する。
  復元後はチケットを消費し、次の更新用に別チケットを登録する。
- `WM_QUERYENDSESSION` はファイル処理・編集中の項目・表示中の編集ダイアログを確認してから保存する。
  作業中や保存失敗時には終了に同意しない。登録を再試行する。
  `WM_ENDSESSION(TRUE)` は保存してトレイへの最小化を解除し、WPFへ終了処理を渡す。
  `WM_ENDSESSION(FALSE)` では常駐終了を確定しない。
  `WM_CLOSE` でも保存し、終了要求をトレイ常駐で妨げない既存の更新中・非表示時の処理を利用する。
  フックはシェルメニュー用の一時的なフック解除から独立している。
- 再起動引数・保存・登録の失敗は既存の `%LOCALAPPDATA%/FastExplorer/logs` へ記録する。
  更新直後の起動では自動更新チェックを一度省略して、同じ更新の再実行を防ぐ。

## 完了通知だけが戻る経路

既存処理では更新対象なしの場合も `Completed` を返す。
Store APIはオプションパッケージも対象にするため、`Completed` だけで本体の再起動が必要とは判断できない。
本体パッケージを含むインストールが `Completed` を返しても実行を継続した場合は、
現在のパッケージ名と手動再起動が必要な可能性をエラーログへ記録する。
この経路で明示的な再起動は実装していない。Restart Managerによる後続の起動との競合や、
旧WindowsAppsパスからの再実行を避けるためであり、実機でこの経路が再現する場合は追加対応が必要。
既存の依存関係にWindows App SDKはなく、`AppInstance.Restart` のための依存関係は追加していない。

## 自動テスト

リポジトリ直下で実行する。制限環境ではTEMP配下のファイル置換や名前付きパイプ・トレイが拒否されるため、
専用テストは `--test-root logs` を指定する。ビルドとコマンド出力は `logs/` に保存する。

```powershell
./scripts/Invoke-LoggedCommand.ps1 -Name store-restart-restore -Command @('dotnet','restore','Tests/StoreRestartRegression','--ignore-failed-sources','-p:NuGetAudit=false')
./scripts/Invoke-LoggedCommand.ps1 -Name store-restart -Command @('dotnet','run','--project','Tests/StoreRestartRegression','--no-restore','-p:BuildInParallel=false','--','--test-root','logs')
./scripts/Invoke-LoggedCommand.ps1 -Name store-update -Command @('dotnet','run','--project','Tests/StoreUpdateRegression','--no-restore')
```

2026-10-21の実行結果:

- 本体のDebugビルド: 成功。
- StoreRestartRegression: 成功。非MSIXテストプロセスで実APIの登録成功と
  `GetApplicationRestartSettings` による引数・フラグの照合、登録解除を確認。
  Top/Side × Splitオン/オフの保存データ往復、複数ウィンドウのデータ分離、
  別プロセスによる同一チケットの排他、消費済み・不正チケット、書き込み失敗時の旧データ保持を確認。
- StoreUpdateRegression: 成功。成功・失敗・キャンセル・閉じる・タイムアウトの5経路。
- ResidentRegression: サンドボックス外の隔離設定で15/15ケース、178アサーション成功。
  通常終了、終了確定・キャンセル、更新中の表示ウィンドウ終了、非表示ウィンドウへのWM_CLOSE、
  複数ウィンドウの識別、Split常駐、トレイとIPCを確認。
  サンドボックス内では一時フォルダーの置換・パイプ接続・トレイで失敗したため、外で再検証した。
- NuGetのオンライン脆弱性情報取得が利用できず、専用テストの復元は `NuGetAudit=false` で実施。
  既存ResidentRegressionのビルドでは、既存アセットのSharpCompressバージョン競合警告も出た。

保存データの検証は、実Store更新からの復帰を検証したものではない。

## 未検証の実機チェック

1. この変更を含むMSIXをStore配布し、各プロセスの再起動登録が成功していることを確認する。
   必要なら対象PIDへ `GetApplicationRestartSettings` を実行し、`--store-restart <チケット>` と `0x0B` を確認する。
2. 起動して60秒以上待つ。Top/Side、グループ、ロック、Split、異なる位置・サイズの複数ウィンドウ、
   トレイ常駐を組み合わせて次版のStore自動更新を行う。
   更新前保存→終了→更新完了→各ウィンドウ/常駐の復帰→復元→二重起動なしを確認する。
3. 更新のない通常終了・トレイからの終了・OS終了では勝手に起動しないことを確認する。
4. ファイル処理中・名前編集中・編集ダイアログ表示中の終了要求と、更新キャンセル後の操作継続を確認する。
5. 更新直後に再度更新が始まらないこと、登録失敗・保存失敗・復元失敗の実ログを確認する。
6. 本体更新が `Completed` を返して実行継続するか確認する。該当ログが出る場合は、
   新版への切替状況を調査し、手動再起動が必要か、別の再起動方式を追加すべきか判断する。

今回、MSIX環境での登録成功、実Store更新による終了・再起動、更新後の画面上の復元、
Store/OS側の起動失敗は未検証。

## 制約と公式資料

- [Store更新後のデスクトップアプリ再起動](https://learn.microsoft.com/en-us/windows/apps/desktop/modernize/desktop-to-uwp-extensions#restart-automatically-after-receiving-an-update-from-the-microsoft-store)
  に従う。再起動はStore/Windows側が実行する。強制終了時には最終の保存が間に合わない可能性があり、
  終了の拒否であらゆるファイル処理や編集中状態を保護できる保証もない。
- [RegisterApplicationRestart](https://learn.microsoft.com/en-us/windows/win32/api/winbase/nf-winbase-registerapplicationrestart)
  の制約として、起動後60秒未満のプロセスはOSによる自動再起動の対象にならない。
  登録成功だけではすべての更新方式・環境での再起動を保証しない。
- [Storeの更新API](https://learn.microsoft.com/en-us/windows/apps/package-and-deploy/package-updates-from-store)
  の完了通知は本体が再起動した証拠ではない。
- OSがプロセスを起動しなかった場合、アプリ内でその失敗を受信する通知はない。
  その場合はアプリからログを書けず、Windows側の診断が必要。
