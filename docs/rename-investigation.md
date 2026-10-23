# 名前変更のエラーとOneDrive待機の調査（2026-10-23）

## 確認できた原因と、未確定の点

修正前のビルドで専用ファイルを `FileShare.Read` で開いてから名前変更すると、「移動する対象を保護できませんでした。」を再現した。`CopyDeletionLease.OpenForRename` がDELETEアクセス付きのハンドル取得に失敗し、Win32例外を移動用のIOExceptionで包む。`RenameItemWithHistoryAsync` がその外側のMessageをそのまま返し、名前変更画面が表示していた。

ファイルを開いていること自体が失敗条件ではない。共有違反を返すハンドルでは失敗し、`FileShare.Delete` を許可したハンドルでは成功することを実ファイルで確認した。実行ログの内部例外は `Win32Exception (32)` であり、推測による「使用中」判定ではない。

F2、右クリック、インライン編集はページの名前変更開始・確定処理から同じ履歴付きサービスを使う。確定経路とCellEditEnding経路の両方に同じ結果・エラーを適用した。

名前変更のWin32 I/Oは修正前から `BackgroundFileWork` のワーカーで実行されていた。しかし完了後、UI側の `UpdateRenamedItem` が `FullPath` を変更するとサイズのキャッシュが消え、WPFのサイズ再バインドから `FileInfo.Length` を同期実行していた。これはOneDriveやネットワークのメタデータ待ちでUIを停止し得る経路である。またコマンドバーの `ren` には、最初のawaitより前にファイル識別・親パス取得を行う経路があった。

今回の専用OneDriveファイルでは報告されたフリーズを再現していない。このため、上記のUI同期I/Oを確認・除去したことと、利用者環境のフリーズ原因を停止時スタックで確定したことは区別する。後者は未完了であり、停止時のUI／ワーカースタックは取得していない。

## 修正

- 名前変更後のサイズ取得をワーカーで行い、名前・パス・拡張子・サイズを通知前にまとめてモデルへ反映する。同じファイルの既存メタデータを維持し、UI再バインドによる同期再取得を避ける。親フォルダーの名前変更による子項目のパス更新にも適用する。
- メタデータ取得が失敗しても、成功した名前変更を失敗としない。サイズは最後に取得できた値を維持し、次の一覧取得で更新する。
- コマンドバーのファイル識別・親検証も追跡付きワーカーに移す。
- ファイルの存在確認に `Exists` だけを使って権限エラーを「存在しない」と誤認しない。属性取得・必須の識別取得では実際の例外を保持する。
- 例外の内部にあるWin32コード、HRESULTのFACILITY_WIN32、例外型を用いて名前変更の説明を決める。移動・コピーの内部エラーテキストは一括置換しない。
- タグ更新はネイティブ成功後の別段階として扱う。タグDBの失敗は既存アプリログへ記録し、実際に成功した名前変更の結果やUndo履歴を失わせない。Undo／Redoにも同じ扱いを適用する。
- コマンド経路も名前変更中の一覧自動更新を保留する。既存の500msスロットリングと編集終了後の再取得を利用する。

| 原因コード等 | 表示する内容 |
| --- | --- |
| 32 / 33 | 使用中のため名前を変更できない。使用しているアプリを閉じて再試行する案内 |
| 5 / UnauthorizedAccessException | 名前変更の権限がない |
| 80 / 183 | 同じ名前のファイルまたはフォルダーが存在する |
| 2 / 3 / FileNotFoundException / DirectoryNotFoundException | 対象が見つからない |
| 206 / PathTooLongException | パスまたは名前が長すぎる |
| 不明なIOException等 | 「名前を変更できませんでした。」（原因を断定しない） |

これらの表示は既存の8言語のreswリソースで管理する。内部例外の詳細は `%LOCALAPPDATA%/FastExplorer/logs` の既存Loggerへ保存する。

## Windows待機・COM・ロックの確認

[MicrosoftのCF_CALLBACK_TYPE仕様](https://learn.microsoft.com/en-us/windows/win32/api/cfapi/ne-cfapi-cf_callback_type)では、NOTIFY_RENAMEで名前変更元のアプリが同期プロバイダーの応答を待つことが示されている。Fast Explorerは同期プロバイダーではないため、ACK_RENAMEを自前で返したり、待機の打ち切りをキャンセル扱いしたりしない。

実行している名前変更は、同一対象を開いたハンドルに対する `SetFileInformationByHandle(FileRenameInfo)` であり、IFileOperationやShell COMではない。ファイルの識別、属性取得、名前変更はCOMを必要としないワーカーで処理する。シェルのアイコン／同期状態取得用STA、Undo／RedoのSTAは既存の構成を維持する。COMオブジェクトを単純にTask.Runへ渡す変更はしていない。

名前変更用ハンドルは属性・DELETEアクセスだけを要求する。ファイル内容、名前付きストリーム、内容ハッシュを取得せず、オンライン専用ファイルを名前変更のためにダウンロードする処理は追加しない。元の実体の識別・親検証・既存保存先の保護も維持する。

PendingRenamesのロックは集合への登録と除去のみ。I/O中に保持しない。Undoサービスも予約と完了の短いロックのみで、I/O中は保持しない。UIはTaskをawaitし、名前変更経路でTask.Wait／Resultによる同期待機を追加していない。フォルダー監視の一時停止／再開に既存のDispatcher呼び出しはあるが、UIがワーカーを同期的に待つ構造にはしていない。

FileSystemWatcherの通知はタグ更新をワーカーへ渡し、一覧更新を既存タイマーへ集約する。UIへの名前変更結果反映自体はファイルを書き換えない。既存のファイル操作通知、履歴、別タブのパス追従も回帰テスト対象とした。

## 計測

EventSource名は `FastExplorer-Rename`。操作ID、段階、begin/end、経過ms、スレッドID、Apartmentを記録する。通常は購読されるまでETW/EventPipeへの出力を行わない。段階名は次のとおり。

- `history.capture`、`identity.capture`
- `rename.core`、`native.open.rename-handle`
- `native.rename.provider-ack`
- `tags.after-rename`、`metadata.after-rename`
- `ui.reconcile`、`operation`

`native.rename.provider-ack` はネイティブ名前変更呼び出し全体の区間名であり、CF_CALLBACKが実際に呼ばれたことを検出するイベントではない。その区間にプロバイダー応答待ちが含まれる可能性を表す。beginだけで止まる段階、経過時間、UI／ワーカーのスタックを合わせると、Windows内部待機とアプリ側待機を区別できる。段階イベントだけでデッドロックと断定しない。

自動テストではEventListenerで段階を計測し、ネイティブ処理の直前とメタデータ取得の直前をそれぞれ止めてDispatcherの入力処理が進むことを確認する。未完了操作は成功・キャンセルと扱わず、ゲート解放後の結果だけを採用する。テスト出力はリポジトリの `logs/` に保存する。

## OneDriveで実施した操作

専用フォルダー `OneDrive/FastExplorer-Rename-Verification-67d53ab3bf5245bb985257c99ae20c02` に69バイトの生成テキストのみを作成した。名前変更、内容保持、実際のパス、Undo／Redoを確認し、検証用に残した。既存ユーザーファイルは操作していない。

新規ローカルファイルの試験と、同じ生成ファイルの再試験はそれぞれ5チェック成功。OneDrive内のネイティブ名前変更区間は1〜2ms、履歴付き操作全体は40〜45msだった。名前変更はMTAワーカー、Undo／Redoのネイティブ操作はSTAワーカーで実行された。

PowerShellの取得では生成ファイルにArchiveとReparsePointが付いたことを確認した。再試験のFile.GetAttributesはArchiveを返した。再試験はOffline／Recall属性があれば中止するようにし、内容の読み取り対象は今回生成したローカルファイルだけに限定した。これらをCF_CALLBACKの呼び出し確認や同期処理中の再現とみなしてはいけない。

## 通常起動アプリでの実GUI検証

デスクトップのロック解除後、通常出力先へ最新版をビルドし直し、2026-10-23夜に実マウス・キーボード入力で確認した。ビルドは警告0・エラー0（`logs/gui-final-build-retry-20261023-231625-174912d6.log`）。

- ローカル専用ファイルをF2で日本語名へ変更し、Ctrl+Z／Ctrl+Yで元の名前と変更後の名前へ戻ることを確認した。表示名と実ファイル名、61バイトの生成内容が一致した。
- 別の専用ファイルをDelete共有なしで開き、右クリックの「名前の変更」から確定した。ダイアログは「ファイルまたはフォルダーが使用中のため、名前を変更できませんでした。使用しているアプリを閉じてから、もう一度お試しください。」と表示された。元の名前・72バイトの内容は保持され、画面も元の名前に戻った。ハンドル解放後、F2で再試行すると成功した。
- OneDriveの上記専用ファイル（緑のチェック表示）をF2で `GUI確認後 テスト.txt` に変更した。Ctrl+Z／Ctrl+Yとその後の選択操作を受け付け、一覧と実ファイル名、69バイトの生成内容が一致した。Redo直後に同期中アイコン、その後に緑のチェックを観察した。ただし、これは長時間のプロバイダー待機を再現した試験ではない。
- 分割表示の左右それぞれで、ファイル選択中に☆を押しても、そのペインの現在のフォルダーが登録されることを保存データで確認した。左右のツールチップ「現在のフォルダーをお気に入りに追加」も目視確認した。

フリーズや一覧の無限更新は今回の操作では観察しなかった。長時間待機中のUI応答性は前述のゲート付き自動テストで確認しており、実OneDriveで同じ遅延条件を確認したという意味ではない。検証後、追加した2件のお気に入り、表示セッション、常駐設定は検証前のバックアップへ復元し、ファイル内容のハッシュ一致を確認した。生成した検証ファイルは専用フォルダー内に残した。

## 実施できていない検証

- Windowsエクスプローラーとの実操作比較。
- オンライン専用ファイル、プロバイダー応答を実際に遅延させた同期処理中の操作。専用ファイルをオンライン専用化する操作は実施していない。
- 実UNC共有での名前変更、実ACLを変更してのアクセス拒否再現。エラーコードの判定は注入例外で検証する。
- 利用者が報告したフリーズそのものの再現と停止時スタック採取。

名前変更にIFileOperationを導入する変更、共有モードを緩めて使用中の保護を回避する変更、進行中操作をタイムアウトで打ち切る変更は行っていない。

## 回帰テストとビルド

| テスト | 結果 |
| --- | --- |
| FileIoResponsivenessRegression | 15項目・125チェック、失敗0 |
| FileOperationsRegression | 1,307チェック成功 |
| CommandBarRegression | Light／Darkの785チェック成功 |
| TabDisplayRegression --pane-shortcuts-only | 60チェック成功 |
| OneDrive新規生成ファイル／生成済みファイルの再試験 | それぞれ5チェック成功 |

ネイティブ操作を制限するサンドボックス内の初回試験は名前変更に失敗したため、専用データを使う通常のWindows権限で上記を確認した。ユーザー設定の内容と更新日時は回帰テストで保護している。

アプリとFileIo／FileOperations／CommandBarのビルドは警告0・エラー0。TabDisplayのビルドはエラー0、NuGet脆弱性情報へ接続できないNU1900警告1件。当初、検証用の出力は `logs/rename-validation/` と `logs/rename-tab/` に分けた。その後、通常起動アプリを終了して通常出力先もビルドし直し、新しく起動した最新版で上記のGUI検証を行った。

## 変更ファイル

- Models: `FileSystemItem.cs`、`RenameOperation.cs`
- Services: `CommandBarService.cs`、`CopyDeletionLease.cs`、`FileIdentity.cs`、`FileSystemService.cs`、`FileSystemService.Rename.cs`、`RenameDiagnostics.cs`（新規）、`RenameErrors.cs`（新規）
- ViewModels/Pages: `ExplorerViewModel.cs`
- Views/Pages: `ExplorerPage.xaml.cs`
- Strings: ja-JP／en-US／de-DE／es-ES／fr-FR／hi-IN／ko-KR／zh-Hansの `Resources.resw`
- Tests/FileIoResponsivenessRegression: `Program.cs`、`AsyncRenameChecks.cs`、`RenameSafetyChecks.cs`（新規）、`README.md`
- 本調査記録
