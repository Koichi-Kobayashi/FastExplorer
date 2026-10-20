# ファイル操作と状態表示の不具合修正（2026-10-20）

開始ブランチ: main。開始HEAD: 2d5e2dcddff21f5026880ee1382c8ca648ed2d14。開始時の未コミット変更なし。
既存ユーザーファイル・残存一時ファイルは操作していません。専用の一時テストデータのみ使用し、SMB実機は未検証です。
修正済みのダブルクリック名前変更とSideタグ表示は変更対象外です。バージョン変更・Pushは行いません。

## P0: 上書き時の元ファイル名消失

原因: FilePublicationは既存ファイルを.fastexplorer-replaced-*.tmpへ移す処理をロールバック用try/catchの外で実行していました。
SMB側で移動が成立しても応答が失われて例外となると、復元に進みません。復元も同じハンドルの再利用に依存し、切断後のハンドルでは失敗します。
復元失敗の例外に含まれる退避先は、上位サービスがboolの失敗結果へ変換するとユーザーへ伝わりませんでした。
実際のSMB障害のスタックは取得しておらず、成立後の応答消失を専用ファイルの障害注入で再現しました。

修正:
- FilePublication.cs: 一時退避自体をtry/catch内へ移し、移動前後の同一性を確認して復元します。同じハンドルで復元できない場合は解放後に退避ファイルを同一性検証付きで開き直します。競合する新規保存は上書きせず、復元不能時は退避ファイルを保持します。保存先の存在を確認できない場合は成功にしません。
- FileRecoveryRequiredException.cs: 保存先・退避先・原因を既存のアプリケーションログへ記録し、UIへ復旧通知を送ります。bool結果への変換で復旧情報を失わないため、復旧が必要な箇所で通知します。
- SmbPublicationRecoveryChecks.cs / Program.cs: 退避前拒否、退避成立後の応答消失、復元ハンドル切断、他アプリの保存との競合、キャンセル、追加ストリーム保全の障害注入を追加しました。

検証:
- Debugビルド: 成功、警告0・エラー0。既存の復元済みパッケージの不一致をdotnet restoreで解消（ソースのパッケージバージョン変更なし）。
- --smb-publication-only: 66項目成功。
- FileOperationsRegression全体: 1,130項目成功（上書き、競合、コピー・移動・削除、Undo/Redo、名前変更、一覧更新等）。
- サンドボックス内ではWin32ハンドル経由の名前変更が拒否されるため、テスト専用データに対するネイティブ操作を許可した環境で実施しました。
- ログ: logs/smb-recovery-build-20261020-195453-f2c4d060.log、logs/smb-recovery-tests-20261020-195526-51399e9e.log、logs/p0-file-operations-suite-20261020-195538-4a697e1e.log。

未検証: 実際のSMB切断・遅延・アクセス制御、復旧通知の手動UI操作。OSによるプロセス強制終了・電源断からの自動復旧は今回の保証対象ではありません。復旧が必要な場合も既存の退避データを自動削除しません。

## P1: SMB上の名前変更によるUI停止

原因: ExplorerPageのList／DataGrid編集確定とExplorerViewModelの名前変更コマンドが、UIスレッド上でExists・履歴の識別情報取得・FileSystemService.RenameItemを同期実行していました。下流にはネイティブの移動とタグDB更新も含まれます。サービスが例外をboolに変換するため、UIでは失敗理由も分かりませんでした。

修正:
- FileSystemService.cs / FileSystemService.Rename.cs: 名前変更の事前確認、履歴取得、ネイティブ操作、タグ更新をBackgroundFileWorkで追跡するワーカーに集約しました。同じ元パスへの要求を重複実行せず、結果・履歴・エラーを返します。既存の同期APIは互換性を維持します。
- ExplorerPage.xaml.cs: 編集確定時に非同期APIをawaitし、UI上の同期Existsを撤去しました。処理中の再編集を抑止し、エディターを閉じても実行中操作の追跡を失わないようにしました。編集開始・ダブルクリックの既存ハンドラーは変更していません。
- ExplorerViewModel.cs: 名前変更コマンドも同じAPIを使い、成功後に該当行を更新します。
- Tests/FileIoResponsivenessRegression/AsyncRenameChecks.cs / Program.cs: 遅延I/O中のDispatcher入力処理、同一項目の重複要求、ファイル／フォルダー、失敗理由・元データ保全、Undo/Redoを検証します。

検証: Debugビルド成功（警告0・エラー0）。UI応答性は12監査・64項目成功。既存のF2／ダブルクリック／編集確定回帰テスト183項目成功。FileOperationsRegression全体1,130項目成功（logs/rename-file-operations-suite-20261020-200438-a0c21eae.log）。
ログ: logs/rename-final-build-20261020-200058-6fabe961.log、logs/rename-responsiveness-tests-20261020-200152-13352a24.log、logs/rename-doubleclick-regression-20261020-200421-44d6eee4.log。

未検証: 実際のSMBフリーズ時のスレッドスタック、実共有上での名前変更・切断。遅い同期I/Oを試験用サービスで停止して、UIが入力に応答することを確認しました。進行中のSMBシステムコールをタイムアウトだけで成功・キャンセル扱いにはせず、実終了を待ちます。
