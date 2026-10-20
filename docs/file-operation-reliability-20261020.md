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

## P1: コピー後・削除後の一覧未更新（共通原因の修正）

共通原因: 貼り付けと削除のコマンドには、FileSystemWatcherが一覧を更新する前提で、明示的な操作結果反映をしない経路がありました。Watcherがない・通知を取りこぼした場合、自分で行った操作も一覧へ反映されません。したがって不具合3・4は重複実装せず、1つの論理的コミットで対応します。

修正:
- FileOperationChanges.cs: 操作完了を、弱参照で登録した各ExplorerViewModelへ通知します。同一フォルダーを表示する左右ペイン・別タブ・非表示タブを区別せず反映対象にし、CloudStatusCacheとShellOverlayCacheも対象パスで失効させます。
- ExplorerViewModel.OperationChanges.cs / ExplorerViewModel.cs: 通知を短時間でまとめ、変更パスのメタデータ・タグだけをワーカーで再確認します。既存の差分パブリッシャーで行・選択・ソート・フィルターを保持します。編集・ナビゲーション中は待機し、パス／世代の不一致・キャンセルで古い結果を捨てます。アクセス不能と存在しない状態を区別し、読み取り失敗で行を誤削除せず再試行します。
- FileTransfer.cs / FilePublication.cs: 新規ファイル・上書き・フォルダーコピー・移動の完了と失敗後の実状態を通知します。部分的なフォルダー統合では、完了した子の結果が個別に反映されます。
- CopyDeletionLease.cs / FileSystemService.cs: ネイティブの削除はハンドル解放後、ごみ箱操作は処理終了後に通知します。
- CopyOperation.cs / DeleteOperation.cs / RecycleBinService.cs: コピーのUndo/Redo、ごみ箱からの復元、再削除でも同じ通知を使います。
- OperationChangeChecks.cs / FileIoResponsivenessRegression/Program.cs: Watcherを停止した複数ViewModelで、貼り付け、ファイル・フォルダーコピー、上書き、部分成功、削除失敗、完全削除、コピーUndo/Redo、ごみ箱Undo、操作後の移動、フィルター・行オブジェクト・選択・差分タグ読み込みを検証します。

検証: Debugビルド成功（警告0・エラー0）。UI応答性・明示結果反映の13監査・80項目成功。FileOperationsRegression全体1,130項目成功。実WPFページのタグ通知・Top/Side・Single/Split回帰385項目、既存編集操作183項目、列設定・フォルダー別列幅保存556項目も成功しました（logs/operation-results-tags-20261020-201747-1d183daa.log、logs/operation-results-editor-20261020-201831-0f38801c.log、logs/operation-results-columns-20261020-201848-f4b5be12.log）。
ログ: logs/operation-results-final-build-20261020-201417-c9c5cea4.log、logs/operation-results-final-tests-20261020-201539-0a6f230c.log、logs/operation-results-file-suite-20261020-201548-7d9c56cd.log。

未検証: 実SMB／実OneDrive上での操作、Windows Shellの本物のごみ箱を用いた手動Undo。復元の自動テストでは、専用一時ファイルとShellの試験用実装を使い、実際にファイルを元の場所へ戻しています。

## P2: OneDrive状態アイコンの下側優先

原因: CloudStatusCacheはFIFOでしたが、CloudStatusImage.ViewportはHashSetの登録順に可視セルを走査して要求していました。WPFのセル生成・再利用が下側から行われると、その順序が取得キューに入り、上側の行が後回しになります。またRect.IntersectsWithは画面境界に接して面積が0の行も交差と判定するため、スクロール後に画面外の境界行も取得されていました。

修正: CloudStatusImage.csで、画面外セルの要求を先に取り消し、正の交差面積を持つ可視セルだけを、座標の上→下（同じ高さでは左→右）で登録します。全行の完了を順番待ちさせるawaitや新しい直列化は追加せず、既存のFIFOキャッシュ、STA処理、画像取得、共有バッジの描画を維持します。

追加テスト: ViewportOrderChecks.cs / CloudStatusRegression/Program.cs。逆順に登録したセルの要求順、遅いAPI中のUI応答、10回の高速スクロール、不要要求の取り消し、重複照会・キュー上限を検証します。

再現結果: 修正前は最初の取得がrow0ではなく最下段のrow5になり、スクロール後も可視行7〜11に加えて画面外の行6を取得しました。追加テストは2件失敗。修正後は7項目成功。これらは模擬OneDriveセッションと実WPFレイアウトを用いた再現であり、実OneDriveの状態変化を観察したものではありません。

検証: Debugビルド成功（警告0・エラー0）。CloudStatusRegression全体559項目成功、失敗0。共有バッジ、公開UIStatus、画像リソース、Shell通知、キャッシュ共有・失効、キャンセル、F5、非表示タブ、行再利用、100／1,000／10,000行の仮想化を含みます。
ログ: logs/cloud-order-baseline-test-20261020-202331-5599c0d2.log、logs/cloud-order-fixed-build-20261020-202358-382e9d28.log、logs/cloud-order-fixed-test-20261020-202445-8f65a097.log、logs/cloud-status-full-tests-20261020-202528-a7e9c381.log。

未検証: 実OneDriveアカウントでの同期・共有状態の変化、実SMB、MSIX／Releaseパッケージ、全回帰プロジェクト一括実行。
以前の作業で判明したTabDisplayRegression全体のネットワーク画像テスト（ImageとShellIconImageの型不一致）は今回の対象外で未修正です。今回の実行は上記の対象別回帰テストです。
