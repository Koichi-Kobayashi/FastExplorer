# OneDrive 状態列 実装・検証報告

作業日: 2026-10-17。開発対象 v1.8.5。作業開始時は main / ac0a425、未コミット変更なし。既存バージョン設定 1.8.4 は変更していません。コミット・Push は行っていません。

## 実装した動作

Single / Split の詳細表示に、名前の直後を初期位置とする `CloudStatus` 列を追加しました。初期幅 56 DIP、最小幅 40 DIP、中央寄せ、読み取り専用、ソート無効です。既存のフォルダー優先ソートには変更を加えていません。

各タブの現在パスが検出済み OneDrive ルート自身またはその配下であり、かつユーザーの列表示設定が有効な場合に表示します。左右のペインは別の `CloudStatusSession` を持ちます。ホーム、ごみ箱、仮想パス、UNC、通常フォルダー、OneDrive 未導入時は対象外です。

## 状態取得 API と判定

既存 `StaDispatcherWorker` 上で `IShellItem2::GetProperty` を呼びます。キーは `System.StorageProviderState`、FMTID `{E77E90DF-6271-4F5B-834F-2DD1F245DDA4}` / PID 3、値は `VT_UI4` です。PROPVARIANT を初期化し `PropVariantClear`、Shell COM 参照を `Marshal.Release` で解放します。FAST Property Store には依存しません。

通常 PowerShell の追加実測 JSON を確認しました。GetProperty / GetDetailsEx とも 18 回中、状態 1 が 12 回、2 が 3 回、9 が 3 回でした。aws は 2、Microsoft File Share・moi・アプリ・図1.png は 1、desktop.ini は 9。FAST は全 18 回で空でした。GetProperty の中央値相当は約 3.49 ms、最大約 4.41 ms、GetDetailsEx は約 3.21 ms、最大約 38.87 ms。PIDL や親フォルダーの管理を追加せずに済む GetProperty を採用しました。この値は既存の追加実測 JSON の集計で、今回の UI 性能測定とは別です。

| 元値 | 扱い | 表示の意味 |
|---|---|---|
| 0 NONE | 成功・状態なし | 空欄。同期済みとは判定しない |
| 1 SPARSE | オンライン専用 | 雲 |
| 2 IN_SYNC | ローカルで利用可能 | 緑の輪郭チェック |
| 3 PINNED | 常にこのデバイスに保持 | 緑の塗りつぶしチェック |
| 4 PENDING_UPLOAD | アップロード待ち | 待機 |
| 5 PENDING_DOWNLOAD | ダウンロード待ち | 待機 |
| 6 TRANSFERRING | 同期中 | 同期 |
| 7 ERROR | 同期エラー | エラー |
| 8 WARNING | 警告 | 警告 |
| 9 EXCLUDED | 同期対象外 | 対象外 |
| 10 PENDING_UNSPECIFIED | 同期待ち | 待機 |
| VT_EMPTY / VT_NULL | 未提供 | 中立の「?」・状態不明 Tooltip |
| 未知値・想定外の型・情報矛盾 | 不明 | 中立の「?」 |
| API 失敗 | 取得不可 | 中立の「?」・状態取得不可 Tooltip |

ビットフラグとして合成しません。取得結果には元値、型、取得元、Outcome、HRESULT、日時、パス、反映時のタブ世代、補助情報を保持します。取得エラーと OneDrive の同期エラーは別です。モデルに翻訳文字列は保存しません。

### Cloud Files API の範囲

Shell が既知の状態を返した場合はその値を使用し、追加の CFAPI 呼び出しは行いません。それ以外では `FindFirstFileW` の属性・reparse tag、`CfGetPlaceholderStateFromAttributeTag`、必要時に `CfGetPlaceholderInfo(STANDARD)` の PinState / InSyncState / OnDiskDataSize を診断用の事実として保持します。

ハンドルは READ_ATTRIBUTES、共有 Read/Write/Delete、OPEN_EXISTING、BACKUP_SEMANTICS / OPEN_REPARSE_POINT / OPEN_NO_RECALL で開きます。内容の Read、Hydrate、Pin/Unpin、設定変更はありません。PARTIAL、NOT_IN_SYNC、PINNED、FilePlaceholderStatus から状態アイコンを推測しません。未知状態を CFAPI の事実で正常へ格上げしません。`CfGetSyncRootInfoByPath` は今回のルート判定には不要で、実装していません。

OneDrive 独自 API・非公開 API は不要です。Explorer の実際の列に使われていた `System.StorageProviderUIStatus` PID 2 / VT_BLOB は独自解析していません。Explorer と完全に同一の複合表示になる保証はありません。

## アイコン

状態値を `PSGetImageReferenceForValue` に渡し、Windows が返した画像参照を `PathParseIconLocationW` で解釈し、`SHDefExtractIconW` で必要ピクセル数の HICON を取得します。WPF BitmapSource に変換して Freeze し、HICON は finally で DestroyIcon します。DLL 名やリソース番号の固定、Windows 画像の同梱はありません。

画像参照を状態・テーマ別、画像を実際の参照文字列・ピクセル数・DPI・テーマ別に共有キャッシュします。上限は画像参照 64、画像 128、期限 60 秒。取得失敗時は小さな WPF ベクター描画で意味を表現します。未知状態にはチェックを使いません。正常状態の代替画像も OS から取得する前提にせず描画でき、OneDrive 未導入環境でも落ちません。

16 DIP を基準とし、既存の密度・Ctrl+ホイール倍率と行高からサイズを制限します。DPI / サイズ / テーマの変更時は画像を再評価します。状態アイコンのための行高変更はありません。

## ルート検出、タブ、列設定

既存 `OneDriveFolders.GetFolders`（環境変数・レジストリ、Personal / Business・複数アカウント）の結果を `OneDriveRoots` の共有非同期タスクで取得します。ナビゲーションも同じ結果を再利用します。DataGrid に独立した OneDrive 判定は作っていません。

フルパス正規化、大文字小文字の無視、ルート一致または末尾区切りを含む配下判定を行います。OneDriveBackup は対象にしません。ルート検出結果はプロセス寿命のキャッシュなので、起動中にアカウント登録が変わった場合はアプリ再起動が必要です。ジャンクションの実体解決や大文字小文字を区別する特殊ディレクトリの個別対応は今回の対象外です。

`ExplorerViewModel.CloudStatus` が各タブのパス・有効性・世代・キャンセルを管理します。既存タブ表示ライフサイクルからアクティブ状態を連携し、終了時は Dispose します。Top / Side、Single / Split とも同じページ・VM を使います。

既存 `DetailsColumnBehavior` の「ユーザー設定 AND パスの表示条件」を再利用します。表示・幅・順序は従来の保存処理の対象です。旧設定に CloudStatus がなければ名前の次に挿入し、既存列同士の順序・幅・表示を保持して DisplayIndex を連番化します。保存済み CloudStatus の位置・非表示設定も尊重します。設定ファイルの初期化は行っていません。

## 非同期、キャッシュ、更新

一覧列挙で全項目の状態を取得せず、実体化した可視セルの交差判定から要求します。Viewport ごとに LayoutUpdated を集約し、UI Dispatcher の Background 優先度で要求開始、Shell COM は専用 STA で実行します。同一パス要求を共有し、キュー 128、状態キャッシュ 2,048 件に制限します。画像取得も共有 STA と有界キャッシュを使います。

TTL は安定状態 30 秒、同期中・待機 2 秒、未提供・失敗等 5 秒です。TTL は次の要求時に評価し、常時ポーリングはしません。表示したまま通知がない状態は期限だけで自動更新しません。スクロール再入場・手動更新・変更通知で再取得します。

行再利用、項目のリネーム、パス変更、タブ非表示・終了、F5 で要求をキャンセルし、パス・項目参照・タブ世代・セル改訂・キャッシュ世代で古い反映を拒否します。待機には 10 秒の上限を設けます。ただし実行済みの同期 Shell COM 呼び出し自体は安全に中断できません。遅い Shell 拡張が専用 STA を占有する可能性は残ります。UI スレッドは待ちません。

既存 FileSystemWatcher の Changed / Renamed と既存のフォルダー更新経路に連携します。加えて有効なクラウドタブがある間だけ、参照カウント付きのメッセージ専用ウィンドウで `SHChangeNotifyRegister` を登録します。NewDelivery の PIDL を Lock / Unlock 内でパスに変換し、対象パスまたはフォルダーのキャッシュを失効して表示セルだけ再評価します。登録できなくても FSW / F5 は継続します。CFAPI のプロバイダー用コールバック登録や常時タイマーは追加していません。

F5 はフォルダーのキャッシュを失効し、世代を更新して可視行を再取得します。AppContainer で未提供となった場合の 30 秒バックオフも明示的更新で解除します。バックオフ中は「API を呼ばなかった結果」として記録し、架空の HRESULT / VARIANT 型を記録しません。

## 多言語

ja-JP、en-US、de-DE、es-ES、fr-FR、hi-IN、ko-KR、zh-Hans の既存 RESW に列名と状態 Tooltip 計 14 キーを追加しました。Tooltip は表示時の言語設定を参照し、言語変更イベントで再評価します。

## 検証結果と実機制約

状態回帰テスト: **337 checks / 0 failures**。0～10、空値と NONE の区別、未知値・失敗・矛盾、複数ルート、境界、設定移行・保存、STA、共有キャッシュ・TTL、10,000 要求の上限制御、キャンセル、行再利用・リネーム・F5・非表示タブ・終了・古い結果の拒否を検証しました。各状態の本番セル描画・Tooltip・言語変更、密度相当サイズ、100 / 125 / 150% 相当ピクセル、Light / Dark も検証しました。

公開 Windows API から状態 1 / 2 / 3 / 4 / 5 / 6 / 7 / 8 / 10 の画像参照と Freeze 済み画像を取得しました。HICON を 150 回生成・破棄するハンドル増加試験も通りました。Shell UPDATEITEM 通知が対象キャッシュに到達することを、作業フォルダー内のテスト用ファイルで確認しました。これは OneDrive プロバイダーが全種類の状態変化で必ず通知する保証ではありません。

既存 ShellOverlayRegression: **70 assertions / 0 failures**。最初の実行では既定 TEMP 内のテストファイルのリネームがアクセス拒否となりました。プロセスの TEMP / TMP を作業フォルダー内に変更した再実行で全件成功し、元の環境変数は復元しました。Shell オーバーレイの本体実装は変更していません。

実ページでの列設定・状態列統合テスト: **495 checks 成功**。Single / Split、Top / Side、左右で異なるパス、ユーザー非表示、類似パスと子パスへの移動を Light / Dark で確認しました。最終再実行の一度目はテスト用設定ファイルの原子置換がアクセス拒否になりましたが、コード変更なしの再実行で成功しました。表示密度の既存回帰テストも **315 checks 成功**（20 / 24 / 30 DIP の単純行高）。

タブ操作の既存回帰テスト: **4,805 checks 成功**。Light / Dark のコマンド・フォーカス・ダブルクリック移動、左右ペイン・グループ間のタブ移動、終了・復元、設定同期を確認しました。当初は既存テストがタブ表示設定を旧配置の AppearanceSettingsPage で探して停止したため、現在の FileListSettingsPage を参照するようテストだけを修正して再実行しました。実ユーザー設定の内容・更新日時が変わっていないこともテスト末尾で検証しています。

ビルド: アプリ・追加テストをビルドできました。CloudStatusRegression は NuGet 脆弱性メタデータ取得不能の NU1900 が 1 件、コンパイルエラー 0。TabDisplayRegression は警告・エラー 0。制限環境でコンパイラーサーバーの名前付きパイプに接続できない場合があり、`-m:1 -nr:false -p:UseSharedCompilation=false` の再実行で成功しました。監査設定の無効化はしていません。

### 性能（今回のハーネスの測定値）

| 項目数 | 初回表示 ms | 可視状態取得完了 ms（開始から） | F5 ms | スクロール ms | 実体化行 | Shell 読み取り要求合計 | managed memory 増分 |
|---|---:|---:|---:|---:|---:|---:|---:|
| 100 | 377.33 | 381.67 | 59.61 | 93.66 | 14 | 38 | 4,255,496 B |
| 1,000 | 341.49 | 342.25 | 46.90 | 93.21 | 14 | 38 | 4,005,040 B |
| 10,000 | 342.50 | 343.15 | 47.28 | 79.20 | 14 | 38 | 3,968,560 B |

項目生成後から計測する、独立 DataGrid の測定です。本番読み取り処理を存在しないローカルのテストパスに対して呼び、取得失敗時でも可視行のみに要求を制限できることを確認しています。38 回は初回・F5・スクロールの合計。失効と異なるパスへの移動なので、この測定のキャッシュヒットは全ケース 0 です。共有要求・キャッシュヒットは別の回帰テストで検証しました。

実際の OneDrive 成功時の 100 / 1,000 / 10,000 件性能、実フォルダーの列挙込み時間、UI 最長停止時間、実際のタブ切り替え時性能、物理モニター間の DPI 移動は未測定です。上表をこれらの実測値として扱わないでください。

### AppContainer / 通常起動 / MSIX

追加実測 JSON の通常 PowerShell は TokenIsAppContainer = 0 で State 1 / 2 / 9 と CFAPI に成功しました。一方、この作業環境から起動した検証プロセスは IsAppContainer = true で、実 OneDrive の State は VT_EMPTY でした。本番読み取り処理でも未知として処理し、正常アイコンに変換しないことを確認しています。

通常 exe の manifest は asInvoker です。MSIX ソースは runFullTrust、生成済み Debug manifest は EntryPoint Windows.FullTrustApplication でした。[Microsoft の資料](https://learn.microsoft.com/en-us/windows/msix/msix-container)でも WPF デスクトップアプリの既定は medium IL / full trust とされ、MSIX という理由だけで AppContainer とは判断しません。ただし manifest は実際の実行トークンの測定ではありません。

**変更後の Fast Explorer 本体を通常デスクトップから起動したときのトークン・実 OneDrive の状態列表示、およびインストール済み MSIX での実行は未検証です。** パッケージの新規作成・インストール、既存ユーザー設定の変更は行っていません。実際の OneDrive 状態 1 / 2 の Explorer 比較は既存調査の確認済みデータであり、今回の新 UI を通常トークンで並べた比較ではありません。状態 3～10 は公開仕様とモックによる実装で、既存実測の 9 を除いて実ファイルからの取得は未確認、3～10 の Explorer との表示一致も未確認です。

## 変更ファイル

新規:

- `FastExplorer/Models/CloudStatusResult.cs`
- `FastExplorer/Services/OneDriveRoots.cs`
- `FastExplorer/Services/CloudStatusNative.cs`
- `FastExplorer/Services/CloudStatusCache.cs`
- `FastExplorer/Services/CloudStatusSession.cs`
- `FastExplorer/Services/CloudStatusImages.cs`
- `FastExplorer/Services/CloudShellNotifications.cs`
- `FastExplorer/Controls/CloudStatusImage.cs`
- `FastExplorer/ViewModels/Pages/ExplorerViewModel.CloudStatus.cs`
- `Tests/CloudStatusRegression/CloudStatusRegression.csproj`
- `Tests/CloudStatusRegression/Program.cs`
- `Tests/CloudStatusRegression/README.md`
- `Tests/TabDisplayRegression/CloudStatusChecks.cs`
- 本報告書

既存変更:

- `FastExplorer/AssemblyInfo.cs`: テストアセンブリへの内部アクセス
- `FastExplorer/Models/DetailsColumnSetting.cs`: 既定列・旧設定移行
- `FastExplorer/Models/FileSystemItem.cs`: 状態結果の通知、パス変更・更新でクリア
- `FastExplorer/ViewModels/Pages/ExplorerViewModel.cs`: パス・F5・FSW・終了の連携
- `FastExplorer/ViewModels/Pages/ExplorerViewModel.TabActivity.cs`: アクティブタブ連携
- `FastExplorer/ViewModels/Pages/ExplorerViewModel.Density.cs`: アイコンサイズ
- `FastExplorer/ViewModels/Windows/MainWindowViewModel.cs`: ルート検出共有
- `FastExplorer/Views/Pages/ExplorerPage.xaml`: Single / Split の列
- `FastExplorer/Strings/{ja-JP,en-US,de-DE,es-ES,fr-FR,hi-IN,ko-KR,zh-Hans}/Resources.resw`: 8 ファイル
- `Tests/TabDisplayRegression/DetailsColumnChecks.cs`: 列数の固定値を既定定義から取得
- `Tests/TabDisplayRegression/Program.cs`: 状態列の統合テスト実行、既存タブ操作テストの設定ページ参照を現在の FileListSettingsPage に整合（製品側の設定ページは変更なし）

## 残る確認事項

通常ユーザーのデスクトップで変更後アプリの状態 1 / 2 と Explorer を比較し、実行トークンを併せて確認することが次の実機検証です。取得プローブの実行方法は `Tests/CloudStatusRegression/README.md` に記載しています。同期状態の変更は不要です。

他プロバイダーには取得関数・結果モデル・ルート判定を拡張できますが、今回の表示対象は OneDrive に限定しています。Google Drive / Dropbox の登録や特性は検証していません。全クラウドプロバイダーへの対応済みとはしていません。
