# 15スロットに依存しないShellオーバーレイ

実施日：2026-10-19。

## 既存実装の調査と変更範囲

通常アイコンは `FileIconConverter` / `FileIconWithSizeConverter` と `AsyncIconCache` が取得・共有する。フォルダー、拡張子、実体依存のexe/lnk/icoなどの既存キーは変更しない。

各表示モードの `ShellIconImage` は通常アイコンを先に描き、`ShellOverlayCache` から非同期で届く合成画像に置き換える。変更前は `SHGetFileInfoW` の ADDOVERLAYS / OVERLAYINDEX と `ShellImageList.GetIcon` のオーバーレイマスクだけを使用し、15スロットを超えられなかった。

既存の共通経路を拡張した。新しい表示コントロールや並列の状態監視機構は追加していない。Details / List / SmallIcons / MediumIcons / LargeIcons / Tiles / Content、Single/Splitの既存テンプレートが同じ経路を利用する。描画は引き続き固定寸法のFrameworkElementで行い、画像の変更で一覧全体を再計測しない。

可視範囲の要求制限、仮想化・行再利用時の世代チェック、非仮想化WrapPanelの分割走査、キャンセル、DPI変更への対応を維持した。F5と既存FileSystemWatcherのRefreshによるキャッシュ無効化も再利用する。

## 登録の列挙と選択

`RegisteredShellOverlays` がHKLMの `SOFTWARE\Microsoft\Windows\CurrentVersion\Explorer\ShellIconOverlayIdentifiers` を読み取り専用で列挙する。15件で打ち切らない。64bit OSでは両方のレジストリビューを調べ、同じCLSIDはプロセスと同じビューを優先して一つにまとめる。無効なGUID、読み取れないキー、COM生成失敗はスキップする。

64bit側の登録と32bit側の登録は同一とは限らない。別ビット数専用のin-process DLLをロードする互換プロキシは追加していない。そのCLSIDが現在のアーキテクチャで生成できなければ安全にスキップする。x86 / ARM64での実機検証は未実施。

COMは明示的なIUnknownインターフェイスとPreserveSigで呼ぶ。

- `GetOverlayInfo`：S_OKのみ採用。ICONFILEフラグと絶対パスを必須とし、ICONINDEXがなければインデックス0。負のリソースIDも維持する。画像ファイル不在・抽出失敗はスキップする。
- `GetPriority`：S_OKかつ0～100のみ採用し、小さい値を優先する。
- `IsMemberOf`：ファイル属性を渡す。S_OKだけを一致、S_FALSEを通常の不一致とする。それ以外や例外は当該ハンドラーをワーカー内で無効化する。

候補は優先度、登録名のOrdinal順、CLSID順で整列し、最初の一致を選択する。低優先度への不要な照会は行わない。Windows Explorerの内部優先規則は非公開部分があり完全再現しない。登録ハンドラーに一致した場合は独自バッジを優先するため、共有などの組み込みバッジと競合する場合にExplorerと異なる可能性がある。lnkとurlは最初からShellの従来選択に任せ、ショートカット矢印を維持する。

## 取得・描画と二重描画の防止

独自バッジは `ExtractIconEx` で取得し、透過PNGとしてプロセス間で受け渡す。システムのオーバーレイスロットへ登録しない。独自バッジがある通常アイコンはADDOVERLAYSを付けず取得する。WPFの `DrawingVisual` / `RenderTargetBitmap` で左下に一つだけ合成する。

物理ピクセル数は既存コントロールがDPIから計算する。小サイズはその寸法、大サイズのバッジは `16 + pixels * 5 / 16` に拡大する。ハンドラーが提供した透過余白は保持する。バッジの元画像は通常32pxであり、大きなDPIでは拡大による画質上限がある。

一致しない場合は既存Shell方式を子プロセスで使用する。COMや画像抽出に失敗した場合は通常アイコンを表示する。子プロセス内のイメージリスト番号を親のイメージリストへ渡すことはしない。サイズ別の通常アイコン／Shell合成画像の抽出も元の子プロセスで行い、親には画像だけを返す。子のPIDを画像キーに含め、終了済みの子が取得した番号で別の子へ描画要求を送らない。

## 性能・隔離・寿命

外部COMのネイティブクラッシュはtry/catchで封じられず、停止中のSTAを安全に強制中断できないため、別プロセス化を採用した。同じFastExplorer.exeの専用引数で起動し、通常起動の常駐転送、DI、設定、ウィンドウ初期化より前に分岐する。追加exeの配布は不要。

子はOLEを初期化した専用STAとDispatcherのメッセージループで、COM生成・メソッド呼び出し・解放を直列実行する。通常終了では同じSTAでRCWを解放し、Dispatcherを終了してOleUninitializeまで完了する。HICONはfinallyでDestroyIconする。

親子はランダム名の `LOCAL\FastExplorer-overlay-...` パイプで通信し、CurrentUserOnlyを指定する。パスはJSONとして渡し、シェルコマンドには展開しない。子は同じユーザー権限で動く。これはクラッシュ隔離であり、拡張DLLの権限を制限するセキュリティサンドボックスではない。

起動接続は3秒、応答待機は2秒、進捗を含む一要求はおおむね15秒を上限とする（最後の応答待機分だけ超過し得る）。停止・切断時は専用の子だけを終了する。処理中のCLSIDを次の子の除外一覧へ渡し、2秒の再起動抑制を設ける。累積3回失敗するとそのアプリセッションのオーバーレイ照会を停止し、通常アイコンを維持する。UI側の既存3秒キャンセルと待機キュー除去も維持する。

正常終了の解放要求は最大250ms待ち、それを超える子は終了する。親の異常終了は子の監視タイマーが検出する。停止・クラッシュ時はOSによるプロセスリソース回収に頼り、応答しないCOMへ解放を強制呼び出ししない。

既存の通常アイコン取得経路は引き続き利用するため、その経路全体を別プロセス化した変更ではない。また、除外は独自の直接呼び出しに適用されるもので、従来Shell APIが内部で選ぶハンドラーまで変更するものではない。

| キャッシュ | 管理 |
|---|---|
| パス別結果 | 最大2,048件、待機128件、成功・不一致5秒、失敗2秒 |
| サイズ別合成画像 | 最大512件・32MiB、30秒。基本番号・バッジ識別子・子PID・サイズ・DPIを区別 |
| バッジ画像 | 子で初期化時に一度抽出。親で最大256識別子を共有し、Freezeした画像を利用 |
| 通常アイコン | 既存AsyncIconCacheを維持 |

登録の変更、ハンドラーのエラー解除、元バッジ画像の変更はアプリ再起動で再読込する。F5はファイル単位の判定を更新する。プロバイダー側だけの状態変更は可視項目の5秒TTLでも再取得するが、即時反映は保証しない。遅い正常ハンドラーも時間制限で除外される可能性がある。

## 互換性とロールバック

既存設定ファイルの形式、通常アイコン、ネットワークデバイス専用画像、OneDriveのCloudStatus列は変更しない。OneDriveは登録されたIShellIconOverlayIdentifierに対応する。Cloud Filesの全状態をこのCOMだけで表現できるとは扱わず、既存CloudStatus機構を維持する。OneDriveの各同期状態を切り替える実機テストは未実施。

`FASTEXPLORER_SHELL_OVERLAYS=legacy` を環境変数に設定してアプリを完全終了後に起動すると、変更前の取得経路に戻せる。この場合は15スロットの上限と従来のin-process Shell照会に戻る。環境変数を削除して再起動すると新方式になる。設定スキーマやレジストリの変更は不要。アプリ本体のエラーログの既存保存先 `%LOCALAPPDATA%/FastExplorer/logs` も変更しない。

MSIXは既存のrunFullTrustを使用する。同梱exeを子として起動し、パッケージフォルダーへ書き込まない。IPCにはパッケージ向けのLOCALスコープを使用する。署名なしx64 Debug MSIXの生成は成功した。新しいMSIXのインストールとパッケージID付きプロセスでの実画面確認は未実施であり、リリース前に別途必要。

## 検証結果

実機のレジストリは64bit側32登録、32bit側27登録。統合後25 CLSIDとなった。レジストリ、Shell拡張設定、クラウドの同期設定は変更していない。

模擬ハンドラーでは0 / 1 / 15 / 16 / 24件、20番目の一致、重複CLSID、優先度競合と同値、COM生成例外、メタデータのS_FALSE、無効な優先度・フラグ・相対パス、存在しない画像相当の抽出失敗、IsMemberOfのS_FALSE・失敗・例外、解放回数を確認する。パイプを使用する別のテスト子では停止・異常終了・除外付き再起動・再起動上限を確認する。

実機では次の対象で独自ハンドラーの一致と、16 / 32 / 48 / 64 / 128 / 256物理ピクセルの最終合成画像を確認した。

| 対象 | 結果 |
|---|---|
| FastExplorerのGit作業フォルダーと変更中Program.cs | 登録順16番目のTortoise2Modified（c5994561-53d9-4125-87c9-f193fc689cb2）が一致。全サイズ成功 |
| Google Driveの既存buttonフォルダー | GoogleDrivePinnedOverlayIconHandlerが一致。全サイズ成功 |
| Google Driveの既存.Encryptedフォルダー | GoogleDriveCloudOverlayIconHandlerが一致。全サイズ成功 |

実機プローブ：`logs/overlay-final-native-probe-20261019-152220-43022eef.log`。

表示密度の回帰確認は315チェック成功。`logs/overlay-layout-density-20261019-152327-a24d9cd5.log`。実際のマルチモニターDPI切替の目視確認は未実施。ピクセル寸法・キャッシュ分離・左下合成はテストで確認する。

MSIX生成：`logs/overlay-msix-verify-20261019-005335-5130d866.log`。サンドボックス内ではパッケージ検証用COMの生成に失敗したが、通常ユーザー権限で生成成功した。

回帰テストは登録ハンドラー、合成、停止隔離、キャッシュ、行再利用、F5、作成・変更・リネーム・削除、1,000件・10,000件の可視範囲制限、ショートカット、GDI/USERハンドルを対象とする。テストの更新通知待機はRefreshの開始だけでなく完了と監視の再接続まで待つよう修正した。古いSQLiteの依存解決情報を復元してから実行する。

最終結果は151アサーション成功・失敗0。`logs/overlay-commit-regression-20261019-152718-e7aee933.log`。正常な実COMワーカーが強制終了を使わず終了コード0で終了することも確認した。10,000件の非仮想化一覧で初期照会129件、末尾へスクロール後の累計258件、入力処理の待ち11ms、合成画像キャッシュは32MiB以内だった。これは模擬ハンドラーを使うテストであり、実プロバイダーの処理時間を保証するものではない。

最終ビルド成功。`logs/overlay-commit-build-20261019-152515-5119bcf4.log`。ネットワーク制限によるNuGet脆弱性情報の取得警告NU1900があるが、コンパイルエラーはない。

## 参考資料

[Tablacus Explorerの解説記事](https://qiita.com/tablacus/items/7470a2b91c89a577e6e9)から、登録ハンドラーを直接照会し独自合成する考え方を参考にした。ソースコードは直接流用していない。

COMの戻り値・優先度・フラグはMicrosoftの [GetOverlayInfo](https://learn.microsoft.com/en-us/windows/win32/api/shobjidl_core/nf-shobjidl_core-ishelliconoverlayidentifier-getoverlayinfo)、[GetPriority](https://learn.microsoft.com/en-us/windows/win32/api/shobjidl_core/nf-shobjidl_core-ishelliconoverlayidentifier-getpriority)、[IsMemberOf](https://learn.microsoft.com/en-us/windows/win32/api/shobjidl_core/nf-shobjidl_core-ishelliconoverlayidentifier-ismemberof)を参照した。MSIXのIPCは [Interprocess communication](https://learn.microsoft.com/en-us/windows/apps/develop/communication/interprocess-communication)を参照した。
