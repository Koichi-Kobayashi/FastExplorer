# Windows Shellオーバーレイ実装報告（v1.8.5向け）

実施日：2026-10-17。既存の調査報告・Probe.ps1・verified-results.csvを確認して実装した。コミット・Push、レジストリ変更、Shell拡張設定変更は行っていない。バージョン定数は既存の1.8.4のまま保持した。

## 変更と既存コードの再利用

| ファイル | 役割・変更 |
|---|---|
| `FastExplorer/Services/ShellOverlayNative.cs`（追加） | 実パス/PIDLに対するShell照会、番号の分離、合成HICON変換と解放 |
| `FastExplorer/Services/ShellOverlayCache.cs`（追加） | パス別状態、要求共有、TTL、失効、上限、サイズ別合成画像共有 |
| `FastExplorer/Controls/ShellIconImage.cs`（追加） | 通常アイコンを先に表示し、可視領域だけ非同期更新。行再利用・DPI・ロード解除に対応 |
| `FastExplorer/Helpers/ShellImageList.cs` | 既存IImageList.GetIconにShellのオーバーレイスロット指定を追加 |
| `FastExplorer/Services/AsyncIconCache.cs` | 既存の正規化・Freeze処理を内部共用。通常アイコンのキー・共有方式は維持 |
| `FastExplorer/Services/StaDispatcherWorker.cs` | 既存STAとメッセージループに明示的なOLE初期化・終了処理を追加 |
| `FastExplorer/ViewModels/Pages/ExplorerViewModel.cs` | Refresh入口で対象フォルダーの状態を失効 |
| `FastExplorer/Views/Pages/ExplorerPage.xaml` | 両ペインの既存アイコンテンプレート11か所を共通表示要素へ接続 |
| `FastExplorer/Views/Pages/ExplorerPage.xaml.cs` | 新しい表示要素を既存クリック判定に含める |
| `FastExplorer/AssemblyInfo.cs` | 回帰テスト用内部アクセス |
| `Tests/ShellOverlayRegression/`（追加） | 独立した回帰・性能・ネイティブAPI確認 |
| `Tests/TabDisplayRegression/DisplayDensityChecks.cs` | 表示要素の型変更に合わせ名前列のアイコンサイズ確認を更新。既存の設定画面再編に追従し、密度設定の参照先もFileListSettingsPageに修正 |

FileIconConverter / FileIconWithSizeConverterの通常アイコン取得をそのままFallbackSourceに使用する。FileSystemItemのIconItem、既存のFileSystemWatcher、一覧の差分反映、Single/Splitのテンプレートも再利用する。Gitやクラウドの状態解析、ハンドラーの独自列挙・採番は追加していない。

## Shell APIと採用方式

方式Aを基本に、大きな画像には方式Bを使用する。SHGetFileInfoWにICON / ADDOVERLAYS / OVERLAYINDEX / SYSICONINDEXを併用する。USEFILEATTRIBUTESは使用しない。長いパスとShell名前空間はSHParseDisplayNameでPIDLに変換する。

| 方式 | 利点 | 制約・今回の使い方 |
|---|---|---|
| A：SHGetFileInfoの合成HICON | Shellの選択・配置をそのまま利用できる | 32物理ピクセル以下の表示と大サイズ取得失敗時の代替。小画像を大きくすると品質に限界 |
| B：システムImageListで合成 | 既存ShellImageListを活用しサイズ別画像を共有できる | Shellが返した基本画像番号とスロットが必要。GetIconのオーバーレイマスクにslot << 8を指定 |

SHGFI_ADDOVERLAYSはHICONの合成、SHGFI_OVERLAYINDEXはiIconの上位8ビットによる番号返却。基本画像番号は下位24ビットとして分離する。SYSICONINDEX指定時の関数戻り値は共有イメージリストのハンドルであり、HICONではない。成功でslot=0と、戻り値=0のAPI失敗を分ける。基本画像番号0も有効として扱う。

大サイズの合成はShellのIImageList.GetIconで行う。バッジを自前で重ねず、二重合成しない。GetOverlayImageで画像を分離する必要がないため今回は採用していない。Microsoftの[SHGetFileInfoW](https://learn.microsoft.com/en-us/windows/win32/api/shellapi/nf-shellapi-shgetfileinfow)と[IImageList.GetIcon](https://learn.microsoft.com/en-us/windows/win32/api/commoncontrols/nf-commoncontrols-iimagelist-geticon)の仕様に基づく。

## キャッシュ、失効、更新とちらつき対策

- 通常アイコン：既存AsyncIconCacheの拡張子などによる共有を維持する。
- 状態：実パスをキーに基本画像番号・スロット・世代を管理。大文字小文字を区別するディレクトリでも誤共有しないようキーはOrdinal。最大2,048件、待機キュー128件。同一パスの取得を共有する。
- TTL：成功（slot=0を含む）5秒、失敗2秒。可視要素のみ期限を確認し、非表示の全ファイルをポーリングしない。
- 合成画像：基本番号・スロット・物理ピクセルサイズ・DPIをキーに共有。最大512件かつ32MiB、TTL30秒。これは合成画像のピクセル予算であり、プロセス全体のメモリ上限ではない。状態側にも小さな合成画像を保持する。
- F5：Refreshで現在フォルダーの状態を失効。表示要素への通知も行い、キャッシュを消すだけで終わらない。通常アイコンは破棄しない。
- ファイル監視：既存の500msデバウンス後のRefreshを通じて作成・変更・削除・名前変更を反映する。非表示タブの保留更新は既存処理を維持。
- Shell変更通知：SHChangeNotifyRegisterは今回導入していない。プロバイダーごとの通知の有無に依存せず、可視要素の5秒TTLと明示的F5で再取得する。Gitインデックスやクラウド側のみの状態変更をFileSystemWatcherだけで完全検出できるとは扱わない。即時性は保証しない。
- ちらつき：同じパスの期限切れ・F5・監視更新中は表示中の画像を保ち、新しい結果が届いた時に差し替える。取得成功でslot=0、または取得失敗・タイムアウトなら通常画像へ戻す。別パスへの行再利用・名前変更・非表示では古い合成画像を外す。
- 描画：Image.Source差し替えによるAffectsMeasureを避け、固定サイズのFrameworkElementに画像を描く。通常のWriteableBitmapの非同期更新も維持する。

## 非同期処理とリソース

専用の1本のSTAで照会・合成する。通常アイコン用STAとは分け、遅いオーバーレイ拡張が通常アイコン取得まで止めないようにする。OLE初期化後にShell APIを実行する。UI上は1要求3秒で待機を打ち切り、再試行を抑制する。ネイティブShell呼び出し自体の安全な強制中断はできない。拡張が戻らない場合にはそのワーカーで新たな結果が得られないが、UIと通常アイコン表示は継続する。ワーカーを無制限に増やして回避しない。

可視領域ごとに観測を共有する。非仮想化WrapPanelでも、実際に交差する画像矩形だけが問い合わせ対象。1万要素の矩形走査も約8msごとにUI処理へ戻す。アンロード・タブ非表示・スクロールアウト時は待機をキャンセルし、未実行のキューを除去する。パス・要求世代・状態世代・可視性を確認してから結果を適用する。

HICONはfinallyでDestroyIcon、PIDLはFreeCoTaskMem、取得したCOM参照はRelease。共有イメージリスト自体は破棄・変更しない。共有BitmapSourceはFreezeする。ネイティブAPIの例外でも解放する。

## 表示対象と実機結果

Details / List / SmallIcons / MediumIcons / LargeIcons / Tiles / Contentの既存7モードに同じ表示要素を接続した。両ペイン、Top/Side、Single/Splitで共通経路を使用する。物理ピクセルサイズとDPIをキャッシュに反映する。存在しない特大モードの追加はしていない。

Google Driveの検証では既存データを変更していない。

| 対象 | 実測結果 | 確認範囲 |
|---|---|---|
| `G:\マイドライブ\button` | 成功、基本番号3、slot14。緑のチェック付き合成画像 | Windows Explorerの緑チェックと照合。Fast Explorer実画面でもGoogle Drive配下の緑チェックを確認（Light、Side、Split左Details） |
| `G:\.Encrypted` | 成功、基本番号3、slot12。雲付き合成画像 | API画像を目視確認。実アプリで同じ対象の全表示モード比較は未実施 |
| `G:\マイドライブ\desktop.ini` | 成功、基本番号50、slot0 | ファイルの負の結果を確認。これをAPI失敗とは扱わない |
| テスト専用ショートカット | slot2 | ネイティブAPI・サイズ別合成・リソースの正の対照。第三者製拡張の確認とは区別 |

API画像と測定ログの保存先：`C:\Users\kobayashi\.codex\visualizations\2026\10\16\01a144e9-dcd0-7d23-8335-fd7f9c434b61\ShellOverlayImplementation`。

Google Driveのオンライン専用／オフライン利用可能／同期中という意味は独自判定していない。これらの状態を意図的に変える検証は未実施。通常ファイルの第三者製オーバーレイの正の実測、およびプロバイダー状態変化後の実データ比較も未完了。

TortoiseGitは既存調査で取得成功を確認できておらず、Explorer限定設定とWindows側スロット制約がある。本変更でその制約を回避しない。TortoiseGitが正常に返す環境での実機確認は残る。OneDriveの状態列・同期状態全体の取得は今回の対象外。同期機能・アプリ設定は変更していない。

## ビルド・回帰確認と残る手動検証

起動中のユーザーのアプリを終了させず、検証用ビルドは上記成果物フォルダー配下へ分離している。最終ShellOverlayRegressionビルドは警告0・エラー0、70アサーション・失敗0。`regression-final.log`に結果を保存した。更新中の画像維持、同じパスでの行の入れ替え、別パスへの再利用、通常WriteableBitmapの描画更新も成功した。

通常出力先への本体ビルドも警告0・エラー0で成功した。`FastExplorer/bin/Debug/net10.0-windows10.0.22621.0/FastExplorer.exe`が生成されている。既に起動しているプロセスは以前のコードを使用するため、反映にはFast Explorer自体の通常終了・再起動が必要。Windowsの再起動は不要で、こちらからアプリの強制終了は行っていない。

関連する既存テスト：`TabDisplayRegression --density-only`は315チェック成功。実ExplorerPageでDetailsと他6モード、Top/Side、Single/Split、左右ペイン、密度・ズームを確認した。既存テストが密度設定を旧AppearanceSettingsPageで探して停止したため、現在のFileListSettingsPageへ参照を合わせてから再実行した。製品の設定画面は変更していない。テストの最終ビルドも警告0・エラー0。

一方、追加実行した`--page-layout-only`は`Program.cs:808`のタブ表示切り替えメニュー探索（`TabDisplayModeMenu`）で`Sequence contains no matching element`となり停止した。該当する製品メニューの処理は今回変更していないが、今回の変更との因果・既存状態での再現は未確定。これを成功扱いせず、Light/Darkの全組み合わせ検証完了とはしていない。`page-layout-final.log`に記録した。分離出力先から既存テストを起動するとソース相対パス前提で停止したため、既存テストは通常出力先から実行した。ビルド中に起動中テストDLLのロックにも遭遇したが、テスト終了後の最終ビルドは成功した。

| 非仮想化要素数 | 最初の表示での照会数 | 末尾スクロール後の総照会数 | 初回描画後の入力遅延 | 初回表示・待機・スクロール・非表示を含む測定時間 |
|---|---:|---:|---:|---:|
| 1,000 | 129 | 330 | 7ms | 2,327ms |
| 10,000 | 129 | 258 | 14ms | 3,556ms |

上記測定時間は初回表示単独の時間ではない。ネイティブAPIは使わず、即応するテスト用プロバイダーで取得数・待機上限・UI動作を確認した値。マシン負荷により変動する。128個の256px合成画像で32MiBの上限を確認。ネイティブShell照会150回のGDIは59→59、USERは66→65で増加しなかった。Google Driveの実アプリ表示確認は、最後のちらつき対策・描画要素変更より前のビルドで行った。最終ビルドでの第三者製アイコンの目視再確認は残る。

| 要求された確認群 | 確認方法と限界 |
|---|---|
| 通常ファイル・フォルダー、lnk、失敗、slot0 | 実Shell APIスモークテスト。通常の拡張子アイコン共有・ネットワーク発見デバイス代替も自動確認 |
| exe・ico・Shell特殊フォルダー・実UNC | 元の取得経路を維持。各対象の実画面比較は未完了 |
| 同じ拡張子の異なる状態・状態更新・行再利用 | 注入データで自動検証。第三者製拡張の全状態を実測したものではない |
| F5、作成・内容変更・名前変更・削除 | 一時フォルダーで実ViewModelとFileSystemWatcherを検証 |
| 7表示モード | 全テンプレートを接続。既存の表示密度テストで全7モードのレイアウトを確認。各モードでのクラウドアイコンの目視比較は未完了 |
| タブ、Top/Side、Single/Split、左右移動、ソート、グループ | 共通表示要素で世代確認・キャンセル。これらを連続操作した全組み合わせの実機確認は未完了 |
| 1,000/10,000件・スクロール・非表示 | 非仮想化WrapPanelによる自動測定。実在1万ファイル＋各社拡張の負荷とは異なる |
| キャッシュ件数・画像予算・問い合わせ数 | 自動テストで上限・共有・キャンセル後未実行を確認 |
| GDI/USERハンドル | 実API150回の取得前後を測定。長時間運用や全COM拡張のリーク保証ではない |
| Light/Dark、100/125/150% DPI | Lightの実画面確認。物理サイズ16～256とDPI別キーを自動検証。全倍率の実モニター間移動・Darkの第三者製オーバーレイ目視は未完了 |

残る制約：Windowsが選ぶ一つのオーバーレイだけを表示する。複数プロバイダーの状態の同時表示やExplorerとの完全一致は保証できない。拡張側のExplorer限定設定・スロット競合・プロセス別キャッシュ・通知遅延の影響を受ける。F5はShellへの再問い合わせを保証するが、拡張自身の古いキャッシュを強制更新しない。
