# Windows サインイン時の事前起動　実装・検証報告

## 結果

「高速な再起動」の下に「Windows起動時にバックグラウンドで起動する」を追加した。既定はオフ。ローカル100ファイルの計測ではプロセス開始から操作可能の判定まで通常約7.22秒、事前起動済みでは要求から約2.54秒だった。約65%短縮したが、探索目標の100msには届いていない。単発の開発環境測定であり、実際のサインインやStore配布版の性能は未確認。

## 実装と変更ファイル

パスは特記のない限り FastExplorer/ 配下。

- リポジトリ直下の FastExplorer.Msix/Package.appxmanifest と Services/SignInStartup.cs に、固定ID FastExplorerStartup、Enabled=false の desktop:StartupTask を追加。外側の Application と同じ FastExplorer\FastExplorer.exe を Windows.FullTrustApplication として起動する。拡張内ではビルド時の名前トークンが展開されないため、生成物で確認したパスを明示した。
- Program.cs はMSIXの uap10:Parameters に指定した専用引数を、通常の常駐転送より先に判定。引数なしの場合は Windows.ApplicationModel.AppInstance の起動情報とタスクIDも確認する。シェルワーカー、パス、タブ分離、Store再起動用の引数は従来の経路を使う。追加のランチャーやRunキーを使わない。
- ViewModels/Pages/SettingsViewModel.cs、SettingsViewModel.Resident.cs、Views/Pages/SettingsPage/GeneralSettingsPage.xaml と同 .xaml.cs、Strings/ 以下8言語の Resources.resw を変更。一般設定の表示・再アクティブ化で GetAsync と State を読み直す。Windows側で Disabled のときだけ、利用者のオン操作で RequestEnableAsync を呼ぶ。Enabled でオフ操作または親設定オフなら Disable。DisabledByUser はWindows設定への案内、両ポリシー状態は実際の状態と管理表示にし、変更を禁止する。EnabledByPolicy はアプリから解除できないため、親設定オフなら待機に入らず終了する。非パッケージ・取得失敗時も操作不可。アプリ設定に起動フラグを複製しない。
- App.xaml.cs、App.Resident.cs、Services/ApplicationHostService.cs、Views/Windows/MainWindow.xaml.cs で、言語・テーマ・DI・ウィンドウの構築まで進め、Show、一覧先読み、タブ復元、DB初期化、更新チェックを初回要求まで保留。トレイ登録に必要な非表示HWNDとRootVisualを接続する。表示に伴う背景画像読込なども保留する。
- Services/ResidentWindowService.cs、ResidentActivation.cs、WpfUiResidentTray.cs は従来のトレイ、利用可能イベント、名前付きパイプを共用する。ユーザー・セッション・実行パス別の名前付きMutexは事前起動の重複防止だけに使う。待機準備前、終了中、IPC失敗、同時要求で先に取得された場合は通常の新規プロセス起動へ進む。表示中のウィンドウへ強制転送しない。トレイを失っても未表示なら画面を出さず終了する。
- Services/WindowSettingsService.cs では未表示中の設定書込みを抑止。初回要求で最新設定を再読込し、通常の初期ページ表示経路で復元する。未表示時の終了は位置やタブ、テーマを保存しない。App.StoreRestart.cs と Services/StoreRestartSession.cs には一度も表示していないことを示す情報を追加。専用の再起動チケットを使い、未表示中の15秒間隔の保存を停止する。通常の表示後は既存の保存を再開する。
- Tests/ResidentRegression/UiChecks.cs、Tests/StoreRestartRegression/Program.cs に設定状態、排他、非表示、同時要求、再起動チケットの検証を追加。scripts/PerfAudit/SignIn.ps1 は既存 Audit.cs の時刻・資源・描画計測を再利用する。

Microsoft資料は [StartupTask](https://learn.microsoft.com/en-us/uwp/api/windows.applicationmodel.startuptask)、[desktop:Extension](https://learn.microsoft.com/en-us/uwp/schemas/appxpackage/uapmanifestschema/element-desktop-extension)、[AppInstance.GetActivatedEventArgs](https://learn.microsoft.com/en-us/uwp/api/windows.applicationmodel.appinstance.getactivatedeventargs) を参照。

## 性能計測

Windows上で pwsh -File scripts/PerfAudit/SignIn.ps1 を実行。ログは logs/signin-f64fcdae/ の run-17376.txt（通常・再表示）と run-11564.txt（事前起動）。作業中のソースを logs/ にコピーし、Releaseビルド、隔離した設定、同一ローカルフォルダーを使用。計測用コピーだけで起動種別を模擬し、別プロセスから製品のIPCを呼び出した。通常起動を先に実行したため、後続のファイルキャッシュ等の効果を含む。並行ビルドなどによる負荷は制御していない。

| 条件（ms） | IPC呼出 | UI側受信 | 表示 | 一覧描画 | 入力優先度 | フォーカス成功 |
|---|---:|---:|---:|---:|---:|---:|
| 通常 | — | — | 6803 | 6899 | 7221 | 7223 |
| 高速な再起動 | 113 | 212 | 213 | 276 | 292 | 314 |
| 事前起動から初回表示 | 217 | 372 | 790 | 2318 | 2533 | 2535 |

通常はプロセス開始、再表示は要求元プロセス開始が0。表示は通常が Show 復帰、他は IsVisible=true。事前起動時は Show 復帰まで2299ms。100行のグリッドを検出して次の Rendering を待ち、DispatcherPriority.Input で処理を実行し、入力可能・ヒットテスト有効な一覧で Focus が成功した時点を操作可能の近似とした。物理ディスプレイへの描画完了や実マウス操作は未計測。事前起動の開始からトレイ・IPC待機完了までは1469ms。初回のページ生成・一覧表示にまだ時間がかかる。

| 待機時点 | 累積CPU秒 | WS MiB | Private MiB | 管理ヒープ MiB | 累積読込/書込 B | スレッド | ハンドル | GDI |
|---|---:|---:|---:|---:|---:|---:|---:|---:|
| 直後 | 2.781 | 136.8 | 78.5 | 10.5 | 241232 / 126 | 24 | 837 | 29 |
| 2秒 | 3.438 | 204.7 | 141.6 | 10.6 | 336136 / 295 | 48 | 1308 | 37 |
| 10秒 | 3.438 | 204.7 | 124.1 | 10.6 | 336136 / 393 | 50 | 1311 | 37 |
| 30秒 | 3.688 | 203.6 | 124.1 | 10.6 | 336136 / 143156 | 48 | 1316 | 37 |

10～30秒のCPUは0.25秒（1コア換算約1.25%）、読込増分0、書込増分142763 B。GetProcessIoCounters の値は計測ログ等を含み、物理ディスクだけの値ではない。書込元の内訳は未特定。強制GCやWS削減なし。未表示中はExplorerページを生成せず、一覧の監視・アイコン・クラウド状態の取得を開始しない構成。既存のDLL先読みなどは残る。ネットワーク通信量、個々のWatcher・タイマー数と長時間の安定性は未測定。

## 回帰試験と残る確認

- ResidentRegression は17ケース、191アサーション。非パッケージ、設定の保存・再読込、Windows状態の模擬、初回非表示、同時要求、既存ウィンドウ再表示、ペイン、トレイメニュー、終了、更新の中止と再開を確認。
- PersistenceRegression は11件・51アサーション、StartupResponsivenessRegression は16件・300アサーション、TabDisplayRegression の --restored-startup-only は62チェック成功。StoreRestartRegression のネイティブ登録・チケット・セッション往復、StoreUpdateRegression の5経路も成功。初回の古いSQLite参照はローカルNuGetキャッシュから復元して解消。
- 計測用アプリで初回表示なしのトレイ終了後も設定ファイルがバイト単位で同じこと、待機中に表示イベントがないこと、通常要求で同じプロセスの一覧にフォーカスできることを確認。
- 未署名 x64 Debug MSIX を生成。依存パッケージの NU1510 警告あり。署名済みMSIXのインストール、Windows設定・タスクマネージャーとの実同期、ポリシー適用、実サインイン時のちらつき・フォーカス、サインアウト・シャットダウン、実際のStore更新時の登録維持・旧プロセス終了、アンインストール後の登録消滅は未検証。次回はテスト用Windowsユーザーでこれらを確認する。
- codex/perf-next-10-tooling-report（733fedf）と重なる App.xaml.cs と Services/WindowSettingsService.cs は共通祖先からの3方向ファイルマージで競合なし。PerfProductが置換するProgram.csの生成行も維持。統合後のビルド・性能試験は未実施。作業ブランチへのマージ・コミット・公開なし。

## コミットメッセージ案

MSIXのStartupTaskでサインイン時にFast Explorerを非表示で事前起動する
