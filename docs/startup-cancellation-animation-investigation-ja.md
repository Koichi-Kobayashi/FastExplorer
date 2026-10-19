# 起動時のキャンセル例外とStoryboard警告の修正

2026-10-19。ユーザー提供ログと ShellOverlayCache.cs:73 で停止した Visual Studio の画像を基に調査・修正しました。コミット・Pushは行っていません。

## 原因の切り分け

| 診断 | 確認できた発生元 | 扱い |
|---|---|---|
| 大量の TaskCanceledException | ShellOverlayCache.GetAsync → ShellIconImage.FetchAsync の WaitAsync(CancellationToken) | 行の破棄・再配置などで要求を取り消す通常の制御。呼び出し側で捕捉するが「スロー時に中断」のデバッガーでは毎回停止する |
| Storyboard Warning 6 | WPF-UI ProgressRing の IsEnabled / IsVisible トリガーが Loaded の BeginStoryboard より先に Resume / Pause / Seek を呼ぶ経路 | 同じ警告を個別テストで再現。開始と解除の順序を修正 |
| WinRT InvalidOperationException と TargetInvocationException | 再現テストでは Microsoft.Data.Sqlite.SqliteConnection の静的初期化 → 反射 → Windows.Storage.ApplicationData.Current | 非パッケージ環境の確認をライブラリが内部で捕捉。今回ライブラリを改変・置換していないため残る |
| ResourceReferenceKeyNotFoundException（追加で検出） | ExplorerPage.UpdateListViewBackgroundColors の任意リソース検索 | 存在しなければ既定色を使う処理なので TryFindResource に変更 |

ユーザーの初回ログにはスタックがありません。WinRTの項目は、同じ型・メッセージの例外をテストで再現し、その発生元を確認した結果です。ユーザーの全WinRT呼び出しを直接採取した結果とは区別します。

SQLite 10.0.13 の[公式ソースの初期化処理](https://github.com/dotnet/efcore/blob/v10.0.13/src/Microsoft.Data.Sqlite.Core/SqliteConnection.cs#L67-L75)にも、ApplicationData.Current を反射で呼び、パッケージなしの場合の TargetInvocationException を無視する処理があります。この経路をアプリから無効化する公開スイッチは確認できませんでした。例外の握り潰し設定や私的なライブラリ書き換えは追加していません。追加テストでは、この確認処理を経てもインメモリーDBの SELECT 1 が正常に完了することを確認しました。

## 修正

- 新規 TaskCancellation.TryWaitAsync: 待機を取り消したことを戻り値で表し、正常な取り消しで await が例外を投げないようにした。完了済み・キャンセル済み・途中キャンセルを扱い、共有Task自体はキャンセルしない。実際の失敗Taskは従来どおり例外を伝える。
- ShellOverlayCache / CloudStatusCache: 上記の待機を使用。キャンセルされた要求は default / null を返し、finally による待機者数・キュー・登録の後始末を維持。
- ShellIconImage / CloudStatusImage: 画像取得と表示待機にも同じ方式を適用。既存のパス・世代・revisionによる古い結果の破棄、タイムアウト時の再試行間隔を維持。
- UiInteractionGate: アイコン表示専用の TryWaitAsync を追加。フォルダー読み込みなど既存の WaitAsync 契約は変更していない。
- ProgressRingStyle.xaml: WPF-UIの既存テンプレートをアプリ側のResourceDictionaryへ取り込み、Loaded・Visible・Enabled の全条件が揃ったときだけ BeginStoryboard、条件を離れたらそのclockをRemove。元の回転・円弧・色・線幅を維持し、非表示中に回し続けない。
- ElementLoadState: CLRのIsLoadedをLoaded/Unloadedから追従する読み取り専用の添付DPとして提供し、テンプレートの条件に使用。
- ProgressRingStrokeConverter: WPF-UIの非公開コンバーターへ依存せず、従来の高さ/8という線幅を維持。
- ControlAnimationStyles.xaml から新しいProgressRingスタイルを読み込む。WPF-UIのライブラリ本体・別リポジトリは変更していない。
- ExplorerPage.xaml.cs: 取得できなくても既定色を使う UnfocusedPaneBackgroundBrush の検索だけを TryFindResource に変更。

通常の例外表示やWPFのトレースを全体で無効にする変更はありません。FirstChanceException の採取はテストプロジェクトの明示的オプションだけです。出荷アプリへ常時の例外フックを追加していません。

## 実測結果

同じ --density-only の隔離テストホスト（Single/Split、Top/Side、密度切り替え、ズーム、行再利用、名前編集）で比較しました。通常起動したFastExplorer.exeのユーザーセッションを直接計測したものではありません。

| 項目 | 修正前 | 修正後 |
|---|---:|---:|
| TaskCanceledException のfirst-chance回数 | 552 | 0 |
| ResourceReferenceKeyNotFoundException | 1 | 0 |
| ProgressRing個別ライフサイクルテストの警告行 | 2 | 0 |

修正後の一覧テストのアニメーション診断文字数も0。SQLite内部で発生する例外の組は残ります。例外イベントでは同じ例外が再送出されるため、採取回数はInvalidOperationException 2、TargetInvocationException 1でした。これは独立したDB故障3件という意味ではありません。

アニメーション試験は最初に意図的な未開始Storyboard操作を1回だけ行い、警告の採取が有効であることを確認した後、採取バッファーをクリアして本体テンプレートを検証します。警告0件という結果を、採取が無効だった場合と混同しないための校正です。

## テストとビルド

- CloudStatusRegression: 552 checks / 0 failures。共有処理の一方の待機者だけを取り消す、事前キャンセル、取り消された共有Task、実際のIOExceptionの伝播、STAキャッシュの重複要求、UI移動ゲートの独立性、first-chanceキャンセル例外0件を追加確認。既存の状態表示・F5・世代・仮想化も通過。
- TabDisplayRegression --density-only --trace-exceptions: 315 checks成功。前後のfirst-chance例外を採取。
- TabDisplayRegression --startup-warnings-only: 72 checks成功。Light/Dark、初期非表示、表示切り替え、有効/無効、切り離し・再接続、確定/不確定表示、表示中のアニメーション、非表示/無効時のclock解除、SQLiteインメモリー問い合わせ。
- ShellOverlayRegression: 通常プロセスで151 assertions / 0 failures。サンドボックス内では隔離子プロセス回復と実COM問い合わせの2テストが失敗したため、通常プロセスで再検証した。実際のユーザーファイルは変更せず、logs配下の専用TEMPだけを使用。
- 本体を含むビルドは成功。NuGetの脆弱性情報取得先 api.nuget.org に接続できないNU1900警告が残る。最終ビルドにコンパイルエラー・新規C#警告はない。

## 追加・変更した検証コード

Tests/CloudStatusRegression/CancellationChecks.cs と Program.cs、Tests/TabDisplayRegression/StartupExceptionTrace.cs・StartupWarningsChecks.cs と Program.cs。

テスト用ConfigurePageResourcesも、本体App.xamlと同じControlAnimationStylesを読むよう修正しました。既存のファイル名右余白の変更や、他の作業のバージョン・Store更新に関する変更は保持しています。

```powershell
./scripts/Invoke-LoggedCommand.ps1 -Name startup-trace -Command @('C:\Program Files\dotnet\dotnet.exe', 'Tests/TabDisplayRegression/bin/Debug/net10.0-windows10.0.22621.0/TabDisplayRegression.dll', '--density-only', '--trace-exceptions', '--test-root', 'logs')
./scripts/Invoke-LoggedCommand.ps1 -Name startup-animation -Command @('C:\Program Files\dotnet\dotnet.exe', 'Tests/TabDisplayRegression/bin/Debug/net10.0-windows10.0.22621.0/TabDisplayRegression.dll', '--startup-warnings-only', '--test-root', 'logs')
```

主なログ:

- logs/startup-exceptions-20261019-230716-925.json（一覧・修正前）
- logs/startup-exceptions-20261019-232202-628.json（一覧・修正後）
- logs/startup-cancellation-regression-20261019-232048-3f32ed95.log
- logs/startup-progress-ring-validated-20261019-232450-1024a81b.log
- logs/startup-cancellation-trace-after-20261019-232142-01ebc462.log
- logs/startup-shell-overlay-normal-process-20261019-232439-9b7a65fb.log
- logs/startup-final-validation-build-20261019-232402-2416273f.log

## 残る範囲

ユーザーの通常起動・実際のVisual Studioアタッチ下での全例外回数の再確認は未実施です。画像に示されたShellOverlayCache経路は実コードと同じテストで再現・修正しました。SQLiteの内部確認による例外は取り除いていません。StartLoadingIndicatorDelayなど、このログで発生元と特定していない他のキャンセル経路は一括して書き換えていません。
