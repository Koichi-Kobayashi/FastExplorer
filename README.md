# FastExplorer
高速に動作するエクスプローラー

[Microsoft Store で入手](https://apps.microsoft.com/detail/9N5BQSLB4NXF)

## ライセンス

FastExplorer 本体には [MIT ライセンス](LICENSE) が適用されます。同梱の Microsoft Fluent System Icons のライセンスは [サードパーティーのライセンス表記](THIRD-PARTY-NOTICES.md) を参照してください。

## ソースからのビルドと起動

Windows 上で Git と .NET 10 SDK 以降を使用します。起動には .NET 10 Desktop Runtime が必要です。

FastExplorer は、独自の修正を含む WPF UI の `feature/main-custom` ブランチを使用します。以下ではビルドを確認したコミット `67dd3018fd3b2de58875724c2d7312b5381b217b` に固定します。[WPF UI の公開ブランチ](https://github.com/Koichi-Kobayashi/wpfui/tree/feature/main-custom)

FastExplorer を `FastExplorer` フォルダーにクローンしたら、その親フォルダーで以下を実行します。`wpfui` は `FastExplorer` と同じ階層に配置してください。

```powershell
git clone --branch 'feature/main-custom' https://github.com/Koichi-Kobayashi/wpfui.git wpfui
git -C wpfui checkout --detach 67dd3018fd3b2de58875724c2d7312b5381b217b

dotnet build wpfui/src/Wpf.Ui.Tray/Wpf.Ui.Tray.csproj -c Release -f net10.0-windows -p:GeneratePackageOnBuild=false
dotnet build wpfui/src/Wpf.Ui.DependencyInjection/Wpf.Ui.DependencyInjection.csproj -c Release -f net10.0 -p:GeneratePackageOnBuild=false

dotnet build FastExplorer/FastExplorer/FastExplorer.csproj -c Debug
dotnet run --project FastExplorer/FastExplorer/FastExplorer.csproj -c Debug --no-build
```

最初の2つのビルドで FastExplorer が参照する WPF UI の DLL が揃います。`FastExplorer.slnx` に含まれる MSIX プロジェクトを署名付きでビルドする場合は、別途、署名用の証明書が必要です。

## テスト

[テスト一覧と日本語の検証内容](Tests/README.md)に、全29プロジェクトの対象と実行方法をまとめています。

## 開発時のログ

ビルド・回帰テスト・調査コマンドのログは、リポジトリ直下の `logs/` に保存します。
このフォルダーはGitの管理対象外です。画面へ出力しながら保存するには、次の共通スクリプトを使います。

```powershell
./scripts/Invoke-LoggedCommand.ps1 -Name build -Command @('dotnet', 'build', 'FastExplorer/FastExplorer.csproj', '-m:1', '-p:UseSharedCompilation=false')
```

ログには日時と固有IDが付き、以前の結果を上書きしません。コマンドの終了コードも引き継ぎます。
スクリプトは呼び出し元の作業フォルダーでコマンドを実行します。
アプリ本体のエラーログは `%LOCALAPPDATA%\FastExplorer\logs` に保存します。

## 設定の分類

| 分類 | 設定項目 |
| --- | --- |
| 全般 | 高速な再起動、言語 |
| 外観 | テーマ、テーマカラー、背景画像、コマンドバー |
| 一覧とタブ | 表示密度、詳細表示の罫線、日付形式、タブ表示、自動更新、選択操作 |
| ホーム | クイックアクセス、ネットワークの場所、最近使用したファイル |
| 右クリックメニュー | Windowsメニューへの入口、よく使う操作の追加・並べ替え |
| タグ | タグの作成・編集・削除、タグ設定済みファイル一覧 |
| 機能一覧・更新履歴 | 機能とキー操作、2026年10月4日以降のタグ別変更履歴 |
| Fast Explorer について | バージョン情報、更新確認 |

設定項目は共通の見出し・余白・罫線で区切ります。保存先と設定値は従来どおり引き継ぎます。

## 高速な再起動（任意）

設定 → 一般 → 高速な再起動で「閉じた後もバックグラウンドで待機する」をオンにします。初期値はオフです。

オンの場合、閉じるボタンでウィンドウを隠し、次に同じexeを起動すると保持したウィンドウとタブを再表示します。WPF-UIの通知領域アイコンからも「ウィンドウを開く」「完全に終了」を選べます。待機中はメモリを使用し続けますが、一覧の自動更新を休止し、再表示後に変更を反映します。

初回起動や完全終了後の起動は通常の起動処理が必要です。表示中のウィンドウがある場合の新規起動と、タブを別ウィンドウへ移す操作は、従来どおり別ウィンドウを開きます。

## 起動速度を確認するための発行

Windows x64向けの事前コンパイル済み実行ファイルを作成します。

```powershell
dotnet publish FastExplorer/FastExplorer.csproj -c Release -r win-x64 --self-contained false -p:Platform=x64 -o FastExplorer/bin/StartupOptimized/win-x64
```

生成先の `FastExplorer.exe` を、同じフォルダーのDLL等と一緒に使用してください。.NET 10 Desktop Runtimeが必要です。

Releaseの全プラットフォームでReadyToRunを有効にしています。ReadyToRunの機械語生成は、対象環境を指定した発行時に行われます。Visual Studioの通常ビルドや `dotnet build` の出力を実行するだけでは、この発行による効果は確認できません。

ReadyToRunは起動時のJITコンパイルを減らしますが、XAMLの生成・レイアウトやフォルダーの読み込み時間は別に発生します。起動比較では、アプリが完全に終了した状態からexe実行・最初のウィンドウ描画・一覧表示をそれぞれ測定し、常駐プロセスの再表示と区別します。

参考: [MicrosoftのReadyToRun解説](https://learn.microsoft.com/en-us/dotnet/core/deploying/ready-to-run)

## 機能一覧・キー操作・更新履歴

設定 → 機能一覧・更新履歴で確認できます。「機能一覧」「更新履歴」のタブを切り替えて表示します。

### Space を2回：ファイルの仕分け

一覧で項目を選択し、500ミリ秒以内にスペースキーを2回押します。移動先の候補からフォルダーを選んで仕分けできます。文字入力中は呼び出しません。

### ファイル操作

コピー・切り取り・貼り付け、移動、名前変更、削除、新規ファイル・フォルダー作成、圧縮・展開、プロパティ、元に戻す・やり直し。

### タブ・分割ペイン

複数タブ、左右2ペイン、タブの移動・並べ替え、グループ化・色分け、タブのロック、閉じたタブを再度開く、上部・サイドのタブ表示。

### 移動・検索・表示

ホーム、クイックアクセス、最近使用したファイル、ネットワーク探索、パンくず・パス入力、戻る・進む、検索・フィルター、並べ替え、アイコン・詳細表示、列設定の保存、OneDrive同期状態。

### タグ・カスタマイズ

タグの作成・編集・付与・検索、右クリックメニューのよく使う操作、コマンドバー、テーマ・色・背景画像、表示密度・日付形式、言語切り替え、任意のバックグラウンド待機による高速な再表示。

### 主なキー操作

Space ×2：仕分け
Ctrl+T：新しいタブ / Ctrl+W：タブを閉じる / Ctrl+Shift+T：閉じたタブを開く
Ctrl+L または Alt+D：パス入力 / F5：更新 / F2：名前変更
Ctrl+C・X・V：コピー・切り取り・貼り付け / Ctrl+Z・Y：元に戻す・やり直し
/：コマンドバー（help でコマンド一覧）

更新履歴は2026年10月4日以降のGit履歴を、タグごとにまとめています。タグ名・コミット範囲と主な変更は [CHANGELOG.md](CHANGELOG.md) でも確認できます。更新時は `GuideSettingsPage.xaml` のバージョン・日付と、各言語の `Resources.resw` の説明を更新してください。公開済みのタグがあるバージョンのみ掲載します。

常駐中に更新プログラムから終了要求が届いた場合は、再び隠さず完全終了します。アプリの更新通知で「今すぐ更新」を選ぶと、Storeアプリを開かずにダウンロードと適用を行います。進行中のファイル処理が完了してから適用し、失敗・キャンセル時は操作と常駐を復元します。失敗時はStoreからの手動更新も選べます。手動で更新する場合はトレイの「完全に終了」から終了できます。

設定画面のサイズ・位置・最大化状態は、メイン画面と別に保存し、次回開いたときに復元します。最小化状態では開きません。初回は従来どおり親ウィンドウの中央に表示します。

## ウィンドウ間のタブ移動と複製

上部・サイドタブを別のFastExplorerウィンドウのタブ領域へドラッグすると、パスと表示モードを渡します。受け取り先でタブを追加して受領を確認した後に、元のタブを閉じます。キャンセル・受け取り失敗時は元のタブを保持します。ロック中のタブは移動できません。最後のタブを移動したウィンドウにはホームタブが残ります。

「新しいウィンドウにタブを複製」は、選んだタブの場所だけを単一タブの別ウィンドウで開きます。保存済みのタブ全体は復元せず、元のタブは残します。ホーム・特殊フォルダー・タグ検索のパスも引き継ぎます。

## 複数ウィンドウの識別とトレイ表示

ウィンドウが2つ以上ある場合だけ、外周に識別色の枠線を表示します（トレイに格納中のウィンドウも含みます）。1つだけなら枠線は表示しません。同時に起動しているウィンドウには異なる色を割り当て、既存ウィンドウの色は維持します。トレイアイコンの小さな色の目印と、右クリックメニューのプレビュー枠にも同じ色を使います。枠線は設定 → 外観 → ウィンドウの識別で無効にできます（初期値は有効）。通常の起動・完全終了はWindowsメッセージで通知して反映します。強制終了や通知漏れを補う確認だけ30秒間隔で行います。

トレイにマウスを重ねると場所とタブ数が分かります。右クリックでは場所・タブ数・分割表示の有無と画面のサムネイルを確認して、そのウィンドウだけを開いたり完全終了したりできます。サムネイルは隠す直前にメモリ上へ保存する静止画で、ディスクへの保存や待機中の連続撮影は行いません。メニューを開くときも撮り直しや説明の再取得はせず、用意済みの内容を表示します。最小化中など撮影できない場合は前回の画像または文字情報を表示します。
