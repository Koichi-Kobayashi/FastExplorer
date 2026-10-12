# 起動時の一覧表示とシェル処理の応答性

Windows / .NET 10 / WPF で実行する回帰テストです。

```powershell
dotnet build FastExplorer/FastExplorer.csproj --no-restore --disable-build-servers -m:1
dotnet run --project Tests/StartupResponsivenessRegression/StartupResponsivenessRegression.csproj
```

アプリと同じマニフェストを使用します。GUID付きの一時フォルダーと隔離した設定を作成し、終了時に削除します。実際のクリップボード、スタートメニュー、ユーザーのタグDBは変更しません。

12項目・269アサーションを確認します。

- アイコンの即時代替表示、同一キーの重複抑制、専用STAの継続使用、入力応答、要求サイズ
- 名前変更後に古いアイコン処理が完了しても現在の画像を上書きしないこと
- 4本の短命STAから3ラウンド、計240回の実画像リスト取得と解放。InvalidComObjectExceptionのfirst-chanceも監視し、標準アイコンのネイティブ構造体定義で実画像が取得できることも確認
- 列挙後に元ファイルを削除しても、サイズ表示が取得済みの値を使うこと
- 実際のFileDataGridTemplateを使った3,000件の名前・サイズ・日時・アイコン表示、入力との交互実行、選択保持、完了時の全体Reset抑制
- 一覧反映中に変更したフィルターの適用
- 所有するネイティブウィンドウへの移動開始・終了通知、移動中の反映待機、キャンセル時の最新ナビゲーション優先
- 移動中のアイコン反映待機と再開
- 最近使ったファイルの非同期メタデータ取得、呼び出し順の保持、重複抑制、古い結果と終了済みタブの結果の破棄
- ショートカット処理のSTA実行、終了待機の追跡、作成先の固定、同名ファイル・フォルダーの回避、公開直前の競合時の非上書きと一時ファイルの清掃
- 実際のWScriptショートカットのリンク先、重複ドロップ、空白を含む引用符付きパス、隔離したスタートメニュー相当のフォルダーへの作成

2026-10-12の検証では12項目が成功しました。3,000件の実DataGrid読み込みは3,638ms、読み込み中の入力タイマーは205回、1回の反映は最大16件、完了時の全体Resetは0回でした。これはテスト環境での観測値であり、性能保証や変更前との比較ではありません。実際にマウスで動かす起動直後の描画を計測したテストではありません。

関連する既存9スイート（ExplorerState、Metadata、FolderLoad、UiWork、FileIoResponsiveness、StatusBar、RuntimeWarnings、TabDisplayのgroups-only、FileOperations）も成功しています。RuntimeWarningsでは実際の行・列仮想化設定を反映し、両ペイン・Light/Dark・6段階の拡大率でスクロールとヘッダーを確認します。
