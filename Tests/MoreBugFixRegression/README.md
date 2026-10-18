# 追加の不具合10件の回帰確認

前回のBugFixRegressionとは別の10件を確認します。
Windows / .NET 10 SDK とアプリ本体の参照DLLが必要です。

```powershell
dotnet build Tests/MoreBugFixRegression/MoreBugFixRegression.csproj -m:1 -p:UseSharedCompilation=false
dotnet Tests/MoreBugFixRegression/bin/Debug/net10.0-windows10.0.22621.0/MoreBugFixRegression.dll
```

対象：設定保存の競合、タグ一覧の重複、タグキーの大小文字、転送拒否時の副作用、
子フォルダー内の改名、cmdのUNC対応、複数パスのショートカット貼付、
アイコンの大小文字別キャッシュ、クラウド状態の有効期限、縦長画像のプレビュー。

10件・27アサーション。設定は2つのサービスから各20回保存して競合を確認し、
画像は寸法・縦横比・ファイルロックの解放・小さい画像を拡大しないことも確認します。
cmdは実際に非表示で起動し、ローカルの `%`・`!`・空白を含むパスへ移動できることを確認します。
UNCでは起動情報を差し替えて検証し、実ネットワークには接続しません。
ショートカット作成はテスト用関数へ差し替えます。

ユーザーの設定・タグDB・クリップボードは変更しません。
一時ファイルはこのプロジェクトのbin内に作成し、終了時に削除します。
