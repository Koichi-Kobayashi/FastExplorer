# 不具合10件の回帰テスト

Windows / .NET 10 SDK と、本体プロジェクトが参照するローカルDLLが必要です。

```powershell
dotnet build Tests/BugFixRegression/BugFixRegression.csproj -m:1 -p:UseSharedCompilation=false
dotnet Tests/BugFixRegression/bin/Debug/net10.0-windows10.0.22621.0/BugFixRegression.dll
```

対象は色選択の同期、透明度の保存、HSV変換の丸め、UTC日時の表示、
Universal日時の暦、環境変数を含む新規タブ、UNCの代替区切り文字、
ネットワーク一覧のインスタンス分離、列幅保存の自動再試行、タグ再読込失敗時の表示保持です。

列幅の試験では一時フォルダーに意図的な保存エラーを作り、追加操作なしで再保存されることを確認します。
ネットワーク列挙にはテスト用の関数を注入し、実ネットワークには接続しません。
ユーザーの設定・タグDBは変更しません。UTC表示の試験は、実行端末のローカル時刻を基準にします。
