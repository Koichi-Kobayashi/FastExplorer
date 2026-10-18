# 色の変換・日時表示・パス移動・キャッシュと保存の再試行の回帰テスト

Windows / .NET 10 SDK と、本体プロジェクトが参照するローカルDLLが必要です。

```powershell
dotnet build Tests/ColorDateNavigationRegression/ColorDateNavigationRegression.csproj -m:1 -p:UseSharedCompilation=false
dotnet Tests/ColorDateNavigationRegression/bin/Debug/net10.0-windows10.0.22621.0/ColorDateNavigationRegression.dll
```

対象は色選択の同期、透明度の保存、HSV変換の丸め、UTC日時の表示、
Universal日時の暦、環境変数を含む新規タブ、UNCの代替区切り文字、
ネットワーク一覧のインスタンス分離、列幅保存の自動再試行、タグ再読込失敗時の表示保持です。

列幅の試験では一時フォルダーに意図的な保存エラーを作り、追加操作なしで再保存されることを確認します。
ネットワーク列挙にはテスト用の関数を注入し、実ネットワークには接続しません。
ユーザーの設定・タグDBは変更しません。UTC表示の試験は、実行端末のローカル時刻を基準にします。

## テスト項目

| 番号 | 確認する動作 |
| --- | --- |
| 01 | 色選択のRGB・16進数入力を同期する |
| 02 | 色の保存時に透明度を保持する |
| 03 | HSV変換を往復しても色を保持する |
| 04 | UTC日時をローカル時刻で表示する |
| 05 | 共通日時形式に西暦を使う |
| 06 | 新規タブで環境変数を含む仮想パスを開く |
| 07 | スラッシュ区切りのUNCパスを認識する |
| 08 | ネットワークキャッシュの項目をタブ間で分離する |
| 09 | 失敗した列幅の保存を自動再試行する |
| 10 | タグ再読み込みの失敗時に表示を保持する |
