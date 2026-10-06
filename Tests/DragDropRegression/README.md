# ドラッグ＆ドロップ回帰確認

Windows / .NET 10 SDK で、FastExplorer リポジトリのルートから実行します。
FastExplorer と同じ Release の Chappy DLL を先に更新してください。

```powershell
dotnet build ../Chappy/Chappy.Wpf.Controls/Chappy.Wpf.Controls.csproj -c Release -f net10.0-windows -p:GeneratePackageOnBuild=false
dotnet run --project Tests/DragDropRegression/DragDropRegression.csproj
```

ファイルを作成・移動せず、実装のパス判定と WPF のルーティングイベントを確認します。

- 元の親フォルダー、自分自身、末尾の区切り文字、大小文字、`..`、ドライブルート、UNC パス。
- 別フォルダー・サブフォルダー・別ドライブを誤って無操作扱いにしないこと。
- Chappy の delegate が内部・外部ドロップを一度だけ処理し、後続ハンドラーに流さないこと。
- delegate 未設定では内部・外部ドロップがアプリ側ハンドラーへ一度だけ届くこと。
- 前回のクリックの選択が次のドラッグに残らないこと、未選択行からのドラッグでその行を使うこと。
- 隠した WPF DataGrid と位置・ボタン状態を指定した移動処理で、横方向の移動中に通常の選択変更を抑止すること。
- 選択が変わっても押下時のファイルを転送データに使い、複数選択からのドラッグも維持すること。
- ドラッグ開始時のFileDropのパスを、Watcherで変更される一覧項目より優先すること。
- Ctrlによるコピー指定、コピーのみを許可するドラッグ元、ドライブ別の既定動作を守ること。
- ドラッグ元が許可していないコピー・移動は行わないこと。

実際の画面でのマウス操作は別途確認が必要です。
同一ペイン内のファイル行・空領域・2列目以降へのドロップ、フォルダー名へのドロップ、
非アクティブ側ペインへのドロップ、Windows Explorer からのドロップ、Undo を確認してください。
