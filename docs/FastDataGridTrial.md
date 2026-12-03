# FastDataGrid の試験表示

FastExplorer と FastDataGrid を同じ親フォルダーにチェックアウトし、FastExplorer のリポジトリから実行します。

```powershell
dotnet build FastExplorer/FastExplorer.csproj -c Release -p:EnableFastDataGridTrial=true
$env:FASTEXPLORER_FASTDATAGRID = '1'
& ./FastExplorer/bin/Release/net10.0-windows10.0.22621.0/FastExplorer.exe
```

試験表示は、新しく起動したプロセスの単一ペインにある通常フォルダーの詳細表示に適用します。起動要求を常駐プロセスへ転送する設定の場合は、先に FastExplorer を終了してください。同じビルドで標準表示と比較する場合は、環境変数を `0` にして起動します。

アイコンと名前を選択色で表示し、更新日時・サイズ列から矩形選択できます。ファイルやフォルダーは、名前・アイコンのダブルクリックまたは Enter で開きます。絞り込みと表示順には既存のファイル一覧を使います。分割ペイン、グループ表示、タグ、ホーム、ごみ箱、ネットワークのルート・サーバー一覧では既存表示に切り替わります。

F2 で選択項目の名前欄を編集できます。Enter で確定し、Escape または入力欄からフォーカスを外すと取り消します。一覧本文の右側・末尾の余白をダブルクリックすると親フォルダーに移動します。

ファイル行を右クリックすると既存のファイル用メニュー、一覧本文の余白を右クリックするとフォルダー用メニューが開きます。選択済みの行への右クリックは現在の複数選択に適用します。FastExplorer で使っている既存のメニューを開きます。

背景・列見出し・区切り線・文字色は FastExplorer のテーマに合わせて切り替わります。選択色と矩形の塗りはアクセントカラー、フォーカスと矩形の枠はテーマの文字色に追従します。

ファイルのドラッグ＆ドロップと OneDrive の状態列は標準表示で利用できます。

## Visual Studio での起動

Visual Studio と常駐している FastExplorer を終了します。Developer PowerShell for Visual Studio で FastExplorer のリポジトリを開き、次を実行します。

```powershell
$env:EnableFastDataGridTrial = 'true'
$env:FASTEXPLORER_FASTDATAGRID = '1'
devenv .\FastExplorer.FastDataGridTrial.slnx
```

ソリューション エクスプローラーで `FastExplorer` をスタートアップ プロジェクトに設定して F5 で起動します。試験用ソリューションには FastDataGrid の参照先プロジェクトも含まれるため、Visual Studio がまとめて NuGet を復元できます。通常の `FastExplorer.slnx` は MSIX を含む通常開発用です。


## 自動比較

```powershell
dotnet build Tests/TabDisplayRegression/TabDisplayRegression.csproj -c Release -p:EnableFastDataGridTrial=true
$probe = './Tests/TabDisplayRegression/bin/Release/net10.0-windows10.0.22621.0/TabDisplayRegression.exe'
$env:FASTEXPLORER_FASTDATAGRID = '0'
& $probe --fast-data-grid-trial-only
$env:FASTEXPLORER_FASTDATAGRID = '1'
& $probe --fast-data-grid-trial-only
```

各実行は一時フォルダーに実ファイル5,000件を作り、詳細表示へのナビゲーションとレイアウト、スクロール更新、行選択を計測します。時間は UI スレッドがアイドル優先度の処理に到達するまでで、画面に描画結果が提示される時刻とは異なります。
