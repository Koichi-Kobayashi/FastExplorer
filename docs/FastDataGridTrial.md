# FastDataGrid の試験表示

FastExplorer と FastDataGrid を同じ親フォルダーにチェックアウトし、FastExplorer のリポジトリから実行します。

```powershell
dotnet build FastExplorer/FastExplorer.csproj -c Release -p:EnableFastDataGridTrial=true
$env:FASTEXPLORER_FASTDATAGRID = '1'
& ./FastExplorer/bin/FastDataGridTrial/Release/net10.0-windows10.0.22621.0/FastExplorer.exe
```

試験表示は、新しく起動したプロセスの単一ペインと左右分割ペインにある通常フォルダーの詳細表示に適用します。起動要求を常駐プロセスへ転送する設定の場合は、先に FastExplorer を終了してください。同じビルドで標準表示と比較する場合は、環境変数を `0` にして起動します。

名前セルの先頭に標準表示と同じファイルアイコンを表示します。Google ドライブや Git などが Windows に登録した Shell オーバーレイは、可視行だけを対象に取得します。選択色は名前セルに付き、サイズ・種類・更新日時・タグの列から矩形選択できます。種類は拡張子、タグはタグ名を文字で表示します。名前セルのダブルクリックまたは Enter で項目を開きます。ヘッダーのドラッグで列を移動でき、クリックで FastExplorer のソート順を切り替えます。ソート中の列には昇順・降順の矢印を表示します。横罫線・縦罫線は FastExplorer の表示設定に従い、Ctrl＋ホイールで文字・行・アイコンを拡大縮小できます。絞り込みと表示順には既存のファイル一覧を使います。グループ表示、タグ、ホーム、ごみ箱、ネットワークのルート・サーバー一覧では、そのペインが既存表示に切り替わります。

F2 で選択項目の名前欄を編集できます。Enter で確定し、Escape または入力欄からフォーカスを外すと取り消します。名前列より右のセル、列の右端や行の下の余白をダブルクリックすると親フォルダーに移動します。

ファイル行を右クリックすると既存のファイル用メニュー、一覧本文の余白を右クリックするとフォルダー用メニューが開きます。選択済みの行への右クリックは現在の複数選択に適用します。FastExplorer で使っている既存のメニューを開きます。

背景・列見出し・区切り線・文字色は FastExplorer のテーマに合わせて切り替わります。ポインターを置いた行は淡く、選択中の名前セルは一段濃く表示します。矩形の塗りも選択色に、フォーカスと矩形の枠はテーマの文字色に追従します。

名前セルからファイルをドラッグできます。フォルダーの名前セルへ落とすとそのフォルダーがコピー・移動先になり、他の列や本文の余白では現在のフォルダーが対象です。ファイルのドロップは左右のペイン間と Windows 標準形式にも対応しています。OneDrive 配下では、標準表示と同じアイコンを名前列の隣の「状態」列に表示します。OneDrive の場所を判定してから列を確定して一覧を表示し、同期アイコンは表示範囲内の行だけ取得し、準備ができた分をまとめて表示します。列を非表示にする既存の設定も反映します。

## 起動時間を重視した試作ビルド

Windows x64 では ReadyToRun を有効にした発行版で、初回起動時の JIT コンパイルを減らせます。.NET 10 Desktop Runtime の x64 版が必要です。

```powershell
dotnet publish FastExplorer/FastExplorer.csproj -c Release -r win-x64 --self-contained false -p:EnableFastDataGridTrial=true -p:FastDataGridTrialByDefault=true -p:PublishReadyToRun=true -o ./FastExplorer/bin/FastDataGridTrial/win-x64
& ./FastExplorer/bin/FastDataGridTrial/win-x64/FastExplorer.exe
```

この発行版では環境変数を設定せずに試作表示が有効になります。`FASTEXPLORER_FASTDATAGRID=0` を指定すると標準表示で比較できます。

## Visual Studio での起動

Visual Studio と常駐している FastExplorer を終了します。Developer PowerShell for Visual Studio で FastExplorer のリポジトリを開き、次を実行します。

```powershell
$env:FASTEXPLORER_FASTDATAGRID = '1'
devenv .\FastExplorer.FastDataGridTrial.slnx
```

ソリューション エクスプローラーで `FastExplorer` をスタートアップ プロジェクトに設定して F5 で起動します。試験用ソリューションには FastDataGrid の参照先プロジェクトも含まれるため、Visual Studio がまとめて NuGet を復元できます。試験用ソリューションは試作ビルドを選び、生成ファイルを `FastExplorer/obj/FastDataGridTrial` と `FastExplorer/bin/FastDataGridTrial` に出力します。通常の `FastExplorer.slnx` は MSIX を含む通常開発用です。


## 自動比較

```powershell
dotnet build Tests/TabDisplayRegression/TabDisplayRegression.csproj -c Release -p:EnableFastDataGridTrial=true
$probe = './Tests/TabDisplayRegression/bin/Release/net10.0-windows10.0.22621.0/TabDisplayRegression.exe'
$env:FASTEXPLORER_FASTDATAGRID = '0'
& $probe --fast-data-grid-trial-only
$env:FASTEXPLORER_FASTDATAGRID = '1'
& $probe --fast-data-grid-trial-only
```

各実行は一時フォルダーに実ファイル5,000件を作り、詳細表示へのナビゲーションとレイアウト、スクロール更新、行選択を計測します。時間は UI スレッドがアイドル優先度の処理に到達するまでで、画面に描画結果が提示される時刻とは異なります。試験表示の実行では、分割時に選択・スクロール・ソートが左右で独立すること、左右間のファイルコピー、OneDrive の状態列が対象ペインだけに出ることも検証します。
