# FastDataGrid の詳細表示

FastExplorer は NuGet.org の FastDataGrid 0.2.0 を復元します。使用するバージョンは FastExplorer.csproj の FastDataGridPackageVersion で管理します。FastExplorer のリポジトリから実行します。

```powershell
dotnet build FastExplorer/FastExplorer.csproj -c Release
& ./FastExplorer/bin/Release/net10.0-windows10.0.22621.0/FastExplorer.exe
```

通常版は単一ペインと左右分割ペインのファイル詳細一覧に FastDataGrid を使います。同じビルドで WPF DataGrid の詳細一覧に切り替えるには、`FASTEXPLORER_FASTDATAGRID=0` を設定して新しいプロセスを起動します。起動要求が常駐プロセスに転送される設定では、終了してから起動し直してください。

名前セルの先頭に標準表示と同じファイルアイコンを表示します。Google ドライブや Git などが Windows に登録した Shell オーバーレイは、可視行だけを対象に取得します。選択色は名前セルに付き、サイズ・種類・更新日時・タグの列から矩形選択できます。種類は拡張子、タグはタグ名を文字で表示します。名前セルのダブルクリックまたは Enter で項目を開きます。ヘッダーのドラッグで列を移動でき、クリックで FastExplorer のソート順を切り替えます。 ヘッダーの右端をダブルクリックすると、見出しと表示中のセルに合わせて列幅を調整します。ソート中の列には昇順・降順の矢印を表示します。横罫線・縦罫線は FastExplorer の表示設定に従い、Ctrl＋ホイールで文字・行・アイコンを拡大縮小できます。絞り込みと表示順には既存のファイル一覧を使います。 大きな一覧を列見出しからソートするときは、FastExplorer が型付きのキー配列を作り、バックグラウンドで行番号を並べ替えます。Windows の自然な名前順やフォルダーの優先設定を維持します。ダウンロードのグループ表示、ごみ箱、タグ、ネットワークの詳細一覧も FastDataGrid で表示します。ホームやアイコン表示などは、それぞれの表示を使います。

F2 で選択項目の名前欄を編集できます。Enter で確定し、Escape または入力欄からフォーカスを外すと取り消します。一覧本文の名前列より右のセルや、行・列の外側にある余白をダブルクリックすると親フォルダーに移動します。

ファイル行を右クリックすると既存のファイル用メニュー、一覧本文の余白を右クリックするとフォルダー用メニューが開きます。選択済みの行への右クリックは現在の複数選択に適用します。FastExplorer で使っている既存のメニューを開きます。

背景・列見出し・区切り線・文字色は FastExplorer のテーマに合わせて切り替わります。ポインターを置いた行は淡く、選択中の名前セルは一段濃く表示します。矩形の塗りも選択色に、フォーカスと矩形の枠はテーマの文字色に追従します。

名前セルからファイルをドラッグできます。フォルダーの名前セルへ落とすとそのフォルダーがコピー・移動先になり、他の列や本文の余白では現在のフォルダーが対象です。ファイルのドロップは左右のペイン間と Windows 標準形式にも対応しています。OneDrive 配下では、標準表示と同じアイコンを名前列の隣の「状態」列に表示します。OneDrive の場所を判定してから列を確定して一覧を表示し、同期アイコンは表示範囲内の行だけ取得し、準備ができた分をまとめて表示します。列を非表示にする既存の設定も反映します。

## 起動時間を重視した発行ビルド

Windows x64 では ReadyToRun を有効にした発行版で、初回起動時の JIT コンパイルを減らせます。.NET 10 Desktop Runtime の x64 版が必要です。

```powershell
dotnet publish FastExplorer/FastExplorer.csproj -c Release -r win-x64 --self-contained false -o ./FastExplorer/bin/publish/win-x64
& ./FastExplorer/bin/publish/win-x64/FastExplorer.exe
```

## Visual Studio での起動

Visual Studio と常駐している FastExplorer を終了します。Developer PowerShell for Visual Studio で FastExplorer のリポジトリを開き、次を実行します。

```powershell
devenv .\FastExplorer.slnx
```

ソリューション エクスプローラーで `FastExplorer` をスタートアップ プロジェクトに設定して F5 で起動します。通常のソリューションに MSIX のプロジェクトが含まれます。FastDataGrid は NuGet パッケージとして復元されます。


## 公開前の NuGet パッケージを検証する

FastDataGrid のリポジトリで `dotnet pack src/FastDataGrid/FastDataGrid.csproj -c Release -o artifacts/nuget` を実行します。続いて FastExplorer のリポジトリで、作成したパッケージのフォルダーとバージョンを指定します。

```powershell
$localFeed = (Resolve-Path ../FastDataGrid/artifacts/nuget).Path
dotnet build FastExplorer/FastExplorer.csproj -c Release -p:FastDataGridPackageVersion=0.2.0 "-p:RestoreAdditionalProjectSources=$localFeed"
```

同じプロパティを Visual Studio の MSBuild で MSIX プロジェクトをビルドするときにも使えます。

## 自動比較

```powershell
dotnet build Tests/TabDisplayRegression/TabDisplayRegression.csproj -c Release
$probe = './Tests/TabDisplayRegression/bin/Release/net10.0-windows10.0.22621.0/TabDisplayRegression.exe'
$env:FASTEXPLORER_FASTDATAGRID = '0'
& $probe --fast-data-grid-trial-only
$env:FASTEXPLORER_FASTDATAGRID = '1'
& $probe --fast-data-grid-trial-only
```

各実行は一時フォルダーに実ファイル5,000件を作り、詳細表示へのナビゲーションとレイアウト、スクロール更新、行選択を計測します。時間は UI スレッドがアイドル優先度の処理に到達するまでで、画面に描画結果が提示される時刻とは異なります。試験表示の実行では、分割時に選択・スクロール・ソートが左右で独立すること、左右間のファイルコピー、OneDrive の状態列が対象ペインだけに出ることも検証します。
