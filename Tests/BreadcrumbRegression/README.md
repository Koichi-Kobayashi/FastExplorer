# パンくずリストの表示・パス入力・移動の回帰テスト

Windows / .NET 10 SDK とアプリの参照DLLが必要です。

```powershell
dotnet run --project Tests/BreadcrumbRegression/BreadcrumbRegression.csproj
```

実際のWPFコントロール、既存のボタンテンプレート、WPF UIのLight/Darkリソースを使います。
通常の階層、長い名前、UNC・shellパス、広い幅から狭い幅への変更と復元、現在地の表示領域内への
保持、表示項目と省略項目の対応、メニューからの移動コマンド、文字列・項目変更、左右独立の
レイアウトと1／2ペイン切り替え、ScrollViewer・Home・編集ボタンを含む有限幅の配置を確認します。
アドレス編集モードに完全なパスが残ることも検証します。

任意の出力ディレクトリを引数に渡すと、Light/Darkの表示をPNGに保存します。
アプリ本体は起動せず、ファイル移動、ユーザーの設定・DB・クリップボードの変更は行いません。
実際のマウスによるSplitter操作やページ全体の見た目は、実画面での確認が別途必要です。
