# 実行時警告の回帰確認

Windows / .NET 10 SDK で、リポジトリのルートから実行します。
FastExplorer と同じ Chappy / Wpf.Ui の DLL が必要です。

```powershell
dotnet run --project Tests/RuntimeWarningsRegression/RuntimeWarningsRegression.csproj
```

- 通常の exe 起動では Store 更新確認をスキップし、first-chance 例外を発生させないこと。
- ExplorerPage.xaml の単一・分割ペイン双方から実際の選択用トリガーと BindingProxy を読み込む。
- FullRow 選択、選択解除、1列目のみの強調設定の切り替え、列順変更を確認する。
- 非表示の WPF 描画元でスクロールによる行の仮想化・再利用と一覧の切り離し・再接続を実行する。
- 親要素のない行・セルにもスタイルを適用し、バインディングの Warning / Error が出ないことを確認する。
- 通常・分割ペインで使う横スクロール用テンプレートを明暗テーマ・6種類のレイアウト拡大率で確認する。
- 横スクロールバーのつまみの左右ドラッグをWPFイベントで実行し、小数のスクロール位置でも動作することを確認する。
- 実際の読み取り専用ヘッダーオフセットへエラーログと同じ負数を設定し、幅を0に補正して正の幅は保持することを確認する。
- ListView・DataGridのHome/End、Ctrl/Shift併用、表示順・フィルター、0件・1件、仮想化された末尾項目への選択・フォーカス・スクロールを確認する。
- 別ペインの選択を保持し、パス・検索入力やDataGrid内の編集TextBox、既存の矢印・PageDown・F2を横取りしないことを確認する。

ユーザーの設定やファイルには変更を加えません。画面全体の操作や MSIX での Store 更新確認は別途確認が必要です。
