# 投稿前レビュー

## 確認範囲

| 対象 | 照合した版・資料 |
| --- | --- |
| FastDataGrid | `e252d349e219a3c28ed422dbf464cb36939c1b56`（0.3.0）。README、CHANGELOG、`docs/` の設計・互換性・計測資料、テストとベンチマーク |
| Fast Explorer | `a8e534040ce8d7048cfdfe3f88ffb5f884b6084a`。詳細一覧の組み込み、テーマ、列、グループ、Cloud Status、F2 編集、ドラッグ＆ドロップ。撮影に使った Release 実行ファイルの依存関係は FastDataGrid 0.2.0 |
| DataGridPerfLab | `8f99d59`。README と標準 DataGrid の仮想化・ItemsSource 更新・測定コード。描画方式間の実測は FastDataGrid の専用ハーネスで取得 |
| WPF | ローカル `8223378b6` および Microsoft Learn と公式ソース。テキスト列の生成、行・セルのコンテナーとテンプレート、アクセサーのキャッシュ、仮想化 |
| rustyfiles | ローカル `9177399f` の README と Cargo 構成。Rust と GPUI の使用を確認。操作の体感は開発の動機として紹介 |

## 実装状態の整理

- 製品版の本文は `FastDataGrid : Decorator` → `ScrollViewer` → `GridSurface : FrameworkElement, IScrollInfo`。`GridSurface.cs` と `GridSurface.Scroll.cs` を照合。描画グループを Visual の実体として数えていない。DrawingVisual の2層方式は既存の比較経路。
- `56c8272` のテキスト描画位置再利用は現在の描画経路に存在する。行描画を保持する仕組みとテキストキャッシュにはそれぞれ別の保持範囲がある。行範囲、列境界、可視行の通知購読、罫線・ホバー・選択の処理は `Viewport.cs`、`GridSurface.*`、`FastDataGrid*.cs` で照合した。
- `Columns.cs` の PropertyDescriptor キャッシュ、手書きの `ValueSelector`、`Columns.Sorting.cs` の実行時デリゲートを区別した。表示用の動的アクセサーや型付きテキスト変換には調査実装があり、XAML 入力からのビルド時アクセサー生成は将来案。
- ビルド時生成の再調査では FastDataGrid のローカル全ブランチと追跡ブランチの履歴、各プロジェクトと props／targets、生成物、Fast Explorer と DataGridPerfLab、関連候補の BindSample を確認した。FastDataGrid 0.3.0 のライブラリの生成済み C# は SDK の GlobalUsings で、XAML パスからの getter は確認できなかった。テストの XAML は `XamlReader.Parse` で読み、`Binding.Path` を検査する。`BindingBenchmark.cs` の `TypedText` や実行時アクセサーと、`binding-study.md`、`typed-sort-validation.md` の Incremental Generator 設計を照合した。Fast Explorer の `FastExplorer.csproj` は 0.2.0 のパッケージを参照し、`ExplorerPage.FastDataGrid.cs` の列設定は `new Binding(path)` を使用している。
- `781cb2b` のソート用 getter 再利用、`4686b18` の調査、`104a76c` の型付き配列採用、`48ba8c4` の列幅自動調整、`01625fb` の対象ランタイム追加を確認。型付き経路は `int`、`long`、`double`、`decimal`、`DateTime` とそれぞれの nullable を対象にし、条件を満たさない場合は既存経路へ移る。構造体比較器を使う製品経路と .NET 11 固有のランタイム効果、研究用 PoC の計測を区別した。
- `Automation.*` と回帰テストを突合。専用テストは Release / .NET 10 で6,507件の STA アサーションと外部 UIA アサーションが通過した。実際のスクリーンリーダーでの操作や全 IME の挙動は未検証。名前編集とその合成入力対策、ファイルのドラッグ＆ドロップは Fast Explorer の実装として記載した。

## 計測と掲載画像

- 新規マトリクスは各3方式・4件数を測定し、データ準備、最初のコールバック、ウィンドウ表示込み、差し替え、スクロール、入力キュー、メモリ、GC を記録。FrameworkElement とソートは補足測定。比較側にも行・列仮想化と Recycling が入っている。
- 100万行の初回 Rendering の短縮率は `1 − 36.7269 / 148.7199 ≈ 75.3%`。Visual 数はグリッド起点の実測値。1,050要素は50行×10列の概算。モニターへの提示、実アプリの起動時間、Rust／WinUIとの速度比較については結論の対象外。
- 冒頭の5指標は既存の描画マトリクスから計算した。100,000行・最適化 WPF の初回 Rendering は156.9528 ms。本文の156.9 msを157.0 msに訂正した。グラフは元から157.0 ms、詳細表は小数第2位の156.95 ms。描画とメモリのベンチマーク図を同じ JSON で再生成し、SVG／PNG が更新前とバイト単位で一致することを確認した。
- 図の SVG と PNG を生成し、PNG を実際に表示して日本語、矢印、レイアウト、数値の対応を確認した。既存の一覧拡大画像は Release から一覧と件数を切り出したもの。プライベートなパス、ユーザー名、実ファイル名が写っていないことを確認した。
- 全体画面は隔離したタブ・列・お気に入り設定を撮影用ホストから渡し、既存 Release の App とメインウィンドウを起動して撮影した。画面上の FastDataGrid が左右に2個あり、8項目・9項目を表示していることを実行時に確認した。1720×760 px のウィンドウ画像を撮影し、縦タブとナビゲーション、ファイル名・サイズ・種類・更新日時を目視した。パンくずのプライベートな親階層は製品本来の省略表示で隠れており、掲載画像に個人名や実ファイル名は写っていない。
- Fast Explorer の現行 Release ビルドでも標準と FastDataGrid の両モードを検証。初回レイアウトは事前に列挙した1,000件/ペインで観測し、標準120件、FastDataGrid 137件のチェックが通過した。合成ファイル5,000件と子フォルダー1件を使った詳細一覧の操作では、標準105件、FastDataGrid 336件が通過した。ソートやアプリの起動時間はこれらの結果と分けた。撮影用ファイル32件は表示例。

## 公開時に確認する箇所

- Qiita へ PNG を添付し、本文の `images/` 相対リンクを添付 URL に置き換える。本文中のローカル Markdown 資料へのリンクは削除済み。詳細表を公開する場合は、第8節のコメント位置に公開 URL を置く。横長の比較表は Qiita のプレビューでスクロールと見切れを確認する。
- Microsoft Store の製品 ID `9N5BQSLB4NXF` は Fast Explorer の README と Store 連携コードで一致し、英語版のページタイトルも Fast Explorer と確認できた。Store ページ本体は JavaScript を要求するため、公開前に掲載リンクをブラウザーで開いて日本語環境の表示を確認する。
- Microsoft Learn のツリー、レイアウト、コントロール・Binding 最適化、DrawingVisual、WinUI Binding／x:Bind、WPF の DataGridTextColumn、DataGridPerfLab、rustyfiles の公開ページを確認した。各プロジェクトの Git remote は `Koichi-Kobayashi/FastDataGrid` と `Koichi-Kobayashi/FastExplorer`。今回の接続では両リポジトリの匿名閲覧を確認できず、FastDataGrid の現行リビジョンはローカルの追跡ブランチにも出ていなかった。本文のコードに公開未確認のコミット URL は割り当てていない。
- 記事は第1回だけを対象にした。XAML コンパイル済みアクセサー、.NET 11 のソート比較、起動高速化の詳細は続編の候補。投稿、コミット、Push は未実施。
