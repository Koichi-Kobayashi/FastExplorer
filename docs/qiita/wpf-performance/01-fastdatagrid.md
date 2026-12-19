# WPFは本当に遅いのか？ 自作DataGridで挑むパフォーマンス改善

WPF パフォーマンス改善シリーズ 第1回

## 1. はじめに

C# と WPF で Windows 向けファイルマネージャーの [Fast Explorer](https://apps.microsoft.com/detail/9N5BQSLB4NXF) を開発しています。

ファイル一覧の高速化に取り組むきっかけとなったのは、Rust と GPUI を使った [rustyfiles](https://github.com/gelenmedya/rustyfiles) です。実際に使ってみると、フォルダーを切り替えたときの一覧表示の速さや、スクロールの軽快さに驚きました。

そこで、別の UI フレームワークに移行するのではなく、WPF のまま描画方式を見直すことで、どこまでパフォーマンスを改善できるのかを検証することにしました。

その取り組みの中で開発したのが、独自の一覧表示コントロールである [FastDataGrid](https://github.com/Koichi-Kobayashi/FastDataGrid) です。

ファイル一覧では、大半のセルが短い文字列か小さなアイコンです。編集が必要なのは、たとえば名前を変更している間の1セルだけです。この使い方に絞り、普段の表示をまとめて描画する構成を試しました。

事前生成した100万行のデータを使い、行・列の仮想化とコンテナーの再利用を有効にした最適化済み標準 DataGrid と比較しました。

| 計測項目 | 最適化済み標準 DataGrid | FastDataGrid | 削減率 |
| --- | ---: | ---: | ---: |
| ItemsSource 設定後の初回 Rendering まで | 148.7 ms | 36.7 ms | 75.3% |
| データ差し替え後の Rendering まで | 235.7 ms | 9.7 ms | 95.9% |
| Visual 数 | 1,045 | 43 | 95.9% |
| 管理メモリの累積割り当て | 38.4 MiB | 9.2 MiB | 76.0% |
| スクロール中の Rendering 間隔（p95） | 24.6 ms | 14.4 ms | 41.5% |

100万行は一覧に渡した件数です。両方式とも表示範囲に必要なセルに処理を絞ります。Rendering は WPF 内の観測点で、モニターへのフレーム提示やアプリの起動完了は計測範囲外です。累積割り当ては計測区間に確保された管理メモリの合計で、保持メモリは第8節に別の指標として載せています。

両方式で仮想化を使っても、Visual の数には大きな差が出ました。可視セルを表示するときに、WPF がどんな要素を用意し、どこでレイアウトや描画を行うかをたどると、この差の理由が見えてきます。

## 2. 標準 DataGrid は何を管理しているか

WPF の `DataGrid` は複数選択を扱う `MultiSelector` を継承し、項目に対応する `DataGridRow` と、その中の `DataGridCell` をコンテナーとして管理します。よく使う `DataGridTextColumn` は表示時に `TextBlock`、編集時に `TextBox` を作り、列の Binding を適用します。セルの `ControlTemplate` にある `ContentPresenter` が表示内容を受け持ちます。テンプレートを展開したパネルや装飾も Visual Tree に入ります。

Logical Tree はコンテンツの親子関係を表し、リソース探索などに関わります。Visual Tree は実際の表示構造を含み、テンプレートが作る要素もたどれます。レイアウトでは子に必要なサイズを問い合わせる `Measure` と、確保した領域に要素を配置する `Arrange` が走ります。各要素の `DependencyProperty` にはローカル値、Style の Setter、Trigger などが関わり、セルに適用された `BindingExpression` はソースとターゲットの値の転送を担います。これらがあるおかげで、セル単位の見た目、編集の検証、キーボード操作を組み合わせられます。 [WPF のツリー](https://learn.microsoft.com/en-us/dotnet/desktop/wpf/advanced/trees-in-wpf)・[レイアウト](https://learn.microsoft.com/en-us/dotnet/desktop/wpf/advanced/layout)・[DataGridTextColumn の実装](https://github.com/dotnet/wpf/blob/main/src/Microsoft.DotNet.Wpf/src/PresentationFramework/System/Windows/Controls/DataGridTextColumn.cs)

標準 DataGrid も行と列を仮想化でき、`Recycling` ではスクロールで外れたコンテナーを使い回します。データが100万件でも、100万行ぶんの表示要素を作る必要はありません。それでも表示する範囲では、可視セルに対応する要素がレイアウトやプロパティ更新に参加します。 [コントロールのパフォーマンス最適化](https://learn.microsoft.com/en-us/dotnet/desktop/wpf/advanced/optimizing-performance-controls)

<!-- Qiitaでは次のローカル画像を添付し、URLを置換する -->
![可視セルを描くまでの比較。標準 DataGrid は行・セルの表示要素を使い、FastDataGrid は1つの描画面にまとめる](images/visual-tree-comparison.png)

## 3. 一覧本体の構造を変える

FastDataGrid は `Decorator` を継承し、子に WPF の `ScrollViewer` を持ちます。そのコンテンツが `FrameworkElement` かつ `IScrollInfo` の `GridSurface` です。外側のレイアウトやスクロールバーは WPF が担い、一覧本文の座標と描画は `GridSurface` が担います。行高は固定で、列幅は列レイアウトで管理します。`GridSurface.MeasureOverride` と `ArrangeOverride` でビューポートを更新し、その中をセル要素なしで描きます。

`ItemsSource` や `RowHeight` は依存関係プロパティです。XAML の `ItemsSource="{Binding Files}"` で ViewModel とつなぎ、配色にテーマリソースを使えます。Fast Explorer では WPF-UI のアプリの中で、スクロールのテンプレートと配色リソースをセットしています。

## 4. DrawingContext で一覧を描く

| 比較項目 | 標準 DataGrid | FastDataGrid の既定経路 |
| --- | --- | --- |
| 行の表示 | `DataGridRow` | 行位置ごとの描画グループ |
| セルの表示 | `DataGridCell` と内容要素 | セル矩形に文字・画像を描画 |
| テキスト描画 | テキスト列では `TextBlock` | `FormattedText` と `DrawText` |
| Visual Tree | 実体化した行・セルやテンプレートの子 | 一覧本文は `GridSurface` に集約 |
| レイアウト計算 | 実体化した各要素の Measure / Arrange | 描画面のレイアウトと可視セルの座標計算 |
| テンプレート展開 | 行やセルに適用可 | スクロール部品に WPF テンプレート、本文は直接描画 |
| イベント処理 | 要素のイベント、ルーティング、コマンド | グリッド側で入力を受け、行・列を特定 |
| ヒットテスト | ヒットした要素から行・セルをたどれる | スクロール位置、行高、列境界から算出 |
| 編集時のコントロール | テキスト列では `TextBox` を生成 | 汎用セル編集は未実装。Fast Explorer が名前編集欄を重ねる |
| UI Automation | グリッドやコンテナーのピア | 行・セル・ヘッダーを論理的なピアとして公開 |

50行×10列の可視テキストセルを考えると、標準側は行50、セル500、TextBlock 500で、ここまでで1,050要素です。スクロールバーやヘッダー、プレゼンターはこの概算に含めていません。後半の Visual 実測とは、対象範囲と条件が異なります。

![50行×10列で本文に生成する要素の概算](images/ui-element-comparison.png)

`DrawingContext` に渡すのは、あとで WPF が描画する命令です。セルごとの `FrameworkElement` がなくても、文字・背景・画像を表示できます。WPF の `DrawingVisual` もレイアウトや入力の仕組みを持たない軽量な描画オブジェクトです。FastDataGrid では、ヘッダーと本文にそれぞれ `DrawingVisual` を割り当てる方式を計測用に実装しました。製品の既定経路は `GridSurface.OnRender` と `DrawingGroup` です。 [DrawingVisual の使い方](https://learn.microsoft.com/en-us/dotnet/desktop/wpf/graphics-multimedia/using-drawingvisual-objects)

`GridSurface.OnRender` の保持描画の分岐を抜粋します。

```csharp
var style = GetStyle();
if (UsesRetainedScroll)
{
    UpdateRetainedScene(style);
    DrawRetainedScene(context, style);
    return;
}
```

`UpdateRetainedScene` が行や列の可視範囲を追跡し、`DrawRetainedScene` が `context.DrawDrawing(retainedCells)` などで各レイヤーを合成します。罫線や選択背景を描く順序もここで決まります。

## 5. セルの値をどう取り出すか

標準 WPF の Binding はパス、ソース、ターゲット、変換、通知を一つの仕組みで扱います。CLR プロパティ、プロパティ記述子、依存関係プロパティなどで解決経路が異なり、アクセサーのキャッシュもあります。値が変化するたびに常にリフレクションで名前を検索するわけではありません。 [WPF のデータバインディング最適化](https://learn.microsoft.com/en-us/dotnet/desktop/wpf/advanced/optimizing-performance-data-binding)

| 比較項目 | WPF `Binding` | WinUI 3 `Binding` | WinUI 3 `x:Bind` | FastDataGrid の列 |
| --- | --- | --- | --- | --- |
| 解決のタイミング | 実行時 | 実行時 | ビルド時に参照を検査、値は実行時 | パス解決と取得は実行時 |
| リフレクション・コード生成 | ソース型に応じた解決とキャッシュ | 実行時のパス解決。アクセス経路は型などに依存 | XAML コンパイラーがアクセスコードを生成 | 表示は `PropertyDescriptor` をキャッシュ。ソートは条件付きで実行時に `CreateDelegate`。XAML アクセサーのビルド時生成は設計案 |
| 型安全性 | 文字列パスは実行時検証 | 同左 | コンパイル時に参照を検査 | パスは実行時。C# のデリゲート内部は型検査あり |
| BindingExpression | WPF の式をターゲットに適用 | WinUI のバインディング式 | 生成クラスで更新 | 本体の依存関係プロパティは WPF の式を利用可。描画セルには式を作らない |
| 初期化・取得の仕事 | 接続、パス解決、通知、変換 | 同種の実行時処理 | 生成コードの初期化、プロパティ参照、必要な通知登録 | 可視セルを読み取り、文字列や画像へ変換 |
| ボックス化 | 値型が `object` 経路を通る場合に発生 | 変換などで `object` を経由すれば発生 | 直接アクセスでは型を保てる。変換経路に依存 | 表示の `object?` 経路では発生し得る。対応するソートキーは型付き配列で保持 |
| 通知 | モードに応じて DP や INPC など | モードに応じて通知 | 既定は `OneTime`。追従は `OneWay` などを指定 | 可視行のルートの INPC を弱参照で購読 |
| XAML | `{Binding Name}` | `{Binding Name}` | `{x:Bind ViewModel.Name}` | 列に `Binding="{Binding Name}"` |
| Native AOT | WPF アプリとしての対応が前提 | 実行時メタデータの保持と SDK の制約に依存 | 生成コードが動的なパス解決への依存を減らす | WPF 上で動作。ライブラリとしての AOT 対応は未検証 |

[WinUI の Binding](https://learn.microsoft.com/en-us/windows/apps/develop/platform/xaml/binding-markup-extension)・[WinUI の x:Bind](https://learn.microsoft.com/en-us/windows/apps/develop/platform/xaml/x-bind-markup-extension)・[Native AOT の制約](https://learn.microsoft.com/en-us/dotnet/core/deploying/native-aot/)

FastDataGrid は、列の `Binding` を値取得と表示変換の設定として解釈します。パス、コンバーター、`StringFormat` などが使えます。たとえば次の書き方です。

```xml
<fast:FastDataGrid ItemsSource="{Binding Files}" RowHeight="28">
    <fast:FastDataGrid.Columns>
        <fast:FastDataGridTextColumn Header="名前" Width="250"
                                     Binding="{Binding Name}" />
    </fast:FastDataGrid.Columns>
</fast:FastDataGrid>
```

`fast` は `clr-namespace:FastDataGrid;assembly=FastDataGrid` です。0.3.0 の表示経路は、型と名前から解決した `PropertyDescriptor` を列ごとにキャッシュし、描画時に `GetValue` を呼びます。C# で指定する `ValueSelector` はパスより優先されます。デリゲートの中では型付きでプロパティを読めますが、戻り値は `object?` なので、値型をそのまま返すとボックス化します。製品のソート経路では、一部の直接 CLR プロパティに `CreateDelegate` で実行時に結合します。

ベンチマークの試作では、手書きの型付き getter で文字列に整形してから `ValueSelector` に返す方式や、式木・`DynamicMethod` でアクセサーを実行時に作る方式を比較しました。XAML の `Page` を MSBuild から `AdditionalFiles` に渡して Roslyn の Incremental Generator に処理させる構想は設計資料にあります。0.3.0 と Fast Explorer の組み込みを確認した範囲では、生成器の実装やビルドへの組み込みは確認できませんでした。WPF が生成する BAML や `InitializeComponent` と、WinUI 3 の `x:Bind` が生成するプロパティアクセスコードも、役割が異なります。Fast Explorer の詳細一覧では、列に `Binding` を設定するほか、一部の列で C# のセレクターを使っています。

![WPF Binding、WinUI 3 x:Bind、FastDataGridの値取得経路](images/binding-comparison.png)

## 6. 可視範囲と描画を保持する

グループを使わない固定行高の一覧は、本文の縦オフセットを `y`、行高を `h`、固定ヘッダーを除く高さを `v` とすると、`floor(y / h)` から `ceil((y + v) / h)` の手前までを描画します。横方向は列の累積境界を保持し、ビューポートの左右を二分探索します。ヒットテストも同じ座標を使うため、端の行や列が一部だけ見えている状態にも対応できます。グループ化された一覧は見出しを含む配置から範囲を求めます。

![FastDataGrid が描画する可視行と可視列の交差部分](images/virtualization.png)

縦スクロールで前後の可視行が重なれば、重なった行の `DrawingGroup` を再利用します。出ていく行の描画を捨て、新しく入ってきた行だけ値を取得して描きます。可視範囲が同じ間は平行移動で対応し、縦スクロールではヘッダーの描画を維持します。横スクロールで可視列の範囲が変わると行描画を組み直します。スクロール要求は Dispatcher の Render 優先度でまとめ、最後のオフセットを適用します。

![3行の可視範囲が1行移動するときの再利用](images/scroll-rendering.png)

テキストの描画キャッシュは最大4,096件です。書体、DPI、ブラシ、言語などが変われば無効化されます。可視行の `INotifyPropertyChanged` も描画の再評価につながります。ネストしたプロパティの変更は、行モデル側から通知を上げる必要があります。整形済みの描画を保持すれば割り当てを減らせますが、キャッシュのぶん保持メモリは増え得ます。

ここでの仮想化は、表示する UI の範囲を絞るものです。100万行を渡せば、そのデータは呼び出し側が用意します。索引付きコレクションは直接読む一方、索引のない `IEnumerable` は配列に展開します。必要なページだけ取得するデータ仮想化はアプリ側の別の設計です。

![FastDataGridの値取得、描画、入力とUI Automation](images/architecture.png)

## 7. ソートは描画と別に考える

本体のソートは、元コレクションを動かさずに表示行と元行の対応を作ります。表示用の文字列に変換する前のキーを UI スレッドで分割取得し、比較と行番号の並べ替えをバックグラウンドに渡します。新しい要求やソースの変更時は進行中の要求を取り消します。キー取得が UI に残るので、重い getter を置けば応答には影響します。

`104a76c` で、条件を満たす直接 CLR プロパティのソートに型付きキー配列と構造体比較器が入りました。同じ型の数値・日時などでは `TValue[]` に格納でき、キー1個ずつのボックス化を避けられます。混在型、独自セレクター、複雑なパスなどには既存の取得・比較経路があります。大きな文字列ソートでは、条件とメモリ上限の範囲で照合キーを並列に準備します。方向を切り替えるときは、新しいキーで前回の順序がまだ有効か調べ、同値グループ内の順序を保ったままグループの並びを反転できます。

現行の .NET 向け型付き経路は `Span.Sort` を呼び、.NET Framework 4.8 では `Array.Sort` を使います。.NET 11 側の変更は既存のジェネリックな `Span.Sort` で構造体比較器のボックス化を避けられる実装です。研究用 PoC は .NET 10 と .NET 11 でキー配列・比較器の効果を切り分けた別の測定です。たとえば同じ構造体比較器で512要素をソートした対照試験では、平均30.957 → 6.017 µs、割り当て88 → 0 Bでした。この数値は配列のコピーを含む比較器の試験に対応します。 [.NET 11 のパフォーマンス改善](https://devblogs.microsoft.com/dotnet/performance-improvements-in-net-11/)

## 8. 同じ WPF ウィンドウで測る

<!-- BEGIN BENCHMARK -->
Windows の同じPCで、標準 DataGrid、セルのテンプレートを薄くした最適化 DataGrid、FastDataGrid 0.3.0 を Release ビルドで比較しました。仮想化とコンテナー再利用は標準側の両条件で有効です。各方式に同じ7列の合成データを渡し、行高、フォント、ウィンドウ寸法、DPI を揃えました。編集や列操作の使い勝手は比較の対象外です。

| 行数 | 標準 DataGrid | 最適化 DataGrid | FastDataGrid |
| ---: | ---: | ---: | ---: |
| 1,000 | 203.9 ms | 158.8 ms | 34.6 ms |
| 10,000 | 180.0 ms | 156.9 ms | 35.2 ms |
| 100,000 | 168.6 ms | 157.0 ms | 34.6 ms |
| 1,000,000 | 169.0 ms | 148.7 ms | 36.7 ms |

表は、表示済みの空グリッドに `ItemsSource` を設定してから最初の WPF `CompositionTarget.Rendering` までの時間です。初回試行を除いた9回の中央値で、データ生成は計測から分離しました。掲載値は元データから小数第1位に丸め、冒頭の削減率は丸める前の値から計算しました。コールバックは WPF 内の観測点です。モニターにフレームが提示される時刻や、画面に描画された全内容を観測するには別の測定が必要です。

100万行では、最適化済み標準 DataGrid の148.7 msから36.7 msへ、約75%短縮しました。差し替えは235.7 → 9.7 ms、スクロール中の Rendering 間隔の p95 は24.6 → 14.4 msでした。一方、新しいウィンドウの表示を含む区間は295.1 → 306.6 msでした。コントロールにデータを渡す区間を短縮しても、ウィンドウを開く時間まで同じ比率で短くなるわけではありません。

![データ件数別の初回Renderingまでの時間と100万行のスクロール描画間隔](images/benchmark-rendering.png)

同じ100万行で、Visual Tree は最適化済み標準の1,045要素に対して43要素でした。設定・差し替え・スクロールを含む区間の管理割り当ては38.4 → 9.2 MiBです。Private Bytes の増分は9.3 → 8.7 MiBで、割り当てほどの差は出ていません。フル GC 後の管理ヒープ増分は0.50 → 1.65 MiBでした。積み上がった割り当て量と、その時点で保持している量を分けて読むと、描画を保持する設計を評価しやすくなります。

![100万行のVisual個数、Private Bytes増分、管理割り当て](images/benchmark-memory.png)

補足計測では100万行の名前列を昇順に並べ替え、順序確定までの中央値が標準9.16秒、最適化済み標準9.37秒、FastDataGrid 1.18秒でした。標準側は `SortDescriptions`、FastDataGrid 側は `SortAsync` で開始しています。文字列のソートなので、数値キーを型付き配列にした効果を測る試験とは別です。

スクロールはプログラムで連続要求を送り、Input 優先度のコールバックまでの遅延も測りました。FastDataGrid では要求したオフセットが描画内容に反映されたことを判定してから Rendering を採取しています。標準側の Rendering には同等の内部判定がありません。
<!-- ベンチマークの詳細資料を公開する場合は、公開URLへのリンクをここに追加 -->
<!-- END BENCHMARK -->

## 9. Fast Explorer で使う

Fast Explorer は単一ペインと左右分割ペインのファイル詳細一覧に FastDataGrid を組み込んでいます。名前列にはアイコンと文字を出し、Shell オーバーレイや OneDrive の状態アイコンは可視範囲に絞って取得します。一覧の配色、選択、スクロールバーにはアプリのテーマ資源を使います。ヘッダークリックはアプリのソート処理につなぎ、自然なファイル名の順序やフォルダー優先の設定を維持します。

[Fast Explorer - Microsoft Store](https://apps.microsoft.com/detail/9N5BQSLB4NXF)

![Fast Explorer の全体画面。ナビゲーションメニュー、縦タブ、左右の分割ペインに Projects と Documents を表示](images/fast-explorer-full.png)

全体画面では、左ペインに Projects、右ペインに Documents を開いています。両ペインとも縦タブと FastDataGrid の詳細一覧を表示しています。ファイル名、サイズ、種類、更新日時は撮影用のサンプルです。

![Fast Explorer で合成ファイルを表示した詳細一覧の実機キャプチャ](images/fast-explorer.png)

どちらも FastDataGrid 0.2.0 を参照する Fast Explorer の Release ビルドで撮影しました。同じ製品ビルドの回帰テストで、1,000件ずつを事前に列挙してからウィンドウを開くと、詳細一覧の初回レイアウトの中央値は単一ペインで681.7 → 221.5 ms、分割ペインで1,323.7 → 317.4 msでした。別の5,001項目の詳細一覧では、スクロール要求からレイアウトと Dispatcher のアイドル処理までの中央値が123.2 → 8.7 msでした。後者は各方式1プロセスで30回操作した結果です。

同じビルドでも、`FASTEXPLORER_FASTDATAGRID=0` をセットして新しいプロセスから起動すれば、標準 WPF DataGrid の詳細表示に切り替えられます。合成データによる上の測定は一覧コントロールの比較です。ファイル列挙、アイコン取得、アプリ起動の所要時間は別々に測る必要があります。

## 10. 独自描画で必要になる実装

入力を1枚の描画面で受けると、クリック位置を行・列に変換し、選択範囲、キーボードナビゲーション、フォーカス表示を同期する責任が生まれます。FastDataGrid は行選択と複数選択、矩形選択、ヒットテストを備えています。Fast Explorer はその上に、名前セルからのドラッグ開始、フォルダーやペインへのドロップなどのアプリ仕様を実装しています。

名前変更では可視セルの文字領域に WPF の `TextBox` を重ねています。日本語変換中のキーを編集確定に使わないよう、テキスト合成イベントも扱います。スクロールや列幅変更で編集欄が動くときの座標調整とフォーカスの復帰もアプリ側の仕事です。

UI Automation には `Grid`、`Table`、`Selection`、`Scroll` などを公開し、セルの名前や行・列の位置を論理ピアで返します。テストではスクロール、テーブル、仮想化項目とピアの寿命を確認しています。キーボード操作や支援技術から見える範囲には、描画の速度とは別の検証が必要です。

任意のセルテンプレート、データ検証付きの双方向編集、可変行高などを多用する画面なら、標準 DataGrid の既存機能を使う方が実装と保守を小さくできます。読み取り中心で描画内容を絞れる一覧では、仮想化に加えて可視セル1個あたりの仕事を減らす設計を検討できます。

## 11. おわりに

同じ WPF の中でも、セルごとの要素で機能を提供する構成と、一覧本文に必要な内容をまとめて描く構成では、表示のたびに扱うオブジェクトと更新範囲が変わります。今回の比較を出発点に、表示、操作、編集のうち、対象の画面でどこまで汎用性が必要かを決めると、削れる部分が見えてきます。

## 参考資料

- [WPF 公式ソース](https://github.com/dotnet/wpf)
- [WPF の DrawingVisual](https://learn.microsoft.com/en-us/dotnet/desktop/wpf/graphics-multimedia/using-drawingvisual-objects)
- [WPF のコントロール最適化](https://learn.microsoft.com/en-us/dotnet/desktop/wpf/advanced/optimizing-performance-controls)・[データバインディング最適化](https://learn.microsoft.com/en-us/dotnet/desktop/wpf/advanced/optimizing-performance-data-binding)
- [WinUI の Binding](https://learn.microsoft.com/en-us/windows/apps/develop/platform/xaml/binding-markup-extension)・[x:Bind](https://learn.microsoft.com/en-us/windows/apps/develop/platform/xaml/x-bind-markup-extension)
- [.NET 11 のパフォーマンス改善](https://devblogs.microsoft.com/dotnet/performance-improvements-in-net-11/)
- [DataGridPerfLab](https://github.com/Koichi-Kobayashi/DataGridPerfLab)・[rustyfiles](https://github.com/gelenmedya/rustyfiles)
