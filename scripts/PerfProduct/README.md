# Fast Explorer の性能比較を再現する

[技術報告書](../../docs/performance-product-20261220-ja.md) と [旧計測器](../PerfAudit/) を併用する。Windows x64 の対話セッション、PowerShell 7、.NET SDK、Visual Studio の Desktop Bridge、Node.js 22 以降、隣接する wpfui の Release 成果物、復元済みの NuGet キャッシュを使う。コマンドはリポジトリ直下から実行する。新規の作業コピーを推奨する。既存の logs は消さない。

## データと実行の分離

- 作業領域は `logs/perf20/`。旧版は `git archive 6bf9060` から取得する。比較対象のファイルだけを作業ツリーからコピーし、単独評価用には該当コードを部分的に旧版へ戻す。文字列の目印が変わったときはパッチ箇所を確認する。
- `Build.ps1` は変種ごとの新規ディレクトリを要求する。計測コードを挿入したコピー内で LocalApplicationData の参照を profile へ移す。通常の製品設定や配布物には計測コードを含めない。アプリを直接起動せず `Run.ps1` を使う。操作用のファイルは実行ごとに新しいディレクトリへ作る。
- テストは専用コピーをビルドする。試験プロセスの TEMP と TMP も隔離する。対象はこの報告の検証済みプロジェクトを想定している。テストの終了後に実行用の PowerShell を閉じる。失敗時も stderr、stdout、ビルド出力と試験データを確認する。メニューやキーボードフォーカスを使う試験は他の GUI 試験と重ねない。
- 操作測定中はビルドや他の負荷試験を実行しない。試行を追加するときは既存の番号を避けて `-Offset` を指定する。初回を含む TSV を保存する。集計時に同じ系列の試行を混ぜない。

## 再実行例

```powershell
# 既存データがある場合は 5 フォルダーの件数・内容が変わっていないことを確認する
./scripts/PerfAudit/Fixture.ps1
foreach ($variant in 'before','direct','ordered','search','crumb','lab','final') {
    ./scripts/PerfProduct/Build.ps1 $variant -Baseline:($variant -eq 'before')
    if ($LASTEXITCODE) { throw $variant }
}
./scripts/PerfProduct/Order.ps1
./scripts/PerfProduct/Run.ps1 before,direct,ordered Nav -Offset 1
./scripts/PerfProduct/Run.ps1 ordered Watch -Loops 8
./scripts/PerfProduct/Run.ps1 ordered Stress -Loops 101
./scripts/PerfProduct/Run.ps1 ordered Passive
./scripts/PerfProduct/Run.ps1 ordered Extra
./scripts/PerfProduct/Run.ps1 lab Trial -Loops 9
./scripts/PerfProduct/Run.ps1 ordered,search Search -Loops 8 -Offset 1
```

`before` は旧版、`direct` は初期二重ソート削減、`ordered` は整列確認までを含む。これに検索だけを加えたものが `search`、パンくずだけを加えたものが `crumb`。製品変更の統合が `final`。試験専用の `lab` はタブとバッファーの方式を同一プロセスで交互に変える。初期に棄却した DataContext 版は作業領域の lab/src にのみ残した。再作成時には修正後のパンくずになる。

```powershell
# 単一 MIBC は既存の logs/startup-mibc-study/profiles/net10/single.mibc が必要
./scripts/PerfProduct/Build.ps1 start -Baseline -Publish
./scripts/PerfProduct/Run.ps1 normal,composite,single Start -Rounds 6
./scripts/PerfProduct/Build.ps1 integrated -Publish
./scripts/PerfProduct/Run.ps1 normal,integrated Integrated -Rounds 6
# WAP は署名・インストール・公開を行わない
./scripts/PerfProduct/Package.ps1
./scripts/PerfProduct/Inspect.ps1
./scripts/PerfProduct/Compare.ps1
```

`Compare.ps1` は Nav、Search、Daily、Extra の系列 2 と、修正版パンくずの Daily 系列 1 を実行し、以下の集計も行う。起動に必要な MIBC がない場合は既存プロファイルを別のデータで代用しない。手元で測れる操作だけの集計は Summary 単体でも可能。

今回の実測では Daily 系列 2 が途中で設定ファイルのアクセス拒否となり、系列 3 で同じ条件を再実行した。さらに系列 4 はプロセスの順番を逆にして 20 周、Extra 系列 5 は両方の ZIP 工程計測を揃えて追試した。現在のビルドスクリプトは before を新規作成する場合にも ZIP 工程を記録する。

```powershell
./scripts/PerfProduct/Run.ps1 final,before Daily -Offset 3 -Loops 12
./scripts/PerfProduct/Run.ps1 before,final Daily -Offset 4 -Loops 20
./scripts/PerfProduct/Build.ps1 matched -Baseline
./scripts/PerfProduct/Run.ps1 final,matched Extra -Offset 5
```

```powershell
node scripts/PerfProduct/Summary.mjs
node scripts/PerfProduct/Chart.mjs
./scripts/PerfProduct/Export.ps1
```

Export はプロファイル、生成したファイル群、実行バイナリを除き、比較表、グラフ、元の時刻列、試験と発行のログを measurements.zip にまとめる。再出力には `-Name` で別の名前を指定する。

## 回帰試験の例

```powershell
./scripts/PerfProduct/Test.ps1 core NaturalSortingRegression,BreadcrumbRegression,FolderLoadRegression,ExplorerStateRegression,StartupResponsivenessRegression
./scripts/PerfProduct/Test.ps1 tabs TabActivityRegression,GroupingTabTransferRegression,DragDropRegression,TabDisplayRegression,UiWorkRegression
./scripts/PerfProduct/Test.ps1 state NetworkRegression,PersistenceRegression,ResidentRegression,SortingTagHistoryRegression
./scripts/PerfProduct/Test.ps1 files FileOperationsRegression,ArchiveExtractionRegression,ArchiveCompressionRegression
```

ArchiveCompressionRegression は 4 GiB を超えるファイルも扱う。十分な空き容量を用意する。複数回の実行には別の試験名を付ける。 `-ReuseBuild` は同じ Area で製品コピーが変わらない場合のテスト再ビルドに限る。

## 出力

- `変種/スイート-アプリ-系列/run-*.tsv` に起動マーカー、操作の生値と時刻列を保存する。`.order` は順序込みの全パスの SHA-256、`.weak` は周回、弱参照の生存数、累計、開いたタブ数。Nav の同一条件でハッシュ差があれば集計を停止する。
- `samples.csv` は初回込み、`summary.csv` は通常 round 1 以降の中央値、最大経過時間 max、最大入力待ちの最大値 worst。1 回だけの resumeFrame はその値を示す。CPU 時間の単位は ms、メモリは MiB。未挿入のマーカーに由来する個数 0 は欠測として扱う。
- `comparison.csv` は同一条件・同じ周回番号で短縮した回数 wins と中央値差を示す。正の percent が短縮。 `comparison.svg` は所要時間の増減を表示するので短縮は負。 `images.csv` は MSIX 内と発行先の PE 検査。すべてリポジトリ直下の logs/perf20 内に生成する。
