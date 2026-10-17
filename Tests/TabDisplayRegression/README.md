# Tab display and file list density regression

## 実ページの起動時一覧表示

```powershell
dotnet run --no-build --no-restore --project Tests/TabDisplayRegression -- --split-startup-only --test-root C:/Users/kobayashi/source/repos/FastExplorer/Tests/TabDisplayRegression/bin/test-data
```

本物のExplorerPage・Sideタブ・詳細表示を、画面外のウィンドウで計測します。単一ペインは3,000件、分割ペインは左右それぞれ別の3,000件を読み込みます。ファイルと設定は隔離し、タグ照会は代替処理にします。表示時間、最初の行、入力タイマー、実体化された行数を記録し、左右の読み込みが各1回であることと、表示後の選択を保持することを確認します。

2026-10-17の起動時先読みも組み込み、ページ生成前に選択フォルダーの列挙を開始します。実際の単一・左右分割ページがその結果を消費することと、別処理になった初回タグ取得の完了を確認します。3,000件の実行は15チェックです。

`--pane-counts` を併用すると、普段の件数を含む10・50・200・1,000件の単一・分割ページを確認します。8ケース・49チェックが成功しました。少数件でも初回の行描画には数百msかかり、件数が小さければ描画全体が比例して速くなるわけではありません。件数ごとの方式切替によって不要な分割待ちを省きますが、初回描画自体の負荷は別に残ります。短い実行でもキューに入れた入力が処理されることを検証し、タイマー回数を性能の基準にはしません。

2026-10-12の比較:

| ページ | 変更前の一覧表示 | 初回通知をまとめた後 | 作成した行 |
| --- | ---: | ---: | ---: |
| 単一、3,000件 | 1,950ms | 707ms | 20行 |
| 分割、左右各3,000件 | 2,771ms | 1,011ms | 左右合計38行 |

ページの構築・空の初期レイアウトは別に記録します。単一ページを先に作るため、分割ページの構築では共有リソースが既に読み込まれています。この表は一覧読み込みの比較であり、プロセス起動全体や物理的なマウス移動の測定ではありません。初回の行描画には約400～500msの入力タイマー間隔も観測されており、この測定から初回描画の停止がすべて解消したとは判断できません。

Build serially, then run the density checks with an explicit isolated settings directory:

```powershell
dotnet build Tests/TabDisplayRegression --no-restore -m:1 -nr:false
dotnet run --no-build --project Tests/TabDisplayRegression -- --density-only --test-root C:/Users/kobayashi/source/repos/FastExplorer/Tests/TabDisplayRegression/bin/test-data
```

The test creates a unique child directory under `--test-root`, redirects the shared settings service and every test service there, verifies that the real user settings bytes and modification time are unchanged, and removes its child directory on completion. `--test-root` may be changed to another writable test directory. Without that argument the existing system temporary directory is used.

The density checks use actual offscreen WPF ExplorerPage layouts. They cover all densities, Single/Split and Top/Side, independent zoom, font/icon limits, dormant tabs, settings compatibility and invalid density values, persistence/restart, live Appearance selection, virtualized rows, rename editor sizing, wrapped tags, and all non-details view modes. The three `density-*.png` renders are written to the test executable's output directory.

Run the existing complete suite by omitting `--density-only`. Physical DPI at 100%, 125%, and 150%, monitor transitions, actual Ctrl/wheel input, IME composition, and Enter/Escape rename interaction still require interactive verification. Offscreen rendering is not physical DPI verification.

タイトルバー統合後のページ配置だけを確認する場合は、`--page-layout-only` を指定します。
既存のCheckLayoutとCheckPageをLight/Darkで実行し、Single/Split × Top/SideのBreadcrumb・ツールバー・タブ・一覧配置を確認します。

同じ実ページで、コマンド完了後のフォーカス復元と選択保持を再現し、余白の最初のダブルクリックが親への移動を1回要求すること、項目上のダブルクリックはその項目を開くことも確認します。

今回のコマンド後の操作・ペイン外周枠だけを検証するには `--command-navigation-only` を指定します。Light/Dark、Single/Split × Top/Sideで実ページのコマンド後フォーカス、選択ありの余白ダブルクリック、項目上のダブルクリック、ペイン外周FocusVisualStyleを確認します。

`--interactive-command-navigation` は一時フォルダーと隔離設定で実マウス操作用の画面を開きます。`--split` を併用するとSplit＋Sideで右ペインに `r cd` を入力済みの状態になります。入力欄をクリックしてEnterを押し、移動先の余白をダブルクリックして確認します。画面を閉じると終了します。
