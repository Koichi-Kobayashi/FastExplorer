# Tab display and file list density regression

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
