# 自然順ソート検証（2026-11-01）

## 調査と変更

- DataGridのSortingは`FileDataGrid_Sorting`がHandledにし、対象タブの`ExplorerViewModel.SortByColumn`へ委譲する。CollectionViewのSortDescriptionsやListCollectionView.CustomSort、独自IComparerでは並べ替えていない。
- 実際の比較は`CreateItemComparison`。通常のList.Sort、大量一覧のArray.Sort、非同期スナップショットのソート、ファイル操作変更の差分反映がこれを共用する。詳細以外の表示モードも同じItems/FilteredItemsViewを使う。
- 初期列挙の`FileSystemService.GetItems`にも独立した名前比較があり、起動時の`StartupDirectoryPrefetch`はその順序を直接表示する。この比較も変更した。
- 従来は名前をOrdinalIgnoreCaseで比較しており、数字も文字単位だった。
- `DisplayFileNameComparer`でshlwapi.dllのUnicode版StrCmpLogicalWを呼ぶ。拡張子を含むNameだけを渡す。絶対パスは自然順比較しない。数値への自前変換・ファイルI/O・新規パッケージはない。
- Windowsの表示順に近づける目的から、.NET NumericOrderingよりWindowsの論理比較を採用。同等と判定された場合だけOrdinalで名前を二次比較し、大小文字等が異なる名前の再ソートを安定させる。既存の同名時FullPath/DeletedDate比較は残す。
- フォルダー優先判定は比較の最初にあり、その後のグループ内比較だけを昇降順で反転する。ごみ箱・ダウンロードを含め既存のフォルダー優先を維持。
- サイズ・日時・拡張子・パス・タグ列の一次比較は変更しない。一次比較が同等のときの名前比較は自然順になる。
- SortColumn/SortAscendingはタブごとのViewModelに保持する。Single/Split左右は独立。既存のDetailsColumnBehaviorによる矢印、選択復元、CaptureSortによるCurrentCell/方向移動位置の復元は変更しない。
- ソート列・方向のディスク永続保存は既存実装にない。タブ内の状態保持、通常フォルダー移動での維持、ネットワークルート/ごみ箱/ダウンロードへの既存の初期ソート切替を維持した。新しい永続化機能は追加しない。
- StrCmpLogicalWは表示専用。識別・永続化・ファイル操作・UI Automationの本体実装は変更していない。

参考: https://learn.microsoft.com/en-us/windows/win32/api/shlwapi/nf-shlwapi-strcmplogicalw
Windowsのバージョン間で比較結果が変わり得るAPIであり、正規順序には使用しない。

## 自動検証

ログはすべてリポジトリのlogs/配下。

| 検証 | 結果 |
| --- | --- |
| 本体Debugビルド | 成功、エラー0。NU1900（NuGet脆弱性情報の通信失敗）警告 |
| 本体Releaseビルド | 成功、エラー0。同警告 |
| NaturalSortingRegression | 389項目PASS |
| RuntimeWarningsRegression | PASS。全列・方向・ビュー・2ソート経路の189比較検証、選択維持、追加/削除/改名、キー操作、バインド警告なし |
| TabDisplayRegression --sort-indicators-only | 10,005項目PASS。Light/Dark × Single/Split × Top/Side、全列切替、矢印、選択、タブの再利用、移動・更新 |

自然順専用テストは基本名の期待順を固定して検証し、先頭ゼロ・複数数字・数字なし・日本語・全角数字・大小文字・拡張子・長い名前・100桁の数字は同じOSのStrCmpLogicalWと二次比較を基準に両方向・両経路を照合する。
当環境の先頭ゼロ昇順は `file001.txt, file01.txt, file1.txt, file2.txt, file10.txt`。
巨大な数値もオーバーフロー例外なくAPIの結果に従う（任意精度整数の数学的順序を独自実装するものではない）。

全7表示モードの公開ソート、フォルダー混在、無効パスのメタデータだけでの比較、空フォルダー、実ファイル監視による追加・改名・削除、別フォルダーへの移動後の再読込を検証。
10万件の名前比較は約1.41秒。1万件の公開非同期ソートでも入力優先Dispatcher処理が実行され、自然順で反映されることを検証した。全ハードウェアでの性能保証や大規模GUI負荷試験ではない。

既存画面テストは初回に古いNuGet解決情報（SQLite 10.0.13と本体10.0.14）でビルド失敗。`-p:NuGetAudit=false --ignore-failed-sources`で依存情報を復元し直した後、警告0・エラー0でビルド・実行成功。プロジェクトの依存バージョンは変更していない。

再実行例（ビルドは-m:1 -nr:false -p:UseSharedCompilation=false、実行は--no-build）:

```powershell
./scripts/Invoke-LoggedCommand.ps1 -Name natural-build -Command @('dotnet','build','Tests/NaturalSortingRegression','-m:1','-nr:false','-p:UseSharedCompilation=false')
./scripts/Invoke-LoggedCommand.ps1 -Name natural-test -Command @('dotnet','run','--project','Tests/NaturalSortingRegression','--no-build')
```

## Windows実入力によるGUI検証

既存Tests/GuiE2Eホストに本番ExplorerPageを表示し、computer-useの@oai/skyからマウス・キーボードの実入力で操作。ユーザー設定/タグDBとは隔離して実行した。本番MainWindowの常駐起動・終了は検証対象外。

- Single/Top: 初期自然順、名前降順、フォルダー優先、昇降順の矢印、名前→サイズ→名前、名前→更新日時→名前を確認。
- file2.txtを選択して降順にしても選択維持。下矢印で次行file1.txtへ移動し、一覧のフォーカスと移動位置が一致した。
- 空の別タブへ切替後、戻ったタブの自然順とfile1.txtの選択が維持された。
- Split/Side: 左右とも自然順で初期表示。左のみ降順にして右の昇順を維持、右も独立して降順に切り替えられた。左右の矢印も一致。
- GUI結果・操作列: logs/gui-e2e/8f35c602-67c0-4b7a-bdf9-934195181ea6/results.json と logs/gui-e2e/d6ea1291-4db4-4a84-a503-1a6d4321c173/results.json。
- Single/SideとSplit/TopはWPF画面自動テストで検証し、実入力の繰り返しは未実施。詳細以外の表示はViewModelで検証し、実入力の繰り返しは未実施。
- Windows標準エクスプローラー画面との同一データによる直接比較は未検証。上記のAPI照合と区別する。
- ドラッグ＆ドロップ、コピー/移動、Undo/Redo等の操作一式の再実行は未実施。これらの処理は変更していない。

## 変更ファイル

- FastExplorer/Helpers/DisplayFileNameComparer.cs
- FastExplorer/Services/FileSystemService.cs
- FastExplorer/ViewModels/Pages/ExplorerViewModel.cs
- FastExplorer/AssemblyInfo.cs（専用回帰テストへのinternal公開）
- Tests/NaturalSortingRegression/NaturalSortingRegression.csproj
- Tests/NaturalSortingRegression/Program.cs
- Tests/RuntimeWarningsRegression/FolderFirstSortingChecks.cs
- Tests/TabDisplayRegression/SortIndicatorChecks.cs
- docs/natural-sorting-validation-2026-11-01.md（本記録）
