# フォルダー並び順設定の検証（2026-11-01）

## 実装

従来のDataGrid.SortingはHandledにしてタブのExplorerViewModelへ委譲し、CreateItemComparisonでフォルダー優先を先に判定した後、指定列と名前・パス・削除日時の二次比較を実行していた。昇降順はグループ内比較だけを反転していた。CollectionViewのSortDescriptions/CustomSortは使わない。初期列挙のGetItemsにもフォルダー優先比較がある。

今回、その種類の前後関係だけをDisplayItemGroupingへ集約した。

| 設定 | 昇順 | 降順 |
| --- | --- | --- |
| AlwaysFoldersFirst（方式A・既定） | フォルダー→ファイル | フォルダー→ファイル |
| Explorer（方式B） | フォルダー→ファイル | ファイル→フォルダー |

同じ種類の中は従来どおり選択した列・方向で比較する。StrCmpLogicalWと同等時のOrdinal比較を行うDisplayFileNameComparerは一切変更していない。サイズ・日時・拡張子・パス・タグの一次比較も変更していない。

初期列挙は名前昇順なので両方式のグループ順は同じ。既存の起動時先読みもそのまま使用できる。通常の読み込み、再ソート、ファイル監視・操作後の差分反映は現在のモードを固定して共通比較する。

既存「一覧とタブ」の表示密度の次に、ComboBoxと方式別説明文を追加した。新規画面や依存パッケージは追加していない。
WindowSettings.FolderSortMode（0=A、1=B）を既存JSONへ保存する。欠落・未定義の数値はA。SettingsViewModel→WindowSettingsService.SetFolderSortMode→既存の原子的JSON保存→変更イベントの順で処理する。

全タブが共有の設定サービスを購読し、現在の項目をSortItems/PendingSortで再配置する。フォルダー再列挙やアイコン取得は要求しない。閉じたタブは購読解除する。ソート列・方向やタブ選択・Split状態は変更しない。既存のソート列・方向はタブのメモリ内状態で、ディスクへの永続化は元々存在しないため追加していない。

FolderSortStateBehaviorは詳細表示/その他表示のSingle/Split双方に接続した。設定変更前のCurrentCell・選択集合・既存CaptureSortによる操作位置を記録し、並べ替え後に復元する。新しいキー/マウス操作、DataContext変更、Unloaded後は古い復元を適用しない。セルへのフォーカス復元が複数選択を縮小するケースをテストで検出し、選択集合を最後に復元するよう修正した。UI Automationやファイル操作本体は変更していない。

## 自動検証

- Debug/Release: 警告0、エラー0でビルド成功（NuGetAudit=false、既存キャッシュ利用）。
- NaturalSortingRegression: 12,856項目PASS。既存の自然順389項目に、両方式×9列×昇降順×通常/大量経路、グループ以外の順序不変、比較の対称性/推移律、新規/旧/不正設定、A↔B、保存と再読込、別タブの独立状態を追加。
- 両方式/両方向で実ファイル監視を使用し、作成・削除・ファイル改名・フォルダー改名・別フォルダーへ移動後の再表示を検証した。
- 10万件の自然順比較は約1.88秒。既存の1万件公開ソートとDispatcher入力優先処理の共存もPASS。今回、全ハードウェアでの速度やUI負荷の保証を意図する測定ではない。
- 新しい画面テスト --folder-sort-only: 289項目PASS。Single/Split左右 × Top/Side × 全7表示モード、モード即時反映、複数選択、CurrentCell、キーボードフォーカス、列・方向・矢印・レイアウト維持。
- 既存 --sort-indicators-only: 10,007項目PASS。Light/Darkの全列・昇降順・矢印・タブ/ペイン独立性を再検証。
- RuntimeWarningsRegression: PASS。全列・方向・2経路の189比較検証、公開ソート・選択維持・追加/削除/改名、ListView/DataGridのキー操作、両グリッドのスクロールとレイアウト、バインド警告なし。
- 設定UI: 日本語/英語で実際のFileListSettingsPageを表示し、ComboBoxの双方向反映と説明文を検証。8言語すべてについて5キーが重複なく存在することを確認。
- 既存ユーザー変更がある8つの翻訳ファイルについて、今回追加した5キーを除去すると作業前バックアップとバイト単位で一致することを検証。

ログ例:

- logs/folder-sort-debug-20261101-185837-d8b6dddb.log
- logs/folder-sort-release-20261101-190547-4449e380.log
- logs/folder-sort-natural-final-20261101-190943-d263c881.log
- logs/folder-sort-ui-final-20261101-191246-f3634201.log
- logs/folder-sort-existing-indicators-20261101-191402-3b84f9ea.log
- logs/folder-sort-existing-regression-20261101-202847-f0d66227.log

実行例（先に各プロジェクトを-m:1 -nr:false -p:UseSharedCompilation=falseでビルド）:

```powershell
./scripts/Invoke-LoggedCommand.ps1 -Name folder-sort-test -Command @('dotnet','run','--project','Tests/NaturalSortingRegression','--no-build')
./scripts/Invoke-LoggedCommand.ps1 -Name folder-sort-ui -Command @('dotnet','run','--project','Tests/TabDisplayRegression','--no-build','--','--folder-sort-only','--test-root','logs')
```

## 通常アプリの実入力GUI検証

ビルドしたFastExplorer.exeを通常起動し、本番MainWindowと設定ウィンドウをcomputer-useの@oai/skyで操作した。隔離ExplorerPageホストのみの検証ではない。
専用データはlogs/folder-sort-gui/files（folder1/folder2/folder10、file1.txt/file2.txt/file10.txt）。

- 方式Aの名前昇順・降順: フォルダー優先、各群の自然順と方向、矢印が期待値と一致。
- 設定画面の日本語タイトル・2選択肢・方式別説明文を確認。
- A→B: 再起動せず、表示済み降順がfile10/file2/file1/folder10/folder2/folder1へ変わる。
- 方式Bの名前昇順: folder1/folder2/folder10/file1/file2/file10となる。
- アプリを終了して通常再起動後、方式Bが復元され、降順操作でファイル先頭になる。設定画面でもB選択を確認。
- B→A: ソート列と降順を維持し、folder10/folder2/folder1/file10/file2/file1へ即時に戻る。
- Split/Side、Single/Side、Single/Topの通常画面を確認。Split/Topおよび全7表示モードは上記WPF画面テストでも検証した。
- Windows標準エクスプローラーの画面との直接比較は未実施。今回の方式Bは依頼に明記された前後関係を実装している。

## 変更ファイル

- FastExplorer/Models/FolderSortMode.cs
- FastExplorer/Helpers/DisplayItemGrouping.cs
- FastExplorer/Helpers/FolderSortStateBehavior.cs
- FastExplorer/Services/FileSystemService.cs（初期列挙の比較のみ）
- FastExplorer/Services/WindowSettingsService.cs
- FastExplorer/ViewModels/Pages/ExplorerViewModel.cs
- FastExplorer/ViewModels/Pages/ExplorerViewModel.FolderSort.cs
- FastExplorer/ViewModels/Pages/SettingsViewModel.cs
- FastExplorer/Views/Pages/ExplorerPage.xaml
- FastExplorer/Views/Pages/SettingsPage/FileListSettingsPage.xaml
- FastExplorer/Strings/{ja-JP,en-US,de-DE,es-ES,fr-FR,hi-IN,ko-KR,zh-Hans}/Resources.resw
- Tests/NaturalSortingRegression/Program.cs
- Tests/NaturalSortingRegression/FolderSortChecks.cs
- Tests/TabDisplayRegression/Program.cs
- Tests/TabDisplayRegression/FolderSortSettingChecks.cs
- docs/folder-sort-mode-validation-2026-11-01.md

## Gitと残る確認範囲

開始時main/48e8147。c68a31bはb2eb6cbのマージで取り込み済み。開始時の未コミット11ファイルと既存スタッシュを保持し、翻訳の更新履歴追加・バージョン変更・GuideSettingsPage変更を今回のコミットへ混入させない。
新規のファイル転送・削除・Undo/Redo・ドラッグ＆ドロップの本体動作検証は今回の変更範囲外。ファイル監視を通じた一覧ソートの回帰は検証した。
