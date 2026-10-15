# v1.8.4 グループドロップ時の範囲外例外

## 原因と再現

ユーザー報告の `SideTabStrip.Tabs_MouseMove` → `DragDrop.DoDragDrop` → `ArgumentOutOfRangeException` に対応し、Sideの実際のDragOver/DropハンドラーとWPFウィンドウで同じ例外を再現した。

再現条件は、タブのグループ所属とコレクション内の位置が同じ操作で変わること。例として `[A(group), B(group), C(group), D, E]` のEをAの前へドロップすると、未所属からgroupへの変更とインデックス4→0の移動が同時に起きる。以前の重点テストには所属変更とインデックス変更が同時に発生する条件が不足していた。

Sideはライブグループ化を無効にした `ListCollectionView` を使用し、所属変更後の再構築をDispatcherのDataBind優先度でまとめて実行している。一方、従来のグループ判定Converterは毎回最新の `ExplorerTab.GroupId` を参照していた。WPF-UI APIがGroupIdを書き換え、再構築前に `ObservableCollection.Move` を通知すると、WPF一覧内の古い所属とConverterの新しい所属が一致しなくなる。移動先グループにまだ存在しないタブをそのグループ内部で移動しようとして、範囲外となっていた。

修正前にFirstChanceExceptionで捕捉した内側のスタック（テストのUIスレッド）:

```text
List<T>.get_Item
ObservableCollection<T>.MoveItem
CollectionViewGroupInternal.Move
CollectionViewGroupRoot.MoveWithinSubgroups
ListCollectionView.ProcessCollectionChangedWithAdjustedIndex
ObservableCollection<T>.OnCollectionChanged
Wpf.Ui.Controls.TabViewCollection.Move
Wpf.Ui.Controls.TabView.ApplyGroupDrop
Wpf.Ui.Controls.TabView.TryMoveTabToGroup
FastExplorer.Controls.SideTabStrip.HandleGroupDrop
FastExplorer.Controls.SideTabStrip.ApplyTabDrop
FastExplorer.Controls.SideTabStrip.Tabs_Drop
```

実アプリではOLEのドロップ処理中に発生して `DoDragDrop` へ伝播するため、報告された最終スタックは呼び出し元のMouseMoveを指している。コレクション移動のリフレクション呼び出しにより `TargetInvocationException` も観測される。

## 修正

`SideTabStrip.Groups.cs` の既存Converterにタブごとの所属判定を保持する。非ライブの一覧が保持している所属を、次の `RefreshGroups` でConverterごと置き換えるまで返す。これにより、所属変更と位置変更の途中でもWPF内部のグループ構造と判定が一致する。既存のDataBind更新で最新の所属・順序をまとめて表示する。

WPF-UI本体、タブモデル、パス、セッション形式には変更を加えていない。例外の捕捉による無視も追加していない。既存の失敗時復元、選択、ロック、タグ、ペイン移動の仕組みを維持する。

変更ファイル:

- `FastExplorer/Controls/SideTabStrip.Groups.cs`
- `Tests/TabDisplayRegression/GroupDropCrashChecks.cs`
- `Tests/TabDisplayRegression/Program.cs`
- 本書および既存Side調査報告

## 検証

- 修正前：上記の具体的な配置で `ArgumentOutOfRangeException` を再現。
- 修正後：`TabDisplayRegression --group-drop-crash-only` は189件成功（Light/Dark）。未所属→グループ先頭/中間/ヘッダー、折りたたみ、ロック済み、グループ間の前方/後方移動、所属解除を検証。すべて所属とインデックスの両方が変わることを明示的に確認する。
- 各ケースで同一タブ参照、全件維持、選択、ロック、再構築後の表示所属を確認。Side一覧が接続された状態で、他の呼び出し元と同じネイティブAPIをポンプなしで連続実行するケースも検証し、FirstChanceの範囲外例外が0件であることを確認する。
- `TabDisplayRegression --tab-interactions-only` は4,605件成功。Top/Side、Single/Split、グループ、ペイン移動、ロック、セッション復元、閉じたタブ、テーマ、失敗時復元を含む。実ユーザー設定のバイト列・更新時刻が維持されることも検証。
- 新規ケースを既存のタブ操作・グループ・Side回帰モードにも組み込んだ。
- テストプロジェクトとアプリのビルド：警告0・エラー0。

## 未検証・補足

物理マウスからOLEのドラッグループを開始する手動確認は未実施。実際のWPFグループ一覧とDropハンドラーによる再現・修正確認を行った。最初のログにあるWinRTの `InvalidOperationException` は、この範囲外例外と同一原因であるとは判断していない。

WPF内部の移動処理も公式ソースで確認した：
[CollectionViewGroupRoot](https://github.com/dotnet/wpf/blob/main/src/Microsoft.DotNet.Wpf/src/PresentationFramework/MS/Internal/Data/CollectionViewGroupRoot.cs)、
[CollectionViewGroupInternal](https://github.com/dotnet/wpf/blob/main/src/Microsoft.DotNet.Wpf/src/PresentationFramework/MS/Internal/Data/CollectionViewGroupInternal.cs)。
