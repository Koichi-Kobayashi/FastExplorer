# v1.8.4 Sideタブの調査・修正

## 調査結果と変更

| 項目 | 結果 |
| --- | --- |
| Side / Topの共通部分 | ExplorerTab、ペインのObservableCollection、TabGroup、TabOrderRules、セッション保存を共有。TopはWPF-UI TabView、Sideは同じモデルをListCollectionViewでグループ化したListBox。 |
| 既存インジケーター | `Controls/PaneTabDrop.cs` のFeedback Adorner。従来はペイン間のタブ単体移動でのみ使用。同一ペイン・グループ操作は表示していなかった。 |
| 実線・点線 | 旧実装の `valid ? DashStyles.Solid : DashStyles.Dash` は移動可否。IsLockedそのものの表現ではない。ロック済みタブが拒否されると点線になっていた。描画上の区別は維持しつつ、依頼仕様に従い無効な位置ではAdornerを表示しない。 |
| クラッシュ再現 | 追加報告を受け、所属変更とインデックス変更が同時に起こる配置でArgumentOutOfRangeExceptionを再現。以前のテストはこの組み合わせのカバーが不足していた。詳細は[group-drop-crash-v1.8.4.md](group-drop-crash-v1.8.4.md)。 |
| イベントログ | 過去7日間・最新300件の.NET Runtimeログに、FastExplorer.exeとして記録された対象クラッシュは見つからなかった。既存のテストプロセスの例外は対象クラッシュと区別した。 |
| クラッシュ対応の範囲 | Sideの非ライブグループ一覧の古い所属とConverterが返す新しい所属の不一致を修正。一覧の再構築まで所属判定を固定する。WPF-UI APIの所属変更・順序変更・復元を維持し、例外を握りつぶす修正は追加していない。 |
| ペイン間グループ移動の原因 | Side/Topの独自ドラッグデータはTabGroupだけを運び、同一TabView専用のCanMoveTabGroup/TryMoveTabGroupを呼んでいた。別ペインの定義を所有していないため拒否される。 |
| 移動方式 | ViewModelの既存タブ転送トランザクションをタブ配列にも対応させ、単体移動と全体移動で共有。移動元・先の定義、タブ順、所属、選択を保存し、失敗時に復元。元ペインが空なら既存のHome補充を使用。 |
| GroupId競合 | 移動先の定義またはタブ所属とIDが競合した場合のみCloneCurrentValueした定義に新GUIDを付与し、全所属タブへ反映。同名という理由では統合しない。競合がなければ元の定義・IDを移す。 |
| 状態保持 | ExplorerTabおよびExplorerViewModelを再生成せず、同じ参照を移動。パス、履歴、ロック、タグ、ソート等は元のインスタンスに残る。開閉状態・色・名前も保持。 |
| ロック順序の原因 | NormalizeLocksが未所属タブを「元の未所属スロット」に戻すため、途中のグループを越えられなかった。 |
| ロック順序の修正 | 未所属のロック済みタブを安定した先頭領域へ集め、グループ所属タブは各グループ内でロック優先。明示的な解除は既存どおり通常領域の先頭。GroupIdは変更しない。 |
| 挿入位置計算 | TabDropPlacementがアンカー・前後・移動元除去を計算し、TabOrderRules.OrderedLocksによる補正後の予定順序を作成。DragOverとDropが同じプラン生成を使用し、APIへ補正後のアンカーを渡す。タブを同じグループ名へ重ねた場合はグループ先頭（ロック優先順で補正）、他グループからのヘッダー移動はグループ末尾、全体移動はグループ境界へ解決する。 |
| WPF-UI APIの制約 | ローカル参照先のGroupMoveApi/GroupDrag/WholeGroupDrag実装を確認。グループ対応テンプレート、生成済みコンテナー、変更可能なItemsSourceが必要。グループの後方境界には最終メンバーのアンカーを渡し、FastExplorer側で全体ブロックの位置を明確化。WPF-UI本体は変更していない。 |
| 挿入線の改善 | 同一ペイン、グループ内外、ヘッダー、折りたたみ、末尾、ペイン間の単体/全体移動で既存Adornerを再利用。アクセント色・2 DIP・非ヒットテスト。グループ所属タブと線をインデント。ヘッダー上端4 DIPはグループ外の先頭挿入。 |
| 挿入線の解除 | Dropのfinally、DragLeave、DoDragDropのfinally、スクロール、所属/コレクション変更、グループ再構築、表示切替、Unloadedで解除。Adornerを追加した元レイヤーから除去し、破棄後の残留を防止。 |
| メニューの原因 | タブ用メニューには、ファイル一覧の共通ContextMenuPresentationが未適用。さらにSideから開くサブメニューでUiMenuItemの暗黙スタイル継承が途切れることをWPFテストで確認。 |
| テーマ修正 | 共通ヘルパーと既存UiContextMenu/UiMenuItemを再利用。開くたびに現在のアプリ配色を解決し、動的に追加した通常のMenuItemにも既存スタイルを接続。明示的な独自スタイル・コマンド・チェック状態を維持。テンプレート追加なし。 |
| Topとの整合性 | 同じロック規則・転送・挿入プランを使用。Topのグループ全体移動にもペイン間転送を接続。既存のTabView API・セッション形式を維持。 |

## 変更ファイル

- `Directory.Build.props`（1.8.4）
- `FastExplorer/Controls/PaneTabDrop.cs`
- `FastExplorer/Controls/SideTabStrip.Groups.cs`
- `FastExplorer/Controls/SideTabStrip.xaml`
- `FastExplorer/Controls/SideTabStrip.xaml.cs`
- `FastExplorer/Controls/TabDropPlacement.cs`
- `FastExplorer/Controls/TabGroupMenus.cs`
- `FastExplorer/Controls/TabGroupPresentation.cs`
- `FastExplorer/Helpers/ContextMenuPresentation.cs`
- `FastExplorer/Models/TabOrderRules.cs`
- `FastExplorer/ViewModels/Pages/ExplorerPageViewModel.PaneTabs.cs`
- `FastExplorer/Views/Pages/ExplorerPage.xaml.cs`
- `Tests/TabDisplayRegression/Program.cs`
- `Tests/TabDisplayRegression/SideDropFixChecks.cs`

## 検証

- `dotnet build Tests/TabDisplayRegression/TabDisplayRegression.csproj --no-restore -m:1`：成功、警告0・エラー0。
- `TabDisplayRegression.dll --side-drop-fixes-only`：323件成功（Light/Dark）。選択メンバー保持、ロック境界、表示切り替え時にロード継続するTop側Adornerの解除も含む。
- `TabDisplayRegression.dll --groups-only`：1109件成功。既存のグループ作成・編集・開閉・単体D&D・Top/Side・Single/Split・セッション・ペイン移動・閉じたタブに、新しい移動/復元/テーマ検証を加えたもの。
- ユーザー設定を一時ファイルへ切り替えて実行し、実ユーザー設定がバイト単位・更新時刻とも変更されていないことをテストで検証。
- 続く総合回帰で、補正後アンカーを検証するだけでは「ロック済みタブを通常タブ上へペイン間ドロップする」既存の拒否条件が広がることを検出。補正前のターゲットの拒否判定をSide/Top双方へ戻し、無効な位置では線を出さないことを重点テストへ追加した。ヘッダーや有効なアンカーの挿入位置補正は維持する。
- 総合テストのネットワークカテゴリ表示検証は`Only populated categories are displayed`で停止。Known Folder変更を退避してビルドした比較実行でも同じ失敗を確認した。総合テスト全体の成功とは報告しない。
- `ContextMenuRegression.dll --menu-theme-only`：既存のファイル一覧/ネットワーク用ポップアップのテーマ20件成功。テストプロジェクトのビルドには脆弱性データの取得先へ接続できないNU1900が1件（エラー0）。アプリとTabDisplayRegressionのビルドは警告0・エラー0。
- 実際のWPFウィンドウ/テンプレートとDragEventArgsを使用する自動検証。人が実アプリでマウス操作した実機確認は未実施。

- クラッシュ追補：所属・位置の同時変更を含む重点検証189件、およびタブ操作総合回帰4,605件が成功（Light/Dark）。[追補報告](group-drop-crash-v1.8.4.md)参照。

## 上方向ドラッグ開始時の挿入線の追補

グループを上へ動かし、直前のタブの下半分へ差しかかると、予定順序は元のままでも次の移動しないタブを基準に挿入線を描いていた。そのタブはドラッグ元グループの下にあるため、線が逆方向へ出ていた。実WPFのDragOverで修正前の再現を確認した。

同一ペインのグループ移動では、予定順序と現在順序が同じ間は挿入線を消す。移動先が変わる境界を越えたら従来の共通プランで線を表示する。Dropの可否や移動処理は維持する。追加テストではLight/Darkと展開/折りたたみで、変化なし→上へ移動→元の境界へ戻る→ドラッグ元ヘッダーへ戻る→上へドロップを検証する。

- `TabDisplayRegression --side-drop-fixes-only`：459件成功。今回の挿入線の24項目、所属・位置同時変更のクラッシュ検証、および既存のペイン移動・ロック・復元・テーマ検証を含む。
- アプリとテストのビルド：警告0・エラー0。物理マウスによる確認は未実施。

## 同じグループ名へのタブ移動の追補

グループ内のタブをそのグループ名へ重ねた場合も、従来は末尾への移動として処理していた。また、挿入線の計算から移動中のタブを除外するため、すでに先頭にいる場合やタブが1枚だけの場合に線が次の行や別の境界へずれる可能性があった。

ユーザー指定に従い、同一ペインの同じグループ名は先頭への移動先として扱う。先頭の挿入線は、移動中のタブ自身を含む実際の先頭行を基準にする。ロック済みタブの優先順を保ち、通常タブはロック領域の直後、ロック済みタブはロック領域の先頭へ補正する。他グループ・別ペインからグループ名へ入れる既存の末尾追加は維持する。

- 修正前：実WPFのDragOverで、グループ末尾のタブを同じグループ名へ重ねても挿入線が先頭に出ないことを確認。
- `TabDisplayRegression --side-drop-fixes-only`：635件成功（Light/Dark）。先頭・中間・末尾・1枚のみ・ロック済み・通常・折りたたみの各ケースで線とDrop後の順序を検証。選択・所属・開閉状態の維持も確認。
- 続いてタブ行とグループ名の往復を3回繰り返すケースを追加し、`TabDisplayRegression --groups-only`：1,433件成功。Top/Side、Single/Split、グループ作成・編集・開閉・移動、ロック、セッション、ペイン移動、閉じたタブの既存回帰を含む。
- アプリとテストのビルド：警告0・エラー0。物理マウスでの実機確認は未実施。

## 未検証・制約

追加報告の範囲外例外は自動テストで再現し、原因を修正した（詳細は追補報告）。物理マウスによるドラッグ中のEscape、OS/DPI変更、アクセント設定画面からの変更、実ファイルを伴うD&D、全既存ショートカットを含む依頼の78操作すべてを手動確認したものではない。失敗復元は一度の変更拒否を注入して検証しており、外部ハンドラーが復元自体を継続的に拒否するケースは保証範囲外。セッションの保存形式は変更していない。
