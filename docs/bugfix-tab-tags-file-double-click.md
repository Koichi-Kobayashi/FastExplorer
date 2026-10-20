# Sideタブのタグ表示・ファイル一覧のダブルクリック修正

作業日: 2026-10-20。開始時のFastExplorer／Chappyは未コミット変更なし。コミット・Push・設定初期化・バージョン変更は実施していません。

## 1. グループ所属Sideタブのタグ

### 原因と再現範囲

現在のコードはSideの所属／未所属で同じItemTemplateを使用し、DataContextはExplorerTabです。GroupStyleはグループ見出しとMembersの展開状態を管理します。GroupId変更には購読・表示更新があり、FolderTagLabel／TagToolTipの通知も既に実装されています。Topは別のヘッダーテンプレートですが、同じタグ表示モデルを参照します。

SideにはListBox.ActualWidthを160pxと比較し、幅が小さいとタグをCollapsedにする表示制御が残っていました。修正前ソース＋強化したWPF回帰テストで、Side幅160pxのグループ所属タグが非表示になることを確認しました。この幅条件は未所属にも適用されます。

**標準幅180pxで「所属タブのみ消える」という報告そのものは、今回の環境では再現していません。** 修正前の既存タグテスト353項目も通過し、実測はstrip=180px、list=176px、所属行=156pxでした。したがって、今回確認した幅による非表示と、元の報告の全条件が同一原因だとは断定していません。

### 修正ファイルと内容

- `FastExplorer/Controls/SideTabStrip.xaml`: Sideの幅によるタグ非表示を撤去。タグなしの場合だけ非表示にします。タグのBinding、管理ロジック、通知を再利用します。
- `Tests/TabDisplayRegression/GroupedTagVisibilityChecks.cs`: 所属／未所属を180／160／140／96pxで検証。所属変更、展開、選択、タグ変更・削除の既存テストに組み込みました。
- `Tests/TabDisplayRegression/FolderTagChecks.cs`: 狭いSideでもタグとツールチップを保持する期待値に更新。Topの幅制御は維持します。

修正後の `--folder-tags-only`: **385項目成功**。Light／Dark、Top／Side、グループ変更・展開、タグDB更新通知、セッション復元、Split左右のタグ操作を含みます。生成したLight／Sideの画像でも所属／未所属双方のタグを確認しました。

## 2. ファイル一覧のダブルクリックと名前変更

### 原因と再現条件

既存仕様として、詳細表示では選択済み行を単独クリックすると時間差で名前変更を開始します。F2と右クリックメニューからの明示的な名前変更も存在します。

1. FastExplorerのCancelDelayedRenameはタイマーだけを停止し、行・セルで立てた候補を残していました。2回目のMouseDownで停止しても、MouseUpで同じ候補から再予約されます。**修正前ソースに差し替えた回帰テストで「second release cannot resurrect a rename candidate」の失敗を確認しました。**
2. 行のPreviewMouseLeftButtonDownとセルからの行ハンドラー再呼び出しで、同じ押下を二重処理していました。さらに一覧Behaviorが選択を変更した後の状態を候補判定に使用していました。
3. FastExplorerの500msとChappyの450msの遅延タイマーが併存していました。固定値はWindowsのダブルクリック許容時間が長い設定とも競合します。この点はコードで確認したもので、OS設定を変更した物理操作の再現試験は実施していません。
4. Dispatcherに予約済みのBeginEditにはキャンセル世代の確認がありませんでした。Chappyの編集抑止も「次の編集1回」という状態に依存し、編集が発生しなかった場合に次のF2を抑止し得ました。

### 修正ファイルと内容

- `FastExplorer/Views/Pages/ExplorerPage.xaml.cs`: ページ祖先で選択前状態を記録。各押下・ダブルクリックでタイマーと候補を消去。セルからの行処理の再呼び出しを撤去。待機時間をmax(500ms, Windows設定+50ms)に変更。発火時の表示・フォーカス・単一選択・マウス状態を確認。Dispatcher上の編集開始も世代で失効させます。
- `FastExplorer/Views/Pages/ExplorerPage.xaml`: Single／Split共通の詳細表示で、Chappy側の遅延名前変更だけを無効にします。編集・キー・確定処理は継続使用します。
- **参照先リポジトリ** `C:/Users/kobayashi/source/repos/Chappy/Chappy.Wpf.Controls/Behavior/DataGridEditGuardBehavior.cs`: IsDelayedRenameEnabledを追加し、既定値はtrueのままにします。BeginningEditはMouseButtonEventArgsを判定して拒否し、F2／明示的なBeginEditを許可します。WPF-UI本体は変更していません。
- `Tests/TabDisplayRegression/FileDoubleClickChecks.cs` と `Program.cs`: `--file-double-click-only` を追加。
- `Tests/TabDisplayRegression/README.md`: 検証範囲とChappyの事前ビルド手順を記載。

修正後の `--file-double-click-only`: **183項目成功**。Single／Split左右、選択前後、名前／実際のShellIconImage、ファイル／フォルダー、連続・時間を空けた2回目の押下、遅延候補解除、予約済みBeginEditの失効、ネイティブのマウス編集拒否、F2、メニューと同じ開始処理、Enter／Esc、単独クリックの時間差名前変更、全7表示モードを含みます。フォルダーは実際の移動完了も検証しています。

## ビルド・既存テスト

ChappyのRelease/net10.0-windowsとFastExplorer／TabDisplayRegressionのDebugビルドは成功しました。FastExplorer側はNU1900（NuGet脆弱性情報取得不可）の警告があり、コンパイルエラーはありません。コンパイラーサーバーへの接続制限があったため、UseSharedCompilation=false、-m:1、-nr:falseで実施しました。

| 検証 | 結果 | ログ（`logs/` 配下） |
| --- | --- | --- |
| Chappy Releaseビルド | 成功、警告・エラー0 | build-chappy-final-20261020-150522-5d240514.log |
| FastExplorer＋TabDisplayRegressionビルド | 成功、コンパイルエラー0 | final-build-tests-20261020-151635-d02c5af1.log |
| タグ・通知・復元・Split操作 | 385項目成功 | final-folder-tags-20261020-151535-836fcf35.log |
| ファイル一覧ダブルクリック・名前変更 | 183項目成功 | final-file-clicks-20261020-151656-753e0921.log |
| 列設定・フォルダー別列幅保存 | 556項目成功 | final-columns-20261020-151711-cf3ebb22.log |
| グループ・展開・タブ移動・ドラッグ操作 | 2,255項目成功 | final-groups-20261020-152007-2c19db01.log |
| Splitショートカット・ごみ箱での名前変更禁止 | 60項目成功 | final-pane-shortcuts-20261020-152138-43acd122.log |
| DragDropRegression | 成功（行選択、イベント伝播、キャプチャ解除、D&Dルーティング） | final-drag-tests-20261020-152211-f0915924.log |
| TabDisplayRegression全体 | 既存のネットワーク画像検証で停止 | final-tab-suite-20261020-151808-c3fe3274.log |
| 修正前の名前変更再現 | 候補再予約の検証で期待どおり失敗 | reproduce-baseline-click-20261020-151328-ba57929f.log |
| 修正前の狭いSideタグ再現 | 幅160pxの所属タグ検証で期待どおり失敗 | reproduce-baseline-tags-20261020-151340-bee76605.log |

全体テストの失敗箇所は `Tests/TabDisplayRegression/NetworkDeviceChecks.cs:124` の `Descendants<Image>` 判定です。現在の `NetworkDeviceTemplate` は `ShellIconImage`（Imageを継承しないFrameworkElement）を使用しています。このテストと表示テンプレートの不一致は今回変更していません。全体テストを成功したとは扱っていません。

DragDropRegressionのビルドも成功しました。既存の復元済み参照でSharpCompress 0.50.5／0.50.6の競合を示すMSB3277警告がありました。パッケージバージョンは変更せず、テスト実行は成功しています。

全出力はリポジトリ直下の `logs/` に保存しています。

## 未検証・制限

- 物理マウスを使った通常ウィンドウ上での手動操作、OSのダブルクリック設定を変更した実機試験、長時間連続操作。
- ファイルの関連付け先アプリの実起動。自動テストは起動コマンド境界を記録し、対象項目が渡ることを確認しています。既存のProcess.Start実装は変更していません。
- 右クリックメニューを物理操作で開いて項目をクリックする経路。自動テストはメニューが呼ぶのと同じStartRename処理を検証しています。
- 標準幅180pxで所属Sideタブだけが非表示になるという元の現象。
- MSIXパッケージ作成、Releaseの本体ビルド、全回帰プロジェクトの一括実行。

FastExplorerはChappyのRelease DLLをファイル参照しています。この修正の持ち運び・再ビルド時は、上記Chappyソース変更も一緒に扱い、先にChappyをビルドする必要があります。
