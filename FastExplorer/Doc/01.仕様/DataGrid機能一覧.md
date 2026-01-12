# DataGrid機能一覧

このドキュメントは、FastExplorerのDataGrid（詳細モード用）に実装されている機能を全て列挙したものです。

## 概要

DataGridは、ListViewの詳細モード（ViewMode.Details）が有効なときに表示されるコントロールです。ListViewの詳細モードの機能をDataGridに移植し、同様の操作が可能になっています。

## 1. キーボード操作

### 基本操作

- **F2**: 選択アイテムのリネーム開始
  - DataGridRowが選択されている状態でF2キーを押すと、名前編集モードに入る
  - `StartRename(System.Windows.Controls.DataGrid dataGrid)`メソッドで処理
  - FileNameTextBoxが前面に表示され、編集可能になる
  - ファイルの場合、拡張子以外の部分が選択された状態になる
  - フォルダーの場合は全選択される
- **Delete**: 選択アイテムの削除（確認ダイアログ表示、ListViewと同じイベントハンドラーを使用）
- **F5**: リフレッシュ（分割ペインモードでは左右両方のペインを並列更新、ListViewと同じイベントハンドラーを使用）
- **上キー/下キー**: 行の移動とフォーカス維持
  - `DataGrid_PreviewKeyDown`イベントハンドラーで処理
  - 上キー/下キーで行を移動
  - 行が選択されていない場合、最初の行を自動選択
  - 選択された行にスクロールして表示
  - DataGridにフォーカスを維持（セルフォーカスを防ぐ）

### クリップボード操作

- **Ctrl+C**: 選択アイテムのコピー（ListViewと同じイベントハンドラーを使用）
- **Ctrl+X**: 選択アイテムのカット（ListViewと同じイベントハンドラーを使用）
- **Ctrl+V**: ペースト（現在のフォルダーに、ListViewと同じイベントハンドラーを使用）
- **Ctrl+A**: すべてのアイテムを選択（ListViewと同じイベントハンドラーを使用）

### ナビゲーション操作

- **Backspace**: 親フォルダーに移動（ListViewと同じイベントハンドラーを使用）

## 2. マウス操作

### クリック操作

- **シングルクリック（選択済みアイテム）**: 
  - 既に選択されているDataGridRowをクリックすると、500ms後に名前編集モードに入る
  - `StartRenameTimerForDataGridRow`メソッドでタイマーを開始
  - ダブルクリックの場合はリネーム処理をスキップ
  - CtrlキーまたはShiftキーが押されている場合は、複数選択モードなのでリネーム処理をスキップ
- **ダブルクリック**: 
  - ファイル/フォルダーを開く（ListViewと同じイベントハンドラーを使用）
  - 空領域をダブルクリックで親フォルダーに移動（ListViewと同じイベントハンドラーを使用）
  - リネーム直後（500ms以内）のダブルクリックは無視（ListViewと同じイベントハンドラーを使用）

### 右クリック操作

- **ファイル/フォルダー上で右クリック**: 
  - ファイル/フォルダーのコンテキストメニュー表示
  - `DataGridRow_PreviewMouseRightButtonDown`と`DataGridRow_MouseRightButtonUp`で処理
  - OS標準メニューとカスタムメニューの切り替え対応
  - ファイルとフォルダーで自動的に異なるメニューが表示される
- **右端の余白（更新日時列より右側）で右クリック**: 
  - 現在表示しているフォルダーのコンテキストメニューを表示
  - `IsRightEmptyArea`メソッドで右端の余白を判定
  - `ListView_MouseRightButtonUp`イベントハンドラーで処理
  - 行のコンテキストメニューが表示されないように、`DataGridRow_PreviewMouseRightButtonDown`と`DataGridRow_MouseRightButtonUp`で処理をスキップ

### マウスボタン操作

- **XButton1（戻る）**: 親フォルダーに移動（ListViewと同じイベントハンドラーを使用）
- **XButton2（進む）**: 次に進む（ListViewと同じイベントハンドラーを使用）

### ホイール操作

- **Ctrl+ホイール**: フォントサイズと行の高さを変更（8pt〜24pt、10%刻み）
  - `ListView_PreviewMouseWheel`イベントハンドラーで処理
  - 既にロードされている行も即座に更新される
  - `UpdateDataGridRowSizes`メソッドで既存行を更新

## 3. ドラッグ&ドロップ

### 内部ドラッグ&ドロップ

- DataGrid内でファイル/フォルダーをドラッグして移動/コピー（ListViewと同じイベントハンドラーを使用）
- `DataGridRow`に`PreviewMouseLeftButtonDown`と`PreviewMouseMove`イベントハンドラーを設定
- `ListViewItem_PreviewMouseLeftButtonDown`と`ListViewItem_PreviewMouseMove`を拡張してDataGridRowも処理
- **複数選択対応**: 複数選択されたアイテムを一度にドラッグ&ドロップ可能
  - 選択されたすべてのアイテムを`_draggedItems`に保持
  - カスタムデータ形式（"FileSystemItems"）で複数アイテムを転送
  - 後方互換性のため、単一アイテム形式（"FileSystemItem"）もサポート
- カスタムデータ形式（"FileSystemItem"、"FileSystemItems"）を使用
- ドラッグ開始の閾値: 5ピクセル以上移動した場合

### 外部ドラッグ&ドロップ

- 外部アプリケーション（デスクトップなど）からのファイル/フォルダーをドロップ（ListViewと同じイベントハンドラーを使用）
- 標準データ形式（DataFormats.FileDrop）を使用

### ドラッグオーバー処理

- ドロップ先の判定（フォルダー上か空領域か、ListViewと同じイベントハンドラーを使用）
- ドライブが異なる場合はコピー、同じ場合は移動
- ドラッグ中の視覚的フィードバック

### ドロップ処理

- ファイル/フォルダーの移動またはコピー（ListViewと同じイベントハンドラーを使用）
- 上書き確認ダイアログ表示
- 複数ファイルの一括処理対応
- **複数選択維持**: 複数選択されたアイテムを維持したままドロップ
  - `FileSystemItems`形式を優先的に取得
  - 後方互換性のため、`FileSystemItem`形式もサポート
  - すべての選択されたアイテムを`sourcePaths`に追加して処理

## 4. 選択機能

### 選択モード

- **単一選択**: クリックで選択
- **複数選択（Extended）**: 
  - Ctrl+クリック: 個別選択/解除
  - Shift+クリック: 範囲選択
- **ボックス選択**: 
  - 空き領域（DataGridRow以外）で左クリック&ドラッグで矩形選択
  - 矩形内の行を一括選択
  - マウスキャプチャを使用した実装
  - `ListView_PreviewMouseMove`と`ListView_PreviewMouseLeftButtonUp`で処理

### 選択状態の視覚的フィードバック

- **マウスオーバー**: `ControlFillColorSecondaryBrush`で背景色を変更
- **選択中**: `AccentFillColorDefaultBrush`で背景色を変更
- `DataGrid.RowStyle`の`IsMouseOver`と`IsSelected`トリガーで実装

### 選択状態の同期

- DataGridの選択とViewModelのSelectedItemを同期
- 選択変更時にViewModelを更新（`SelectionChanged`イベント）
- 複数選択時は、DataGridの`SelectedItems`をViewModelの`SelectedItems`に同期
- `ListView_SelectionChanged`イベントハンドラーで処理

## 5. 表示機能

### 列表示

- **名前列**: アイコンとファイル名を表示（幅350px）
- **サイズ列**: フォーマット済みサイズを表示（右揃え、幅120px）
- **種類列**: 拡張子を表示（幅90px）
- **更新日時列**: フォーマット済み日時を表示（幅200px）

### 垂直方向の配置

- すべての列の内容が垂直方向に中央揃え
- `DataGrid.CellStyle`で`VerticalAlignment="Center"`と`VerticalContentAlignment="Center"`を設定
- 各列の`TextBlock`にも`VerticalAlignment="Center"`を設定

### 背景色とテーマ対応

- 背景色をテーマカラーに合わせる
- 行の背景色を透明にして、DataGridの背景色を表示
- セルの背景色も透明に設定
- `UpdateListViewBackgroundColors`メソッドでDataGridの背景色も更新

## 6. フォントサイズ機能

### フォントサイズ設定

- フォントサイズをListViewに合わせて設定可能
- `ViewModel.ListViewFontSize`に基づいて各列の`TextBlock`のフォントサイズを設定
- Ctrl+マウスホイールで動的に変更可能（8pt〜24pt、10%刻み）

### 動的更新

- `DataGridRow_Loaded`イベントでフォントサイズを設定
- `DataGridRow_Unloaded`イベントでキャッシュから削除（メモリリーク防止）
- `_dataGridRowCache`でキャッシュ管理
- `UpdateDataGridRowSizes`メソッドで既にロードされている行も即座に更新

## 7. フォーカス管理

### フォーカス処理

- `GotFocus`イベントでDataGridにフォーカスが移ったときの処理（ListViewと同じイベントハンドラーを使用）
- 分割ペインモード: アクティブペインの自動切り替え
- 背景色の更新: アクティブペインの背景色を変更
- **セルフォーカスの行フォーカスへの変換**: `DataGridCell_GotFocus`イベントハンドラーで、セルへのフォーカスをDataGrid行に移動
  - セルへのフォーカスを防ぎ、DataGridにフォーカスを移動
  - 行選択モードを維持
- **キーボード操作時のフォーカス維持**: `DataGrid_PreviewKeyDown`イベントハンドラーで、上キー/下キー操作時にフォーカスを維持
  - 上キー/下キーで行移動時にDataGridにフォーカスを維持
  - 行が選択されていない場合、最初の行を自動選択
  - 選択された行にスクロールして表示

## 8. スクロール機能

### スクロール処理

- スクロール位置のリセット: フォルダー移動時にスクロール位置を0に戻す（ListViewと同じ処理）
- `ScrollViewer.CanContentScroll="True"`でコンテンツスクロールを有効化
- 水平/垂直スクロールバーの自動表示

## 9. 仮想化機能

### 仮想化

- `VirtualizingStackPanel.CacheLength="0,1000"`でキャッシュ範囲を設定
- パフォーマンス最適化のため仮想化を有効化

## 10. デザイン時サポート

### サンプルデータ表示

- `d:ItemsSource`でデザイン時にサンプルデータを表示
- `DesignTimeFileSystemItem.SampleItems`を使用
- 8つのサンプルアイテム（フォルダーとファイル）を表示

### デザイン時の表示制御

- `d:Visibility="Visible"`でデザイン時にDataGridを表示
- 単一ペインモードのTabControlは`d:Visibility="Collapsed"`で非表示
- 分割ペインモードのTabControlは`d:Visibility="Visible"`で表示

## 11. 名前編集機能

### リネーム開始方法

- **F2キー**: DataGridRowが選択されている状態でF2キーを押すと、即座に名前編集モードに入る
- **シングルクリック**: 既に選択されているDataGridRowをクリックすると、500ms後に名前編集モードに入る

### リネーム処理の実装

- `StartRename(System.Windows.Controls.DataGrid dataGrid)`: F2キーでリネームを開始
- `StartRenameForDataGridRow`: DataGridRowのリネーム処理を開始
- `StartRenameForDataGridRowInternal`: リネーム処理の内部実装
- `StartRenameTimerForDataGridRow`: シングルクリック時のリネームタイマーを開始
- `FindNameCellInRow`: DataGridRowから名前列のセルを取得
- `FindDataGridCellRecursive`: 再帰的にDataGridCellを探す

### リネーム確定方法

- **Enterキー**: リネームTextBoxでEnterキーを押すと、名称変更が確定される
- **別のセルをクリック**: リネーム中に別のDataGridCellをクリックすると、名称変更が確定される
  - `DataGridCell_PreviewMouseLeftButtonDown`イベントハンドラーで処理
  - リネーム中のセル以外をクリックした場合に確定

### リネームキャンセル方法

- **Escapeキー**: リネームTextBoxでEscapeキーを押すと、リネームがキャンセルされる

### リネーム時の動作

- **TextBoxの表示**: FileNameTextBlockを非表示にし、FileNameTextBoxを表示
- **前面表示**: TextBoxを前面に表示するため、親要素のZIndexを1000に設定
- **テキスト選択**: 
  - ファイルの場合、拡張子以外の部分が選択された状態になる（例: `file.txt` → `file`部分が選択）
  - フォルダーの場合は全選択される
- **フォーカス**: TextBoxに自動的にフォーカスが設定される
- **イベントハンドラー**: `RenameTextBox_KeyDown`と`RenameTextBox_LostFocus`を追加

### リネーム終了時の動作

- **ZIndexのリセット**: リネーム終了時に親要素のZIndexを0にリセット
- **TextBoxの非表示**: FileNameTextBoxを非表示にし、FileNameTextBlockを表示
- **イベントハンドラーの削除**: 追加したイベントハンドラーを削除

### リネーム処理の最適化

- **DataGridRowの生成待機**: DataGridRowがまだ生成されていない場合は、生成されるまで待機（最大5回試行）
- **セルの検索再試行**: セルが見つからない場合は、少し待ってから再試行
- **TextBlock/TextBoxの検索再試行**: TextBlockやTextBoxが見つからない場合は、最大3回まで再試行

## 12. イベントハンドラー

### 実装済みイベントハンドラー

- `ListView_KeyDown`: キーボード操作（DataGridでも使用）
- `ListView_MouseDoubleClick`: ダブルクリック操作（DataGridでも使用）
- `ListView_MouseButtonDown`: マウスボタン操作（DataGridでも使用）
- `ListView_MouseRightButtonUp`: 右クリック操作（DataGridでも使用、右端の余白クリック時も処理）
- `ListView_PreviewMouseDown`: プレビューマウスダウン（DataGridでも使用）
- `ListView_PreviewMouseLeftButtonUp`: プレビューマウス左ボタンアップ（DataGridでも使用）
- `ListView_PreviewMouseMove`: プレビューマウス移動（DataGridでも使用）
- `ListView_PreviewMouseWheel`: マウスホイール操作（DataGridでも使用）
- `ListView_DragOver`: ドラッグオーバー（DataGridでも使用）
- `ListView_Drop`: ドロップ（DataGridでも使用）
- `ListView_GotFocus`: フォーカス取得（DataGridでも使用）
- `ListView_SelectionChanged`: 選択変更（DataGridでも使用）
- `ListViewItem_PreviewMouseLeftButtonDown`: ドラッグ開始の検出（DataGridRowでも使用）
- `ListViewItem_PreviewMouseMove`: ドラッグ開始の判定（DataGridRowでも使用）
- `DataGrid_Loaded`: DataGridの読み込み（DataGrid専用、SelectionUnitとSelectionModeを設定）
- `DataGrid_PreviewKeyDown`: DataGridのキー操作（DataGrid専用、上キー/下キーで行移動、フォーカス維持）
- `DataGridRow_PreviewMouseRightButtonDown`: DataGrid行の右クリック（DataGrid専用、右端の余白クリック時はスキップ）
- `DataGridRow_MouseRightButtonUp`: DataGrid行の右クリックアップ（DataGrid専用、右端の余白クリック時はスキップ）
- `DataGridRow_Loaded`: DataGrid行の読み込み（DataGrid専用）
- `DataGridRow_Unloaded`: DataGrid行のアンロード（DataGrid専用）
- `DataGridCell_PreviewMouseLeftButtonDown`: DataGridセルのクリック（リネーム確定用）
- `DataGridCell_GotFocus`: DataGridセルのフォーカス取得（DataGrid専用、セルフォーカスを行フォーカスに変換）

## 13. パフォーマンス最適化

### キャッシュ機能

- `_dataGridRowCache`: DataGridRowの高さとフォントサイズをキャッシュ
- メモリリーク防止のため、アンロード時にキャッシュから削除

### 検索機能

- `FindDataGridInSinglePane`: 単一ペインモードのDataGridを検索（キャッシュ付き）
- `FindDataGridInPane`: 分割ペインモードのDataGridを検索（キャッシュ付き）
- `_cachedSinglePaneDataGrid`, `_cachedLeftDataGrid`, `_cachedRightDataGrid`でキャッシュ管理

### 右端余白判定機能

- `IsRightEmptyArea`: DataGridの右端の余白をクリックしたかどうかを判定
- 列の幅の合計とクリック位置を比較して判定

### ボックス選択機能

- `_isBoxSelecting`: ボックス選択中かどうかを示すフラグ
- `_boxSelectStartPoint`: ボックス選択の開始位置
- `_boxSelectDataGrid`: ボックス選択中のDataGridを保持
- `ListView_PreviewMouseMove`: マウス移動中に矩形範囲内の行を選択
- `ListView_PreviewMouseLeftButtonUp`: マウスボタンを離したときにボックス選択を終了
- ボックス選択中はドラッグ&ドロップを無効化（`ListViewItem_PreviewMouseMove`で処理）

### 複数選択ドラッグ&ドロップ機能

- `_draggedItems`: 複数選択されたアイテムのリストを保持
- `ListViewItem_PreviewMouseLeftButtonDown`: 選択されたすべてのアイテムを`_draggedItems`に設定
  - DataGrid: `SelectedItems`から取得
  - System.Windows.Controls.ListView: `SelectedItems`から取得
  - Wpf.Ui.Controls.ListView: ViewModelの`SelectedItems`から取得
- `ListViewItem_PreviewMouseMove`: 複数アイテムをドラッグデータに設定
  - `FileSystemItems`形式で複数アイテムを転送
  - `DataFormats.FileDrop`で複数ファイルパスを設定
- `ListView_Drop`: 複数アイテムを処理
  - `FileSystemItems`形式を優先的に取得
  - すべてのアイテムを`sourcePaths`に追加して一括処理

## 14. スタイル設定

### DataGridスタイル

- 背景色を透明に設定
- 行の背景色を透明に設定
- セルの背景色と境界線を透明に設定
- グリッド線を非表示
- `SelectionUnit="FullRow"`: 行全体を選択単位として設定
- `SelectionMode="Extended"`: 複数選択モードを有効化
- `RowHeaderWidth="0"`: 行ヘッダーを非表示
- `HeadersVisibility="Column"`: 列ヘッダーのみ表示

### DataGridRowスタイル

- 背景色を透明に設定
- 最小高さを32pxに設定（ViewModelの設定で変更可能）
- マウスオーバー時の背景色変更
- 選択時の背景色変更

### DataGridCellスタイル

- 背景色を透明に設定
- 境界線を透明に設定（`BorderThickness="0"`、`BorderBrush="Transparent"`）
- 垂直方向の中央揃え
- 選択時にテキストボックスのように見える罫線が表示されないように設定

## 15. 実装ファイル

- **XAML**: `Views/Pages/ExplorerPage.xaml`
  - DataGridの定義（単一ペインモード用と分割ペインモード用の2つ）
  - 列定義（名前、サイズ、種類、更新日時）
  - スタイル定義
- **コードビハインド**: `Views/Pages/ExplorerPage.xaml.cs`
  - DataGrid専用のイベントハンドラー
  - フォントサイズの更新処理
  - ドラッグ&ドロップ処理（DataGridRow対応、複数選択対応）
  - ボックス選択処理（DataGrid対応）
  - 右端余白の判定処理
  - キャッシュ管理
  - フォーカス管理（セルフォーカスを行フォーカスに変換）
  - キーボード操作（上キー/下キーで行移動、フォーカス維持）
- **ViewModel**: `ViewModels/Pages/ExplorerViewModel.cs`
  - `ListViewFontSize`プロパティ
  - `ListViewItemHeight`プロパティ
- **Page ViewModel**: `ViewModels/Pages/ExplorerPageViewModel.cs`
  - DataGridのドラッグ&ドロップ処理の中継（`BuildDragPayload` / `OnDrop` のdelegateプロパティ）
- **サンプルデータ**: `Models/DesignTimeFileSystemItem.cs`
  - デザイン時用のサンプルデータクラス

## 16. ListViewとの違い

### 実装されていない機能

- **グループ化**: DataGridでは実装されていない（ListViewのみ）

### 実装されている機能

- 基本的な操作（キーボード、マウス、ドラッグ&ドロップ）はListViewと同じイベントハンドラーを使用
- フォントサイズの設定はListViewと同様に動作（Ctrl+マウスホイールで動的変更可能）
- 右クリックメニューはDataGrid専用のイベントハンドラーで実装
- 右端の余白を右クリックした場合は、フォルダーのコンテキストメニューを表示
- ドラッグ&ドロップは完全に実装済み（DataGridRowでドラッグ開始可能）
- **ボックス選択**: ListViewと同様に、空き領域でマウスドラッグして矩形選択可能
- **複数選択時のドラッグ&ドロップ**: 複数選択されたアイテムを維持したままドラッグ&ドロップ可能

## 17. 注意事項

- DataGridは詳細モード（ViewMode.Details）のときのみ表示される
- ListViewとDataGridは同じViewModelのデータソース（`FilteredItemsView`）を使用
- 選択状態は`SelectedItem`プロパティでViewModelと同期
- フォントサイズはCtrl+マウスホイールで動的に変更可能（8pt〜24pt、10%刻み）
- デザイン時には分割ペインモードのTabControlが表示される
- 右端の余白（更新日時列より右側）を右クリックすると、フォルダーのコンテキストメニューが表示される
- 行を選択したときにテキストボックスのように見える罫線は表示されない（`BorderThickness="0"`、`BorderBrush="Transparent"`で設定）

## 18. 整理メモ（内部実装）

- 2026-01-12
  - DataGridのD&Dは `DataGridDragDropBehavior` がdelegateを要求するため、`ExplorerPageViewModel` 側は `BuildDragPayload`/`OnDrop` を **delegateプロパティ**として提供。
  - リネーム終了時のフォーカス復帰で、対象アイテムが`null`になり得るケースをガード（`ExplorerPage.xaml.cs`）。

