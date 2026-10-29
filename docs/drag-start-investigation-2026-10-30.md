# ドラッグ開始判定の調査・修正（2026-10-30）

## 原因と修正

| 調査項目 | 調査結果 |
| --- | --- |
| 開始経路 | 詳細表示はChappyのDataGridDragDropBehavior。押下した行と選択項目を保持し、PreviewMouseMoveで判定する。ExplorerPageの旧行ハンドラーは共有Behavior有効時には開始しない。 |
| 時間条件 | 移動距離に加え、押下から500ms経過を必須としていた。高速操作を抑止する直接の原因。今回この条件だけを削除。遅延リネームとホバーの待機は別機能のため変更しない。 |
| 距離条件 | 横または縦の移動がSystemParameters.MinimumHorizontalDragDistance / MinimumVerticalDragDistance以上。今回の環境は各4 DIP。固定の物理ピクセル値ではない。 |
| ペイン外のイベント | 元DataGridのPreviewMouseMoveだけでは、別ペインへルーティングされた移動を取得できない。特に選択済み複数行の押下は既定処理を抑止するため、既定の捕捉にも依存できない。 |
| 開始前の処理 | 選択リストの収集・選択の復元・行の表示更新・IDataObject作成。通常ファイルでは転送や明示的待機はない。大量選択では選択数に比例する処理がある。ごみ箱のShellデータ取得は従来仕様。 |

既存のInputManager.PreProcessInputに現在の押下元の追跡を追加した。別ペインの移動も元DataGridの座標に変換して判定する。候補は弱参照とし、開始時に一度だけ消費する。次の押下・解放・右ボタン押下・非表示／無効・Unloadで残存候補を無効化する。新規のマウスキャプチャは導入していない。

実装変更は隣接するChappyリポジトリの `Chappy.Wpf.Controls/Behavior/DataGridDragDropBehavior.cs`。FastExplorerはそのRelease DLLを参照するため、Chappyを先にビルドする必要がある。詳細表示以外のListViewの開始経路には変更していない。

## 検証結果

- Chappy Release / net10.0-windows: ビルド成功。
- FastExplorerを含むReleaseビルド成功。回帰テストの最終ビルドは警告・エラーとも0。
- DragDropRegression: 全通過。
  - 押下直後に横・縦の境界値で開始し、しきい値未満では開始しない。
  - 最初の移動で元ペイン外まで飛ぶケースと、別DataGridをSourceとする入力監視経路。
  - 550ms待ってからの開始、同じ押下での二重開始防止。
  - MouseUp、取りこぼしたMouseUp、Behavior無効化による候補解除。
  - 登録されたInputManagerフックを通したボタン解放の検出。
  - 押下元の選択と複数選択の保持、FileDropのパス固定、Ctrlコピー意図・ドライブ別のコピー／移動・許可された効果。
  - 名前列以外／空白からの矩形選択、ヘッダー・スクロール操作、捕捉解除。
  - 10パス判定、4ドロップイベント経路。
- 隔離GuiE2Eホストの本番ExplorerPageにcomputer-useで実入力:
  - 左から右への単一ファイル移動。
  - Ctrl+Aで選択した複数ファイル・フォルダーのペイン間移動。元の全ファイルのSHA-256と一致。
  - 同一ペインでファイルをフォルダーへドロップ。
  - 通常クリック、フォルダーのダブルクリック、Shift+Upでの範囲選択。

実入力APIはドラッグ速度を指定できないため、500ms未満の高速条件と550ms後の低速条件は回帰テストで制御した。Ctrl/Shift+クリックそのもの、全表示モード、別ドライブ・ごみ箱・外部Explorerとの実ファイル転送は今回の実画面検証には含めていない。Ctrl+Spaceは既存の仕分け機能に割り当てられており、個別選択の検証には使えない。

診断ログや一時的デバッグコードの本体への追加はない。アプリの既存エラーログ保存先は変更していない。検証出力・隔離ファイルはすべてFastExplorer直下のlogsに保存した。

最終回帰テストログ: `logs/drag-regression-verified-20261030-084826-d26ea640.log`

実画面検証記録: `logs/gui-e2e/fbe49f5a-5c3d-4b35-b56a-114620098f76/results.json`
