# ファイル一覧の操作基準を保持する修正

## 原因

前回の `PrepareMouse` はヘッダー以外のクリックで保持中のパスを消去していた。
名前列以外のセルでは、名前列だけを行選択に使用する設定の矩形選択処理がイベントを処理済みにし、選択を解除する。
そのため通常のセルハンドラーがフォーカスを設定せず、DataGrid本体にフォーカスが残った。
`CurrentCell` は元のファイルを保持していたが、前回の方向キー補完はそれを参照せず「操作対象なし」と判定していた。

通常起動で `file-3.txt` の名前セル→同じ行のサイズセル→↑を操作したところ、修正前は `file-7.txt` へ移動した。
記録は `logs/cell-cursor-before.jsonl`。UI Automationの `focused_element` は検索欄を返す場合があるため、実画面とアプリ内のWPFフォーカス記録を併用した。

## 変更

- クリックした行を選択状態とは別の操作基準として、FullPathで記憶する。
- 実際に行へキーボードフォーカスが移るたびに記憶を更新する。Ctrlによる移動や複数選択の先頭項目との違いを保持する。
- 矩形選択によって通常処理が省略された場合だけ、クリック後にその行のセルフォーカスを復元する。↑↓の隣接行計算はDataGrid標準処理に任せる。
- 実フォーカス行、表示中の記憶済みファイル、有効なCurrentCell、SelectedItemの順で操作基準を解決する。暗黙に先頭を指すことがあるコレクションビューのCurrentItemだけでは操作基準にしない。
- ソート後も同じFullPathを現在の表示一覧から検索して復元する。行番号は保持しない。
- 有効な基準が存在しない場合だけ↑で末尾、↓で先頭を開始点とする。フィルター除外項目は使用しない。
- 既存のWindowフォーカス回復経路にも同じ基準解決を使用し、復元したセルへキーのバブルイベントを届けてDataGrid標準の処理を使用する。
- 検索・名前変更などの入力欄や他のコントロールから一覧へ方向キーを転送しない。保留中の復元は、その後のクリック・キー移動で無効化する。

## 通常起動GUIの確認

通常のFastExplorer.exeを `--single-tab logs/focus-fixture` で起動し、Computer Useの実マウスクリック・キー入力で確認した。隔離GUIホストによる確認ではない。

| 操作 | 実測 |
| --- | --- |
| file-3を選択→同じ行のサイズセル→↑↓ | file-2→file-3 |
| 別の行file-4のサイズセル→↑↓ | file-3→file-4 |
| file-3の種類セル→↓↑ | file-4→file-3 |
| file-5の更新日時セル→↑↓ | file-4→file-5 |
| サイズ昇順ソート→↑ | 保持したfile-4から、並べ替え後の直前のfile-5へ |
| file-5を保持してサイズ降順へ→↑↓ | file-5が3行目から5行目に移っても、file-4→file-5 |
| 種類・更新日時ソート→↑↓ | 保持したfile-5を基準にfile-4→file-5 |
| Shift+↑ | 2項目の範囲選択 |
| Ctrl+A | 表示中の7項目を選択 |

`Keyboard.FocusedElement`、FocusManagerの論理フォーカス、SelectedItem/SelectedItems、DataGrid.CurrentItem/CurrentCell、コレクションビューのCurrentItem、ActivePaneを記録した。
操作対象のセルへフォーカスが移り、★ボタンへ移動しないことを確認。記録は `logs/cell-cursor-after.jsonl`。
通常の↑↓15操作について、キー入力前のファイルと表示順から期待する隣接ファイルを算出し、入力後のCurrentCell・実フォーカスと一致することも照合した（`logs/cell-cursor-gui-results.json`）。

## 回帰テスト

`Tests/TabDisplayRegression --directional-focus-only --test-root logs` で、Single/Split左右、Top/Side、Details/List/Tiles/LargeIcons、1007項目の仮想化、フィルター、空一覧、1項目、ソートと遅延復元、検索入力の除外を検証する。
Detailsでは名前列限定選択の有効・無効それぞれでサイズ・種類・日時セルのクリックをルーティングし、通常のDataGrid.KeyDownで隣接行へ動くことも確認する。
これらはオフスクリーンのWPF回帰テストであり、上記の通常起動GUI確認と区別する。

最終結果は **909チェック成功**。Windowへ実フォーカスが移った状態の回復、CurrentCellも実フォーカスもなく選択だけが残った場合の回復も含む。
実行ログは `logs/cell-cursor-final-regression-20261022-205309-b7cc894b.log`。
