# 名前変更中のマウス範囲選択修正（2026-11-02）

## 再現条件と根本原因

ファイル／フォルダーをF2等で名前変更し、編集TextBox内で左ボタンを押したまま移動すると、親のファイルD&Dがテキスト選択に割り込む。

詳細表示のSingle／Splitはともに `DataGridDragDropBehavior.IsEnabled=True` を使用する。共有Behaviorは `PreviewMouseLeftButtonDown` を `handledEventsToo:true` で購読し、OriginalSourceからDataGridRowを取得するが、編集TextBoxや編集中の判定がない。ページの行ハンドラーにある `_isRenaming` のreturnでは、この独立したBehaviorを抑止できない。

確認した処理経路は次のとおり。

1. TextBox内部からの押下 → ページのPreview処理 → DataGridの共有Behavior `OnMouseDown` → `HandleMouseDown`。
2. TextBoxの祖先行をドラッグ元として登録し、選択項目と `s_pendingDragGrid` を保持する。
3. 次の移動 → `InputManager.PreProcessInput` → `HandlePendingMouseMove` → `HandleMouseMove`。通常のDataGrid.PreviewMouseMoveからも同じ処理へ到達する。
4. しきい値未満でも移動イベントをHandledにし、しきい値到達時には矩形選択解除・行選択復元・ペイロード生成 → `DragDrop.DoDragDrop` に進む。TextBoxの標準選択よりファイルD&Dが優先され、ドロップ対象がなければ禁止カーソルになる。

ListView系にはページ自身の `ListViewItem_PreviewMouseMove` → Shell／内部ファイルD&Dという別経路があり、従来はここに編集中のガードがない。MouseDownでは `_isRenaming` の判定より前に `_draggedItem` を更新していたため、以前の `_draggedItems` と組み合わさる余地もあった。

GiveFeedback／QueryContinueDragを用いるタブ移動は別経路で、今回の変更対象にしていない。TextBoxの初期フォーカスや拡張子を除く選択処理にも変更はない。修正前アプリでの実マウス再現は行っておらず、原因経路はソースとWPF回帰テストで確認した。

## 修正内容と影響

- 名前変更開始時にページ側のファイルドラッグ候補を解除する。
- 編集するDataGridの共有Behaviorだけを一時無効化する。既存の無効化処理がInputManagerの押下候補も解除するため、子TextBoxでHandledを設定する対処では届かない入力監視経路も止まる。
- 元から有効だったDataGridを記録し、共通の `EndRename` で再有効化する。元から無効なら無効のままにする。`SetCurrentValue` を使い、プロパティの値の供給元を置き換えない。
- ListViewとDataGridの旧フォールバック経路は、編集中・編集TextBox保持中・TextBox由来の移動を処理しない。確定の非同期処理中に `_isRenaming` だけ先にfalseになっても、編集TextBoxが残る間は開始しない。

TextBox側のHandled設定やマウス捕捉の取得・解放は追加していない。標準の文字選択と文字入力に任せる。F2、Enter、Esc、Tab、初期選択、外側クリックの確定ロジックは変更しない。

共有Behaviorの一時無効化中は、そのDataGridの共有ドロップ／ホバーイベント購読も一時停止する。編集中に外からファイルをドロップする動作は未検証。編集終了後には同じイベント購読を復元する。通常時のドラッグ開始距離、時間条件、複数選択の保存、Splitペイン外への高速移動監視、コピー・移動処理には変更を加えていない。

## 自動検証

`Tests/DragDropRegression/RenameDragChecks.cs` を追加し、既存の実DataGridRow／DataGridCell内へTextBoxを置いたWPFツリーで確認した。

- 編集前の押下候補があっても、編集開始時に解除される。
- TextBoxのPreviewMouseLeftButtonDown（未処理／処理済み）とPreviewMouseMoveをRaiseEventでルーティングする。
- InputManagerからの移動転送にもPressedを渡し、ファイルペイロード生成が0回、Handledの変更なし、TextBoxのマウス捕捉維持を確認する。DoDragDrop直前のペイロード生成へ到達しないことを検証する。
- 共通EndRenameとTextBoxの実PreviewKeyDownルートによるEscキャンセルで有効状態が復元され、その後の押下・移動ではペイロード生成へ1回到達する。
- 元から共有Behavior無効だった場合に勝手に有効化しない。

物理マウス入力による選択範囲の算出そのものを、この自動テストで代用してはいない。通常時はペイロード生成まで検証し、OLEのモーダルDoDragDropは起動しない。

既存のD&D回帰も全件成功：横／縦4 DIPs境界、しきい値未満、高速ペイン外移動、550ms後の低速ドラッグ、MouseUp取りこぼし、複数選択保持、10パス判定、4ドロップイベント経路、転送効果、矩形選択開始・終了。

`UiWorkRegression` も12/12監査、28アサーション成功。変更なし／キャンセルのCellEditEnding後に編集状態が解除される既存テストも成功した。

## 実GUI検証

computer-useスキルの `@oai/sky` を用い、DebugのFastExplorer.exeを通常起動した。隔離GUIホストではない。ファイル操作は `logs/rename-mouse-fixture` と `logs/rename-mouse-target` の専用データのみを使用した。

| 条件／操作 | 結果 |
| --- | --- |
| Split左・Sideタブ・詳細、日本語＋英数字＋拡張子ありファイルをF2 | 成功。拡張子以外を初期選択 |
| Homeで初期選択解除後、左→右へドラッグ | `日本語-file` の部分選択を画面／selected_textで確認 |
| 選択文字列をreplacedへ置換しEnter | `replaced-123.txt` が画面と実ファイルに反映 |
| 日本語フォルダーをF2 | 全名の初期選択を確認 |
| Endで選択解除後、右→左へドラッグ | `folder-123` の部分選択を画面／selected_textで確認 |
| フォルダー編集をEsc | 編集欄終了、実名維持 |
| 編集終了後、ファイルを左→右ペインへD&D | 成功。元から消え、移動先と右一覧に出現 |
| 右ペインでF2／Esc | 編集欄の開始・終了を確認 |
| 右ペインでドラッグ範囲選択 | 判定保留。アクセシビリティのフォーカス情報が古い検索欄を返し、選択結果を確定できなかった |
| 右→左ペインへファイルD&D | 成功。元の専用フォルダーに戻り、右の専用フォルダーから消失 |
| Single・Sideタブ・詳細 | 表示切替まで確認。編集ドラッグは未検証 |
| Topタブ、List／Tiles／LargeIcons等、長い名前、拡張子なしの編集 | 未検証 |
| Ctrl+A、Shift+矢印、単語ダブルクリック、Tab、外側クリック確定 | 実GUI未検証。関連実装は変更なし |
| 複数ファイル／フォルダーの実D&D、同一ペイン内フォルダーへのドロップ、実入力の高速移動 | 未検証。通常D&Dの選択・開始条件は自動回帰で確認 |

GUIツールの状態取得には更新遅延があり、初回のドラッグでは選択結果が確定しない場合があった。確認できた選択結果だけを成功としている。Single表示へ切替後、古いアクセシビリティ要素への操作がタイムアウトし、ツールが `Computer Use helper already has an active request` を返し続けた。軽量呼出し再試行とJSカーネル再初期化でも復旧せず、スキルの回復手順に従って追加のGUI入力を中止した。アプリ不具合と判定できる情報はない。

## ビルド・実行ログ

- Debug本体：成功、初回ビルドは警告0／エラー0。`logs/rename-debug-build-20261102-000626-14dae60e.log`
- Release本体：成功、エラー0。NuGet監査データ取得失敗のNU1900が2件。`logs/rename-release-build-20261102-000815-3f4b0a8c.log`
- D&D回帰：成功。`logs/rename-final-drag-tests-20261102-001355-f6ceab15.log`。Escルーティング追加後にも再ビルド・再実行した（`logs/rename-escape-test-build-*`、`logs/rename-escape-drag-tests-*`）。
- UI回帰：成功。`logs/rename-ui-tests-20261102-001149-9cd39ec1.log`。テストビルドには既存Vanara参照バージョン競合MSB3277とNU1900の警告あり。
- 初期のdotnet runはビルド失敗だけを返したため、明示的なdotnet buildとDLL実行に切替。追加テストの初回実行では復帰後移動イベントのRoutedEvent指定漏れで失敗し、テストを修正して再実行済み。

## 変更ファイルとGit

- `FastExplorer/Views/Pages/ExplorerPage.xaml.cs`：編集中のD&D停止／復帰、旧ドラッグ開始経路のガード。
- `Tests/DragDropRegression/RenameDragChecks.cs`：WPF回帰テスト追加。
- `Tests/DragDropRegression/Program.cs`：テスト呼出し追加。
- `Tests/DragDropRegression/README.md`：検証範囲追記。
- 本書。

開始時はmain、HEAD `8d17e4a`、作業ツリーはクリーン。既存スタッシュ39件を保持し、別リポジトリChappyは変更していない。修正は独立した1コミットにまとめ、Pushしない。コミットSHAはチャットの最終報告に記載する。

残る確認事項は上表の未検証／判定保留項目。テキスト範囲選択の実GUI成功と自動回帰成功をもって、全表示構成の実入力成功とみなしてはいない。
