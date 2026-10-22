# 中央GridSplitterのドラッグ中断（2026-10-23）

## 原因の特定

Sideタブ・通常ウィンドウ・Split復元起動のRelease版で、ユーザーの手動ドラッグを一時診断コードにより記録した。
Keyboard.FocusedElementとMouse.CapturedはいずれもSplitPaneGridSplitterで、Thumb.IsDraggingもtrueのまま継続していた。
入力先やマウス捕捉を失った問題ではなかった。

ログでは、ドラッグ開始時の分割領域幅1476px（左736・中央4・右736）が、最初の列幅更新後に1475pxとなった。
次のDragDeltaで左右のWidthが元の「*」へ戻り、その後のDragDeltaでも更新されない。
WPFのGridSplitter.MoveSplitterは、左右ともStar幅の場合、開始時と現在の左右合計幅が異なるとCancelResizeを実行して元のWidthへ戻し、リサイズ用の内部状態を破棄する。
この取消はThumb自体のドラッグ終了と別であるため、IsDragging=trueや最後のCompleted canceled=Falseとも両立する。

証跡: logs/splitter-gesture.jsonl（2026-10-22 23:46:23、23:48:56）。
WPF実装: https://github.com/dotnet/wpf/blob/main/src/Microsoft.DotNet.Wpf/src/PresentationFramework/System/Windows/Controls/GridSplitter.cs

親Gridの不要な列の削除も試したが、手動ドラッグで同じ1px変動と取消が再現したため、その変更は採用していない。
領域幅が変動するレイアウト処理そのものを特定したという主張はしない。

## 初回の回避策（7338c7c）

中央のSplitPaneGridSplitterだけShowsPreviewをTrueとする。
WPF標準のプレビュー線をドラッグ中に表示し、マウスボタンを離した際にペイン幅を確定する。
ドラッグ途中のペイン再レイアウトを避けることで、上記の幅変動による取消を防ぐ。
独自のドラッグ処理やマウス捕捉、親Grid変更は追加しない。一時診断コードと固定ログパスは削除した。

## 実GUIと回帰検証の区別

通常起動のRelease版でユーザーの手動操作により旧動作を再現し、その実際のイベント・列幅を記録した。
ShowsPreview=Trueへの変更後、ユーザーから「これだと動きますね」と正常動作の確認を得た。
一時診断コード削除後の実GUI再操作は行っていない。

追加した --splitter-resize-only はオフスクリーンのWPF回帰テストであり、実マウス操作とは区別する。
Top/Sideと奇数/偶数幅で、ペイン再レイアウト時の1px変動をモデル化し、従来の逐次リサイズでは取消が起こること、標準プレビューでは2回目以降のDragDeltaも反映され、リリースで幅を確定できることを比較する。
Debugビルドと59チェックが成功（logs/splitter-final-regression-20261022-235507-b2faea90.log）。

最終Releaseビルド成功。Release版も59チェック成功（logs/splitter-release-final-regression-20261023-012639-db6009ad.log）。ビルドはNU1900警告1件・エラー0件。

## ライブリサイズへの改善

中央バーをGridSplitterの派生型LivePaneGridSplitterへ変更し、ShowsPreview=False、ResizeDirection=Columnsとした。
左右ともStar幅のままドラッグすると、WPFは前述の合計幅変動を検出して操作を取り消す。
ドラッグ開始のクラスハンドラーで、WPFが内部状態を初期化する前に左列だけを現在のPixel幅へ変更する。
WPF標準のPixel/Starリサイズ処理で左列を動かし、右列は残り幅へ自動追従する。
このモードでは、利用可能幅の1px変動でStar/Star用の取消処理に入らず、マウス押下中も左右が伸縮する。

通常終了時は選択した左右幅をStar比率へ戻し、後のウィンドウ伸縮にも追従させる。
ドラッグ中は反対側のMinWidth/MaxWidthを左列の一時制約へ反映する。終了時に制約を復元する。
中断、Escape、フォーカス喪失では開始前の比率に戻す。プライベートなWPF状態のリフレクション操作、独自マウス捕捉、独自の移動計算は使用しない。

回帰テストをライブ更新用に変更し、Top/Side、幅1475/1476で、リリース前の更新、1px変動後の更新継続、終了後の比率維持、取消/Escape、右ペイン最小幅を確認。
Debug/Releaseの各87チェックが成功。中央バーの既存タブ移動・ドロップ境界の173チェックも成功。
ログ: logs/splitter-live-regression-20261023-013316-eb1a7d7a.log、logs/splitter-live-release-regression-20261023-013426-0e8ec095.log、logs/splitter-live-drop-boundary-20261023-013453-6e34b355.log。
Debug/Releaseビルド成功（テストプロジェクトでNU1900警告1件）。

通常起動のRelease版・Sideタブ・通常サイズ・Split復元の実GUIで、Computer Useの実マウスドラッグにより、中央境界の右方向790→910px、左方向910→705pxへの移動を確認。
リリース前に実際に左右が更新されることは上記WPFテストでも個別に検査した。

ユーザーの手動操作でも、通常起動した同じReleaseウィンドウで『押したまま左右ペインが追従する』ことを確認済み。
