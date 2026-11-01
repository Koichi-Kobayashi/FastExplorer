# ダイアログ背景の整理（2026-11-01）

## 調査結果と適用対象

| 画面 | 既存のタイトル・本文・フッター | 共通化後 |
| --- | --- | --- |
| 設定 | FluentWindow + WPF-UI TitleBar。RootGridはApplicationBackgroundBrush。左NavigationViewはTabAndNavigationBackgroundBrushを指定するが、テンプレートが透過描画する部分では本文と同化。フッターなし | 共通タイトル、本文の既存色を維持。左側を共通補助面と右境界線で区別 |
| MessageBox | WPF-UI MessageBox。テンプレート内TitleBarとタイトルTextBlock。背景はApplicationBackgroundBrush、上部オーバーレイを透明化。フッターは同じウィンドウ背景と標準境界線 | 上部オーバーレイをタイトル行だけに限定。本文色を維持し、フッターに共通背景と境界線を適用 |
| 競合確認 | OverwriteContentDialog、ホストがない場合はOverwriteMessageBox。本文は共通ConflictResolutionView / ConflictListView | 上記2経路の共通表示ヘルパー経由で反映。選択・続行・スキップ・キャンセル判定は変更なし |
| その他のContentDialog | フォルダー作成エラー、よく使う操作の追加など。独立タイトルバーなし。WPF-UIのタイトルと本文を含む上部面、ボタンの下部面 | 良好なタイトル・本文配置を維持し、上部はアプリ本文色、下部は共通フッター。標準の境界線を利用 |
| タグ作成、タグキー編集、色選択、ファイル振り分け、タグ付きファイル一覧 | FluentWindow + WPF-UI TitleBar。本文はApplicationBackgroundBrush。本文Grid内のボタン行まで同じ背景 | 共通タイトルとフッターBorder。既存のボタン・名前・イベント・配置方向を維持 |
| タグ編集 | FluentWindow + TitleBar。本文はApplicationBackgroundBrush。既存ButtonsBorderはControlFillColorDefaultBrushと上境界線 | 既存Borderに共通フッタースタイルを適用 |
| 独自プロパティ | FluentWindow + TitleBar。本文はApplicationBackgroundBrush。ルート最下行のButtonsGridに専用背景なし | 共通タイトル、ボタン行の周囲に共通フッター |
| Store更新進捗 | 通常のWPF Window、OS管理のタイトルバー。本文はApplicationBackgroundBrush。StackPanelに状態・進捗・キャンセル | OSタイトルバーを維持し、キャンセル領域だけ共通フッター |

メイン画面、OpenFileDialog、Shell標準のプロパティ等は変更していない。従来は共通の色設定ヘルパーがある一方、ダイアログのタイトル・フッターをまとめる明示的スタイルはなかった。

## 色の取得元と配色

本文は既存の `ApplicationBackgroundBrush` を使う。Lightでは設定済みのThemeColorCode（ブルーは `#CAE2F4`）、Darkでは既存の `ResetToDefaultDarkThemeColors` の暗色が供給される。`TabAndNavigationBackgroundBrush` は従来の副色。文字は `TextFillColorPrimaryBrush`、境界線は既存の `ControlStrokeColorDefaultBrush` を参照する。

各画面にHEX値を追加していない。`DialogSurfaces.UpdatePalette` が既存の本文色から色相を保った補助色を生成し、既存のLight色設定・Dark初期化・Light既定色復帰の処理に合わせて更新する。

- `DialogTitleBarBackgroundBrush`：Lightは本文に黒を8%混合。暗い本文では25%混合し、黒付近でも差を確保する。
- `DialogFooterBackgroundBrush`：Lightは本文に黒を3%混合。暗い本文では白を3.5%混合する。
- `DialogTitleBarStyle`：WPF-UI標準TitleBarスタイルを継承し、背景と下境界線のみ設定。
- `DialogFooterStyle`：背景と上境界線だけを持つBorderスタイル。

本文と境界線は既存リソースを再利用するため、別名のブラシは増やしていない。色はDynamicResource / SetResourceReferenceで参照する。ContentDialog内のブラシのローカルコピーをなくし、ボタンやチェックボックスはWPF-UIの動的テーマリソースに任せる。

MessageBox / ContentDialogのテンプレート全体は複製していない。読み込み時に既存の名前付き本文パーツから背景面を特定し、装飾用Borderだけを変更する。ライブラリを更新してテンプレート構造が変わった場合は、対応する回帰テストで確認する必要がある。

## 動作の維持

TitleBarの入力処理・WindowChrome・ウィンドウ操作・Owner・ShowDialogAsync / ShowAsync・戻り値・フォーカス処理・キー処理・保存復元・高速再起動を変更していない。MessageBoxのCloseボタンは従来どおり `MessageBoxResult.None` を返す。ファイル操作、ソート処理、タブ管理は変更していない。

## 検証

最終結果と未実施事項は、このファイル末尾の検証記録を参照。

コマンド出力と画像はリポジトリの `logs/` に保存する。実アプリのエラーログ保存先は変更していない。画像はコミット対象外。

## 変更ファイル

- `FastExplorer/App.xaml`、`App.xaml.cs`：共通辞書の読み込み、既存の色更新経路でパレット更新。
- `FastExplorer/Resources/DialogStyles.xaml`、`Helpers/DialogSurfaces.cs`：共通の背景・境界スタイルと表示補助。
- `Helpers/MessageBoxPresentation.cs`、`ContentDialogPresentation.cs`：既存の非同期表示経路から装飾を適用。
- `Helpers/StoreUpdateProgressDialog.cs`：ネイティブタイトルバーを維持したフッター装飾。
- `Views/Windows/SettingsWindow.xaml`、`ColorPickerDialog.xaml`、`FileSortDialog.xaml`、`PropertiesDialog.xaml`、`TagCreateDialog.xaml`、`TagEditDialog.xaml`、`TagKeyEditDialog.xaml`、`TaggedFilesListDialog.xaml`：共通スタイル適用。
- `Tests/TabDisplayRegression/Program.cs`、`MessageBoxChecks.cs`、`FileSortDialogChecks.cs`：共通辞書の初期化、動的背景・全ボタン戻り値・フッターの検証、描画画像保存。
- `Tests/StoreUpdateRegression/Program.cs`：フッターBorder内の既存キャンセルボタンを取得するよう試験を調整。
- 本報告書。

## 検証記録

| 項目 | 結果 |
| --- | --- |
| Debugビルド（アプリとTabDisplayRegression） | 成功、警告0・エラー0。`logs/dialog-debug-verified-20261101-223444-224801aa.log` |
| Releaseアプリビルド | 成功、警告0・エラー0。`logs/dialog-release-verified-20261101-223444-7312933d.log` |
| ダイアログ関連回帰 | 787チェック成功。Light / Dark、全MessageBoxボタンの結果、明示・暗黙・入れ子Ownerからの中央表示、表示中の背景・文字・境界の更新、振り分けの確定・キャンセル、Esc優先順位。`logs/dialog-verified-regression-20261101-223636-9a228261.log` |
| フォーカス復帰 | 183チェック成功。単一/分割、上/横タブ、Details/Listからの復帰、編集欄や別ペインからフォーカスを奪わないこと。`logs/dialog-focus-regression-20261101-223136-f5ac2a37.log` |
| 競合・キャンセル | 635チェック成功。ContentDialog / MessageBoxの選択結果・Esc・閉じる・転送確認を含む。`logs/dialog-conflict-regression-20261101-223000-b02f742e.log` |
| 更新進捗 | 成功・失敗・キャンセル・閉じる・タイムアウトの5ケース成功。ネイティブモーダル動作とOwnerの入力復帰を確認。`logs/dialog-store-tests-20261101-223325-46cd209b.log` |
| コピー履歴 | 3回反復、36チェック成功。`logs/dialog-copy-history-20261101-223444-343aafe8.log` |
| 追加Undo安全性テスト | 途中停止。最初の反復でコピー・移動の履歴保護など8ケースを通過後、一時ジャンクション作成に失敗。全試験成功とは扱わない。`logs/dialog-undo-regression-20261101-223058-194b94a7.log` |

FileOperationsRegressionのビルドはNuGet脆弱性情報の取得不可によるNU1900警告1件（コードエラー0）。起動中のアプリexeのロックによる追加テストビルド失敗は、アプリ終了後の再ビルドで解消した。MessageBoxの全ボタン試験を拡張した際のClose期待値は、ライブラリの既存仕様Noneに合わせて修正済み。テスト側のDark初期化もアプリ独自の背景・文字を含めて行うよう修正し、最終画像を目視確認した。

実アプリでは設定のLight / Dark、動的切り替え、ドラッグ移動、最大化・復元、最小サイズ760×520への縮小、閉じる・再表示と、LightのエラーMessageBoxの表示・OKボタン・元のアドレス欄への復帰を確認した。ContentDialogとMessageBoxのLight / DarkはWPF実ウィンドウを作成する回帰テストでも描画し、画像を目視確認した。これらの描画画像を、実アプリで全操作を手動確認した証拠とは扱わない。

画像は `logs/dialog-surfaces/`。`settings-before-light.jpg` が変更前、`settings-after-light.jpg` / `settings-after-dark.jpg` / `settings-small-light.jpg` / `message-box-after-light.jpg` が実アプリの変更後、`message-box-Light.png` / `message-box-Dark.png` / `content-dialog-Light.png` / `content-dialog-Dark.png` が回帰テストの描画。変更前Darkと変更前MessageBoxの画像は未取得。

未実施：OSのDPIを100% / 150% / 200%に切り替えた検証、実アプリのDark MessageBoxの実入力、実アプリでの競合転送操作、その他すべての独自ダイアログの実入力網羅、最小化、MessageBoxの実入力によるEsc / Enterの確定的な検証、高速再起動・位置保存復元の専用E2E。今回の実GUI操作でEnterを親ウィンドウへ送った試行は、モーダルへの入力配送を確定できないため成功に数えていない。

既存の変更は作業開始時点でなし。既存スタッシュは保持し、作業中に追加・適用・削除していない。1コミットにまとめ、Pushは行わない。コミットSHAは完了報告に記載する。
