# タイトルバーへのコマンド入力統合

2026-10-11。実装・検証後、ユーザーの追加指示によりコミット。pushなし。

## 最終仕様

タイトルバーは `[既存アイコン] Fast Explorer    [ > コマンド入力 ]    [最小化][最大化/復元][閉じる]`。
後続はBreadcrumb、ファイル操作ツールバー、タブ/ファイル一覧。最新の指示に従いL/RボタンはSingle/Splitとも削除した。

`l コマンド` / `L コマンド` は左、`r コマンド` / `R コマンド` は右。先頭の単独トークンと空白を解析する。
入力や候補確定ではアクティブペインやフォーカスを変更しない。正常終了後に操作対象の一覧へフォーカスを戻す。
実行中に次の入力、対象ペイン、Single/Splitを変更した場合は古い実行結果で入力やフォーカスを上書きしない。
失敗時は入力を保持し、help/settings系のコマンドで一覧へフォーカスを奪わない。
Singleでは接頭辞を除去して唯一のペインを操作する。従来の接頭辞なし入力と `/L` / `/R` も維持した。

Enterは入力済みの有効なcdパスを実行する。上下キーで明示的に選んだ候補、またはパス未入力・入力途中の候補は先に確定してから実行する。自動選択された子フォルダーで入力済みパスを置き換えないため、途中のフォルダーへ直接移動できる。
Tabまたは候補クリックで補完を確定し、上下キーで候補を選択できる。
選択中の候補のコマンド文字・説明文字は、追加の指示に従って黒に変更した。

## 配置と既存機能

MainWindowの既存TitleBarと同じGridセルに、背景のないContentControlを配置した。
ExplorerPageの既存CommandBarインスタンスをResourcesに保持し、Loaded/Unloadedでホストへ着脱する。
DataContextをExplorerPageへ明示的に保持し、既存のCurrentPath/左右パス/Single-Split/表示設定Binding、サービス、イベントを再利用する。
TextBox、補完Popup、クリア、Escape、F1、既存のCtrlショートカットとコマンド実行処理は同じコントロールに残る。

入力欄はGrid内でタイトルバー全体の中央へ配置する。通常450 DIP、MaxWidth 500 DIP。
既存テンプレートのタイトル右端とCaption Buttons左端をDIPで実測し、左右の除外幅の大きい方を両側へ確保する。
幅は `min(450, タイトルバー幅 - 2 × 除外幅)` とし、不足時に縮小する。
既存最小ウィンドウ幅800 DIP・高さ600 DIPは変更していない。Top/SideやSingle/Splitで中央位置を変える要素はない。

FluentWindowのWindowChromeはCaptionHeight=0で、WPF-UI TitleBarが独自にWM_NCHITTESTを処理する実装をローカルソースで確認した。
入力BorderへWindowChrome.IsHitTestVisibleInChromeを設定し、TitleBar.WndProcInvokedで入力欄上だけHTCLIENTを返す。
画面座標からPointFromScreenで入力領域を判定し、空白のHTCAPTION、既存のCaption Buttons、リサイズ境界はWPF-UIに委譲する。
WPF-UI本体は変更していない。入力コントロールはTitleBarの子ではなく同じ行のホスト内にあるため、右クリックがTitleBarのシステムメニュー処理へ流れない。

PopupのPlacementTargetは同じCommandInput TextBox。幅を入力BorderのActualWidthへBindingした。
ウィンドウ移動・サイズ変更・状態変更・DPI変更・入力欄サイズ変更で再配置する。
UnloadedでPopupを閉じて候補検索をキャンセルし、Windowのイベント購読を解除する。
TextBoxのContextMenuを開くと候補Popupを閉じる。入力フォーカスがない場合に候補を自動再表示しない。

背景、境界、通常文字、Hoverは既存DynamicResourceを再利用した。選択候補の黒文字は今回の追加指定による例外。
AutomationProperties.Nameをコマンド入力へ設定した。既存TextBoxのキーボード操作は維持する。

## 削除した行と高さ

ExplorerPage.RootGridのコマンド専用Auto行と、その下の内容を配置するGrid.Row指定を削除した。
コマンド専用のBorder・Margin(4,6)・Padding(8,4)を廃止し、タイトルバー内の入力Borderを高さ32 DIPへ調整した。
TitleBarは既存48 DIPのまま。既存のテーマ付きTextBoxと旧Border寸法をWPF LayoutRoundingで計測した旧行は38 DIP。
したがってコマンドバー表示時のファイル一覧領域は縦に38 DIP増加する（100%相当の自動計測）。
元々コマンドバーを非表示にしていた場合の増加は0 DIP。物理DPI違いによる端数の丸めは実画面未検証。

## 変更ファイル

- FastExplorer/Views/Windows/MainWindow.xaml: タイトル行のコマンドホスト
- FastExplorer/Views/Windows/MainWindow.xaml.cs: 着脱、タイトル/Caption寸法計測、HitTest
- FastExplorer/Views/Pages/ExplorerPage.xaml: 既存インスタンスの保持、旧行削除、完了時フォーカスイベント
- FastExplorer/Views/Pages/ExplorerPage.xaml.cs: Binding元保持、ホストへの着脱、完了後の対象一覧フォーカス
- FastExplorer/Controls/CommandBar.xaml: L/R削除、入力寸法、Popup幅、選択候補の黒文字
- FastExplorer/Controls/CommandBar.xaml.cs: 中央幅制御、Popup追従、Enter実行、完了時のフォーカス要求
- FastExplorer/Services/CommandBarService.cs: 先頭l/r解析と補完への指定保持
- Tests/CommandBarRegression/Program.cs: 接頭辞、入力中/完了時の対象制御、cdのEnter、候補色とレイアウト回帰
- Tests/CommandBarRegression/README.md: 自動確認内容
- Tests/TabDisplayRegression/Program.cs: ページ配置だけの--page-layout-only追加
- Tests/TabDisplayRegression/README.md: 実行方法
- Tests/CommandBarRegression/TITLEBAR_REPORT.md: 本報告

## 確認と制約

自動テストと実画面の観察は区別する。Computer Useで起動し、Light・Split+Sideの実画面にて中央入力、L/R不存在、旧行不存在、TextBoxへの入力、入力直下のPopupを観察した。
操作中のユーザー入力が検出されたため、その後のマウス/ウィンドウ操作を自動で割り込ませていない。
自動レイアウトテストはLight/Dark、幅800/900/1100、Single/Split往復、同じTextBoxのPopupターゲット、Chrome属性を確認する。
コマンドテストは先頭l/r全大小文字、空白入りパス、補完後の接頭辞保持、入力中の対象不変更、非同期コピー後のフォーカス保護、Enter/Tab、選択候補の黒文字を確認する。

実画面未検証: 文字列のドラッグ選択、単語ダブルクリック、TextBox ContextMenu、候補のマウスクリック、空白タイトルバーのドラッグ/ダブルクリック、Caption Buttons、最小化復帰、リサイズ中のPopup追従、物理DPI100/125/150%、異なるDPIのマルチモニター移動、Dark/Accent/Hover/Disabledの実画面、IME。
Single/Split × Top/Sideのアプリページ配置は既存TabDisplayRegressionの自動WPF描画で確認するが、全4組合せのネイティブ操作を実画面で網羅してはいない。

起動中のアプリを終了せず検証するため、テストはbin/TitleBarValidation以下へ別ビルドした。
通常出力先はUseAppHost=falseで既存exeを保持したままアプリDLLを最新へビルドした。最新変更の利用には起動中のFast Explorerの再起動が必要。
セッション形式、NavigationView、タブグループ/ロック/復元、Breadcrumb、ファイル操作、一覧の表示密度の値は変更していない。移動時にセルが一時的にDataGridから外れても文字サイズ・余白のBindingエラーが出ないよう、各DataGridのResourcesにCellDensityProxyを置き、その一覧のタブViewModelを使うBindingに置き換えた。ページ全体のRowSelectionProxyは選択設定専用とし、文字サイズ・余白には使わない。

## 回帰テスト結果

| テスト | 結果 |
|---|---|
| FastExplorer通常出力先ビルド | 成功、警告0・エラー0 |
| CommandBarRegression | 350項目成功。Light/Dark、l/r、完了時フォーカス、cd Enter、Tab、黒文字を含む |
| BreadcrumbRegression | 304項目成功 |
| DragDropRegression | 成功（ヘッダー、選択、ドロップルーティング等） |
| NetworkRegression | 28項目成功 |
| OneDriveRegression | 25項目成功 |
| RuntimeWarningsRegression | 成功。Home/End、ソート189項目、Light/Dark・6レイアウト倍率・Binding警告なしを含む |
| StatusBarRegression | 181項目成功 |
| TabDisplayRegression --page-layout-only | 2919項目成功。Single/Split × Top/SideをLight/DarkでWPF描画し、切替・既存UIを確認 |
| TabDisplayRegression全体 | 失敗。DisplayDensityChecks.csのgrid.BeginEdit()で「Rename begins」検証に失敗 |
| FileOperationsRegression | 失敗。依存復元後、Split解除時の右タブイベント解除検証に失敗 |
| ContextMenuRegression | 失敗。設定画面のお気に入り候補一覧で「Picker UI did not settle」 |

失敗箇所の表示密度・タブ寿命管理・ContextMenuは今回の変更対象外で、修正を加えていない。全回帰テスト成功とは報告しない。
最初のFileOperationsテストは古い依存解決結果によるSharpCompress競合もあったため依存関係を再復元し、ZIP上書き確認を通過した後の上記失敗まで再検証した。
テストログは実行環境のTempにFastExplorer-*-titlebar-*.logとして保存した。

追加修正: cd候補を確定してからEnter実行するテストと、一覧入れ替え・セル切り離し中の文字サイズ/余白更新テストを追加した。通常出力先ビルドは警告0・エラー0。

親フォルダー移動時の追加修正: RowSelectionProxyがExplorerPageViewModelを参照するため密度プロパティを解決できなかった問題を修正。通常・分割ペイン各一覧のCellDensityProxyからExplorerViewModelを参照する。回帰テストもページとタブの参照元を分離し、実際のExplorerPageのセルスタイルで参照先とズーム追従を検証する。

追加検証結果: RuntimeWarningsRegressionはBinding警告なしで成功。実ページの各タブ参照を含むTabDisplayRegression --page-layout-onlyは2919項目成功。通常出力先ビルドは警告0・エラー0。親フォルダーへのダブルクリック操作そのものは実画面で未検証。

cd成功後のキャンセル例外通知: コマンド候補の150ms待機をキャンセルすると、捕捉済みTaskCanceledExceptionがデバッガーへ通知されていた。短い待機終了後に取消トークンを確認して古い候補を破棄する方式へ変更した。連続入力・成功後クリア・Popup再表示防止を含むCommandBarRegressionは350項目成功。この追加修正は未コミット。

コマンド後の余白ダブルクリック・ペイン外周枠の追加修正: 余白に項目がない場合、残っているSelectedItemを開くフォールバックを除去して親移動を優先した。Single/左右SplitのTabViewだけFocusVisualStyleをnullにし、ペイン全体の外周フォーカス表示を抑制した。入力欄や個々の操作コントロールのフォーカス表示は維持する。TabDisplayRegression --command-navigation-onlyは317項目成功。通常出力先とテストビルドは警告0・エラー0。追加の全page-layout実行は途中で停止して今回の対象に限定した検証を完了した。実際のマウス操作とホーム遷移後の枠の実画面再確認は未検証。追加修正は未コミット。

再修正・実マウス検証: DataGridにはページ側の矩形選択を終了するPreviewMouseLeftButtonUpが接続されておらず、捕捉解除を通常・分割の両一覧へ接続した。余白のダブルクリックはPreviewMouseDoubleClickで先に処理する（ヘッダー・スクロールバー・操作部品を除外）。一覧自体のFocusVisualStyleもnullにして外周枠を抑制した。コマンド後のフォーカス先はキャッシュ検索を使わず、対象TabView内の表示中・選択中タブの一覧から選ぶ。Singleで隠れたSplitペインが検索される問題も解消した。
検証: --command-navigation-onlyは365項目成功（表示中の一覧へのフォーカス、MouseUpのイベント経路と捕捉解除も追加）。DragDropRegressionは成功。通常ビルドは警告0・エラー0。隔離した実ページ画面のSingle＋TopおよびSplit＋SideでComputer Useによる実マウス入力を実施し、cd／r cdの成功通知、空入力へ戻ること、移動先で最初のダブルクリックにより親へ戻ること、一覧外周枠が出ないことを確認した。マウスログもDown 1→Up（捕捉なし）→Down 2→Up（捕捉なし）。これにより上記の該当実画面未検証項目を一部解消した。物理DPIや全テーマ・全組み合わせのネイティブ操作の網羅は未検証。追加修正は未コミット。

初回ダブルクリックの再報告への対応: 先のネイティブ確認は通常Windowに実ページを載せた隔離画面であり、実アプリの起動経路では再発報告があった。フォーカス／テンプレート／マウス捕捉の変化でWPFのクリック対象が変わる場合を想定し、余白のPreviewMouseLeftButtonDownをページで先に観測し、同じ一覧・座標・Windows設定の時間内にある2回のクリックから親移動を判定する。ドラッグ・項目や操作部品へのクリックは候補を破棄し、通常のMouseDoubleClickとの二重移動を防止する。DPIに応じたWindowsのダブルクリック矩形を使う。--command-navigation-onlyは437項目成功（クリック間のフォーカス変更・離れた位置の除外・重複イベントの除外を追加）。実アプリの再発条件での物理操作は未検証であり、完全解消とは断定しない。追加修正は未コミット。

cd後のタブ名／パス不一致への対応: NavigationRequestedをTaskを返す通知に変更し、cd・..・~は対象ViewModelのNavigateToDirectoryAsyncが完了してから成功通知・入力クリア・フォーカス復元へ進む。CurrentPath変更時のタブ名更新をBackgroundキューから同期更新へ変更し、クリックやDispatcher待機を挟まずタブのパス・名前を一致させる。既存のFileOperationsRegressionの通知購読もTask.CompletedTaskへ合わせた。通常ビルドは警告0・エラー0。追加検証はTabDisplayRegression --command-navigation-only 443項目成功、CommandBarRegression 362項目成功（移動待機中の入力保持・ペイン非切替・フォーカス非復元を含む）。同時実行した初回の候補選択テストは一度失敗したが、単独で3回連続成功した。原因は断定していない。実アプリの再発条件での物理操作は未検証。追加修正は未コミット。

画像のC:誤表示と初回親移動の根本原因: 候補が付加する末尾の区切り文字によりPath.GetFileNameが空になってドライブ名へフォールバックし、Directory.GetParentも同じフォルダーを返していた。GetTabTitleFromPathとFileSystemService.GetParentPathで末尾区切り文字を扱い、cdの要求パスはGetFullPathとTrimEndingDirectorySeparatorで正規化する。..コマンドも同じ親パス対策を適用した。前回の独自クリック回数判定は削除し、既存のダブルクリック処理を使う。末尾\・/、.aws、ドライブ直下・UNCタイトルと、実際の一時フォルダーでcd完了→初回親移動までの回帰テストを追加した。通常ビルドは警告0・エラー0、CommandBarRegressionは362項目成功。ユーザーの実画面の再発条件は未検証。追加修正は未コミット。
追加実行結果: TabDisplayRegression --command-navigation-onlyは395項目成功。旧クリック判定専用チェックを除き、実フォルダーのcd→初回親移動、末尾区切り文字によるタブ名誤表示の検証に置き換えた。
