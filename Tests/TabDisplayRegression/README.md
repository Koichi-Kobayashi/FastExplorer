# タブ表示・分割ペイン・グループ・復元・一覧の列と表示密度の回帰テスト

`--side-append-only` はLight／Dark × Single／Split左右 × 6／35タブ × 新規タブ追加位置の両設定で、＋下の余白への実ルーティングイベントを検証します。同一ペイン・左右間の末尾移動、グループ解除、折りたたみ状態・ロック順序の保持、末尾再ドロップの無変更、0／1件の宛先、スクロール途中、＋のクリックとドロップの分離、DragLeave・キャンセル時の表示解除、セッション保存・復元を対象にします。Windowsのマウス実入力検証とは区別します。

0件では既存の選択タブ用コンテンツが非表示になるため、同じサイドタブコントロールを独立配置して空の宛先処理を検証します。空ペインの表示仕様は変更しません。

`--sort-indicators-only` はLight／Dark × Single／Split左右 × Top／Sideで、全ソート可能列の昇降順と実際の比較順、非対象列の消去、FluentIconの方向、選択保持、左右の独立性、列幅・列順変更、タブのDataContext差し替えと再表示、フォルダー移動、フィルター解除、名前変更・削除後の明示更新を確認します。WPFページ上の回帰テストであり、Windowsのマウス実入力検証とは区別します。

```powershell
./scripts/Invoke-LoggedCommand.ps1 -Name sort-indicators -Command @('dotnet','Tests/TabDisplayRegression/bin/Debug/net10.0-windows10.0.22621.0/TabDisplayRegression.dll','--sort-indicators-only','--test-root','Tests/TabDisplayRegression/bin/test-data')
```

`--favorite-tooltip-only` は☆ボタンの説明と登録対象を、Light／Dark × Single／Split左右 × Top／Side × 選択なし／ファイル／フォルダー／複数／混在選択で確認します。反対のペインをアクティブにしてもボタンのタブの現在フォルダーを登録すること、重複防止と解除も検証します。お気に入りと設定は専用の試験フォルダーに隔離します。

`--side-insertion-only` はサイドタブの新規追加位置を検証します。新規・旧設定の末尾既定値、不正な数値・文字列・null・オブジェクト等のフォールバック、Single／Split左右 × 両モード × 未所属／グループ × 展開／折りたたみ × 選択なし・先頭・中間・末尾 × 複数ロックを確認します。設定変更時の既存順序と選択の維持、反対ペインへの非干渉、セッションの順序・所属・ロック・選択復元も対象です。

実際のExplorerPageと設定ページでも、Light／Darkの設定バインディング、両設定でのSide／Topの＋・複製、グループ・ロック、折りたたみグループへの挿入とスクロール、＋の固定位置、ドラッグ領域を検証します。これは通常起動アプリへの実入力検証とは区別してください。

```powershell
./scripts/Invoke-LoggedCommand.ps1 -Name side-insertion-build -Command @('dotnet','build','Tests/TabDisplayRegression','--no-restore','-m:1','-nr:false','-p:UseSharedCompilation=false')
./scripts/Invoke-LoggedCommand.ps1 -Name side-insertion-tests -Command @('dotnet','run','--no-build','--no-restore','--project','Tests/TabDisplayRegression','--','--side-insertion-only','--test-root','Tests/TabDisplayRegression/bin/test-data')
```

`--side-add-only` はサイドの＋配置を実際のExplorerPageで確認します。Light／Dark、Single／Split左右、1・4・12・36件、ウィンドウ高さ420／780、グループ展開／折りたたみ、Top／Side切り替え、スクロール両端での＋の表示、未所属タブの末尾追加と自動スクロール、末尾余白へのグループ外ドロップ、＋上のドロップ無効、保存済みスクロール位置の復元を対象にします。既存のコピー操作との互換性は `--tab-interactions-only` で確認します。

```powershell
./scripts/Invoke-LoggedCommand.ps1 -Name side-add-build -Command @('dotnet','build','Tests/TabDisplayRegression','--no-restore','-m:1','-nr:false','-p:UseSharedCompilation=false')
./scripts/Invoke-LoggedCommand.ps1 -Name side-add-tests -Command @('dotnet','run','--no-build','--no-restore','--project','Tests/TabDisplayRegression','--','--side-add-only','--test-root','Tests/TabDisplayRegression/bin/test-data')
```

`--interactive-side-add` は同じ本番ページを隔離設定の可視ウィンドウで開きます。上部の試験用ボタンで件数、グループ、Single／Split、Top／Side、高さ、テーマを切り替え、サイドの＋・スクロール・ドラッグを実入力で確認できます。通常のユーザー設定は変更しません。通常起動のMainWindow復元とは区別してください。

`--dialog-focus-only` はSingle／Split左右 × Top／Side × Details／Listで、削除確認後に失われたフォーカスを元の一覧へ戻す処理を検証します。削除対象セルから一覧への移動、全件削除後、別の入力欄・反対ペインへの移動、タブ差し替えを含みます。WPFのフォーカス状態を直接設定する回帰テストであり、実GUI入力テストとは区別してください。

`--select-all-only` は全7表示モードの既存確認に加え、1,005件のDataGridで名前・サイズ・種類・更新日時を各2回ソートし、直後のキーボードフォーカスと全選択を確認します。Single／Split左右、Top／Side、反対ペインの選択維持も対象です。

`--non-name-focus-only` はサイズ・種類・更新日時の本文クリックを、Single／Split左右 × Top／Side × 名前列のみ選択のオン／オフで検証します。コマンド入力・検索・パンくずボタンから開始し、実レイアウト位置で矩形選択処理が入力を消費しても一覧へキーボード入力が届くことを確認します。WPFイベント直接入力であり、Windowsの実入力とは区別してください。

`--deleted-refresh-only` は専用211件中7件の削除・復元を3回繰り返し、FileSystemWatcherと明示操作通知の両方による自動更新、内容保持、ファイル不存在／キャンセルのfirst-chance例外数を確認します。Shell境界は専用領域内の移動で代用し、ユーザーのタグDBは使用しません。

`--folder-tags-only` は実際のWPFページと隔離したSQLiteを使い、Light／Dark × Top／Side × グループ所属／未所属のタグ表示を確認します。Sideは180／160／140／96pxで所属・未所属とも表示を維持します。グループ追加・解除、折りたたみ・再展開、タブ選択、タグ変更・削除の通知、セッション復元後の表示、Topの狭い幅での非表示とツールチップ維持も対象です。

`--file-double-click-only` はSingle／Split左右で、選択前後・名前／アイコン・ファイル／フォルダー・連続／時間を空けた2回目の押下、遅延候補の取り消し、Dispatcher上のBeginEdit失効、マウスによるDataGrid編集の禁止、F2、メニューと同じ明示的な名前変更開始、Enter／Esc、全7表示モードを確認します。ファイルの外部起動はコマンド境界で記録し、関連付けアプリを起動しません。マウス入力は実際のWPF行・セルに対してイベントハンドラー順を再生し、キーはエディターからルーティングします。物理マウスによる手動操作の検証とは区別してください。

FastExplorerの詳細表示はChappyの編集ガードを使い、遅延名前変更だけをFastExplorerで管理します。参照先 `../Chappy/Chappy.Wpf.Controls/Behavior/DataGridEditGuardBehavior.cs` の `IsDelayedRenameEnabled` とマウス編集ガードの変更も必要です。現状のプロジェクトはChappyのRelease DLLを参照するため、先に以下をビルドします（出力ログはFastExplorerの `logs/`）。

```powershell
./scripts/Invoke-LoggedCommand.ps1 -Name chappy-rename -Command @('dotnet','build','../Chappy/Chappy.Wpf.Controls/Chappy.Wpf.Controls.csproj','-c','Release','-f','net10.0-windows','-p:GeneratePackageOnBuild=false','-p:UseSharedCompilation=false')
./scripts/Invoke-LoggedCommand.ps1 -Name file-clicks -Command @('dotnet','run','--project','Tests/TabDisplayRegression','-p:UseSharedCompilation=false','--','--file-double-click-only')
```

画像の出力先を共有するため、この回帰テストの各実行とビルドは直列で行ってください。

```powershell
./scripts/Invoke-LoggedCommand.ps1 -Name folder-tags -Command @('dotnet','run','--no-build','--no-restore','--project','Tests/TabDisplayRegression','--','--folder-tags-only','--test-root','Tests/TabDisplayRegression/bin/test-data')
```

`--side-drop-fixes-only` には、グループ末尾の挿入線と実際のドロップ位置の一致も含まれます。「ホーム」のグループにグループ外の「ScreenCapture」を追加する配置、複数メンバー、すでに末尾にいるタブ、次のグループ、折りたたみ、一覧末尾をLight／Darkで確認します。ドラッグ中のタブや次のグループ外タブの位置を基準に線がずれないことを、描画座標で検証します。

`--pane-selection-only` は、左右どちらへのペイン移動でも、元のペインで閉じる場合と同じタブが選択されることを確認します。同じグループの右側・左側の優先、通常の右隣・左隣、未選択タブの選択維持、グループ全体の移動、コレクション更新中の一時的な選択変更を検証します。`--pane-moves-only` では、この確認と実ページのドラッグ・メニュー操作、最後のタブを移した場合のホーム作成、失敗時の復元を合わせて確認します。

ペイン移動中の表示・自動更新ポリシー・選択後処理は、移動完了後の状態でまとめて反映します。上記テストではクラウド状態のキャンセル世代も観測し、表示を続けるタブは取得を停止・再開しないこと、表示が変わるタブは一度だけ切り替わることを確認します。修正前の中央タブ移動では不要な更新が2回発生し、修正後の期待値は0回です。失敗時の復元も対象です。これは不要な更新回数の比較であり、画面全体の移動時間の測定値ではありません。

## 実ページの起動時一覧表示

### タブ復元を含む初回描画

```powershell
dotnet run --no-build --no-restore --project Tests/TabDisplayRegression -- --restored-startup-only
```

設定からタブを復元する実際のOnNavigatedToAsyncとExplorerPageを使います。比較条件を揃えるため先読みが完了した状態でページ作成を開始し、10件・3,000件の単一／左右分割ページを順に測定します。設定・ファイル・タグDB参照を隔離し、画面外にウィンドウを作ります。

2026-10-17の比較（ページViewModelの作成開始から最初の行のレイアウトまで）:

| 復元する一覧 | 変更前 | 初回描画への直接反映後 |
| --- | ---: | ---: |
| 単一、10件 | 2,024ms | 1,537ms |
| 分割、左右10件 | 左1,103ms／右1,394ms | 左右939ms |
| 単一、3,000件 | 887ms | 626ms |
| 分割、左右3,000件 | 左869ms／右1,064ms | 左647ms／右648ms |

再実行では、単一3,000件680ms、分割3,000件は左564ms／右565msでした。一方、最初の単一10件は2,010msとなり、初回の共有リソース・JIT・描画時間には揺れが残ります。他のビルドと重なった実行では単一3,000件が1,409msとなりました。これらは一回ごとの観測値で、起動全体の一定の短縮率を示すものではありません。

変更後はウィンドウの初回レイアウト前に選択タブの一覧が揃うことをアサーションで確認します。読み込み済み設定の取得に使っていたワーカーへの往復と、復元途中のTask.Yieldを省き、通常の名前順・詳細表示・8,192件以下の準備済み一覧を直接渡します。タグの読み込みは描画後に始めます。準備途中、別の表示設定、変更済みのフォルダーは通常の読み込みへ渡します。

4ケース・21チェックで、単一／分割の初回反映、選択されたパス、非表示タブの未読み込み、行の仮想化と実ユーザー設定の不変を確認します。最初の10件のケースで共有リソースの初期化が発生するため、後続ケースと単純に件数比例で比較できません。この値には.NETプロセス自体の起動や先読み時間を含めません。

### 一覧読み込み部分の検証

```powershell
dotnet run --no-build --no-restore --project Tests/TabDisplayRegression -- --split-startup-only --test-root Tests/TabDisplayRegression/bin/test-data
```

本物のExplorerPage・Sideタブ・詳細表示を、画面外のウィンドウで計測します。単一ペインは3,000件、分割ペインは左右それぞれ別の3,000件を読み込みます。ファイルと設定は隔離し、タグ照会は代替処理にします。表示時間、最初の行、入力タイマー、実体化された行数を記録し、左右の読み込みが各1回であることと、表示後の選択を保持することを確認します。

2026-10-17の起動時先読みも組み込み、ページ生成前に選択フォルダーの列挙を開始します。実際の単一・左右分割ページがその結果を消費することと、別処理になった初回タグ取得の完了を確認します。3,000件の実行は15チェックです。

`--pane-counts` を併用すると、普段の件数を含む10・50・200・1,000件の単一・分割ページを確認します。8ケース・49チェックが成功しました。少数件でも初回の行描画には数百msかかり、件数が小さければ描画全体が比例して速くなるわけではありません。件数ごとの方式切替によって不要な分割待ちを省きますが、初回描画自体の負荷は別に残ります。短い実行でもキューに入れた入力が処理されることを検証し、タイマー回数を性能の基準にはしません。

2026-10-12の比較:

| ページ | 変更前の一覧表示 | 初回通知をまとめた後 | 作成した行 |
| --- | ---: | ---: | ---: |
| 単一、3,000件 | 1,950ms | 707ms | 20行 |
| 分割、左右各3,000件 | 2,771ms | 1,011ms | 左右合計38行 |

ページの構築・空の初期レイアウトは別に記録します。単一ページを先に作るため、分割ページの構築では共有リソースが既に読み込まれています。この表は一覧読み込みの比較であり、プロセス起動全体や物理的なマウス移動の測定ではありません。初回の行描画には約400～500msの入力タイマー間隔も観測されており、この測定から初回描画の停止がすべて解消したとは判断できません。

Build serially, then run the density checks with an explicit isolated settings directory:

```powershell
dotnet build Tests/TabDisplayRegression --no-restore -m:1 -nr:false
dotnet run --no-build --project Tests/TabDisplayRegression -- --density-only --test-root Tests/TabDisplayRegression/bin/test-data
```

The test creates a unique child directory under `--test-root`, redirects the shared settings service and every test service there, verifies that the real user settings bytes and modification time are unchanged, and removes its child directory on completion. `--test-root` may be changed to another writable test directory. Without that argument the existing system temporary directory is used.

The density checks use actual offscreen WPF ExplorerPage layouts. They cover all densities, Single/Split and Top/Side, independent zoom, font/icon limits, dormant tabs, settings compatibility and invalid density values, persistence/restart, live Appearance selection, virtualized rows, rename editor sizing, wrapped tags, and all non-details view modes. The three `density-*.png` renders are written to the test executable's output directory.

Run the existing complete suite by omitting `--density-only`. Physical DPI at 100%, 125%, and 150%, monitor transitions, actual Ctrl/wheel input, IME composition, and Enter/Escape rename interaction still require interactive verification. Offscreen rendering is not physical DPI verification.

タイトルバー統合後のページ配置だけを確認する場合は、`--page-layout-only` を指定します。
既存のCheckLayoutとCheckPageをLight/Darkで実行し、Single/Split × Top/SideのBreadcrumb・ツールバー・タブ・一覧配置を確認します。

同じ実ページで、コマンド完了後のフォーカス復元と選択保持を再現し、余白の最初のダブルクリックが親への移動を1回要求すること、項目上のダブルクリックはその項目を開くことも確認します。

今回のコマンド後の操作・ペイン外周枠だけを検証するには `--command-navigation-only` を指定します。Light/Dark、Single/Split × Top/Sideで実ページのコマンド後フォーカス、選択ありの余白ダブルクリック、項目上のダブルクリック、ペイン外周FocusVisualStyleを確認します。

`--interactive-command-navigation` は一時フォルダーと隔離設定で実マウス操作用の画面を開きます。`--split` を併用するとSplit＋Sideで右ペインに `r cd` を入力済みの状態になります。入力欄をクリックしてEnterを押し、移動先の余白をダブルクリックして確認します。画面を閉じると終了します。

## ウィンドウ間のタブ転送

```powershell
dotnet run --no-build --no-restore --project Tests/TabDisplayRegression -- --window-tab-transfer-only --test-root Tests/TabDisplayRegression/bin/test-data
```

- OLEへ公開するデータにUI・ViewModelを含めず、同じプロセス内のタブとグループは一時トークンで参照します。
- 実際のCOM IDataObject.GetDataで全形式をTYMED_HGLOBALへ書き出し、COMだけを公開する受け取り側からUnicodeの転送情報を読み戻します。DV_E_TYMEDの再発を検証します。
- 別のテストプロセスで日本語・空白を含むパスを読み、名前付きイベントで受領を通知します。クリップボードは使用しません。
- 実ページの上部・サイドタブのDragOver／Drop処理で、追加後の受領通知、ロック中の拒否、通知先不在時の取り消し、最後の元タブ移動後のホーム維持を確認します。
- 「新しいウィンドウにタブを複製」の実コマンドを起動処理の代替へ接続し、選択パス・ホーム・特殊フォルダー・タグ検索と--single-tabを検証します。通常のアプリ起動と区別し、実ユーザーの設定は変更しません。


`--select-all-only` は実ページのフォーカスを使い、全7表示モード・Single/Split左右・Top/SideでCtrl+Aの選択処理を検証します。1,005件のファイル/フォルダー、未選択/一部選択/再実行、フィルター・ソート、単一/空のビュー、選択件数、選択同期、Esc、テキスト欄と別ウィンドウのフォーカスを対象にします。キーと修飾キーはショートカット処理へ明示して渡すため、物理キーボードのE2Eとは区別します。DataGridは未生成行も選択し、仮想化と選択変更通知の一括処理を維持することを確認します。

```powershell
./scripts/Invoke-LoggedCommand.ps1 -Name select-all-build -Command @('dotnet','build','Tests/TabDisplayRegression','--no-restore','-m:1','-nr:false','-p:UseSharedCompilation=false')
./scripts/Invoke-LoggedCommand.ps1 -Name select-all-tests -Command @('dotnet','run','--no-build','--no-restore','--project','Tests/TabDisplayRegression','--','--select-all-only','--test-root','Tests/TabDisplayRegression/bin/test-data')
```


`--virtual-folder-menus-only` は、ごみ箱・ネットワークルート・サーバー一覧の空白メニューを実ページから開き、Single/Split左右、Top/Side、Details/Listで「更新」だけを表示することと、閉じた後の状態解除を確認します。共有ルート以下は実フォルダー扱いを維持します。ごみ箱からのフォルダー/ファイル/テキスト/ショートカット作成は、コマンド・APIの各入口で拒否されることも検証します。実SMBへの通信や実ごみ箱の変更は行いません。


ネットワーク機器表示の画像検証は現行のShellIconImageを対象にします。Split右タブの模擬ローダーは、ページのCollectionViewが購読する前に登録したRightPaneTabs.CollectionChangedで設定します。選択後の注入では、既に始まった実ネットワーク列挙が共有され、模擬5件と異なる結果になるためです。件数・グループ・ペイン・要求数は失敗メッセージに含めます。

## DataGrid の名前変更・選択・右クリック

`--grid-rename-only` は Light/Dark、Single/Split左右、Top/Side で実ファイルシステムの名前変更を実行します。編集中の位置・パス保持、変更あり/なしの Enter 確定、2回目の Enter によるフォルダー移動、Esc、Watcher 更新後の選択・CurrentCell・フォーカス、右クリック中の位置維持とメニュー操作対象、メニュー終了後のソートと選択保持を確認します。マウス対象の保持後の継続処理は直接呼び出すため、物理マウスの E2E とは区別してください。

`--cell-click-selection-only` は Light/Dark、Single/Split左右、通常/ごみ箱の一覧で、同じ行のサイズ・種類・更新日時・元のパス列をクリックした際の SelectionChanged が0件であること、別行、Ctrl/Shift、矩形選択、後続操作によるキャンセルを確認します。

```powershell
./scripts/Invoke-LoggedCommand.ps1 -Name grid-build -Command @('dotnet','build','Tests/TabDisplayRegression','--no-restore','-m:1','-nr:false','-p:UseSharedCompilation=false')
./scripts/Invoke-LoggedCommand.ps1 -Name grid-rename -Command @('dotnet','Tests/TabDisplayRegression/bin/Debug/net10.0-windows10.0.22621.0/TabDisplayRegression.dll','--grid-rename-only','--test-root','logs')
./scripts/Invoke-LoggedCommand.ps1 -Name grid-selection -Command @('dotnet','Tests/TabDisplayRegression/bin/Debug/net10.0-windows10.0.22621.0/TabDisplayRegression.dll','--cell-click-selection-only','--test-root','logs')
```

共有コントロールの `BoxSelectBehavior.DeferRowSelectionClear` と、処理済みキーを尊重する `DataGridEditGuardBehavior` が必要です。先に隣接する Chappy の `Chappy.Wpf.Controls` を Release/net10.0-windows でビルドしてください。

## タブ選択履歴

`--tab-history-only` は履歴上限、分岐、クローズ、ペイン間移動、セッション復元を検査します。`--tab-history-window` は実際の `MainWindow` を開き、UI Automation でタイトルバーのボタンを操作して、Top／Side Tab と分割ペインを検査します。`--dark` でダークテーマを指定できます。`--history-screenshot <既存の出力ディレクトリ>` は検査中のウィンドウを PNG に保存します。`--interactive-tab-history` を加えると検査後もウィンドウを開いたままにします。

`--tab-history-window --tab-history-timing` は Top／Side で同じ2枚のタブを通常選択と履歴操作で切り替え、処理時間の中央値とタブ見出しのスクロール要求数を表示します。

## 縦タブの上下キー

`--side-tab-keys-only` は実際の ExplorerPage のウィンドウに Windows のキー入力メッセージを送り、タブの選択とキーボードフォーカスを確認します。グループ内外と見出し、折りたたみ、ロック、並べ替え・追加・削除、リピート入力とスクロール、左右ペイン、Top Tab への切り替え、ファイル一覧での上下キーを検査します。`--side-tab-history-keys-only` は同じ入力で、タイトルバーの戻る・進むを UI Automation で操作した直後の縦タブ操作を検査します。
