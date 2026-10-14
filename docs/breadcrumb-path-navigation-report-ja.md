# Breadcrumbのパス入力・ナビゲーション修正（2026-10-14）

## 1. 原因調査と根本原因

修正前の単体画面では、右側余白から編集して実在フォルダーへEnterで移動する基本操作は成功した。報告された実環境の発生条件そのものは再現未確認である。追加で提示された実パスは、修正後のLight／Dark画面部品を用いたEnter操作で移動できた。

調査・回帰検査で再現した問題は、遅延して実行されるセッション復元／初回読み込みが、新しく要求されたナビゲーションを古いパスで上書きする競合である。タブ選択時に保存したCurrentPathを、DispatcherのLoaded処理から後で開いていた。新しいパスの入力後でも、その古い要求が実行されると、新しい要求がキャンセルされ、元のパスへ戻り得た。起動時の指定パスが復元パスへ戻る既存テストでも再現した。

さらにTryNavigateToPathAsyncは、通常パスで共通処理をawaitした後に常にtrueを返していた。キャンセルや読み込み失敗を成功と扱い、編集欄を閉じてしまう。現在パスと履歴も、フォルダーを読み込む前に更新していた。

編集側には次の不足もあった。

- 確定処理はKeyDownだけに接続され、先に処理済みとなったバブリングイベントには届かない。
- BeginPathEditingでTextを直接設定し、OneWay Bindingを置き換えていた。
- 非同期処理中のEnter連打を抑止していなかった。
- LostFocusで無条件に編集を終了し、エラーダイアログ表示時にも入力欄を閉じていた。
- Ctrl+L／Alt+Dから既存の編集開始処理への接続がなかった。

Window／PageのPreviewKeyDown、RoutedCommand／InputBindingも確認した。既存WindowのEnter捕捉はFileNameTextBoxの名前変更が対象で、Breadcrumb専用のEnter InputBindingは存在しなかった。標準WPFのEnter編集コマンドはAcceptsReturnがfalseの場合にルーティングを継続するため、TextBoxがEnterを常に消費すると断定していない。[WPFの公式実装](https://github.com/dotnet/wpf/blob/main/src/Microsoft.DotNet.Wpf/src/PresentationFramework/System/Windows/Documents/TextEditorTyping.cs#L928)

## 2. 今回の変更ファイル

- `FastExplorer/Views/Pages/ExplorerPage.xaml`：既存2テンプレートの編集TextBoxをPreviewKeyDownへ接続。
- `FastExplorer/Views/Pages/ExplorerPage.xaml.cs`：編集状態、最新入力、IME、連打、ショートカット、入力保持、対象タブと成功後のフォーカス。
- `FastExplorer/ViewModels/Pages/ExplorerViewModel.cs`：共通ナビゲーションの成否、読み込み後のパス・履歴確定、読み込み失敗とキャンセルの扱い。
- `FastExplorer/ViewModels/Pages/ExplorerViewModel.Navigation.cs`：要求番号・進行中状態・既存エラー通知の状態。
- `FastExplorer/ViewModels/Pages/ExplorerPageViewModel.cs`：古い遅延復元の実行抑止。
- `FastExplorer/ViewModels/Pages/ExplorerPageViewModel.Navigation.cs`：ロック用一時タブで通知済みのエラーを元の編集処理へ伝達。
- `Tests/TabDisplayRegression/BreadcrumbEditChecks.cs`：編集から確定までの実画面部品による検査。
- `Tests/TabDisplayRegression/Program.cs`：専用検査と全体検査への接続。
- `Tests/NetworkRegression/Program.cs`：読み込み完了後に現在パスを確定する期待動作へ更新。
- 本報告書。

直前のペイン間移動の未コミット変更は保持した。WPF-UI本体は変更していない。

## 3. Enterの処理経路

5種類の開始経路はすべてBeginPathEditingを使用する。既存のPathTextBox／PathTextBoxNormalから、PreviewKeyDownで既存のPathTextBox_KeyDownへ入り、対象タブを確定してTryNavigateToPathAsyncをawaitする。

Enter／Escapeを処理した場合はHandledを設定する。KeyDownとの二重接続は行わない。TextBoxごとの処理中フラグで、最初のEnterから非同期処理・エラー表示の終了まで再実行を防ぐ。IMEのKey.ImeProcessedとTextCompositionの開始・終了を区別し、変換確定のEnterはナビゲーションに使わない。

Escapeは下書きを破棄してBreadcrumbへ戻す。成功時は実際の移動先の読み込み済み状態を反映し、Breadcrumbへ戻して、レイアウト後にそのタブの一覧へフォーカスを移す。無効入力は既存のPathNotFoundError／MessageBoxを使用し、入力と選択状態を保持して訂正できるようにする。

## 4. 最新の入力値

TextBox.TextをEnter時に直接取得し、await前に文字列を保持する。Text BindingのMode=OneWayを維持するため、UpdateSourceでCurrentPathへ下書きを書き戻さない。

編集開始・終了時の表示値はSetCurrentValueで設定し、Bindingを保持する。UpdateSourceTriggerの変更は不要だった。入力中の未確定文字列によって現在パスが変わらないことを検査した。

## 5. 共通ナビゲーションとの連携

既存のTryNavigateToPathAsync → NavigateToDirectoryAsync → NavigateToDirectoryCoreAsync、FileSystemService、NetworkItemsLoaderを利用する。Breadcrumb用のフォルダー移動処理は追加していない。publicのNavigateToDirectoryAsyncのTask APIは維持し、内部処理のTask<bool>で成否を伝える。

ファイルシステムの読み込み失敗を空フォルダーとして扱わず、現在パス・履歴・最近使ったフォルダーの更新を読み込み成功後へ移した。UNCは既存のタイムアウト・ネットワークエラー通知を利用する。パス比較は既存NavigationPathIdentityを使い、末尾区切りなどの正規化後でも正しく成功と判定する。

既存のネットワークエラーを通知済みの場合は、編集側で同じ失敗についてもう一つダイアログを開かない。遅延復元は要求番号と進行中状態を確認し、後から始まった明示的なナビゲーションを上書きしない。遅延復元と入力を競合させた検査を追加した。

## 6. Single／Split

編集開始時のExplorerTabをTextBox.Tagに保持する。確定時はそのタブを使い、ActivePaneへ置き換えない。Tagがない場合も編集欄自身のGrid.DataContextから対象を取得する。

ショートカットはフォーカスのあるペインを優先し、ペイン外のフォーカスではActivePaneを利用する。Single、Split左、Split右それぞれで、余白・現在名・ペン・Ctrl+L・Alt+Dを検査した。Splitでは入力後にActivePaneを反対側へ変更してからEnterを送り、反対側のパスが変わらないことを確認した。

## 7. ロック済みタブ

既存のNavigationRedirect／RedirectLockedNavigation／OpenLockedDestinationAsyncを再利用する。元のロック済みタブのパスと履歴を保持し、同じペインに未ロックの移動先タブを作成する。Single、Split左、Split右で検査した。

未ロックタブは同じExplorerTab／ViewModelで移動する。読み込み中にロックされた場合も、読み込み後の共通処理から既存の転送を再確認する。転送先で既存のエラー通知を済ませた場合は、現在の要求に限って通知状態を元へ渡す。

## 8. ビルドと回帰検査

ローカルの.NET SDK 10.0.401でビルドした。すべて警告0・エラー0。

| 検査 | 結果 |
| --- | --- |
| Breadcrumb編集専用（提示された実パスも含む） | 291項目成功 |
| タブ全体（ペイン移動・ロック・グループ・セッション等） | 5,087項目成功 |
| 既存BreadcrumbRegression | 306項目成功 |
| NetworkRegression | 28項目成功 |
| ExplorerStateRegression | 10監査・49アサーション成功 |
| FolderLoadRegression | 5検査・10アサーション成功 |
| git diff --check | 成功 |

専用検査とタブ全体検査は一部重複する。タブ全体検査の後、ショートカットのKeyUp側への不要な二重接続を削除し、専用・関連検査を再実行した。さらに任意の実パスを環境変数FASTEXPLORER_BREADCRUMB_TEST_PATHで指定できる検査を追加し、専用検査291項目を再実行した。

提示された `C:\Users\kobayashi\source\repos\KanjiVariants\.local\final-release-1.2.1-b4bab26c457a\pack` は実在フォルダーだった。このパスを右側余白から既存TextBoxに入力してEnterを送り、現在パスの一致と編集欄の終了をLight／Dark両方で確認した。対象フォルダーには書き込みを行っていない。

専用検査は実在する日本語・空白入りフォルダー、同じパス、無効パス、通常ファイルをフォルダーとして入力した場合、Escape、IMEイベント、Enter連打、3ペインの全開始方法、ロック、遅延復元との競合を扱う。UNCの待機・成功・アクセス拒否は既存の共通ローダーへの注入で再現した。

検証用設定と一時ファイルはワークスペース内へ分離した。実ユーザー設定の内容・更新日時を保持する既存検査も実行する。

## 9. 未検証・制約

- 報告された実環境での同一発生条件は未確認。基本操作だけでは修正前も成功したため、再現した競合とコード上の不足を区別して報告している。
- 実ネットワーク共有への認証・通信・アクセス権は未検証。UNC検査は共有ローダーを使う模擬応答であり、実共有の接続確認ではない。
- 実際のIME候補ウィンドウ・物理キー入力は手動未確認。自動検査ではTextCompositionとキーイベントを使用した。Ctrl+L／Alt+Dの組み合わせ判定・対象選択は共通ショートカット処理を検査した。
- 異なる物理DPIでの手動確認は未実施。

コミット・Pushは行わない。
