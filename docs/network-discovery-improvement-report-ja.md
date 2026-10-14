# ネットワーク探索・機器一覧の改善（2026-10-15）

## 1. タイムアウトの原因と調査範囲

ネットワーク項目は個別ClickでShellパスを開く一方、共通のRootNavigation_ItemInvokedにも入り、Tagの「NETWORK」をパスとして渡していた。WPF-UIのイベント仕様・操作経路によって共通処理にも到達し得るため、経路間でタグと実パスが一致していなかった。起動時復元は正しいShellパスを直接使用し、このメニュー処理を通らない。項目のTagをNetworkBrowserService.RootPathへ統一する。使用中のWPF-UIはTargetPageTypeのない項目で個別Clickが入口になるため、Clickは維持し、同じネットワークパスの進行中ナビゲーションをViewModel側でも共有する。2経路が重なっても最初の要求をキャンセル・再開始しない。

さらにNavigationViewで対象タブがない場合、CreateNewTabForPathからCreateTabInternal(path)で探索を開始し、その後NavigateToPathInternalから同じパスのコマンドを再実行していた。後の要求が前の要求をキャンセルするが、実行中の同期Shell APIはCancellationTokenで強制停止できない。前のSTAがワーカー枠を占有したまま、同じ探索がもう一度開始され得た。探索サービスも呼び出しごとに作成され、要求の共有・キャッシュがなかった。

また、Dispatcherのasyncデリゲートの内側のTaskまで待ち合わせておらず、内部処理もExecuteによる開始だけで完了を待たなかった。これらをコードで確認し、要求回数・待ち合わせ・キャンセルを模擬ローダーで検証した。

**ユーザー環境で「復元では成功、NavigationViewではタイムアウト」という現象そのものの完全な再現は未確認。** 通常フォルダータブから開く条件に対応するメニューの経路不整合と、タブがない場合の二重要求を確認したが、ネイティブプロバイダーの待ち時間まで同じ原因と断定していない。実機の制限外探索は約31秒で終了した。45秒のタイムアウト値は延長していない。

## 2. 起動経路の比較

| 経路 | 修正後の動作 |
| --- | --- |
| NavigationView | 必要なタブは初回移動なしで作成し、TryNavigateToPathAsyncを1回await。Dispatcherの内側のTaskも待つ |
| 起動時復元 | 既存の復元・要求番号による遅延読み込みの保護を維持。同じ共有サービスへ接続 |
| 新しいタブ | 通常の初回移動から共有サービスへ接続。15秒以内の成功キャッシュを利用可能 |
| F5／更新ボタン | 既存RefreshのforceRefreshを共有サービスへ渡し、完了済みキャッシュを使わず再探索 |
| 探索中の連続更新 | 同じパスの進行中要求を共有し、重複したネイティブ探索を開始しない |

WNetOpenEnum／WNetEnumResourceをアプリから直接呼ぶ実装はなかった。既存の取得はShellFolderの列挙であり、Shell内部が使用するプロバイダーや標準エクスプローラーの内部実装を断定していない。

## 3. ネットワーク列挙の修正

NetworkBrowserService.Sharedを通常の取得・復元・更新から共用する。パス単位で進行中のTaskを共有し、成功した結果を15秒だけキャッシュする。キャッシュは最大64パス、完了した要求は管理表から除去する。

呼び出し側のキャンセルはそのタブの待機だけを中止する。同じ探索を待つ別ペインは中断されない。UIへの適用は既存のナビゲーション世代・CancellationTokenで保護され、閉じたタブや移動済みのタブに遅い結果を適用しない。実行中の同期ネイティブ呼び出しを強制停止できない制約は残り、STAワーカーは従来どおり最大2本に制限する。

Traceにはワーカー取得までの時間、完了・タイムアウトまでの時間、取得件数だけを出す。機器名、UNCパス、IPアドレス、認証情報は出力しない。既存プローブのパス一覧出力も件数・カテゴリ集計へ変更した。

## 4. Windows APIの比較と採用

Windows SDK 10.0.26100.0のfunctiondiscoveryapi.h、functiondiscoverycategories.h、functiondiscoverykeys.h、propkey.h、shellapi.hを確認した。

| 方式 | 対象・分類 | スレッドと応答・キャンセル | 権限・解放・保守 |
| --- | --- | --- | --- |
| Shell NetworkFolder／IShellFolder・IShellItem | Windowsがネットワーク名前空間へ公開したPC・共有・各機器。公開プロパティから分類 | COMを作成・使用・解放する同じSTAで実行。プロバイダー次第で遅く、同期呼び出しを強制キャンセルできない | 現在のWindows検出設定とユーザー権限に従う。ShellFolder／子ShellItemをusingで解放。既存Vanaraを再利用して採用 |
| WNetOpenEnum／WNetEnumResource／NETRESOURCE | ネットワークプロバイダーのサーバー・ディスク／プリンター共有。スキャナーや複合機の機能分類を網羅するAPIではない | COM要件はないが同期プロバイダー呼び出しが待つ。APIにCancellationTokenはない | WNetCloseEnumとバッファ管理が必要。公開APIだが今回の主取得方式として追加しない |
| Function Discovery／PnP-X／WSD／SSDP | 各プロバイダーが公開する機能とPnP-X分類。ネットワーク以外のカテゴリもある | 非同期プロバイダーは通知クエリが必要。GetInstanceCollectionだけではE_PENDINGの結果を取得できない。通知・クエリ・COMライフタイムの管理が必要 | 追加の独自スキャンは不要。ただし今回の実機同期プローブはE_INVALIDARGで、取得能力の実証は未完了。別バックエンドとしては採用せず、Shellに公開されたPnP-X情報を使用 |
| Windowsデバイス情報／公開Shell Property | System.Devices.CategoryIdsおよびPKEY_PNPX_DeviceCategoryで機能分類 | 機器を発見する処理とは別。Shell item上のプロパティを列挙STAで読み取る | 書き込みは行わない。名前・メーカー名の推測を避ける分類に採用 |

RootはFOLDERID_NetworkFolderを指定した既存ShellFolderを使う。SHCONTF_FOLDERS相当だけだったフィルターを、rootではNONFOLDERS相当も含むものへ拡張し、UNC以外のShell項目も残す。サーバー以下は従来どおりUNC共有だけを返し、共有内はFileSystemServiceへ移動する。SHCONTF_ENABLE_ASYNCは変更通知の受信が前提のため、単に追加して結果を欠落させる変更は行わない。

Microsoft公式資料：

- [Shell namespace](https://learn.microsoft.com/en-us/windows/win32/shell/namespace-intro)
- [SHCONTFと非同期列挙の条件](https://learn.microsoft.com/en-us/windows/win32/api/shobjidl_core/ne-shobjidl_core-_shcontf)
- [WNetEnumResource](https://learn.microsoft.com/en-us/windows/win32/api/winnetwk/nf-winnetwk-wnetenumresourcew)
- [Function Discoveryのカテゴリ](https://learn.microsoft.com/en-us/previous-versions/windows/desktop/fundisc/category-definitions)
- [Function Discoveryの同期取得の制約](https://learn.microsoft.com/en-us/windows/win32/api/functiondiscoveryapi/nf-functiondiscoveryapi-ifunctiondiscovery-getinstancecollection)
- [PnP-Xの公開カテゴリ](https://learn.microsoft.com/en-us/previous-versions/windows/desktop/fundisc/pnp-x-provider-pkeys)
- [System.Devices.CategoryIds](https://learn.microsoft.com/en-us/windows/uwp/devices-sensors/device-information-properties)
- [ShellExecuteExとSTA](https://learn.microsoft.com/en-us/windows/win32/api/shellapi/nf-shellapi-shellexecuteexw)

## 5. 表示可能な機器と分類

PC・NAS・ファイル共有に加え、Shellが公開するスキャナー、プリンター、その他の機器、複合機を残す。これはWindowsが実際に返した項目だけが対象であり、すべてのネットワーク機器が必ず検出される保証ではない。

分類にはSystem.Devices.CategoryIdsを優先し、情報がない場合はSDK定義のPKEY_PNPX_DeviceCategoryを参照する。Computer／Computersの下位分類とStorage.NAS、Scanner／Scanners／Imaging.Scanner、Printer／Printers／PrintFax.Printer、MFP／PrintFax.MFPを対応付ける。明示された複合機の分類を優先する。UNCサーバーは共有ナビゲーション可能なコンピューターとして扱い、分類情報がない項目は「その他のデバイス」へ置く。機器名やメーカー名は分類に使用しない。

既存FileSystemItemにNetworkCategoryとShellParsingNameを追加し、KindにNetworkDeviceを追加した。COMオブジェクトをViewModelやモデルへ保存しない。

## 6. Windowsエクスプローラー・実機との比較

制限外の実機Shell列挙は30,857msで2件を返した。いずれも取得した分類情報では「その他のデバイス」になった。実行制限内のプローブでは0件だったため、0件を実ネットワークに機器が存在しない証拠とは扱わない。

標準エクスプローラーの開いているウィンドウを読み取り専用で確認したが、ネットワーク表示のウィンドウは0件だった。したがって、画面上の機器名・件数・分類・アイコン・既定操作の一致比較は未検証。2件を標準エクスプローラーと一致したと報告しない。

Function DiscoveryはCOMオブジェクトの作成後、NetworkDevices／WSD／SSDP／Netbiosの同期取得プローブがE_INVALIDARGを返した。これはこのプローブで取得できなかった結果であり、Windows 11全般でFunction Discoveryが非対応、あるいはこれらの方式で機器を検出できないという結論ではない。

## 7. カテゴリ別の画面

ネットワークrootだけ、既存メインListViewにNetworkDeviceTemplateとカテゴリのグループ化を適用する。共通のGroupStyle／Expanderを使い、実項目があるグループだけが表示される。NavigationViewへカテゴリは追加しない。

通常の詳細DataGridはrootで非表示にし、保存されているViewModeは変更しない。通常フォルダーへ戻ると既存のレイアウトとグループ設定へ戻す。フォーカスは非表示の詳細グリッドやホーム内リストではなく、対象タブの表示中の機器一覧へ移す。Single、Split左右、Top／Sideで同じテンプレートを使用する。

## 8. 非同期・部分結果・タイムアウト

ネットワークの同期Shell列挙はバックグラウンドSTAで行う。UIスレッドでCOM列挙を待たない。取得済み項目をスレッド安全な部分結果として保持し、45秒で完了しなければNetworkEnumerationTimeoutExceptionへ付ける。

部分結果がある場合は既存のエラー通知を維持して表示へ適用する。F5の不完全な探索では以前の項目と識別子で統合し、未検出の項目を切断扱いで削除しない。完全な次の探索が成功したときに結果で置き換える。取得ゼロの失敗では以前の正常な一覧を維持する。

カテゴリごとの独立したFunction Discoveryクエリや、取得項目ごとの即時UIストリーミングは追加していない。現段階の段階的結果対応はタイムアウト時の部分結果であり、PCを必ず先に表示する設計ではない。

## 9. 重複処理

Shellの絶対ParsingNameを識別子として保持し、同じ識別子だけを統合する。UNCはサーバー／共有の既存正規化を維持する。同じ表示名でも異なる識別子の項目は残し、複合機の異なる機能が異なるShell identityなら統合しない。物理機器のContainerIdによる強制統合は行わない。

## 10. アイコンと既定操作

既存AsyncIconCacheを再利用する。キャッシュキーはShell identityと要求サイズ。アイコンSTAでShellItemを再作成してShellのアイコンを取得し、その場でCOM・HICONを解放する。COM参照を別STAへ渡さない。失敗時は既存のShell stockアイコンを使用する。

PC／NAS／共有は既存NavigateToItemのフォルダー移動を使う。それ以外は専用STAでShell itemを作り直し、PIDLと既定verbによるShellExecuteExを行う。ダブルクリックと右クリックの「開く」を同じ処理へ接続した。失敗は既存のネットワークエラー表示へ渡す。IPからURLを生成したり、探索時に機器を起動したりしない。

実機のプリンター・スキャナー等の既定操作は実行していない。模擬Invokerで分岐だけを検証する。Light／Darkは既存テーマリソースを使用する。物理DPI変更後の画質・アイコン一致は未検証。

## 11. 更新と多言語

F5とツールバーの更新は既存Refreshへ接続したまま、defaultのネットワークローダーだけforceRefreshを共有サービスへ渡す。進行中の同一探索を共有し、終了後の更新ではキャッシュを使わない。

5カテゴリとタイムアウトの文言を全8言語のRESWへ追加した。WPF-UI本体は変更しない。ネットワーク設定・共有設定・認証情報の保存・機器設定変更・IP／ポートスキャンは追加しない。

## 12. 今回の変更ファイル

- FastExplorer/Services/NetworkBrowserService.cs
- FastExplorer/Services/NetworkEnumerationTimeoutException.cs（追加）
- FastExplorer/Models/FileSystemItem.cs
- FastExplorer/Models/FileSystemItemKind.cs
- FastExplorer/Models/NetworkDeviceCategory.cs（追加）
- FastExplorer/Helpers/NetworkResourceIcon.cs
- FastExplorer/Helpers/Converter/FileIconConverter.cs
- FastExplorer/Helpers/Converter/FileIconWithSizeConverter.cs
- FastExplorer/ViewModels/Pages/ExplorerViewModel.Network.cs
- FastExplorer/ViewModels/Pages/ExplorerViewModel.cs
- FastExplorer/ViewModels/Windows/MainWindowViewModel.cs
- FastExplorer/Views/Pages/ExplorerPage.xaml
- FastExplorer/Views/Pages/ExplorerPage.xaml.cs
- FastExplorer/Views/Pages/ExplorerPage.Network.cs
- FastExplorer/Strings/{ja-JP,en-US,de-DE,es-ES,fr-FR,hi-IN,ko-KR,zh-Hans}/Resources.resw
- Tests/NetworkRegression/Program.cs
- Tests/NetworkRegression/ProbeNetworkApis.ps1（追加）
- Tests/TabDisplayRegression/NetworkDeviceChecks.cs（追加）
- Tests/TabDisplayRegression/Program.cs
- 本報告書

直前のマウス履歴操作の修正は保持した。追加のユーザー指示に従い、今回のネットワーク修正を日本語メッセージでコミットする。Pushは行わない。

## 13. ビルド・テスト結果

ローカル.NET SDK 10.0.401で5検査プロジェクトをビルドし、すべて警告0・エラー0だった。

| 検査 | 最終結果 |
| --- | --- |
| NetworkRegression | 46項目成功 |
| 機器画面・NavigationView経路の専用WPF検査 | 173項目成功 |
| NavigationPaneOverlay単独（Light／Dark） | 基礎レイアウトを含む93項目成功 |
| Breadcrumb編集・タグの編集抑止 | 343項目成功 |
| マウス履歴操作 | 225項目成功 |
| 既存BreadcrumbRegression | 306項目成功 |
| ExplorerStateRegression | 10監査・49アサーション成功 |
| FolderLoadRegression | 5検査・10アサーション成功 |
| git diff --check | 成功 |

タブ全体の検査も実行したが、DarkのNavigationPaneOverlayで「展開前後に確保幅が変わらない」という断言に失敗し、未完走だった。その後、この検査を単独でLight／Darkとも再実行すると成功した。全体の実行順序での失敗原因は未解決であり、全体検査を成功とは扱わない。ネットワーク画面と関連経路は専用検査で別に検証した。単独で実行できる--navigation-overlay-onlyを追加して切り分け可能にした。

検査用設定と一時ファイルはワークスペース内に分離した。実ユーザー設定を保持する既存検査も使う。

## 14. テスト範囲

模擬データで、5分類・空カテゴリ・同名別ID・共有／UNC移動・UI応答・STA・キャンセル・探索中の別ペイン移動・タブクローズ・成功キャッシュ・連続更新共有・強制再探索・失敗時一覧保持・部分タイムアウト・不完全な再探索を検査した。NavigationView内部経路の要求回数と、新規タブが初回要求を重複開始しないことも検査する。

実画面部品では、Single、Split左右、Top／Side、Light／Dark、機器カテゴリ表示、一覧フォーカス、通常Details表示への復帰、各機器のInvoker分岐を検査する。実機試験とこれらの模擬試験を区別する。

## 15. 未検証・残る制約

- ユーザーの実際のNavigationViewタイムアウト条件の完全な再現と、修正後の同条件の手動確認。
- 標準エクスプローラーの実画面と機器名・分類・アイコン・既定動作の一致。
- 実機にあるPC／NAS／プリンター／スキャナー／複合機それぞれの取得・既定動作。
- Function Discoveryの通知クエリでWSD／SSDP機器を取得する実装・実証。
- 実機のネットワーク切断・認証が必要な共有・遅いプロバイダーでの再検証。
- 物理DPI変更、表示中の言語変更によるカテゴリ見出し再生成の手動確認。
- 同期ネイティブ呼び出しの強制停止。タイムアウト後も呼び出し終了まではワーカーを占有し得る。
- 取得項目ごとのUIストリーミング／カテゴリごとの独立探索。現在は完了時またはタイムアウト部分結果を適用する。

未検証項目を成功とは扱っていない。

## 16. 仮想機器の例外・表示切り替え・アイコンの追加修正（2026-10-15）

ユーザーのWCN／SSDP機器で探索完了後に発生していたFileNotFoundExceptionは、選択項目のサイズ取得がShellの仮想パスを `FileInfo.Length` へ渡すことが原因だった。ネットワーク資源はファイルサイズを取得せず、サイズ欄とステータスのサイズ表示も空にした。通常のファイルやUNC共有内のファイルのサイズ取得は維持する。

ネットワークから通常フォルダーへ戻る際は、CurrentPathを変更して詳細表示へ切り替える前に古い機器の一覧・選択を取り除く。戻り先の読み込みが失敗した場合は従来の一覧を保持し、成功後だけ切り替える。

ListViewItemのMinHeightは、取り外された行からListViewの祖先を検索するバインドでエラーになっていた。高さと余白を継承可能な添付プロパティで一覧から行へ渡すように変更した。Single／Splitの両テンプレートに適用し、ネットワーク名の文字サイズも既存のフォント継承を利用する。

ネットワーク一覧のアイコンは、拡大した旧式のShell画像から、既存WPF-UIのカテゴリ別シンボルへ変更した。PCはモニター、スキャナーはスキャン、プリンター・複合機はプリント、その他は接続機器のシンボルを使用する。機器名から種類を推測しない。36pxの枠内に28pxの線画を表示し、Light／Darkの中性色に追従する。

追加・変更ファイル：`FileSystemItem.cs`、`ExplorerViewModel.cs`、`ExplorerViewModel.Status.cs`、`ExplorerPage.xaml`、新規 `FileListPresentation.cs`／`NetworkDeviceSymbolConverter.cs`、NetworkRegression／TabDisplayRegressionの関連テスト。

回帰結果：NetworkRegression 49項目、ネットワーク画面・マウス戻る・Single／Split・Top／Side・Light／Dark 205項目、既存マウス履歴225項目、MetadataRegression 24項目が成功。アプリ・関連テストのビルドは警告・エラーとも0件。仮想パスでのサイズ取得について、FirstChanceExceptionの監視でFileNotFoundExceptionが発生しないことを確認した。実機のWCN／SSDP探索後の同条件の手動確認は未実施。

`FASTEXPLORER_NETWORK_PREVIEW_DIR` に出力先を指定してTabDisplayRegressionの `--network-devices-only` を実行すると、Light／Darkの画面PNGを保存できる。機器はテスト用の模擬データで、実機への操作は実行しない。

## 17. Windows標準の機器アイコンへ変更（2026-10-15）

ユーザー指定に従い、前節のカテゴリ別線画への置き換えは取りやめた。`NetworkDeviceSymbolConverter` を削除し、機器のShellParsingNameから [IShellItemImageFactory.GetImage](https://learn.microsoft.com/en-us/windows/win32/api/shobjidl_core/nf-shobjidl_core-ishellitemimagefactory-getimage) でWindowsが提供する機器アイコンを取得する。48pxを指定し、より大きい画像が取得できた場合は既存キャッシュで縮小する。以前は汎用の大アイコン取得と標準「ネットワーク接続」アイコンへのフォールバックだけを使っていた。

機器固有のShell画像取得が失敗する場合だけ、既存Shellアイコン取得を試す。それも失敗した場合はWindows標準のネットワークアイコンを使用する。独自の図柄・機器名によるアイコン判定は行わない。COMとHBITMAPは背景STAで取得・解放し、UIには画像だけを渡す。サイズごとに別のキャッシュキーを使う。前節のサイズ例外・画面切り替え・バインド修正は維持する。

NetworkRegressionの `--native-icons-probe-only` で実機を読み取り、取得画像を `Tests/bin/network-native-icons` に保存できる。機器に対する操作や設定変更は実行しない。Windows標準エクスプローラーの実画面との並列比較は未実施。

実機確認では2台を取得し、XG-100NEのルーター画像と、名前が空白の機器の本体画像を48×48pxで取得・保存・目視確認した。回帰テストはネットワーク49項目とLight／Dark・Single／Splitなどの画面205項目が成功。アプリと関連テストのビルドは警告・エラーとも0件。

## 18. 右クリック・読み込み中メニューのカラーテーマ（2026-10-15）

ネットワーク機器のメニューは通常のContextMenuを作成するだけで、アプリのカラーテーマを適用していなかった。また、Open WithとShell extensionsのサブメニューは、非同期取得が完了した後にPopupのBorderを塗り直していたため、読み込み中はWPF-UI既定のFlyout背景が表示されていた。

共通 `ContextMenuPresentation` で、メニュー作成時に所有画面の背景・文字・枠を適用する。Popupを開く前に `FlyoutBackground`／`FlyoutBorderBrush` などのローカルリソースも設定し、読み込み前後で同じ色にする。ネットワーク機器のメニューと通常ファイルの右クリックメニュー、Open With、Shell extensionsの遅延サブメニューへ適用した。WPF-UI本体は変更していない。

Light／Darkの独自パレットで、読み込みを待たせた初回Popupの実際の背景・枠とネットワークメニューを20項目検証して成功。既存Open With 664項目、右クリックメニュー・タグ作成80項目も成功した。Open Withの項目数はそのPCの現在の登録候補数に依存する。ビルドは成功し、NuGet監査情報が取得できないNU1900警告が1件ある。

## 19. 複数タブの探索待機表示と戻る操作（2026-10-15）

同じネットワーク探索は既存サービスで共有され、Bタブの要求もAタブの探索結果を待つ。タブ別のIsLoadingは存在していたが、ネットワーク専用の待機状態がなく、表示開始も通常フォルダーと同じ遅延処理にしていた。また、移動先は取得成功後に確定するため、検索中はまだ戻る履歴が追加されておらず、元の画面に戻る目的のBack操作を使えない場合があった。

`IsNetworkSearchPending` を各ViewModelで管理し、ネットワーク探索では読み込み表示を即時に開始する。戻るボタンは履歴がなくても検索中は利用できるようにした。検索中のBackはそのタブのCancellationTokenとUI待機だけを取り消し、元のパス・一覧・履歴を維持する。サービスが共有している探索や他タブの待機は中断しない。遅れて届いた結果は取消済みのタブへ反映しない。検索成功後のBack／Forwardは既存の履歴処理を使用する。

遅延する模擬探索で、AからBへの切り替え、ホームから検索するBの即時ProgressRing、実際の戻るボタン・マウス戻る、Bの取消後にAだけが移動すること、完了後の履歴を確認した。実機の探索時間短縮や新しい別探索の開始を目的とした変更ではない。

NetworkRegression 54項目、ネットワーク画面219項目、既存マウス履歴225項目、Breadcrumb編集343項目、合計841項目が成功。アプリ・関連テストのビルドは警告・エラーとも0件。実機のA／Bタブで同条件の手動確認は未実施。

## 20. ホームのBタブでのリング表示・戻る履歴の補強（2026-10-15）

ユーザーの追加情報で、Bタブはホームからネットワークを開いていると確認した。前節では検索状態を導入したが、実際のリングのVisibilityは依然として汎用のIsLoadingだけに接続され、テンプレート内にはホーム時に非表示にする別のスタイル条件も残っていた。

`IsNavigationBusy = IsLoading || IsNetworkSearchPending` を表示へ直接バインドし、ホームからの探索でもネットワークの待機が終わるまで表示する。Single／Split双方の重複したホーム非表示条件を削除し、読み込み表示のZIndexを明示した。汎用IsLoadingが解除された状態でも待機中のリングが描画されることを、Light／Darkの画面PNGで確認した。

ネットワーク移動の戻る履歴は、取得後のCurrentPath・IsHomePageの状態で判断する方法から、取得開始時に保存した移動元のパスを使う方法へ変更した。空パスはホームとして保存する。Bを取り消す場合に加えて、Bの探索が完了した後にホームへ戻る場合も検証した。

NetworkRegression 57項目、ネットワーク画面223項目、既存マウス履歴225項目、Breadcrumb編集343項目、計848項目が成功。ビルドは警告・エラーとも0件。画像は `FASTEXPLORER_NETWORK_PREVIEW_DIR` を指定すると `network-loading-B-Light.png`／`network-loading-B-Dark.png` として保存される。模擬探索を使った実際のWPF画面の確認であり、実機ネットワークの同条件の手動操作は未実施。
