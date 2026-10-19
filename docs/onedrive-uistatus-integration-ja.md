# OneDrive UIStatus 複数アイコンの本体統合

2026-10-19。作業開始・終了時のブランチは main、HEAD は 1b66694。コミット・Push・バージョン変更は行っていません。作業開始時に未追跡だった CloudUiStatusProbe と追加調査報告は保持しました。

## 実装結果と確認範囲

成功した CloudUiStatusProbe の処理を、本体の CloudStatusNative / CloudStatusImage に統合しました。指定の `C:\Users\kobayashi\OneDrive\図1.png` から同期状態 2 と順序付きの画像参照 2 件を取得し、本体 ExplorerPage の実際の DataGrid / CloudStatusImage で緑チェック＋人型を描画しました。対照の aws は緑チェック 1 個、Microsoft File Share は雲 1 個でした。人型の意味をリソース番号から推測していません。

確認画像は `logs/uistatus-application-page-{Light,Dark}-{Top,Side}-{Single,Split}-{Compact,Standard,Comfortable}.png` の24枚です。例えば `logs/uistatus-application-page-Light-Side-Split-Compact.png` は両ペインに同じ実ファイルの緑チェック＋人型を描画しています。

**この実測は本体の XAML・ViewModel・コントロール・取得サービスを隔離設定のテストホストで動かした結果です。独立プローブだけの結果ではありません。一方、通常起動した FastExplorer.exe のユーザーセッション全体の操作・撮影は未実施です。** テスト中の実アプリ設定のバイト列・更新日時が不変であることも検査しました。

## 変更ファイル

既存ファイルの変更:

| ファイル | 内容 |
|---|---|
| FastExplorer/Models/CloudStatusResult.cs | 同期 State と独立した Presentation、取得 Outcome、順序付き Badge、プロバイダー表示値を追加 |
| FastExplorer/Services/CloudStatusNative.cs | 既存同期取得に UIStatus を追加。同一 Shell item を使用。画像参照のローカル資源検証、補足 CFAPI 失敗時の結果保持 |
| FastExplorer/Services/CloudStatusImages.cs | 参照からの共有画像キャッシュ、全画像成功時だけ採用する一括ローダー |
| FastExplorer/Controls/CloudStatusImage.cs | 固定高さの複数アイコン描画、クリップ、Tooltip、テーマ/DPI更新、行再利用時の消去 |
| FastExplorer/Views/Pages/ExplorerPage.xaml | Single/Split のセルの固定 Width のみ解除。Height と既存列設定は維持 |
| Tests/CloudStatusRegression/Program.cs | 追加テスト登録、実ファイル検証モード、成果物を logs/ 配下へ |
| Tests/CloudStatusRegression/README.md | 実行方法・確認範囲 |
| Tests/TabDisplayRegression/Program.cs | 本体ページの実ファイル検証モードを登録 |

今回の新規ファイル:

- FastExplorer/Services/CloudStatusPresentationNative.cs
- Tests/CloudStatusRegression/PresentationChecks.cs
- Tests/TabDisplayRegression/NativeUiStatusChecks.cs
- docs/onedrive-uistatus-integration-ja.md（本書）

既存の未追跡 `Tests/CloudUiStatusProbe/` と `docs/onedrive-uistatus-shell-view-investigation-ja.md` は今回新規作成したものではなく、そのまま保持しました。CloudStatusCache、CloudStatusSession、FileSystemItem、DetailsColumnBehavior、列設定モデル、RESW、WPF-UI 本体は変更不要でした。

## API と検証コードからの再利用

採用した取得経路:

1. 既存の IShellItem2::GetProperty(System.StorageProviderState) を維持。
2. 同じ IShellItem2 で System.StorageProviderUIStatus（E77E90DF-6271-4F5B-834F-2DD1F245DDA4 / 2）を取得。
3. VT_BLOB、非空、1 MiB 以下を要求。PSCreateMemoryPropertyStore → QI(IPersistSerializedPropStorage) → SetPropertyStorage → GetPropertyStorage を実行。
4. サイズと全バイトが元と一致した場合だけ IPropertyStore::GetCount / GetValue で表示情報を取得。
5. System.StorageProviderCustomStates の VT_VECTOR|VT_UI1 にも同じ往復検査を適用。
6. System.PropList.StatusIcons のプロパティ順に、同期状態の PSGetImageReferenceForValue とプロバイダーの ItemCustomState.IconReferences を組み合わせる。
7. PathParseIconLocationW / SHDefExtractIconW → WPF BitmapSource / Freeze。HICON は DestroyIcon。

Probe の ValidateBlob / StringVector と BadgePreview の動的参照・画像取得を再利用しています。IShellFolder2、IExplorerBrowser、PSGetNamedPropertyFromPropertyStorage は本体では不要でした。PROPERTYKEY は PSGetPropertyKeyFromName で解決します。

BLOB 自体のヘッダー・オフセットは読んでいません。コード中の offset 8 / 16 / 12 は公開 PROPVARIANT の union / count / pointer の ABI です。生のバイト列は Windows のパーサーと完全一致の比較だけに使います。

対応条件はプローブで確認した表示形式に限定しました。StatusIconsDisplayFlag は観測値 3 を互換性のゲートとして検査し、ビットの意味を独自定義していません。StatusIcons は State と CustomStates が一度ずつ現れるリストのみ対応し、返された順を維持します。未知プロパティの追加・別フラグは従来表示に戻ります。

CustomStates の StateList / Values / IconReferences は同数、最大32件を要求。各 ID の数値を共有へ変換せず、画像や ID の見た目・番号による判定をしません。同期画像参照が得られなければカスタム画像だけを採用しません。空のカスタム表示は「非共有」という意味フラグに変換しません。

## 描画・Tooltip・フォールバック

CloudStatusResult.State / Outcome は従来の同期状態です。Presentation は Success / NotProvided / Unsupported / Failed と ordered Badges、HRESULT、取得元を保持し、片方の失敗で他方を失いません。ネイティブ資源から取り出した文字列はマネージド領域へコピーしてから全 COM / PROPVARIANT を解放します。

CloudStatusImage は高さを既存 CloudStatusIconSize に追従させ、幅を「個数×高さ＋間隔2 DIP」で計測します。列設定の幅・順序・表示条件・永続化には触れません。状態列のソート無効も維持します。狭い列ではクリップし、行高を増やしません。DPI の画像ピクセル数はストリップ全幅ではなくアイコン高さから決定します。

UIStatus の全アイコン画像が取得・Freeze できた場合にまとめて表示を切り替えます。途中の画像だけ、特に人型だけになる部分表示は採用しません。失敗時は既存 StorageProviderState の画像、さらに既存のベクター描画へ戻します。両方の状態取得失敗は既存の不明／取得不可表示で、同期エラーや正常チェックに変換しません。

VT_EMPTY、欠落／空BLOB、サイズ超過、不適合ストア、往復不一致、未知リスト／フラグ、型不一致、ベクター不整合、画像参照なし、画像抽出失敗、例外は安全にフォールバックします。AppContainer の既存バックオフも維持します。OneDrive 未導入や通常フォルダーでは既存のルート判定が列を表示しません。

Tooltip は8言語の既存同期説明を維持。有効な全画像表示を採用した場合だけ、プロバイダーの Values を併記します。実例では「ローカルで利用可能 / 共有」です。「共有」はコードの独自推測／追加翻訳リソースではなく、OneDrive が返した表示文字列です。その言語はプロバイダー／OS に依存します。

## キャッシュ・非同期・F5

ファイル単位の構成は既存 CloudStatusCache のパス・世代・失効単位に含まれます。異なるファイルに別ファイルの構成を使い回しません。COM は従来どおり STA ワーカーで取得。可視行要求、最大128待機／2048状態、重複要求の共有、タブの token、パス／世代／revision 検査を維持しています。同期 Shell 呼び出し自体は中断できないため、古い処理は完了後に破棄します。

画像は参照・物理ピクセル数・DPI・テーマ＋中立ブラシで共有。最大128画像／60秒、失敗も短時間共有し、処理中エントリーは破棄しません。全ファイルで毎回同じ画像を生成しません。画像の取得 STA は既存の画像ワーカーです。相対パス、UNC、URL、対象外拡張子、offline / recall / reparse 属性の資源を拒否し、クラウド上の画像資源を実体化しません。

Loaded/Unloaded、可視範囲、DPI、テーマ、項目再利用で要求・表示を更新します。幅変更だけでは再取得せず、複数アイコンによる自分自身の幅増加で再取得がループしないようにしました。

F5 の既存 CloudStatusSession.Refresh は状態と UIStatus を含む結果全体を失効させます。同期状態が同じでも別の表示構成を再取得します。属性変更／Shell変更通知も既存の失効経路をそのまま利用。共有変更が必ず通知されるとは仮定せず、少なくとも手動更新で再取得できます。常時ポーリングや再帰走査は追加していません。画像参照が変われば画像キャッシュのキーも変わります。

## ビルドとテスト

最終の本体を含む CloudStatusRegression / TabDisplayRegression ビルドはいずれも警告0・エラー0。

- CloudStatusRegression: **538 checks / 0 failures**。UIStatus のネストした Windows 生成ストア・往復・順序・失敗・画像・行再利用に加え、既存の同期／ルート／STA／キャンセル／多言語／性能テストを含みます。
- TabDisplayRegression --details-columns-only: **556 checks 成功**。Single/Split、Top/Side、Light/Dark、ユーザー非表示、列順、通常パスでの列非表示、フォルダー別列幅、左右独立を検査。
- TabDisplayRegression --native-uistatus-page: **297 checks 成功**。実3項目を本体ページで24構成描画、左右幅42/87 DIP、F5相当の状態再取得を確認。
- TabDisplayRegression --density-only: **315 checks 成功**。表示密度、ズーム、既存行高との整合。

追加テストのカバー範囲（ユーザー指定番号との対応）:

| 番号 | 検証方法と限界 |
|---|---|
| 1–8 | Windows生成の正規ストアで取得・ネスト・複数参照・順序。VT_EMPTY/NULL、無効BLOB、未知形式、型不一致、API変換失敗、欠落参照も検査 |
| 9–16 | 本体コントロールの1/2/3画像、空・未知、Light/Dark、12/16/24 DIP。本体ページで実3密度も描画 |
| 17–19 | 96/144/192 DPI 相当オフスクリーン描画、狭いレイアウト、項目差し替え。物理モニター移動は未検証 |
| 20–25 | UIStatus不適合・両取得失敗・無効画像・途中例外・失効後再取得。取得失敗と同期エラーの分離は既存テストでも検査 |
| 26–32 | 本体ページおよび既存回帰でF5相当、タブ/パス/世代、Single/Split、左右、列幅保存、非OneDriveの非表示を検査 |
| 33 | 二つのテストウィンドウで本体コントロールと別セッションの独立性を検査。通常起動の複数MainWindow全体は未検証 |
| 34–36 | COM/PV/HICON の finally 解放を実装・確認。プロパティストア100回、画像150回の反復、ハンドル数の有界性、Freeze、キャッシュ同一画像参照の再利用を検査。長時間リーク保証ではない |
| 37–40 | 10,000要求の有界性／キャンセル、100/1,000/10,000行仮想化、スクロール、失効・古い結果排除は既存回帰で検査。物理F5連打の実アプリ操作は未検証 |

テスト途中では、完全に空のメモリストアが0バイトになるケースと、別ケースへ切り替える際に意図的な失敗結果がキャッシュへ残るテスト側の不備を修正しました。未知形式を受け入れるよう本体の検証条件を緩めてはいません。

## 実測性能

通常プロセス（IsAppContainer=false）、指定した各項目5回。STA 内の Read 全体（Shell item 作成を含む）を測定し、UIテストの Dispatcher 待機時間は含めません。取得順は同期のみ5回→追加あり5回です。厳密な無負荷ベンチマークではなく、その時点のローカル実測です。

| 対象 | 従来相当・中央値ms | UIStatus追加・中央値ms |
|---|---:|---:|
| 図1.png | 28.85 | 44.20 |
| aws | 36.44 | 52.20 |
| Microsoft File Share | 26.93 | 43.21 |

図1.png の初回同期のみ取得は338.36 msで、初回負荷の影響があります。追加コストは今回の中央値で約15–16 ms/項目。可視行へ限定していても背景での取得完了までの時間は増えます。UIStatus を全件同期取得する方式にはしていません。

本体ページの3項目検証ホストで、window.Show開始→最初のPump完了はLight 963 ms / Dark 437 ms、最初の3行の構成取得完了は1349 / 482 ms。テーマ辞書等の初回負荷・テストのPumpを含み、通常アプリのフォルダー列挙時間や統合前との比較ではありません。24構成＋F5の間のパスキャッシュ統計は Light 6クエリー/9ヒット、Dark 3クエリー/12ヒット（Darkは直前キャッシュを再利用）。ヒット率はそれぞれ60% / 80%で、この試験専用の値です。

100/1,000/10,000行は存在しないローカル fixture パスでの回帰測定です。OneDrive UIStatus 成功時の大量ファイル性能とは異なります。

| 行数 | 初回描画ms | F5相当ms | スクロールms | 実体化行 | 初回/F5/スクロールのnative要求合計 |
|---:|---:|---:|---:|---:|---:|
| 100 | 341.0 | 42.4 | 82.0 | 14 | 38 |
| 1,000 | 301.3 | 47.3 | 86.8 | 14 | 38 |
| 10,000 | 325.2 | 46.9 | 68.3 | 14 | 38 |

画像専用の実ファイル描画は18キャッシュエントリー（3画像×3物理サイズ×2テーマ）。画像画素データは約23 KiB相当で、マネージド／WPF／キャッシュ管理オーバーヘッドを含む実メモリ量ではありません。画像の同一条件での参照再利用は自動テストで確認。画像キャッシュ全体のヒット率、実環境のスクロールfps、10,000実OneDrive項目、統合前アプリの初回描画・F5との比較は未測定です。

## 残る制約・手動確認

- 通常起動の FastExplorer.exe の既存ユーザーセッションでの画面操作、実キーボードによるF5連打、複数MainWindowの運用。
- 物理モニター間のDPI変更と、実行中OSテーマ変更。画像のテーマ別キャッシュ、ブラシ変更時の再取得、相当DPI描画は自動検証済み。
- 常に保持・同期中・同期エラーの実項目、共有フォルダー、Business/複数アカウント、新しいWindows/OneDrive版、MSIX。存在する状態を作り変えてはいません。
- Explorerとの比較は前回確認済みの同じ実ファイルの緑チェック＋人型と一致。本作業中のExplorer再撮影は未実施。
- Windows が返す画像をそのまま使うため、Darkでの人型のコントラストも提供画像に依存します。自前の色変更や固定画像への置換はしていません。
- UIStatus / CustomStates の生成元が正規シリアライズストアであること、ItemCustomStateベクターの対応関係は将来にわたる公開契約を確認できていません。今回明示的に採用を指示された成功プローブと同じ互換性条件で統合しています。SetPropertyStorage の公開契約と現在の実測適合を区別し、未対応条件はフォールバックします。
- 元の調査資料の公式API参照は維持。非公開API、BLOB独自パーサー、画像番号固定、共有boolean推測、Graph認証、Explorer注入、OneDrive設定変更は追加していません。

## 再実行・ログ

実行方法は Tests/CloudStatusRegression/README.md。コマンド出力と画像はすべて logs/ 配下です。主なログ:

- uistatus-multiwindow-test-build-20261019-195447-8f55333e.log
- uistatus-final-regression-verified-20261019-195700-a814110e.log
- uistatus-complete-page-build-20261019-195252-6dfa5a20.log
- uistatus-details-columns-regression-20261019-194921-3d82292a.log
- uistatus-density-final-20261019-195413-87bf5c1a.log
- uistatus-production-page-final-20261019-195402-2fc1e319.log
- uistatus-native-final-20261019-195325-2cef6cd9.log
- logs/cloud-status-regression/performance.json

実ファイルは Shell メタデータの読み取り対象だけに使用しました。内容の読み取り、実体化、共有権限・同期状態・レジストリの変更は行っていません。

## 実装後の表示調整・ユーザー確認

ユーザー提供の通常起動した Fast Explorer の画像で、Split 左右の図1.pngに緑チェック＋人型、共有PDFに雲＋人型が表示されることを確認しました。上記のテストホストでの検証とは別の、ユーザー提供画像による確認です。

その後の依頼に合わせ、Single/Split の状態アイコンを左寄せにし、他の列と同じ左右8 DIPの余白を追加しました。列の保存幅・表示設定には変更を加えていません。最終の表示調整ビルドは警告0・エラー0（logs/cloud-status-cell-margin-build-20261019-221030-3440357f.log）。
