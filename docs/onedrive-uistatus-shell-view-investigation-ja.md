# OneDrive UIStatus / Tablacus Explorer 追加調査

2026-10-19。既存調査コミット `1b66694` の追補。Fast Explorer 本体は変更していません。独立した検証コードと本報告のみを作成し、コミット・Push は行っていません。

## 結論

**判定は B（この環境での表示用メタデータ再利用の PoC が成立）です。** 共有／非共有を返す汎用の意味フラグは引き続き取得できていませんが、UIStatus → CustomStates のメモリプロパティストアから、プロバイダーが指定する人型の画像参照と Tooltip を取得し、独立した WPF DataGrid で緑チェック＋人型を描画できました。

これは Windows の IconList コントロールそのものを WPF に移植した結果ではありません。Windows の公開 Property System API と画像取得 API を使って、返された表示情報を再利用したものです。同期情報だけを読む現在の DataGrid との差を実測できました。

**正式な製品対応の互換性保証までは確認できていません。** UIStatus / CustomStates の内容が公開契約として常にシリアライズ済みストアであることや、ItemCustomState の各ベクターの意味・対応関係は、今回確認した Microsoft の公開 SDK / 資料では保証を確認できませんでした。下記の形式適合・往復一致は現在環境での互換性実測です。この制約を許容せず、文書化されたデータ生成元契約だけを必須とする場合は、製品採用判断は C に留まります。

## 1. Tablacus Explorer の実コード

公開リポジトリを取得して確認した版は `d1a5f934af006ac0aeded7a63f79373facbcf515`（2026-10-14）。コードは調査用に取得しただけで、ダウンロードしたバイナリ・スクリプトを実行していません。

| 箇所 | 確認した動作 |
|---|---|
| [TE.h 175–180](https://github.com/tablacus/TablacusExplorer/blob/d1a5f934af006ac0aeded7a63f79373facbcf515/TE/TE.h#L175-L180) | ファイル一覧のホストは CteShellBrowser。IShellBrowser、IExplorerBrowserEvents 等を実装 |
| [TE.cpp 6232–6270](https://github.com/tablacus/TablacusExplorer/blob/d1a5f934af006ac0aeded7a63f79373facbcf515/TE/TE.cpp#L6232-L6270) | NavigateEB が CLSID_ExplorerBrowser を生成、Initialize、Advise、SetOptions、BrowseToObject を実行 |
| [TE.cpp 9890–9934](https://github.com/tablacus/TablacusExplorer/blob/d1a5f934af006ac0aeded7a63f79373facbcf515/TE/TE.cpp#L9890-L9934) | IShellFolder を BrowseToObject に渡し、GetCurrentView で Shell ビューを取得 |
| [TE.cpp 9766–9799](https://github.com/tablacus/TablacusExplorer/blob/d1a5f934af006ac0aeded7a63f79373facbcf515/TE/TE.cpp#L9766-L9799) | OnViewCreated が Windows の IShellView を保持 |
| [TE.cpp 7492–7509](https://github.com/tablacus/TablacusExplorer/blob/d1a5f934af006ac0aeded7a63f79373facbcf515/TE/TE.cpp#L7492-L7509)、[7560–7580](https://github.com/tablacus/TablacusExplorer/blob/d1a5f934af006ac0aeded7a63f79373facbcf515/TE/TE.cpp#L7560-L7580) | SetColumnsStr が列指定をキーへ変換し、IColumnManager.SetColumns / SetColumnInfo へ渡す |
| [TE.cpp 7812–7823](https://github.com/tablacus/TablacusExplorer/blob/d1a5f934af006ac0aeded7a63f79373facbcf515/TE/TE.cpp#L7812-L7823) | GetDefaultColumns は Shell ビューの既定の可視列を取得。状態列を TE 独自の同期 enum に置き換えていない |
| [TE.cpp 9237–9257](https://github.com/tablacus/TablacusExplorer/blob/d1a5f934af006ac0aeded7a63f79373facbcf515/TE/TE.cpp#L9237-L9257) | 条件付き旧経路でも CreateViewObject → IShellView.CreateViewWindow |
| [TE.cpp 7144–7186](https://github.com/tablacus/TablacusExplorer/blob/d1a5f934af006ac0aeded7a63f79373facbcf515/TE/TE.cpp#L7144-L7186) | 列置換は IFolderView2 経由でビュー上の項目に適用される |

TE の `TE/*.cpp,*.h` に `IShellView2` / `IShellView3` の明示的な利用は見つかりませんでした。IShellView を使うことから、これらを直接呼んでいるとは推定しません。後述の独立検証で Windows 側ビューが両インターフェイスを提供することは別途確認しました。

OneDrive 関連コードが皆無という意味ではありません。[sync.js 602–607](https://github.com/tablacus/TablacusExplorer/blob/d1a5f934af006ac0aeded7a63f79373facbcf515/Debug/script/sync.js#L602-L607) は StorageProviderState とクラウドパスを調べ、[sync1.js 3827](https://github.com/tablacus/TablacusExplorer/blob/d1a5f934af006ac0aeded7a63f79373facbcf515/Debug/script/sync1.js#L3827) はクラウドルート候補を扱います。しかし、検索したソースには OneDrive の人型を判定する専用描画や UIStatus / CustomStates の独自解析は見つかりませんでした。

アドオンは [sync.js 1230–1263](https://github.com/tablacus/TablacusExplorer/blob/d1a5f934af006ac0aeded7a63f79373facbcf515/Debug/script/sync.js#L1230-L1263) の ColumnsReplace などで列表示を変更できます。したがって、任意のアドオン構成まで標準動作と断定はしません。今回は全外部アドオンの監査や、ユーザーが使用する TE の設定比較は行っていません。

[公式 Wiki](https://github.com/tablacus/TablacusExplorer/wiki/Window-structure) の説明とも整合し、基本経路は「TE のタブ → IExplorerBrowser → フォルダーが提供する IShellView → 標準列」です。TE の公開コードから Windows 内部の描画関数まで特定できたわけではありません。[IExplorerBrowser の公開説明](https://learn.microsoft.com/en-us/windows/win32/api/shobjidl_core/nn-shobjidl_core-iexplorerbrowser)

## 2. UIStatus の実測

対象は `C:\Users\kobayashi\OneDrive\図1.png`（ユーザーが共有し、前回 Explorer で人型を確認）と、対照の aws / Microsoft File Share。Windows NT 10.0.28000.0、.NET 10、OneDrive の既存環境です。今回、同期・共有設定には手を加えていません。

| 項目 | GetProperty の HRESULT / 型 / サイズ | GetDetailsEx の HRESULT / 型 | 同期状態 |
|---|---|---|---:|
| 図1.png | S_OK / VT_BLOB (65) / 752 B | S_OK / VT_UNKNOWN (13) | 2 |
| aws | S_OK / VT_BLOB / 516 B | S_OK / VT_UNKNOWN | 2 |
| Microsoft File Share | S_OK / VT_BLOB / 516 B | S_OK / VT_UNKNOWN | 1 |

サイズ・ハッシュの差を共有判定には使いません。BLOB の先頭、オフセット、内部ヘッダー、差分バイトから状態を解釈していません。

通常プロセスでは上表のとおり取得できます。一方、同じツールを AppContainer 内で実行した結果は、図1.png / aws とも GetProperty・GetDetailsEx が S_OK / VT_EMPTY。空を非共有と扱っていません。

### 取得経路による型の違い

GetDetailsEx の VT_UNKNOWN に対する QueryInterface は次の結果でした。

- IPropertyStore: E_NOINTERFACE (`0x80004002`)
- IPersistSerializedPropStorage: E_NOINTERFACE
- IStream: S_OK

IStream から読み取った **UIStatus メタデータ**は、GetProperty の BLOB と全 3 項目でバイト単位の完全一致でした。ファイル本体のストリームではありません。これは [PropVariantToVariant の公開変換仕様](https://learn.microsoft.com/en-us/windows/win32/api/propvarutil/nf-propvarutil-propvarianttovariant)（VT_BLOB → IStream を保持する VT_UNKNOWN）と整合します。VT_UNKNOWN だから IPropertyStore とみなす変換はしていません。

独立 IExplorerBrowser の実ビューから `IFolderView2.GetFolder(IShellFolder2)` を取得した文脈でも、GetDetailsEx は VT_UNKNOWN / IStream。直接 GetProperty とサイズ・ハッシュが完全一致しました。今回、通常プロセスでは「標準ビューの中だけに別の UIStatus が現れる」という差は見つかっていません。

取得時間の一例（最終 DataGrid 描画実行の単発値、初回負荷を含む。平均値ではない）:

| 項目 | GetProperty ms | GetDetailsEx ms |
|---|---:|---:|
| 図1.png | 75.5026 | 16.6371 |
| aws | 24.9755 | 17.1495 |
| Microsoft File Share | 15.4052 | 16.0227 |

本番一覧の性能測定ではありません。既存の同期状態だけの取得より追加コストがあるため、製品へ組み込む場合は可視行・STA・キャッシュを必須にすべきです。

## 3. 公開 API で形式適合を検証

参考の [Stack Overflow の事例](https://stackoverflow.com/questions/47803994/how-to-create-an-iconlist-property-in-the-windows-property-system) は手がかりとして参照しましたが、その記載内容を現在環境の仕様とは扱っていません。今回、次を独立して実測しました。

1. `PSCreateMemoryPropertyStore` で Windows のメモリストアを作成。
2. 明示的な互換性検証モードで `IPersistSerializedPropStorage.SetPropertyStorage` に UIStatus のバイト列とサイズを渡し、Windows のパーサーの結果を確認。
3. `GetPropertyStorage` で再シリアライズ。元とサイズ・全バイトが一致した場合だけ `IPropertyStore.GetCount / GetAt / GetValue` を実行。
4. `PSGetPropertyFromPropertyStorage` / `PSGetNamedPropertyFromPropertyStorage` は、その後の **GetPropertyStorage から得たバッファー**に対して呼び出す。
5. ネストした CustomStates の VT_VECTOR|VT_UI1 にも同じ適合確認を行う。

独自の BLOB パーサー、未公開構造体、ヘッダーの推測はありません。使っているバイト数・ポインターの配置は公開 PROPVARIANT の定義です。Windows のストア読み込みが成功しても、往復不一致なら内容は列挙しません。

**公開契約の注意:** [SetPropertyStorage の公式資料](https://learn.microsoft.com/en-us/windows/win32/api/propsys/nf-propsys-ipersistserializedpropstorage-setpropertystorage) は GetPropertyStorage によって生成されたデータを要求します。UIStatus の生成元がその契約を満たすという公式保証は見つかっていません。今回の最初の読み込みは、その形式互換性を調べる明示的な実験です。成功・完全一致は現在の互換性の証拠であり、将来のサポート契約の証明ではありません。通常の読み取りモードでは、任意 BLOB をストアとして読み込みません。

[PSCreateMemoryPropertyStore](https://learn.microsoft.com/en-us/windows/win32/api/propsys/nf-propsys-pscreatememorypropertystore)、[PSGetPropertyFromPropertyStorage](https://learn.microsoft.com/en-us/windows/win32/api/propsys/nf-propsys-psgetpropertyfrompropertystorage)、[PSGetNamedPropertyFromPropertyStorage](https://learn.microsoft.com/en-us/windows/win32/api/propsys/nf-propsys-psgetnamedpropertyfrompropertystorage)、[IPropertyStore](https://learn.microsoft.com/en-us/windows/win32/api/propsys/nn-propsys-ipropertystore)

### 実際に取得できた内容

全 3 項目の UIStatus は SetPropertyStorage = S_OK、GetPropertyStorage = S_OK、完全往復一致。ストアは 4 プロパティでした。

- System.PropList.StatusIcons: `prop:System.StorageProviderState;System.StorageProviderCustomStates`
- System.PropList.StatusIconsDisplayFlag: UInt32 `3`（未公開の値の意味を独自定義せず、今回はそのまま記録）
- System.StorageProviderState: 図1.png / aws = `2`、Microsoft File Share = `1`
- System.StorageProviderCustomStates: VT_VECTOR|VT_UI1

CustomStates も全件 S_OK・完全一致。図1.png は 460 B / 4 プロパティ、対照 2 項目は 221 B / 1 プロパティでした。

| CustomStates 内のプロパティ | 図1.png | 対照 |
|---|---|---|
| StorageProviderFullyQualifiedId | プロバイダー／アカウント識別情報（報告では省略） | 同種の識別情報 |
| ItemCustomState.StateList | 文字列ベクター `["1"]` | プロパティなし |
| ItemCustomState.Values | 文字列ベクター `["共有"]` | プロパティなし |
| ItemCustomState.IconReferences | 人型画像へのリソース参照 1 件 | プロパティなし |

実際の参照は `C:\Program Files\Microsoft OneDrive\26.189.0928.0007\FileSync.Resources.dll,-582` でした。**これは観測値で、コードに固定していません。** StateList の `"1"` を共有フラグへ変換せず、Values の「共有」という文字列でも判定していません。

共有プロパティ A / B は、外側・内側のストアでも空でした。外側ストアの canonical name を PSGetNamedPropertyFromPropertyStorage に渡すと S_OK / VT_EMPTY、キー指定では上記の値が取得できます。文字列名で保持した Named Property と canonical PROPERTYKEY は別の経路です。自己テストでは INamedPropertyStore.SetNamedValue → GetPropertyStorage → PSGetNamedPropertyFromPropertyStorage の成功も確認しています。

## 4. 標準ビューと独立 DataGrid の比較

独立 WinForms ウィンドウに `CLSID_ExplorerBrowser` をホストし、OneDrive ルートへ BrowseToIDList しました。Initialize、GetCurrentView(IShellView)、QI(IShellView2 / IShellView3 / IFolderView2 / IColumnManager)、SetColumns(Name / UIStatus / Size) はすべて S_OK。幅は IColumnManager で設定し、EBO_NOPERSISTVIEWSTATE / NOTRAVELLOG を指定しました。

ただし、Computer Use の dotnet アプリへの画面取得は承認されなかったため、**独立した標準ビューの人型をこちらで目視する検証は未完了**です。API 成功だけで人型の描画確認済みとは扱いません。ユーザー確認も未取得です。

別モードの独立 WPF DataGrid では、実際に取得した同期状態の標準アイコンと CustomStates の画像参照を読み込み、次を画像で確認しました。

- 図1.png: 緑チェック＋人型。Tooltip「ローカルで利用可能 / 共有」
- aws: 緑チェックのみ
- Microsoft File Share: 雲のみ

公開 `PathParseIconLocationW` / `SHDefExtractIconW` で参照を読み、WPF BitmapSource に変換・Freeze、HICON を解放しています。DLL の同梱や固定リソース番号はありません。56 DIP の状態列、22 DIP のコンパクト相当行高に収まっています。

Light / Dark × 100 / 125 / 150% 相当の 6 画像を生成しました。物理モニターを移動する DPI 試験や、実行中 OS テーマ切り替えの試験ではありません。

| 比較対象 | 描画／取得経路 | 同じ項目の確認範囲 |
|---|---|---|
| Windows Explorer | Shell 標準ビュー、UIStatus / IconList | 前回の実機観察で緑チェック＋人型を確認。今回、追加の再観察はしていない |
| Tablacus Explorer | 公開コードでは IExplorerBrowser → IShellView、IColumnManager | ユーザーから同じ共有表示の報告あり。こちらの TE 実行・アドオン構成確認は未実施 |
| Fast Explorer | GetProperty(State) → CloudStatusImage → WPF DataGrid | 既存コードとユーザー画像で同期アイコンのみを確認。本体変更なし |
| 独立標準ビュー | IExplorerBrowser + UIStatus 列 | API 成功とビュー文脈でのデータ一致を確認。人型の画面目視は未完了 |
| 独立 WPF DataGrid | 公開 API で得た表示バッジ → 動的画像参照 | 同じ実ファイルの緑チェック＋人型を画像で確認 |

Windows 内部の IconList が具体的にどの非公開関数で CustomStates を取り出すかは断定しません。ただし、UIStatus 内の列挙・CustomStates の画像参照・独立描画結果は対応しており、単なる「Shell ビューだから表示できる」という説明から先へ進めています。

## 5. WPF DataGrid を維持する具体案（未実装）

| ファイル | 変更案 |
|---|---|
| CloudStatusResult | 同期 State を維持し、別の PresentationResult / Badges を追加。各バッジはプロバイダー表示値・画像参照・取得 Outcome を保持。共有 Boolean は Unknown のままでも表示可能 |
| CloudStatusNative | 既存 State 取得を維持。追加 UIStatus 取得を専用 STA で行い、明示的な対応条件の下でネストしたストアを公開 API で取得。空・不適合・往復不一致・過大サイズは追加表示だけ中止 |
| CloudStatusCache | 既存パス・世代・可視行要求を再利用。同期結果と表示結果の成否を分け、追加取得失敗で既存成功を失わない。F5 / Shell 通知 / FSW で失効 |
| CloudStatusImage | 単一画像から同期＋追加バッジへ拡張。返された参照をそのまま描画し、1 や -582 を共有と認定しない。Tooltip にプロバイダーの表示値を併記 |
| CloudStatusImages | 追加画像を参照・サイズ・DPI・テーマで有界キャッシュ。Freeze と HICON 解放を継続 |

DataGrid 全体の Shell ビュー置換は不要です。状態列の既定 56 DIP は 16 DIP 画像 2 個と間隔に足り、保存済み列幅も維持できます。狭い幅や多数バッジはクリップ／省略と Tooltip を設計すべきです。

安全策として、サイズ・プロパティ数・ベクター数・深さ・画像サイズの上限、正しい型、ネストの完全一致を確認し、失敗時は追加表示を止めます。画像参照は許可したローカルリソースに限定し、HTTP / UNC 等を拒否する設計を推奨します。公開契約を確認できない形式・プロパティの変化には対応済みと見なさず、従来の同期表示へフォールバックします。

## 6. 検証コード・ログ・制約

新規コードは `Tests/CloudUiStatusProbe/` の csproj、Program.cs、BadgePreview.cs、ShellViewWindow.cs、README.md。本体のプロジェクト参照はありません。

最終ビルド: 警告 0 / エラー 0。自己テスト 8 checks 成功。システム生成メモリストアでキー・Named Property・シリアライズ往復・文字列ベクターを確認しました。途中で WinForms / WPF 型名の衝突と、実行中ツールの DLL ロックがありましたが、型の明示と検証ウィンドウ終了後のビルドで解消しています。

主要ログ（すべてリポジトリ直下 logs/）:

- `uistatus-probe-build-final-20261019-165254-f480bb6f.log`
- `uistatus-self-test-final-20261019-165308-f20203c4.log`
- `uistatus-render-final-20261019-165312-dd61a8a5.log`
- `uistatus-view-context-final-20261019-165320-de34253e.log`
- `uistatus-sandbox-20261019-165113-3a61ffea.log`
- 画像: `uistatus-datagrid-{light,dark}-{1,1.25,1.5}.png`

現在のサンプル以外の共有ファイル、共有フォルダー、複数アカウント、Business、複数カスタム状態、非共有へ戻した更新、実際の F5 反映、10,000 項目の性能、長時間のリソースリーク、MSIX は未検証です。StateList と各ベクターの一般的な対応を仕様として固定していません。

今回の B は、表示メタデータを公開 API で扱えた実験結果に基づく実現可能性の判断です。「すべての OneDrive で共有の意味情報を正確に取得できる」「UIStatus の形式が将来も公式に保証される」という A の結論ではありません。
