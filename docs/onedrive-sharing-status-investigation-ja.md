# OneDrive 人型共有アイコンの調査結果

調査日: 2026-10-19。開始時 HEAD: `187f2c4`、作業ツリーはクリーン。

## 結論と実施範囲

**共有済み項目の人型は Explorer で確認できましたが、候補の公開共有プロパティ A / B は通常の非 AppContainer プロセスでも VT_EMPTY でした。この環境では、検証した経路から人型の有無を正確に区別できません。**

ユーザーの「取得できない場合は、誤判定する実装を追加しない」という条件に従い、人型表示を本体に追加していません。実装したのは再現可能な読み取り専用の検証ツールとその自己テストです。共有アイコンの欠落自体は未修正です。

既存の同期状態取得、モデル、キャッシュ、F5、XAML、列幅・保存設定、多言語リソースには変更を加えていません。既存の雲・緑チェックは従来どおりです。

## 1. 人型が表示されなかった理由

現在の `CloudStatusResult` は `StorageProviderState` 由来の同期状態のみを持ち、共有状態を持っていません。`CloudStatusNative.Read` が呼ぶのも同期状態のキーであり、`CloudStatusImage` は同期状態アイコンを 1 個描画します。人型を描画する分岐はありません。

共有情報の取得処理を追加すれば必ず解決するわけでもありませんでした。今回確認した共有プロパティは、共有済みファイルでも値が返らないためです。同期の成功値から共有の有無を推定することはできません。

確認した既存ファイル:

- `FastExplorer/Models/CloudStatusResult.cs`、`FastExplorer/Models/FileSystemItem.cs`
- `FastExplorer/Services/CloudStatusNative.cs`、`CloudStatusCache.cs`、`CloudStatusImages.cs`、`CloudStatusSession.cs`
- `FastExplorer/Controls/CloudStatusImage.cs`
- `FastExplorer/Views/Pages/ExplorerPage.xaml`
- `FastExplorer/Helpers/DetailsColumnBehavior.cs`、`FastExplorer/Models/DetailsColumnSetting.cs`

## 2. 公開仕様と SDK の確認

Windows SDK `10.0.26100.0/um/propkey.h` と Microsoft 公式資料でキー・型・定数を確認しました。実行環境の `PSGetPropertyKeyFromName` と `PSGetPropertyDescription.GetPropertyType` でも、キーと型の登録が一致することを確認しました。プロパティの存在とプロバイダーによる値の提供は別です。

| SharingStatus 値 | SDK 名 | 将来値が提供された場合の扱い |
|---|---|---|
| 0 | NotShared | 明示的な非共有 |
| 1 | Shared | 共有 |
| 2 | Private | Private として区別し、人型を付けない |
| 3 | Public | 公開共有 |
| 4 | SharedOwned | 共有。Owned が含まれることを理由に抑制しない |
| 5 | SharedCoOwned | 共有 |
| 6 | PublicOwned | 公開共有 |
| 7 | PublicCoOwned | 公開共有 |
| VT_EMPTY / VT_NULL / 未知値 | — | Unknown。非共有とは断定しない |
| 失敗 HRESULT | — | RetrievalFailed。非共有とは断定しない |

この表は公開定義に基づく設計判断であり、今回これらの共有値を実項目から取得できたという意味ではありません。[StorageProviderSharingStatus の公式定義](https://learn.microsoft.com/en-us/windows/win32/properties/props-system-storageprovidersharingstatus)

ShareStatuses は `VT_VECTOR | VT_LPWSTR`、GetDetailsEx の VARIANT では `VT_ARRAY | VT_BSTR` です。定義される文字列は Private / Shared / Public / Group / Owner。Owner だけで共有と判定する根拠にはせず、Group の個別表示も実機比較が必要です。今回、配列値自体は実項目から取得できませんでした。[ShareStatuses の公式定義](https://learn.microsoft.com/en-us/windows/win32/properties/props-system-storageprovidersharestatuses)

`System.IsShared` は非継承 ACL を調べる一般的な共有情報です。クラウド共有とは無条件に同一視できません。`System.SharingStatus` についても今回明確な反例が得られました。[IsShared](https://learn.microsoft.com/en-us/windows/win32/properties/props-system-isshared)、[SharingStatus](https://learn.microsoft.com/en-us/windows/win32/properties/props-system-sharingstatus)

## 3. 実際の Explorer 表示

ユーザーが共有後に指定した `C:\Users\kobayashi\OneDrive\図1.png` を確認しました。Explorer の状態列の ID は `System.StorageProviderUIStatus`、UI Automation の表示文字列は「このデバイスで使用可能, 共有」。スクリーンショットでも緑の輪郭チェックと人型を確認しました。

対照の aws は「このデバイスで使用可能」で緑チェックのみ、Microsoft File Share は「オンライン時に使用可能」で雲のみ。名前に Share が含まれることを共有判定には使っていません。

後からユーザーが提供した Fast Explorer のスクリーンショットでも、左右両ペインで図1.png が緑チェックのみで、人型がないことを確認しました。本体への追加の画面操作は承認待ちがタイムアウトしたため行っていません。比較のためにファイルを開いたり同期状態を変更したりしていません。

## 4. 実測結果

主測定環境: Windows NT 10.0.28000.0、.NET 10.0.13、x64、`isAppContainer = false`。OneDrive exe の FileVersion は `26.189.0928.0007`。共有済み項目と 2 つの対照項目を 3 経路 × 3 回、計 162 回測定しました。

| プロパティ | 図1.png（共有の人型あり） | aws / Microsoft File Share（人型なし） |
|---|---|---|
| StorageProviderSharingStatus | S_OK / VT_EMPTY | S_OK / VT_EMPTY |
| StorageProviderShareStatuses | S_OK / VT_EMPTY | S_OK / VT_EMPTY |
| StorageProviderState（GetProperty / GetDetailsEx） | S_OK / VT_UI4 / 2 | aws = 2、Microsoft File Share = 1 |
| IsShared（GetProperty / GetDetailsEx） | S_OK / VT_BOOL / false | 同じく false |
| SharingStatus（GetProperty / GetDetailsEx） | S_OK / VT_UI4 / 1 | 同じく 1 |
| StorageProviderUIStatus（GetProperty） | S_OK / VT_BLOB (65) | 同じ型。中身は解析していない |
| StorageProviderUIStatus（GetDetailsEx） | S_OK / VT_UNKNOWN (13) | 同じ型。未公開インターフェイスを推測して呼び出していない |

FAST はすべての対象プロパティが空でした。共有 A / B に関しては、全経路・全項目の **54 回すべて S_OK / VT_EMPTY**。通常プロセスで同期状態が取得できる一方、共有候補だけが空となっています。AppContainer だけが原因という説明は成り立ちません。

初回の AppContainer プロセスでも、共有 A / B は両経路とも空でした。通常プロセスでは同期状態と UIStatus が取得できるため、両環境の結果を区別しました。新たな共有後から時間をおいた複数の測定でも、結果は変わりませんでした。

図1.png の主測定（各 3 回、API 呼び出しとその呼び出しラッパーの時間。Shell item 作成時間は含めない）:

| プロパティ | 経路 | 中央値 ms | 最大 ms |
|---|---|---:|---:|
| SharingStatus (PID 117) | GetProperty | 0.0581 | 0.7135 |
| SharingStatus (PID 117) | GetDetailsEx | 0.0027 | 0.6191 |
| SharingStatus (PID 117) | FAST.GetValue | 0.0030 | 0.3363 |
| ShareStatuses (PID 111) | GetProperty | 3.8313 | 29.8831 |
| ShareStatuses (PID 111) | GetDetailsEx | 3.0226 | 3.1087 |
| ShareStatuses (PID 111) | FAST.GetValue | 0.0308 | 0.0312 |

これは値未提供時の応答時間であり、共有情報を取得できた場合の性能ではありません。

生の HRESULT・型・値・各回時間は `logs/sharing-probe-final-20261019-155412-65e63a75.log` に保存しています。ログはローカル検証結果として保持し、コミットに含めません。

## 5. 原因として分かったこと・分からないこと

現行アプリに共有情報の取得・描画がないことと、この OS / OneDrive / アカウント / 項目で候補 A / B が未提供であることは確認済みです。キー誤り、登録型誤り、全 Shell API の失敗ではありません。

OneDrive が内部的にどの情報を UIStatus へ渡しているか、なぜ A / B に同じ情報が公開されないかは、この検証だけでは確定できません。すべての OneDrive アカウントや Windows バージョンで未提供だと一般化もしません。UIStatus の BLOB の構造・バイト差分から人型を推定していません。

## 6. アイコン取得

`PSGetImageReferenceForValue` に SharingStatus の 0～7 をそれぞれ渡しましたが、すべて `E_FAIL (0x80004005)`、画像参照なしでした。ShareStatuses の各列挙メンバー（文字列 Private / Shared / Public / Group / Owner）を単独で渡した画像照会も同じ結果でした。実項目のベクター取得が成功した試験ではありません。

公開 API でこの環境の人型リソースを取得できる経路は確認できていません。DLL リソース番号の固定、内部画像の抽出・同梱は行っていません。共有状態が将来明確に取れる場合は、既存 FluentIcons.Wpf の人型を代替にできますが、今回の値では表示条件を満たしません。同期状態アイコンとの合成も追加していません。

画像照会の追加対照では、同じプロセス・API で同期状態 1 / 2 の画像参照は S_OK で取得でき、共有の画像照会は E_FAIL でした。画像 API 全体が使用できないわけではありません。この対照の実行でも、図1.png の共有 A / B は引き続き空でした。記録: `logs/sharing-image-control-20261019-155821-8adb7859.log`。

## 7. キャッシュ・F5・UI の扱い

本体の変更はないため、共有状態のモデル・キャッシュ・F5 再取得は未実装です。空を NotShared に変換するコードも追加していません。状態列の初期幅 56 DIP / 最小幅 40 DIP、保存済み列幅、Single / Split、コンパクト、テーマ・DPI、Tooltip は従来のままです。

将来取得経路が確認できた場合は、同期結果と別の SharingResult（Shared / NotShared / Unknown / RetrievalFailed、元値・型・HRESULT・日時）を持たせ、既存キャッシュの 1 要求内で個別の成否を保持する構造が適しています。片方の取得失敗で他方の成功を破棄せず、既存 STA・可視行取得・キャンセル・失効・F5 を共用します。2 アイコンで 16 + 余白 + 16 DIP 程度に収めれば、56 DIP の既定幅を維持でき、保存済み幅のリセットは不要です。これは未実装の設計案です。

## 8. ビルド・テスト・未検証

検証ツールのビルドは警告 0・エラー 0。`--self-test` は **20 checks 成功**。空と 0 の区別、0～7 と未知の UInt32、真偽値、Unicode / BSTR、空 BSTR、PROPVARIANT 文字列ベクター、VARIANT SAFEARRAY、BLOB 非解析、失敗 HRESULT の記録を確認しました。COM 参照・PROPVARIANT / VARIANT・PIDL・画像参照は対応する解放処理を finally で行います。

アプリ本体の Debug ビルドも警告 0・エラー 0。記録は `logs/sharing-app-build-20261019-155608-bc00b545.log`、ツールの最新ビルドは `logs/sharing-probe-build-20261019-155540-b655513f.log`、自己テストは `logs/sharing-probe-self-test-20261019-155802-d3726b2c.log` です。

共有ファイルについては実測済みですが、共有フォルダーの対象は未提供です。オンライン専用＋共有、常に保持＋共有、共有 UI のモック描画、F5 による共有変化、列幅・密度・テーマ・DPI 別の 2 アイコン表示は、人型 UI を追加しなかったため未検証です。既存同期状態の回帰テストを今回の共有対応済みの証拠として流用していません。

## 9. 変更ファイル

新規追加のみ:

- `Tests/CloudSharingProbe/CloudSharingProbe.csproj`
- `Tests/CloudSharingProbe/Program.cs`
- `Tests/CloudSharingProbe/README.md`
- `docs/onedrive-sharing-status-investigation-ja.md`（本書）

既存アプリの変更はありません。コマンド出力は既存 `scripts/Invoke-LoggedCommand.ps1` を使い、リポジトリ直下の `logs/` に保存しています。アプリ本体のログ保存先も変更していません。

## 10. 代替手段と次の判断

当面の確実な確認方法は Explorer の人型表示です。別の OneDrive Business / Windows バージョン等でも同じ検証ツールを実行し、A / B の値が提供される環境が見つかれば、その実測を根拠に限定対応できます。

Microsoft Graph のアクセス権 API は別の取得経路の候補ですが、認証・権限・ネットワーク要求を伴い、今回のローカルメタデータ取得とは別設計です。今回追加・認証・アクセスはしていません。[Microsoft Graph の driveItem permissions](https://learn.microsoft.com/en-us/graph/api/driveitem-list-permissions?view=graph-rest-1.0)

Explorer のローカライズされた表示文字列の解析、一般 ACL の共有情報による代用、UIStatus の独自解析は採用しません。今回の結果をもって、正確な共有アイコンの表示対応が完了したとはしていません。
