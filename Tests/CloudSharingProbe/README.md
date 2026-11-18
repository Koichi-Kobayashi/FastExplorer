# OneDrive 共有状態の公開 API 検証

共有済みの既存項目と非共有の対照項目を、通常ユーザーの PowerShell から指定します。Explorer の人型アイコンの有無は目視で別途記録してください。このツールは共有状態の正解を自動判定しません。

```powershell
# リポジトリのルートで実行。出力は画面と logs/ に保存。
./scripts/Invoke-LoggedCommand.ps1 -Name sharing-build -Command @(
  'dotnet', 'build', 'Tests/CloudSharingProbe/CloudSharingProbe.csproj',
  '-m:1', '-nr:false', '-p:UseSharedCompilation=false'
)
./scripts/Invoke-LoggedCommand.ps1 -Name sharing-self-test -Command @(
  'dotnet', 'Tests/CloudSharingProbe/bin/Debug/net10.0-windows/CloudSharingProbe.dll', '--self-test'
)
./scripts/Invoke-LoggedCommand.ps1 -Name sharing-items -Command @(
  'dotnet', 'Tests/CloudSharingProbe/bin/Debug/net10.0-windows/CloudSharingProbe.dll',
  "$env:USERPROFILE\OneDrive\SharedItem", "$env:USERPROFILE\OneDrive\ControlItem"
)
```

前提は Windows と .NET 10 SDK / ランタイムです。管理者としての起動は不要です。通常デスクトップ起動と AppContainer 起動を出力の `isAppContainer` で区別してください。

取得経路は `IShellItem2.GetProperty`、`IShellFolder2.GetDetailsEx`、`IPropertyStore.GetValue`（FAST のみ）の 3 つです。指定項目ごとに 3 回取得し、HRESULT、型、値、呼び出し時間を JSON で出力します。プロパティ名・キー・登録型と公開画像参照も確認します。

対象は StorageProviderSharingStatus、StorageProviderShareStatuses、StorageProviderState、IsShared、SharingStatus、StorageProviderUIStatus です。PROPVARIANT の文字列ベクターと VARIANT の BSTR SAFEARRAY を区別して処理・解放します。UIStatus の BLOB / IUnknown は解析せず、型だけを記録します。

ファイル内容の読み取り、再帰走査、共有設定・同期設定の変更、Pin/Unpin、Hydrate、OneDrive プロセス操作は行いません。GPS_DEFAULT / HANDLERPROPERTIESONLY / OPENSLOWITEM も使いません。戻り値の空を 0 や非共有に変換しません。

`--self-test` は空値・0～7・未知の UInt32・Boolean・文字列・文字列ベクター・SAFEARRAY・BLOB 非解析・HRESULT 失敗の記録を確認します。アプリの共有アイコンの UI テストではありません。

2026-10-19 の結果と実装判断は `docs/onedrive-sharing-status-investigation-ja.md` を参照してください。共有済み項目でも A / B が空であるため、今回のツールは Fast Explorer 本体に人型アイコンの表示を追加していません。
