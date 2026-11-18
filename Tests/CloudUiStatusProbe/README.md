# UIStatus / Shell view investigation

Fast Explorer 本体への参照・変更を持たない独立した検証アプリです。Windows / .NET 10 Desktop Runtime と、ビルド時は .NET 10 SDK が必要です。リポジトリのルートから実行します。

```powershell
$dotnet = (Get-Command dotnet -CommandType Application | Select-Object -First 1).Source
./scripts/Invoke-LoggedCommand.ps1 -Name uistatus-build -Command @(
  $dotnet, 'build', 'Tests/CloudUiStatusProbe/CloudUiStatusProbe.csproj',
  '-m:1', '-nr:false', '-p:UseSharedCompilation=false'
)
$probe = 'Tests/CloudUiStatusProbe/bin/Debug/net10.0-windows/CloudUiStatusProbe.dll'
./scripts/Invoke-LoggedCommand.ps1 -Name uistatus-self-test -Command @($dotnet, $probe, '--self-test')
```

通常プロセスの PowerShell から既存項目を指定してください。昇格は不要です。`isAppContainer` が true の場合と false の場合を区別して記録します。

```powershell
# 基本取得: BLOB はサイズ・SHA256 のみ。未知の形式の独自解析はしない。
./scripts/Invoke-LoggedCommand.ps1 -Name uistatus-read -Command @(
  $dotnet, $probe, "$env:USERPROFILE\OneDrive\Shared.png", "$env:USERPROFILE\OneDrive\Control"
)
# 公開 API による形式適合の実験。Windows パーサーの成功と完全な往復一致後のみ列挙。
./scripts/Invoke-LoggedCommand.ps1 -Name uistatus-roundtrip -Command @(
  $dotnet, $probe, '--validate-public-roundtrip',
  "$env:USERPROFILE\OneDrive\Shared.png", "$env:USERPROFILE\OneDrive\Control"
)
# 同じ実験結果から独立 WPF DataGrid を描画。6 PNG を logs/ へ保存。
./scripts/Invoke-LoggedCommand.ps1 -Name uistatus-render -Command @(
  $dotnet, $probe, '--render',
  "$env:USERPROFILE\OneDrive\Shared.png", "$env:USERPROFILE\OneDrive\Control"
)
# 独立 IExplorerBrowser。第2引数以降の項目名はそのフォルダーの直下名。
./scripts/Invoke-LoggedCommand.ps1 -Name uistatus-view -Command @(
  $dotnet, $probe, '--view', "$env:USERPROFILE\OneDrive", 'Shared.png', 'Control'
)
```

`--view` は 90 秒で閉じます。観察専用として使用し、ファイルを開いたり編集したりしないでください。`EBO_NOPERSISTVIEWSTATE | EBO_NOTRAVELLOG | EBO_NOBORDER` を設定し、表示設定の保存・履歴を無効にしています。項目の操作は自動実行しません。検証ウィンドウが閉じてから再ビルドしてください。

`--validate-public-roundtrip` / `--render` は UIStatus の内容が将来も同じ形式だと保証するオプションではありません。`SetPropertyStorage` の通常の公開契約は `GetPropertyStorage` 由来のバッファーを要求します。UIStatus の生成元についてその契約は確認できていないため、明示的な互換性実験として分離しています。Windows のパーサー成功と `GetPropertyStorage` のバイト単位の往復一致が両方成立した後に限り `IPropertyStore` を列挙します。不適合なら取り出しを中止します。独自のヘッダー判定・BLOB パーサーはありません。

ネストした `StorageProviderCustomStates` も同じ適合確認を行います。1 MB、128 プロパティ／文字列、最大ネスト段数の上限を設けています。`PSGetPropertyFromPropertyStorage` と `PSGetNamedPropertyFromPropertyStorage` は `GetPropertyStorage` で生成したバッファーに対して実行します。

`--render` は返された画像参照と表示値を使う実験です。`StateList` の数値、DLL 番号、ローカライズされた「共有」という文字列から Boolean の共有状態を推測しません。画像 DLL のパスや番号をコードに固定していません。HICON は画像へ変換・Freeze 後に破棄します。

`GetDetailsEx` の `VT_UNKNOWN` は公開 `IStream` として調べます。読むのは UIStatus のメタデータストリームであり、ファイル本体のストリームではありません。COM / PROPVARIANT / VARIANT / PIDL / CoTaskMem は対応する解放処理を実行します。

レジストリ書き込み、共有・同期設定変更、Pin/Unpin、Hydrate、ファイル内容の読み取り、再帰走査は行いません。生ログにはプロバイダーのアカウント識別情報が含まれる場合があるので、そのまま公開しないでください。

調査結果・公開 API 契約の限界は `docs/onedrive-uistatus-shell-view-investigation-ja.md` を参照してください。
