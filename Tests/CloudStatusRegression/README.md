# クラウド同期状態の表示・キャッシュ・アイコン更新の回帰テスト

リポジトリのルートから実行します。テスト用設定・画像・性能結果は `logs/cloud-status-regression` に保存し、実際の OneDrive ファイルの内容や同期状態は変更しません。

```powershell
dotnet build Tests/CloudStatusRegression/CloudStatusRegression.csproj -m:1 -nr:false -p:UseSharedCompilation=false
dotnet Tests/CloudStatusRegression/bin/Debug/net10.0-windows10.0.22621.0/CloudStatusRegression.dll
```

本番の読み取り処理を通常ユーザーの PowerShell から確認する場合は、既存項目の絶対パスを指定できます。状態プロパティと必要時のメタデータだけを読み取り、ファイル内容は開きません。

```powershell
dotnet Tests/CloudStatusRegression/bin/Debug/net10.0-windows10.0.22621.0/CloudStatusRegression.dll --probe 'C:\Users\User\OneDrive\ExistingItem'
```

出力は実行プロセスの `IsAppContainer` と各項目の状態・元値・型・HRESULT・取得元です。AppContainer での未提供後のバックオフは、実際に API を呼んだ結果と区別して出力します。

状態 0～10、未提供・失敗・未知値、ルート判定、列設定移行、STA・キャッシュ・キャンセル、行再利用、世代更新、表示・言語、Windows の公開画像 API、Shell 通知、100 / 1,000 / 10,000 行を検証します。状態の描画はサービスをモックし、実際の同期状態を作り出しません。

性能測定は、あらかじめ生成した項目を持つ WPF DataGrid と、存在しないローカルのテストパスを使用します。実際の OneDrive に対する取得成功時の性能や、フォルダー列挙時間の測定ではありません。DPI 画像テストは相当するピクセル数での描画であり、実際のモニター間移動試験ではありません。

既存ページとの統合確認:

```powershell
dotnet build Tests/TabDisplayRegression/TabDisplayRegression.csproj -m:1 -nr:false -p:UseSharedCompilation=false
dotnet Tests/TabDisplayRegression/bin/Debug/net10.0-windows10.0.22621.0/TabDisplayRegression.dll --details-columns-only --test-root logs
dotnet Tests/TabDisplayRegression/bin/Debug/net10.0-windows10.0.22621.0/TabDisplayRegression.dll --density-only --test-root logs
dotnet Tests/TabDisplayRegression/bin/Debug/net10.0-windows10.0.22621.0/TabDisplayRegression.dll --tab-interactions-only --test-root logs
```

UIStatus の追加テストは通常のテスト実行に含まれます。Windows が生成したメモリプロパティストア、ネストした CustomStates、形式不適合、画像の部分失敗、順序、F5 相当の失効、行再利用、テーマ／サイズ／DPI 相当の描画を検証します。モックの追加バッジには既知の同期画像を使い、共有を推測した人型は使いません。

実項目の本体取得・本体コントロール描画・取得時間比較（通常ユーザー、非 AppContainer）:

```powershell
./scripts/Invoke-LoggedCommand.ps1 -Name uistatus-native -Command @('C:\Program Files\dotnet\dotnet.exe', 'Tests/CloudStatusRegression/bin/Debug/net10.0-windows10.0.22621.0/CloudStatusRegression.dll', '--native-presentation', 'C:\Users\kobayashi\OneDrive\図1.png', 'C:\Users\kobayashi\OneDrive\aws', 'C:\Users\kobayashi\OneDrive\Microsoft File Share')
```

実際の ExplorerPage XAML を隔離設定で描画する追加モード（同じ既存3項目の Shell メタデータだけを使用）:

```powershell
./scripts/Invoke-LoggedCommand.ps1 -Name uistatus-page -Command @('C:\Program Files\dotnet\dotnet.exe', 'Tests/TabDisplayRegression/bin/Debug/net10.0-windows10.0.22621.0/TabDisplayRegression.dll', '--native-uistatus-page', '--test-root', 'logs')
```

Single/Split × Top/Side × Light/Dark × 3密度を `logs/uistatus-application-page-*.png` へ出力します。通常起動した FastExplorer.exe のセッションを操作する試験とは区別してください。サンプルを共有解除した場合など、期待する既存の状態が変わった環境では件数のアサーションも変わります。共有・同期設定をテストのために変更しません。
