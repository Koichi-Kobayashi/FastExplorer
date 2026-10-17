# FastExplorer
高速に動作するエクスプローラー

## 高速な再起動（任意）

設定 → 一般 → 高速な再起動で「閉じた後もバックグラウンドで待機する」をオンにします。初期値はオフです。

オンの場合、閉じるボタンでウィンドウを隠し、次に同じexeを起動すると保持したウィンドウとタブを再表示します。WPF-UIの通知領域アイコンからも「ウィンドウを開く」「完全に終了」を選べます。待機中はメモリを使用し続けますが、一覧の自動更新を休止し、再表示後に変更を反映します。

初回起動や完全終了後の起動は通常の起動処理が必要です。表示中のウィンドウがある場合の新規起動と、タブを別ウィンドウへ移す操作は、従来どおり別ウィンドウを開きます。

## 起動速度を確認するための発行

Windows x64向けの事前コンパイル済み実行ファイルを作成します。

```powershell
dotnet publish FastExplorer/FastExplorer.csproj -c Release -r win-x64 --self-contained false -p:Platform=x64 -o FastExplorer/bin/StartupOptimized/win-x64
```

生成先の `FastExplorer.exe` を、同じフォルダーのDLL等と一緒に使用してください。.NET 10 Desktop Runtimeが必要です。

Releaseの全プラットフォームでReadyToRunを有効にしています。ReadyToRunの機械語生成は、対象環境を指定した発行時に行われます。Visual Studioの通常ビルドや `dotnet build` の出力を実行するだけでは、この発行による効果は確認できません。

ReadyToRunは起動時のJITコンパイルを減らしますが、XAMLの生成・レイアウトやフォルダーの読み込み時間は別に発生します。起動比較では、アプリが完全に終了した状態からexe実行・最初のウィンドウ描画・一覧表示をそれぞれ測定し、常駐プロセスの再表示と区別します。

参考: [MicrosoftのReadyToRun解説](https://learn.microsoft.com/en-us/dotnet/core/deploying/ready-to-run)
