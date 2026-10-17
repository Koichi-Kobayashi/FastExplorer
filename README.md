# FastExplorer
高速に動作するエクスプローラー

## 起動速度を確認するための発行

Windows x64向けの事前コンパイル済み実行ファイルを作成します。

```powershell
dotnet publish FastExplorer/FastExplorer.csproj -c Release -r win-x64 --self-contained false -p:Platform=x64 -o FastExplorer/bin/StartupOptimized/win-x64
```

生成先の `FastExplorer.exe` を、同じフォルダーのDLL等と一緒に使用してください。.NET 10 Desktop Runtimeが必要です。

Releaseの全プラットフォームでReadyToRunを有効にしています。ReadyToRunの機械語生成は、対象環境を指定した発行時に行われます。Visual Studioの通常ビルドや `dotnet build` の出力を実行するだけでは、この発行による効果は確認できません。

ReadyToRunは起動時のJITコンパイルを減らしますが、XAMLの生成・レイアウトやフォルダーの読み込み時間は別に発生します。起動比較では、アプリが完全に終了した状態からexe実行・最初のウィンドウ描画・一覧表示をそれぞれ測定し、常駐プロセスの再表示と区別します。

参考: [MicrosoftのReadyToRun解説](https://learn.microsoft.com/en-us/dotnet/core/deploying/ready-to-run)
