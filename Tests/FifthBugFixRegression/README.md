# 5回目の追加不具合10件の回帰確認

Windows / .NET 10 SDKと、アプリ本体が参照するローカルDLLが必要です。

```powershell
./scripts/Invoke-LoggedCommand.ps1 -Name fifth-build -Command @('dotnet', 'build', 'Tests/FifthBugFixRegression/FifthBugFixRegression.csproj', '-m:1', '-nr:false', '-p:UseSharedCompilation=false')
./scripts/Invoke-LoggedCommand.ps1 -Name fifth-tests -Command @('dotnet', 'Tests/FifthBugFixRegression/bin/Debug/net10.0-windows10.0.22621.0/FifthBugFixRegression.dll')
```

10件・21アサーション。名前変更での末尾文字の正規化、日本語日付とOSの暦の違い、
UTC日時のグループ、作成日時での2行／160行の並べ替え、不正なウィンドウサイズ、
負のモニター座標、常駐の再表示失敗後の再試行、仕分けダイアログを開いた際の副作用、
トルコ語環境でのワイルドカード選択、表示モードの実際のTwoWayラジオバインドを確認します。

設定とファイルはbin内の固有フォルダーへ隔離し、終了時に削除します。
仕分け先もこの領域へ注入するため、実デスクトップは変更しません。
常駐の通信先はテストプロセス自身だけで、実ユーザーの常駐ウィンドウには接続しません。
名前付きパイプの通信が制限される環境では、通常ユーザーのローカル実行環境で確認してください。

常駐の失敗は保存済みの修正前DLLだけを別のAssemblyLoadContextへ読み込んでも比較できます。

```powershell
dotnet Tests/FifthBugFixRegression/bin/Debug/net10.0-windows10.0.22621.0/FifthBugFixRegression.dll --resident-baseline C:/path/to/old/FastExplorer.dll
```

この比較モードは指定DLLの常駐クラスだけを使い、修正前はコールバック1回でlistenerがFaulted、
修正後は2回目の要求を受理することを同じ条件で確認します。
