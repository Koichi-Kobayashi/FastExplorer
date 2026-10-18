# ファイル名検証・日時と作成日時順・ウィンドウ復元・常駐再表示の回帰テスト

Windows / .NET 10 SDKと、アプリ本体が参照するローカルDLLが必要です。

```powershell
./scripts/Invoke-LoggedCommand.ps1 -Name file-name-date-window-build -Command @('dotnet', 'build', 'Tests/FileNameDateWindowRegression/FileNameDateWindowRegression.csproj', '-m:1', '-nr:false', '-p:UseSharedCompilation=false')
./scripts/Invoke-LoggedCommand.ps1 -Name file-name-date-window-tests -Command @('dotnet', 'Tests/FileNameDateWindowRegression/bin/Debug/net10.0-windows10.0.22621.0/FileNameDateWindowRegression.dll')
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
dotnet Tests/FileNameDateWindowRegression/bin/Debug/net10.0-windows10.0.22621.0/FileNameDateWindowRegression.dll --resident-baseline C:/path/to/old/FastExplorer.dll
```

この比較モードは指定DLLの常駐クラスだけを使い、修正前はコールバック1回でlistenerがFaulted、
修正後は2回目の要求を受理することを同じ条件で確認します。

## テスト項目

| 番号 | 確認する動作 |
| --- | --- |
| 01 | 名前変更で別パスに正規化される名前を拒否する |
| 02 | アプリの日時表示に安定した暦を使う |
| 03 | 同じ瞬間のUTC日時とローカル日時を同じグループにする |
| 04 | 作成日時の列を実際の作成日時で並べ替える |
| 05 | 不正な保存済みサイズでもウィンドウを復元する |
| 06 | 負のモニター座標へウィンドウを復元する |
| 07 | 常駐の再表示失敗後も次の要求を受け付ける |
| 08 | 仕分けダイアログを開くだけではフォルダーを作らない |
| 09 | ワイルドカード選択で地域依存の大小文字判定を避ける |
| 10 | 表示モードのラジオボタンから値を更新する |
