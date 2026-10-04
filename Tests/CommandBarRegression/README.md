# コマンドバー入力保持の回帰確認

Windows / .NET 10 SDK とアプリの参照DLLが必要です。

```powershell
dotnet run --project Tests/CommandBarRegression/CommandBarRegression.csproj
```

実際のCommandBarとCommandBarServiceをLight/Darkで使い、非同期コピー中の入力変更、
同じ文字列の消去・再入力、入力クリア、成功時の通常クリア、失敗時の入力保持、
完了イベントからの入力変更を検証します。

16MBのテストファイルをGUID付き専用Tempディレクトリ内でコピーし、終了時に除去します。
ユーザーのファイル・設定・DB・クリップボードは変更しません。
アプリ全体の実画面によるキーボード操作は別途確認が必要です。
