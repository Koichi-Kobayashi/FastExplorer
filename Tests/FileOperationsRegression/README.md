# ファイル操作の回帰確認

Windows / .NET 10 SDK と、FastExplorer が参照する Chappy / Wpf.Ui DLL が必要です。

```powershell
dotnet run --project Tests/FileOperationsRegression/FileOperationsRegression.csproj
```

ZIP の危険なパスの拒否と正常な展開、ごみ箱の元パス・名前・削除日時の照合、
シェルキューの STA とスレッド所有権、フォルダー配下と編集中の名前変更のタグ更新、
部分失敗後の Undo/Redo 再試行、ファイルとフォルダーの大小文字だけの名前変更を確認します。

ファイル操作は実行ごとに作成した一時ディレクトリ内だけで行い、終了時に削除します。
DB はメモリ上、ごみ箱は模擬データを使用し、ユーザーの設定・DB・ごみ箱を変更しません。
実際のシェル拡張メニューとごみ箱の操作は実画面での確認が別途必要です。
