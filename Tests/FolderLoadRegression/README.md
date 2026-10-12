# 詳細一覧の読み込み中のUI応答

ファイル列挙と並べ替えは既にバックグラウンド処理でしたが、続くタグ照会はUIスレッドで呼ばれていました。Microsoft.Data.SqliteのAsync APIは、この環境では照会を同期的に完了します。`async` / `ConfigureAwait(false)` だけではUI入力を処理できるとは限りません。

起動時のDB初期化、タグビューの実体確認、通常の一覧のタグ読み込み、タグだけの再読み込みを明示的にワーカーへ移しました。タグ再読み込みは表示項目のスナップショットへ取得し、中断・パス変更後の結果は破棄します。表示の反映はUIスレッドで行い、選択と項目の同一性を維持します。タグブラシのキャッシュは並行アクセス可能にしました。

一覧の50件単位の追加は、固定の20ms待機からDispatcher処理の完了待ちへ変更しました。未処理の追加を積み上げず、Background優先度の各追加の間に入力を処理します。タグ表示更新の項目照合も、繰り返しの線形検索からHashSetへ変更しました。

テストは実際の3,000ファイル、WPFの詳細DataGrid、実スキーマを持つメモリ内SQLiteを使います。メタデータ処理にゲートを設け、DispatcherのInput処理がワーカーを解放できるか検証します。修正前は初回読み込み・タグ更新・移動による中断の3件が失敗しました。

- 初回読み込み中にInputを処理し、全3,000件と名前順を保持する
- タグ照会の実行スレッドがUIスレッドと異なり、SQLite照会自体は同期的に完了することを記録する
- タグのみの更新でInputを処理し、選択を保持する
- 中断を無視して完了したワーカーの結果も表示項目へ反映しない
- 新しい移動が古いフォルダーの読み込みを中断する
- 開始前に中断したタグ更新は照会を始めない

```powershell
dotnet restore Tests/FolderLoadRegression --ignore-failed-sources -p:NuGetAudit=false
dotnet build Tests/FolderLoadRegression --no-restore --disable-build-servers -m:1
dotnet run --no-build --no-restore --project Tests/FolderLoadRegression
```

ファイルと設定はGUID付きの一時フォルダーへ隔離し、終了時に削除します。実ユーザーのDB・設定・お気に入り・クリップボードは変更しません。Windows / .NET 10 SDKとFastExplorerの参照DLLが必要です。読み込み時間はテスト環境の記録であり、実際のウィンドウのマウス移動を測定した値ではありません。

修正後は5件・10項目の確認が成功しました。最終実行では3,000件の初回読み込みが1,891ms、メタデータ処理はスレッド6、UIはスレッド2でした。SQLite照会タスクの同期完了も確認しました。

関連するFileOperationsRegression（1,061項目）、TabDisplayRegressionの `--groups-only`（655項目）、StatusBarRegression（181項目）、NetworkRegression（28項目）も成功しました。5スイート・1,935項目を確認し、本体と関連テストのビルドは警告・エラーとも0件でした。
