# 残るUIスレッドの重い処理の確認

追加調査で次の処理を修正しました。

- 大量一覧の列ヘッダーによる並べ替えと、未取得のファイルサイズの照会をワーカーで行う。小さな一覧の取得済みデータだけを使う処理は同期のままにする。
- 一覧の入れ替えは50項目・8msを目安に区切り、Background優先度で入力を受け付ける。項目の同一性と複数選択を保持し、新規項目の不要なIndexOfを避ける。
- ホームの存在確認、最近使った項目の列挙、ショートカット解決、既知フォルダー照会を、上限2スレッドのSTAワーカーへ移す。無効化・ページ移動・タブ終了後の結果は反映しない。
- Ctrl+Z / Ctrl+Yのコピー検証・復元・再実行を、UIから専用STAワーカーへ移す。履歴を予約し、二重実行を防ぐ。実行中に追加した履歴は完了後に順序を保って積み、履歴クリア後に古い操作を復活させない。
- テキストプレビューのFileInfo.Lengthをワーカー内で取得する。FileInfoの生成だけを移しても、その後のLength取得は遅延I/Oになるため。

並べ替えはメタデータのスナップショットと一回の比較規則を使い、最新の並べ替え・ページ移動・編集状態を確認してから表示へ反映します。ホームのCOM処理にはSTAを維持し、Undo/Redoのファイル操作開始後は途中キャンセルせず、完了まで履歴の予約を保ちます。ページ側とメインウィンドウ側の両方のキーハンドラーを非同期にし、ウィンドウ終了要求は履歴操作の完了を待ってから再実行します。

```powershell
dotnet restore Tests/UiWorkRegression --ignore-failed-sources -p:NuGetAudit=false
dotnet build Tests/UiWorkRegression --no-restore --disable-build-servers -m:1
dotnet run --no-build --no-restore --project Tests/UiWorkRegression
```

4,000行のWPF一覧で入力処理と複数選択保持、並べ替えの最新要求、実ファイルのサイズ順、分割入れ替えを確認します。ホームのショートカットと履歴操作は入力で解放するゲートを設け、UI入力を止めないこととSTAを確認します。無効化後のホーム結果破棄、履歴の追加・クリア・重複要求、実コピーのUndo/Redoも確認します。

データ・設定はGUID付き一時領域に隔離し、実ごみ箱やクリップボードを変更しません。Windows / .NET 10 SDKとFastExplorerの参照DLLが必要です。マウスによる実ウィンドウ移動や切断したネットワークの実機測定は、この自動テストの対象外です。

新規10件・18項目の確認が成功しました。関連するFileOperationsRegression、TabDisplayRegressionの `--groups-only`、FolderLoadRegression、StatusBarRegression、NetworkRegression、ExplorerStateRegression、FailureRecoveryRegression、RuntimeWarningsRegressionも成功しました。本体と関連テストのビルドは警告・エラーとも0件でした。
