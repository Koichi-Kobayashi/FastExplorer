# 圧縮ファイル展開の回帰テスト

```powershell
$env:DOTNET_CLI_TELEMETRY_OPTOUT = '1'
./scripts/Invoke-LoggedCommand.ps1 -Name extraction-build -Command @('dotnet', 'build', 'Tests/ArchiveExtractionRegression/ArchiveExtractionRegression.csproj', '-m:1', '--disable-build-servers')
./scripts/Invoke-LoggedCommand.ps1 -Name extraction-test -Command @('dotnet', 'Tests/ArchiveExtractionRegression/bin/Debug/net10.0-windows10.0.22621.0/ArchiveExtractionRegression.dll')
```

一時フォルダー内で ZIP を生成し、4種類の保存先、最上位項目によるスマート展開、同名ファイル・フォルダーの回避、上書き許可・拒否、展開中のキャンセル、一時領域の後始末、不正パス、パスワードの正誤、失敗後の再実行を検証する。

WPF の実ウィンドウでサブメニューの開閉、複数選択時の有効条件、詳細表示とアイコン表示の選択・スクロール・フォーカス、非同期一覧反映後の選択、更新による選択保持、正常時に通知がないこと、失敗時の通知を検証する。ページのショートカット処理も呼び出し、Ctrl+E が保存先ダイアログ、Ctrl+Shift+E がスマート展開へつながることを検証する。物理キー入力の E2E テストではない。

テストは検証用ウィンドウを一時的に表示する。設定は一時フォルダーへ分離し、テスト終了時にデータを削除する。Files のソース調査と実装差分は `docs/ArchiveExtraction.md` に記載している。

長い圧縮ファイル名の展開サブメニューを開閉し、親メニューの実測幅が変化しないことをライト・ダーク両テーマで検証する。
