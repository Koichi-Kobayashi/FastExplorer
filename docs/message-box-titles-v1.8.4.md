# v1.8.4 メッセージボックスの表示元を明確化

## 1. 使用箇所と既存の共通処理

アプリのC#ソースでWPF-UI MessageBoxの生成を36か所確認した。すべて既存の `MessageBoxPresentation.ShowCenteredAsync` を使用している。`System.Windows.MessageBox.Show` や、この共通処理を迂回する `ShowDialogAsync` の呼び出しは検出しなかった。ContextMenuLibraryにもメッセージボックスの独自表示はなかった。

| ファイル（FastExplorer配下） | 生成数 | 主な用途・従来タイトル |
| --- | ---: | --- |
| Services/FileSystemService.cs | 3 | 移動エラー、コピーエラー、ファイルの上書き確認 |
| ShellContextMenu/FilesContextMenuWrapper.cs | 8 | 展開/圧縮の情報・エラー、ファイル起動/端末起動エラー、上書き確認 |
| ShellContextMenu/ListViewEmptyAreaContextMenu.xaml.cs | 1 | 共通エラー表示のフォールバック（引数のタイトル） |
| StoreAutoUpdater.cs | 1 | 更新ありの通知（従来は情報） |
| ViewModels/Pages/ExplorerPageViewModel.ClosedTabs.cs | 1 | 閉じたタブの復元エラー |
| ViewModels/Pages/ExplorerViewModel.cs | 7 | 移動/コピー/削除/名前変更などの確認・失敗、共通エラー表示 |
| ViewModels/Pages/ExplorerViewModel.Network.cs | 1 | ネットワーク |
| ViewModels/Pages/SettingsViewModel.cs | 2 | 言語変更、更新確認の情報通知 |
| ViewModels/Pages/TagsSettingsViewModel.cs | 4 | タグ操作のエラー・削除確認（従来は日本語固定） |
| ViewModels/Windows/TagKeyEditDialogViewModel.cs | 1 | タグキー操作エラー |
| Views/Pages/ExplorerPage.xaml.cs | 3 | エラー、名前の変更、情報 |
| Views/Windows/TagCreateDialog.xaml.cs | 1 | タグ作成エラー |
| Views/Windows/TagEditDialog.xaml.cs | 1 | タグ編集エラー |
| Views/Windows/TagKeyEditDialog.xaml.cs | 1 | タグキー編集エラー |
| Views/Windows/TagCreationFlow.cs | 1 | タグ保存エラー |

ContentDialogの生成は4か所。上記の共通エラー表示2か所にも同じタイトル解決を適用した。残りのファイル上書き確認と「よく使う操作を追加」は具体的なタイトルとして維持した。タグ編集・作成、プロパティ、設定、色選択などの独自編集ウィンドウは変更していない。

## 2. 修正したタイトルと解決方法

既存ヘルパーに `ResolveTitle(string? title)` を追加し、MessageBox表示直前に1回適用する。画面ごとにアプリ名付きの固定文言を追加していない。

対象は現在言語の次のRESW値、およびそれらの英語のキー/標準値に完全一致するタイトル。既存呼び出し元が翻訳欠落時に返す日本語の汎用値も識別する。

| キー | 日本語の表示例 | 英語の表示例 |
| --- | --- | --- |
| Information | Fast Explorer - 情報 | Fast Explorer - Information |
| Confirmation | Fast Explorer - 確認 | Fast Explorer - Confirmation |
| Warning | Fast Explorer - 警告 | Fast Explorer - Warning |
| Error | Fast Explorer - エラー | Fast Explorer - Error |
| UpdateAvailableTitle | Fast Explorer - 更新のお知らせ | Fast Explorer - Update Available |

アプリ名は既存 `ApplicationTitle` を使用し、区切りは ` - `。具体的なタイトルと、すでにアプリ名を含むタイトルは完全一致の対象に入らないため、そのまま返す。部分一致による書き換えはしない。null・空文字・空白のみの場合は、メッセージ種別を推測せず `Fast Explorer` とする。

TagsSettingsViewModelの日本語固定の「エラー」「確認」は、既存Errorと追加ConfirmationのRESW取得へ変更した。警告を新たに表示する処理は追加せず、共通解決で対応可能にしている。

## 3. 具体的なタイトルの維持

MoveErrorTitle、CopyErrorTitle、FileOverwriteConfirmTitle、DeleteConfirmTitle、RenameTitle、LanguageChangedTitle、Networkは維持する。既存の「移動エラー」「コピーエラー」「ファイルの上書き確認」「削除の確認」「名前の変更」「言語変更」「ネットワーク」に、無条件でアプリ名を付加しない。

## 4. 更新通知

既存ShowUpdateAvailableDialogAsyncのTitle、PrimaryButtonText、CloseButtonTextのみRESW参照先を変更し、既存本文リソースを8言語で更新した。

日本語:

- タイトル：Fast Explorer - 更新のお知らせ
- 本文：Fast Explorerの新しいバージョンが公開されています。／Microsoft Storeを開きますか？（実際は改行）
- ボタン：Microsoft Storeを開く／後で

英語:

- タイトル：Fast Explorer - Update Available
- 本文：A new version of Fast Explorer is available.／Would you like to open Microsoft Store?（実際は改行）
- ボタン：Open Microsoft Store／Later

更新検出・パッケージ判定・Store URI・Store起動処理・Primaryの分岐は変更していない。「後で」は元のCloseボタンと同じ戻り値Noneで、Storeを開かずfalseを返す。

## 5. 多言語・RESW

対応言語はja-JP、en-US、de-DE、es-ES、fr-FR、hi-IN、ko-KR、zh-Hansの8言語。アプリ名は全言語でFast Explorerのまま。

- 再利用：ApplicationTitle、Information、Error。
- 追加：Confirmation、Warning、UpdateAvailableTitle、OpenMicrosoftStore、Later。
- 更新：NewVersionAvailableOpenStoreMessage。

現在のLocalizationHelperを各表示時に参照するため、次に開くダイアログは変更後の言語を使用する。開いているダイアログのタイトルを途中で切り替える仕組みは追加していない。

タイトル用のRESWが欠落した場合は、既存GetStringのdefaultValueで読み取れる英語へフォールバックする。既存の日本語フォールバックを渡された場合も、汎用タイトルだけを識別してアプリ名を付加する。ファイル全体の読込失敗時にen-USを試す既存LocalizationHelperの処理には変更を加えていない。

## 6. Owner・テーマ・WPF-UIとの整合性

ShowCenteredAsyncの既存処理は、指定OwnerまたはActiveOwnerから親をたどってアプリウィンドウを所有者とし、CenterOwner（所有者なしならCenterScreen）で表示する。ApplicationBackgroundBrushとTextFillColorPrimaryBrushを動的参照し、MessageBoxTopOverlayを透明にする仕組みも維持した。

今回追加したのは表示前のタイトル代入のみ。Owner選択、モーダル指定、非同期API、既定ボタン、キー操作、戻り値は変更していない。Single/Splitのペイン分岐も追加していない。アプリ内のMessageBoxは共通ヘルパーの既定のモーダル表示を使用しており、独自の非モーダル経路は検出しなかった。WPF-UI本体は変更していない。

## 7. 変更ファイル一覧

- FastExplorer/Helpers/MessageBoxPresentation.cs
- FastExplorer/StoreAutoUpdater.cs
- FastExplorer/ShellContextMenu/ListViewEmptyAreaContextMenu.xaml.cs
- FastExplorer/ViewModels/Pages/ExplorerViewModel.cs
- FastExplorer/ViewModels/Pages/TagsSettingsViewModel.cs
- FastExplorer/Strings/{ja-JP,en-US,de-DE,es-ES,fr-FR,hi-IN,ko-KR,zh-Hans}/Resources.resw（8ファイル）
- Tests/TabDisplayRegression/MessageBoxChecks.cs
- Tests/TabDisplayRegression/MessageBoxTitleChecks.cs
- docs/message-box-titles-v1.8.4.md（本書）

作業中にPackage.appxmanifestのバージョンが1.8.3.0から1.8.4.0へ別途更新されていることを検出した。このファイルは今回の編集対象に含めず、その変更を保持した。

## 8. ビルド・テスト結果

- `dotnet build Tests/TabDisplayRegression/TabDisplayRegression.csproj --no-restore -m:1 -v minimal`：アプリとテストのビルド成功。警告0・エラー0。
- `TabDisplayRegression.dll --message-box-only`：467件成功。既存のOwner・中央配置・テーマ・既定ボタン・Secondary結果の回帰を含む。
- 8言語：汎用5種、具体的な7種、重複防止、任意タイトル維持、未指定、言語切替、リソース欠落と既存日本語フォールバックを検証。
- 実WPFウィンドウ：Light/Dark、明示Owner・入れ子Owner・暗黙Owner、アプリ背景色/文字色の動的変更、ボタンと安全な既定値の維持を検証。
- 実際の更新通知：8言語×Light/Darkでタイトル・本文・2ボタンの翻訳とOwnerを確認し、「後で」でStoreを開かずfalseとなることを検証。
- 汎用確認：Primary、Close、ウィンドウを閉じる操作の戻り値を検証。既存Secondary検証も維持。ボタンはWPF-UIのTemplateButtonCommand、ウィンドウ閉じる操作はWindow.Closeを使用した。
- RESW静的検証：8言語×9キーの72項目について欠落・空値・重複がないこと、およびアプリ名がFast Explorerのままであることを確認。
- 実ユーザー設定がバイト列・更新時刻とも変更されないことを既存テストで確認。

## 9. 未検証・残存課題

- 物理キーボードのEscape/Enter、タイトルバーの閉じるボタン、物理マウス操作、Single/Splitの全実操作は未確認。自動検証は実際のWPFダイアログと既存コマンドによる。
- Storeを実際に起動する肯定操作、Store版の更新検出、パッケージインストール状態での確認は未実施。該当処理は変更していない。
- 非モーダル表示の実行、全ContentDialog/独自編集ダイアログを開いての実機確認、OSアクセント設定画面での色変更は未実施。共通MessageBoxのアプリ色動的追従は自動検証済み。
- 既存のTagsSettingsViewModelには本文・一部ボタンの日本語固定が残る。今回の汎用タイトル修正とは別の既存課題として保持した。
- 全機能の総合回帰は今回実行していない。変更に直接関係する既存メッセージボックス回帰へ上記検証を組み込んで実行した。

後続の依頼に従い、修正内容を日本語メッセージでコミットする。Pushは行わない。
