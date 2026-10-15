# v1.8.4 Known Folderのタブ表示名

## 原因と修正

NavigationViewはDesktop / Downloads / Documents / Pictures / Music / Videosの既存RESWキーを使用する一方、タブの`GetTabTitleFromPath`は通常パスを常に`Path.GetFileName`で表示していた。このため、同じ場所でも「ダウンロード」と「Downloads」が混在していた。またNavigationViewやBreadcrumbのDownloadsパスはユーザープロファイル直下に固定され、保存先変更を反映できなかった。

`KnownFolderDisplayNames`を共通化し、次の順で解決する。

1. Windowsの登録済み実パスを取得。DesktopDirectory / MyDocuments / MyPictures / MyMusic / MyVideosは`Environment.GetFolderPath`、Downloadsは既存依存ライブラリの`KnownFolders.Downloads.Path`を使用する。
2. 入力パスを絶対パスとして正規化し、大小文字と末尾区切りを揃えて実パスと完全一致した場合だけKnown Folderと識別する。
3. 対応する既存のRESWキーをアプリの表示言語で解決する。Windows Shellの表示言語が異なっても、NavigationViewと同じアプリ言語を優先する。
4. 一致しないフォルダーは従来どおり実際の末尾名を使用する。同名の通常フォルダー、Known Folderの子フォルダー、登録先と異なるOneDrive配下のDocuments等は翻訳しない。

登録先の取得に失敗したDownloadsをフォルダー名から推測しない。パスはプロセス単位でキャッシュし、表示名は解決のたびに現在のRESWを参照する。アプリ設定の言語変更は既存仕様どおり再起動後に反映する。Known Folderの保存先を実行中に変更した場合も再起動後に再取得する。

## 各機能への反映

| 対象 | 対応 |
| --- | --- |
| Top / Side、Single / Split左右 | 共通のExplorerTab.Title更新処理だけに接続。レイアウト別の命名ロジックは追加していない。 |
| フォルダー移動 | 既存のCurrentPath変更通知が同じ表示名解決を呼ぶため、NavigationView・アドレス入力・Breadcrumb等の経路に依存しない。 |
| セッション | 従来形式の実パスからCreateAndRestoreTab時に名称を再解決。固定の翻訳名を新たに保存しない。旧セッション形式との互換性を維持。 |
| Tooltip / タグ | 実パスのCurrentPathとTagToolTipは変更せず、既存のタグ名も維持。 |
| ロック / グループ | 表示名解決はIsLocked、GroupId、グループ名・色・開閉状態を変更しない。 |
| NavigationView / Breadcrumb / 標準お気に入り | 同じ登録パス情報を共有。Downloadsのリダイレクトと通常フォルダーの誤識別を防ぐ。保存済みのカスタムお気に入りは書き換えない。 |
| 多言語 | ja-JP / en-US / de-DE / es-ES / fr-FR / hi-IN / ko-KR / zh-Hansの既存Resources.reswを利用。新しい翻訳ファイルや文字列は追加していない。 |

## 変更ファイル

- `FastExplorer/Helpers/KnownFolderDisplayNames.cs`
- `FastExplorer/Helpers/Converter/PathToBreadcrumbItemsConverter.cs`
- `FastExplorer/Services/FavoriteService.cs`
- `FastExplorer/ViewModels/Pages/ExplorerPageViewModel.cs`
- `FastExplorer/ViewModels/Pages/ExplorerViewModel.cs`
- `FastExplorer/ViewModels/Windows/MainWindowViewModel.cs`
- `Tests/TabDisplayRegression/KnownFolderTitleChecks.cs`
- `Tests/TabDisplayRegression/Program.cs`
- 本報告書

## 検証結果

- アプリおよびTabDisplayRegressionのビルド成功、警告0・エラー0。
- `TabDisplayRegression.dll --known-folder-titles-only`：365件成功。実際の登録先、全8言語、NavigationView項目、Breadcrumb、通常フォルダー・同名OneDriveフォルダー、パス変更通知、Single/Splitのセッション復元、Top/SideのWPFバインディング、ロック・所属・Tooltip・タグを検証。
- 保存先変更とOneDriveリダイレクトは、登録パスを模した入力で識別処理を検証。ユーザーのWindows設定やフォルダーを移動するテストは行っていない。
- `BreadcrumbRegression.dll`：306件成功（Light/Dark、幅変更、オーバーフロー、左右独立、ナビゲーション、実パス編集）。
- 総合テスト`--continue-on-failure`は、ネットワーク機器表示の`Only populated categories are displayed`で停止。`--network-devices-only`でも失敗し、Known Folder関連変更だけを退避・再ビルドした比較実行でも同じ失敗を確認した。Known Folder変更によるものとは確認されておらず、総合テスト全体が通ったとは扱わない。
- ネットワーク等の独立機能で停止しても今回の全タブ操作を最後まで検証できるよう、`--tab-interactions-only`を追加。4489件成功（Light/Dark、Top/Side、Single/Split、ロック、グループ、ペイン間移動、メニュー、ショートカット、履歴、セッション復元等）。
- 最終状態へKnown Folder変更を戻して再ビルドし、`--known-folder-titles-only`の365件成功も再確認。以降の表示切り替え時のAdorner解除修正はSide重点323件で検証した。
- テストは一時設定を使用し、実ユーザー設定が変更されないことを検証する。

## 未検証項目

実アプリを人が操作してのNavigationViewクリック・アドレス入力・Breadcrumbクリック、Windowsの表示言語自体の切り替え、実際のKnown Folder保存先変更・OneDrive移行は未実施。経路共通のCurrentPath通知とWPF表示・復元は自動テストで確認した。ファイルやディレクトリの実名、Windows設定、既存セッションファイルをこの修正で変更する処理はない。WPF-UI本体も変更していない。
