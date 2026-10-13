# タグ作成入口と設定画面のEscape

タグ選択ダイアログと遅延生成される右クリック「タグ」メニューに「新しいタグを作成...」を追加した。設定画面もTagCreationFlowを使い、既存TagCreateDialog/TagCreateDialogViewModelの検証・キャンセル・保存処理を共通利用する。保存成功時の正確なCreatedTagKeyを返すため、入力変更や似た名前からキーを推測しない。既存のキー重複時の採番仕様は変更しない。

TagCreationFlowは呼び出し時のOwnerと対象パス配列を保持する。右クリックは従来のfilePaths（複数選択対象）を使い、メニューを閉じた後も対象を変更しない。作成成功後はTagDatabaseService.AssignCreatedTagAsyncのトランザクションで全対象へ付与し、TagAssignmentsChangeNotifierで即時反映する。作成失敗・キャンセルでは付与しない。付与失敗は既存のローカライズされた保存エラーを表示する。タグ選択UIは一覧を再読み込みし、既存の未確定チェックを維持しつつ作成タグを選択する。

設定からの作成入口はOwner未指定だった。共通入口がアクティブな呼び出し元をOwnerとして設定し、既存CenterOwner/ShowDialogを利用する。右クリック・タグ選択UIは明示的に呼び出し元を渡す。

作成ウィンドウには前景・コンテンツ背景のテーマリソースが指定されていなかった。ApplicationThemeManager.ApplyとDynamicResourceを利用し、特にMicaがWindow背景を透過する場合にもRootGridに現在の背景色を適用する。WPF-UIのボタン・入力スタイルと現在のアクセントを共有し、タグ自身の色は維持する。

SettingsWindowにはEscを閉じる操作へ結びつけるハンドラーがなかった。DialogEscapeを共通で登録し、PreviewKeyDownでIME変換、開いているComboBox・ContextMenu・Popup、所有子ウィンドウを先に検出し、親終了を抑止する。子操作がない場合のみ既存Close/キャンセル処理を呼ぶ。汎用Popupは先に閉じ、ContentDialogは既存Hide(None)でキャンセルする。タグ作成の従来PreviewKeyDown即時終了を置き換え、子操作を優先する。Esc専用の保存処理は追加しない。

「新しいタグを作成...」は全8言語のRESWへ追加した。WPF-UI本体の変更はない。

変更ファイル:

- FastExplorer/Helpers/DialogEscape.cs
- FastExplorer/Services/TagDatabaseService.cs
- FastExplorer/Views/Windows/TagCreationFlow.cs、TagCreateDialog.xaml/.cs、TagEditDialog.xaml/.cs、SettingsWindow.xaml.cs
- FastExplorer/ViewModels/Windows/TagCreateDialogViewModel.cs
- FastExplorer/ViewModels/Pages/TagsSettingsViewModel.cs
- FastExplorer/ShellContextMenu/FilesContextMenuWrapper.cs
- FastExplorer/Strings/全8言語/Resources.resw
- Tests/TagUiWorkRegression/Program.cs
- Tests/ContextMenuRegression/Program.cs
- Tests/TabDisplayRegression/DialogEscapeChecks.cs、Program.cs

タグDBの作成・付与・キャンセル・保存失敗・複数対象スナップショット、実右クリックメニューのファイル/フォルダー × Light/Dark、Owner・中央配置・テーマ・Esc、設定内ContentDialogの優先終了、設定Esc終了・変更保持・再表示を確認した。実機IMEとマルチモニター等の確認範囲は[検証結果](検証結果.md)を参照。
