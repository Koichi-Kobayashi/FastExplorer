# 設定メニューの例外と選択背景の修正

## 原因と変更

- WPFの `ComboBoxAutomationPeer.GetPattern` は、閉じたComboBoxのScroll要求に自身を返すが、このクラスはIScrollProviderを実装していない。UI AutomationのScrollProviderWrapperが型変換するため、アクセシビリティツリー照会を契機にInvalidCastExceptionが繰り返される。
- 設定画面の11個のComboBoxを `SettingsComboBox` に置き換え、Scroll応答がIScrollProviderを実装している場合だけ公開する。開いたドロップダウンの有効なスクロール、ExpandCollapse / Selection / Valueなどの他パターン、WPF-UIのスタイル・バインドは維持する。例外の握りつぶし、UI Automationの無効化、WPF-UI本体の変更は行わない。
- 選択項目を設定する際に全項目をfalseへ戻す処理をやめ、変化する項目だけ更新する。同じページの再クリックではFrameへの再ナビゲーションもしない。
- 単階層の設定メニュー専用テンプレートで、ホバー・押下中は同じ背景を優先する。クリック後もポインターがある間は背景を保ち、ポインターが離れると選択背景と左側インジケーターを表示する。既存のFluentテーマブラシを使用する。

参考：[WPF ComboBoxAutomationPeer](https://github.com/dotnet/wpf/blob/main/src/Microsoft.DotNet.Wpf/src/PresentationFramework/System/Windows/Automation/Peers/ComboBoxAutomationPeer.cs)、[ScrollProviderWrapper](https://github.com/dotnet/wpf/blob/main/src/Microsoft.DotNet.Wpf/src/PresentationCore/MS/internal/Automation/ScrollProviderWrapper.cs)。

## 検証

- 修正前の回帰テストで、選択中メニューの再クリックによるIsActiveの解除を再現（`logs/settings-navigation-baseline-20261101-225914-d5150771.log`）。
- Debugビルド成功、警告0・エラー0（`logs/settings-navigation-fixed-build-20261101-225956-14c4b6e8.log`）。
- Releaseビルド成功、警告0・エラー0（`logs/settings-navigation-release-20261101-230109-f4e71bc8.log`）。
- Light / Darkの設定関連313チェック成功。メニュー切り替え、選択中項目の再クリックでIsActiveが変わらないこと、ページインスタンスの維持、各ComboBoxへのScrollパターン・プロパティの反復照会、展開・折りたたみ・選択パターン、開いた状態のScroll型を確認。FirstChanceExceptionで監視したIScrollProviderへのInvalidCastExceptionは0件（`logs/settings-navigation-regression-20261101-230128-053bab43.log`）。
- 既存ダイアログ関連787チェック成功（`logs/settings-dialog-regression-20261101-230250-ca1b0fda.log`）。
- 実アプリでLight / Darkのメニュー切り替えと選択中項目の再クリックを確認。全般・外観・一覧とタブ・ホーム・右クリックメニューを操作し、言語ComboBoxの展開とEscによる折りたたみも確認。スクリーンショットは `logs/settings-navigation/light.jpg`、`dark.jpg`。検証後は元のLightテーマへ戻す。
- Visual Studioのデバッガを接続した状態での出力件数の確認は未実施。代わりに回帰テストでFirstChanceExceptionを直接監視し、UI Automationプロバイダー経由の要求で検証した。静止画による確認をフレーム単位の動画測定とは扱わない。

変更は設定画面と回帰テストに限定。ファイル操作、タブ管理、前回の共通ダイアログ背景は変更していない。
