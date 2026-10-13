# Breadcrumbの編集開始操作

OverflowBreadcrumbBarの末尾ボタンは既存ナビゲーションCommandを実行せず、EditPathRequestedを通知する。親・ドライブ・省略メニューは元のCommandを維持する。バー自身の透明な背景上で、末尾項目より右側をクリックした場合だけ同じ編集要求を通知する。子ボタン、区切り、省略ボタン、メニュー等のイベントを無条件に編集へ変換しない。

ExplorerPageはペンアイコンと編集要求を同じBeginPathEditingへ集約した。クリック側のGrid/DataContextからタブを取得し、既存TextBoxへフルパスを入れ、フォーカス・全選択を行う。Splitでも反対側のタブを選ばない。編集開始時にタブ参照を保持し、Enter後は共通ナビゲーションへ渡す。ロック判定はタブロックの共通処理へ委譲する。

Enterの既存エラー表示、Escape・フォーカスアウトによるキャンセルを維持する。Escapeは処理済みにする。編集開始だけではタブを作らない。省略レイアウト・現在地の表示優先・スタイル・ペンアイコンは維持した。

変更ファイル:

- FastExplorer/Controls/OverflowBreadcrumbBar.cs
- FastExplorer/Views/Pages/ExplorerPage.xaml、ExplorerPage.xaml.cs
- Tests/BreadcrumbRegression/Program.cs
- Tests/TabDisplayRegression/Program.cs

Breadcrumb単体のLight/Dark・幅変更・省略・動的更新・独立ペインの回帰を実行した。動的ラベルの既存テストは、MaxItemWidthで収まる400 DIPから実際に省略される320 DIPへフィクスチャ幅を修正した。実ページで末尾クリック、フルパス・全選択、対象タブ保持、Escを確認する。物理マウスによる余白クリックやIME等の確認範囲は[検証結果](検証結果.md)を参照。
