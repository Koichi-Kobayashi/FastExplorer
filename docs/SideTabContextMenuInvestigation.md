# Sideタブのコンテキストメニュー調査（2026-11-01）

## 確認できた実装上の問題と修正

修正前は `SideTabStrip` が `PreviewMouseRightButtonDown` で、行に共有された
ContextMenu の DataContext / Tag / PlacementTarget を変更し、IsOpen を直接 true にしていた。
Placement は既定の MousePoint。PlacementTarget を指定しても行基準の配置にはならず、
WPF がマウス入力元の座標を使って表示位置を計算する。

実GUIで、再右クリックのDown時点に IsOpen=false でも前回の HwndSource が残る状態を観測した。
この段階で手動で開く処理を外し、Down は ListBoxItem の右クリック選択を抑止するだけにした。
右ボタンUpで起動する標準 ContextMenuService に表示・閉鎖・PlacementTarget の管理を任せ、
ContextMenuOpening では右クリックした行の DataContext / Tag だけを設定する。
Side行の ContextMenuService.Placement を Right にし、行の右側へ配置する。
既存メニューとコマンドを保持し、Delay・例外の握りつぶし・メニューの再生成は追加しない。

WPF実装の確認先:

- [PopupControlService.ProcessMouseUp / RaiseContextMenuOpeningEvent](https://github.com/dotnet/wpf/blob/main/src/Microsoft.DotNet.Wpf/src/PresentationFramework/System/Windows/Controls/PopupControlService.cs)
- [Popup.GetMouseRect / PopupSecurityHelper.GetMouseCursorPos](https://github.com/dotnet/wpf/blob/main/src/Microsoft.DotNet.Wpf/src/PresentationFramework/System/Windows/Controls/Primitives/Popup.cs)

## 元の現象についての限界

ユーザーからの追加情報は「Split表示、VSは停止しなかった」。
ユーザー設定を隔離した実際の ExplorerPage を持つウィンドウで、修正前の単一ペインと
Split左右を操作したが、画面左上への表示と報告された Win32Exception 自体は再現できなかった。
したがって上記の不適切な表示経路は確認できたが、元の現象の直接原因と断定はできない。
無効だった HWND の値・破棄元、および元の例外の完全なスタックは未取得。
First-chance / 未処理の分類も、VSが停止しなかったという情報だけでは確定できない。
存在しない呼び出し履歴を推定で補完しない。

診断ホストは Win32Exception の FirstChanceException と DispatcherUnhandledException を別々に監視する。
前者では Exception.ToString と、その時点の StackTrace を記録する。後者は Handled を変更しない。
ログはリポジトリの logs/side-context-*.log へ保存し、実アプリのログ保存先は変更しない。

## グループ調査

- 内部所属は ExplorerTab.GroupId。Topの TabViewItem.GroupId とTwoWayバインドされる。
- Sideは専用の非Live ListCollectionViewとGroupNameConverterで表示所属を構成する。
  所属変更時はDataBind優先度で表示を更新し、選択を保存・復元する。
- ロックはGroupId単位で並びを正規化する。右クリック表示はGroupIdへ代入しない。
- グループメニュー、D&D、ペイン移動、追加、閉じたタブの復元には明示的な所属変更経路がある。
- Top/Side切替は表示変更。セッションはペイン別の所属配列・グループ定義・展開状態を保存する。

今回の右クリック実GUI操作では、内部GroupIdとタブ順序は維持された。
元の「意図しないグループ脱落」は再現できず、右クリック問題との因果関係は確定していない。
グループの処理は変更しない。モデル所属の変化（A）と、表示上だけの脱落（B）を混同しない。

## 検証方法

`Tests/TabDisplayRegression` に `--side-context-only` と `--interactive-side-context` を追加。
前者は実際のWPFサービスの表示入口を呼び、Downで開かないこと、行付近の実Popup座標、
メニュー対象、選択、ActivePane、モデル所属・順序を検証する。
PreviewMouseRightButtonDown はdirectイベントなので、テストでは元のtunnelイベントである
Mouse.PreviewMouseDownEventをRaiseし、実際のルーティングを通す。
後者は同じExplorerPageを表示して実マウス入力を確認できる。設定は既存ホストの隔離先を使う。

診断ログの出力と未処理例外の記録は `#if DEBUG` 内に限定した（アプリ本体への診断フック追加なし）。

## 最終検証結果

ビルド: Debug成功、警告0・エラー0。
コンパイラサーバー接続がsandboxで拒否されるため、`-m:1 -p:UseSharedCompilation=false` を使用した。

- `--side-context-only`: **498チェック成功**。
  `logs/side-context-final-regression-20261101-155616-ec225cb1.log`
- `--groups-only`: **2255チェック成功**（Light/Dark、グループ、D&D、ペイン移動、保存・復元等）。
  `logs/side-context-group-regression-20261101-155639-7df13432.log`
- `--interactive-side-context`: マウスとキーボードによる実GUI検証。
  ユーザー設定を隔離した実ExplorerPage。実アプリの既存セッションそのものをロードした検証ではない。
  専用テストとGUI検証のWin32Exception First-chance通知・未処理通知はいずれも0件。

| 項目 | 自動テスト | 実GUI |
|---|---|---|
| 1 選択中Sideタブ | 成功 | 行の右側に表示 |
| 2 非選択Sideタブ | 成功 | Split左右・単一で行の右側に表示、選択維持 |
| 3 連続右クリック | 各ペイン20回の閉鎖直後再表示成功 | 同じ行への再右クリック成功 |
| 4 表示中に別タブを右クリック | 閉鎖処理待ちなしの対象切替成功 | 左から右ペインへメニュー切替成功 |
| 5 Esc | ― | メニュー終了、選択維持 |
| 6 メニューから閉じる | 右側を閉じる対象検証成功 | 右ペインで非選択タブを基準に右側を閉じる操作成功 |
| 7 ロック・解除 | 対象と所属を検証成功 | FastExplorerのみロック・解除、選択はホームのまま |
| 8 所属タブ | モデルと表示グループの一致 | 左の所属タブで成功 |
| 9 グループ外タブ | 同上 | 左Outside・右ペインで成功 |
| 10 折りたたみ | 所属維持・行非表示・再展開成功 | 折りたたみ中のOutsideメニューと再展開成功 |
| 11 Split左右 | 成功、ActivePaneと両選択を検証 | 両方で位置と対象を確認 |
| 12 Topメニュー | 専用テスト・既存テスト成功 | 非選択FastExplorerの既存メニュー表示成功 |
| 13 D&D | 既存グループ回帰成功 | 右ペイン内で並び替え成功 |
| 14 所属と順序 | 右クリック前後のGroupId・順序・表示所属を検証 | 左グループ維持、ロックによる既存の順序変更とD&D以外の移動なし |
| 15 保存・復元 | 保存内容検証、既存グループテストで復元成功 | 実セッションの終了・再起動復元は未実施 |

テストで元の不具合が必ず解消したとまでは立証できない。
未解決は元環境での再現、完全な例外スタックとHWND破棄元の捕捉、および再現手順不明のグループ脱落。
今回のコミットにはSideのメニュー表示経路と回帰テスト・調査記録だけを含める。
