# コマンドバー追加監査（2026-10-11）

前回の3件とは別に、以下の10件を修正前のテストで再現してから修正した。
1～9は `--ten-issue-audit` でLight/Darkとも失敗、10は実際のExplorerPageのListViewで失敗した。

| # | 修正前の不具合 | 修正後 |
|---|---|---|
| 1 | copy等のファイル操作で既存ファイルが補完候補に出ない | ファイル・フォルダーを補完。cdはフォルダーだけを維持 |
| 2 | `touch "name` のように引用符が閉じていなくても実行される | 実行前に解析エラーを返し、ファイルを作成しない |
| 3 | `filter ""` の空引数が失われ、フィルターを解除できない | 明示した空引数を保持し、解除要求を送る |
| 4 | `sort banana` が成功扱いで名前順に変更される | 不正な指定を拒否し、表示を変更しない |
| 5 | `view banana` が成功扱いでDetailsに変更される | 不正な指定を拒否し、表示を変更しない |
| 6 | `newtab` が存在しないフォルダーのタブを開く | フォルダーの存在を確認してから開く。Home・仮想パスは維持 |
| 7 | ファイル操作のパスで `%変数名%` が展開されない | mkdir/touch/del/ren/copy/moveのパスを共通の方法で解決 |
| 8 | `cd \Windows` 等が対象ペインでなくプロセスのドライブを使う | 対象ペインの現在パスを基準に解決 |
| 9 | Homeで相対パスのファイル操作をするとアプリの作業フォルダーが使われる | 相対パスの基準がない場合は拒否。絶対パスは使用可能 |
| 10 | List表示の `select *` が非表示のDataGridだけを操作する | 選択したタブの表示中のDataGrid/ListViewを操作。表示対象からパターン選択 |

## 実行内容

`TenIssueChecks.cs` は本体のParseInput/ExecuteCommandAsyncを使い、Light/Darkで
mkdir → touch → copy → ren → move → delを実行する。
GUID付きの専用Tempフォルダーで、作成・コピー内容・元と先の存在・削除結果を確認する。
ユーザーのファイル、設定、クリップボードは変更しない。

cd、..、~、find、filter、sort、view、hidden、select、newtab、refresh、help、settingsも
サービス経由で実行し、成功結果・要求パラメーターを確認する。
これらのサービス単体テストでは画面への要求を捕捉し、外部アプリは起動しない。
TabDisplayRegressionでは実ExplorerPageでcdによる移動・タブ名の同期・親階層への移動と、
表示中のListViewに対するselectを確認する。

## 検証結果

- アプリとテストプロジェクトのビルド：警告0、エラー0。
- CommandBarRegression：516項目成功。今回の9件、実コマンド実行、既存の入力・候補・ペイン・フォーカス・非同期実行を含む。
- TabDisplayRegression `--command-navigation-only`：419項目成功。Single/Split × Top/Side、Light/Darkを含む。
- FileOperationsRegression：1060項目成功。ファイル操作、コマンド、タブ、Undo/Redoの既存回帰テスト。

既存テストの候補選択はPopupの生成後に明示するようにして、候補数による選択のずれを防いだ。
ファイル操作の既存テストは、前回修正済みのcdパス正規化（末尾区切りの除去）に期待値を合わせた。
Split解除後も右タブを保持して再利用する現行実装に合わせ、右タブのイベント・監視の保持を確認する期待値へ更新した。
タブの保持・監視に関する本体コードは変更していない。

## 未検証

実アプリの画面を操作した手動確認、IME、物理DPI・マルチモニター、ネイティブのタイトルバーマウス操作。
cmd/powershell/terminal/code/explorerによる外部アプリの起動。
grepは既存の未実装状態で、今回の変更対象外。
