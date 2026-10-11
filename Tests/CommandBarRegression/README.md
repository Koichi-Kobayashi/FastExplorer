# コマンドバー入力保持の回帰確認

Windows / .NET 10 SDK とアプリの参照DLLが必要です。

```powershell
dotnet run --project Tests/CommandBarRegression/CommandBarRegression.csproj
```

実際のCommandBarとCommandBarServiceをLight/Darkで使い、非同期コピー中の入力変更、
同じ文字列の消去・再入力、入力クリア、成功時の通常クリア、失敗時の入力保持、
完了イベントからの入力変更を検証します。

`r`を指定したコピー中に操作対象を選び直す、左右を往復する、次の入力を編集する、
1ペインへ切り替える場合も、元のコピー先を維持しつつ、完了時に新しい操作対象を
上書きしないことを確認します。操作しなかった場合の通常のペイン切り替えも検証します。

16MBのテストファイルをGUID付き専用Tempディレクトリ内でコピーし、終了時に除去します。
ユーザーのファイル・設定・DB・クリップボードは変更しません。
アプリ全体の実画面によるキーボード操作は別途確認が必要です。

タイトルバー統合の確認も同じテストで実行します。

- Light/Dark、幅800/900/1100 DIP、Single/Splitを往復して入力欄がウィンドウ中央に残り、タイトル・Caption Buttonsと重ならないこと。
- タイトルバー48 DIP、入力欄32 DIPを維持し、旧コマンド行の38 DIPを削除できること（100%相当のWPF LayoutRounding計測）。
- L/Rボタンが存在せず、先頭の `l` / `L` / `r` / `R` と空白で対象ペインを指定できること。
- 入力・補完でペインを変更せず、完了後のみ対象一覧へフォーカスを要求すること。次の入力や表示モード変更がある場合は古い実行結果でフォーカスを奪わないこと。
- Singleでは先頭指定を受け付け、唯一のペインを操作すること。従来の `/L` / `/R` 指定も受け付けること。
- 入力済みの有効なcdパスはEnterで実行すること。上下キーで選んだ候補、または未入力のフォルダー候補は確定後に実行し、Tabは補完のみ行うこと。引用符付きパスと `r` 指定を維持すること。
- 選択中の候補文字がLight/Darkとも黒であること。
- 連続入力とcd成功後の入力クリアでTaskCanceledExceptionが通知されず、古い候補がPopupを開かないこと。
- PopupのPlacementTargetが同じ入力TextBoxで、入力欄のHitTestVisibleInChromeが有効であること。

物理DPI、異なるモニター間の移動、ネイティブのドラッグ・ダブルクリック、Caption Buttons、実画面のマウス選択とIMEは自動レイアウト計測には含みません。

追加監査（2026-10-11）では、修正前にEscape後の非同期候補要求残存、候補スクロール操作の誤確定、Enter連打による同一コマンド重複実行をLight/Darkで確認した。`--audit-only`で追加ケースだけを実行できる。通常実行にも含まれる。実候補のクリック、完了後の再実行、同一入力でも別ペインへの実行を維持する。

さらに10件の追加監査と実コマンド実行を通常テストに含める。1～9だけを確認する場合は
`--ten-issue-audit` を指定する。10件目のList表示での選択はTabDisplayRegressionで確認する。
不具合一覧、実ファイルでの操作、画面要求の検証範囲、未検証項目は
[TEN_ISSUE_AUDIT.md](TEN_ISSUE_AUDIT.md)を参照。

追加調査の6件は通常テストの `FollowupAuditChecks.cs` で確認する。
修正内容と検証範囲は [FOLLOWUP_AUDIT.md](FOLLOWUP_AUDIT.md) を参照。
r/R単独はrefreshの短縮入力、r/R＋空白は右ペイン指定として区別する。

cdを付けないパス直接入力も `DirectPathAuditChecks.cs` で確認する。
個別実行は `--direct-path-audit`。詳細は [DIRECT_PATH_AUDIT.md](DIRECT_PATH_AUDIT.md) を参照。
