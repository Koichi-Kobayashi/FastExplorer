# 「アプリを指定して開く」の直接起動修正（2026-10-24）

## 原因調査

候補は `SHAssocEnumHandlers(ASSOC_FILTER_NONE)` で取得し、推奨候補を上位、未推奨候補を「その他のプログラム」へ配置する。IDはセッション内の `IAssocHandler` オブジェクトに対応し、名前が同じハンドラーも区別して保持する。

実GUIで `.htm` のEmEditor項目を選択するとWindows標準のアプリ選択画面へ進むことを再現した。診断記録では、正しいEmEditorのハンドラーIDと選択ファイルが `InvokeAsync` に渡っており、Fast Explorer自身の `ChooseAsync` は呼ばれていなかった。`IAssocHandler.Invoke` が成功を返しても、その後Shell内部から選択画面へ進む経路がある。別STA／メインSTA、`CreateInvoker/SupportsSelection/Invoke` の比較も行い、単純なAPIの置き換えやスレッド変更では解消しないことを確認した。Windows内部の実装理由までは断定しない。

この経路にFast Explorerの `ShellExecuteEx(openas)`、既定アプリへの再実行、例外を隠して選択画面に進む処理はなかった。根本は「取得したハンドラーのInvokeが常にアプリを直接起動する」という前提だった。従来の自動テストはInvoke直前で外部起動を差し替えていたため、この実環境での挙動を検出できなかった。

## 最終実装

候補列挙は引き続き `SHAssocEnumHandlers` を使用する。

Win32実行ファイルを識別名として返すハンドラーについては、その識別名から `AssocQueryString(ASSOCF_OPEN_BYEXENAME)` で `ASSOCSTR_COMMAND` と `ASSOCSTR_EXECUTABLE` を取得する。表示名から実行ファイルを推測せず、アプリ名やレジストリ値を決め打ちしない。APIが返す実行先が選択ハンドラーのパスと一致することを確認し、同名の別インストールを代用しない。

登録コマンドを `CommandLineToArgvW` で分解し、登録済みのオプションとファイルプレースホルダー `%1/%L/%l/%*` を保持する。ファイルは一度だけ展開し、`ProcessStartInfo.ArgumentList` と `UseShellExecute=false` で登録済み実行ファイルへ渡す。既定関連付けの再検索や自作のパス引用符連結を行わない。日本語、空白、UNC、ファイル名中のパーセント記号を扱う。

パッケージのアプリID、DDE、DelegateExecute、DropTarget、解釈できないShellテンプレート等は、独自の起動方式を尊重して元の `IAssocHandler.Invoke` を使用する。どの方式を使うかは起動前に決める。起動を試した後で別方式を試すことはなく、二重起動や別アプリへの再実行を避ける。

アプリ候補と選択画面には別々の `AsyncRelayCommand` を接続し、候補の `CommandParameter` に取得した `OpenWithCandidate` を保持する。`StaysOpenOnClick` により、起動要求を専用STAへ渡してからメニューを閉じる。従来の「Click前に候補を削除し、COM解放だけContextIdleへ遅延する」タイミング依存も除去した。

起動失敗時はアプリ表示名、Shell識別名、ファイル、元のHRESULTを表示し、既存のILoggerへ記録する。未インストールの実行ファイルは起動前に検出する。失敗を隠した選択画面への自動フォールバックはない。ログ保存先 `%LOCALAPPDATA%/FastExplorer/logs` の仕様は維持する。

`SHOpenWithDialog` は明示的な「別のプログラムを選択」専用とし、`OAIF_EXEC | OAIF_HIDE_REGISTRATION` を維持する。`MakeDefault` や関連付けの書き込みは行わない。複数選択では従来どおりアプリ指定メニューを表示しないため、先頭ファイルだけの起動や逐次起動もしない。

COM取得・実行・解放、Shellの登録照会、プロセス開始は既存のOLE初期化済み専用STAで行い、UIスレッドは非同期に待つ。COMと選択IDataObjectの解放も同じSTAで行う。`CommandLineToArgvW` のメモリーは `LocalFree` で解放する。

## 公開API

- [SHAssocEnumHandlers](https://learn.microsoft.com/en-us/windows/win32/api/shobjidl_core/nf-shobjidl_core-shassocenumhandlers)：登録済み候補の列挙。
- [IAssocHandler::Invoke](https://learn.microsoft.com/en-us/windows/win32/api/shobjidl_core/nf-shobjidl_core-iassochandler-invoke)：Shell固有の起動処理。
- [AssocQueryString](https://learn.microsoft.com/en-us/windows/win32/api/shlwapi/nf-shlwapi-assocquerystringw)：選択アプリの登録コマンド／実行先の取得。
- [CommandLineToArgvW](https://learn.microsoft.com/en-us/windows/win32/api/shellapi/nf-shellapi-commandlinetoargvw)：Windowsのコマンドライン分解。

## 検証

最終Debug／Releaseの `--open-with-only` は、`.txt/.htm/.slnx/.md/.csv/未知拡張子`、Light/Dark、アイコン、同じ表示名の別ハンドラー、全IDと選択パスの対応、専用STA、未推奨候補のクリック、破棄前のコマンド確定、二重実行防止、失敗の詳細表示、失敗時の選択画面0回、明示的な選択画面1回、再表示、複数選択の非表示を確認する。登録コマンドのオプション、各プレースホルダー、UNC／日本語／空白／パーセント記号、別インストールの非代用、パッケージID、未インストールも追加した。外部アプリ起動とエラー表示は自動テストでは差し替える。

Debug／Releaseのビルド成功、両構成のOpen With回帰テストはそれぞれ1280項目成功。右クリックメニュー全体の回帰テストも254項目成功。ビルドにはネットワーク制限によるNuGet脆弱性情報取得失敗（NU1900）の警告があるが、コンパイルエラーはない。

実GUI検証は、通常起動した修正済みRelease版をマウス操作して実施した。

| ケース | 結果 |
|---|---|
| 通常フォルダー／Splitの `.htm` → EmEditor | 成功。選択ファイルのフルパスをEmEditorのタイトルで確認。選択画面なし |
| `.txt` → メモ帳（既定はEmEditor） | 成功。テスト本文の表示を確認。選択画面なし |
| Singleの検索結果 `file.txt` → EmEditor | 成功。日本語・空白を含むファイルが直接開く |
| UNC共有上の未知拡張子 →「その他のプログラム」→ EmEditor | 成功。`\\localhost\Users\...\日本語 folder\日本語 file.fastopenprobe3` をEmEditorのタイトルで確認。選択画面なし |
| 「別のプログラムを選択」 | Windows標準画面を表示。確定せずキャンセル |
| コンテキストメニューの再表示 | 複数回実行して候補取得／実行が正常 |
| 既定関連付け | `.txt/.htm/.slnx/未知拡張子` のUserChoice ProgIDとHashが検証前後で一致 |

実インストールアプリのアンインストールや関連付け変更は行わず、起動失敗／未インストールは回帰テストで検証した。インストール済み旧MSIX 1.8.13.0との比較も行ったが、修正後の新MSIXパッケージのインストール検証は行っていない。

調査出力、ビルド、回帰テスト、検証用ファイル、関連付け比較はリポジトリの `logs/` に保存する。診断用に一時追加した固定パスへの記録と実験コードは最終ソースから削除済み。
