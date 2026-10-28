# Windows標準プロパティ表示の修正（2026-10-28）

## 原因と呼び出し経路

ExplorerPageのListView/DataGrid右クリック → SelectItemForContextMenu → 対象タブのSelectedItems同期 → ShowFileContextMenu → FilesContextMenuWrapper → Custom/OSStandardの分岐。

CustomのBuiltIn.PropertiesはCommand/CommandParameterを使用せず、パス配列を保持するClickで実行していた。単一選択ではActivator.CreateInstance(PropertiesDialog型, firstPath)を呼んでいたが、実際のPropertiesDialogには文字列引数の公開コンストラクターがない。CreateAsync(string)とprivate PropertiesDialog(PropertiesDialogViewModel)のみである。MissingMethodExceptionを握りつぶした結果、Shell APIに到達せず無表示になっていた。

複数選択では別のInvokeVerb経路を使用していたが、owner HWND未指定、InvokeCommandのHRESULT未検査、bool結果の無視があった。呼び出し直後にメニューのSTAを終了する構造も、呼び出しより長く生きるShell UIのホストとして不適切だった。これらの構造上の問題と単一選択の直接原因は区別する。

OSStandardはShellContextMenuServiceがQueryContextMenu/TrackPopupMenuExを使用する。選択コマンドIDからidCmdFirstを引いたオフセットでcanonical verbを取得し、propertiesだけ共通処理へ振り分ける。ThemedShellはOSStandardへフォールバックする。

## 実装

既存VanaraのShellItem、ShellFolder.GetChildrenUIObjects<IContextMenu>、既存StaDispatcherWorkerを再利用する。選択全体をIShellFolder.GetUIObjectOfへ渡し、QueryContextMenu(CMF_OPTIMIZEFORINVOKE)後にcanonical propertiesを1回実行する。CMINVOKECOMMANDINFOEXにはANSI/Unicode双方のverb、CMIC_MASK_UNICODE、有効なowner HWND、SW_SHOWNORMALを設定する。ANSI文字列は呼び出し中SafeResourceIdで保持する。QueryとInvokeのHRESULTはMarshal.ThrowExceptionForHRで検査する。

所有者はWindowInteropHelper.EnsureHandleから取得し、GetUIObjectOfとInvokeCommandへ渡す。独自の強制前面化、画面移動、モーダル待機、Task.Runは追加しない。STAはOLE初期化済みでDispatcher.Runを継続し、プロセス終了まで保持する。COM生成・実行・解放を同じSTAで行う。メニュー閉鎖やInvokeCommandの復帰でSTAを終了しない。対象、親、メニュー、IContextMenuはusing/finallyで解放する。

ShellExecuteEx(properties, SEE_MASK_INVOKEIDLIST)およびSHObjectProperties(SHOP_FILEPATH)は単一対象向け入力のため、今回の選択セット全体を扱う既存基盤の統一には使用しない。新しいP/Invokeや独自プロパティUIは追加していない。

既存の右クリック選択仕様は変更しない。選択外を右クリックすればその項目へ置換、選択内なら複数選択を保持する。対象ペイン/タブの選択配列を実行時にもコピーするため、メニュー閉鎖後の選択変更に依存しない。複数選択は1つの選択セットのIContextMenuで実行し、ファイルごとのループ起動はしない。

同じ親の項目に対応する。異なる親にまたがる検索結果等は、既存GetUIObjectOf基盤の単一親前提に反するため明示的に非対応エラーとする。別親のPIDLを先頭の親の相対PIDLとして渡して誤った対象を表示しない。これはWindows Shell全体の制約ではない。

従来メニューのproperties判定で使うContextMenuLibrary.GetCommandStringは、UnicodeのcchMaxをバイト数で渡していた。これを文字数260へ訂正し、オフセットと文字数を検査する回帰テストを追加した。

例外は対象とHRESULTを既存のアプリログへ記録し、所有者付きで「プロパティを表示できませんでした。」を通知する。OperationCanceledExceptionとHRESULT 0x800704C7は通常キャンセルとして扱う。UI上でFile.Exists/Directory.Existsによる事前アクセスを行わず、内容も開かない。Shell側の通信・情報取得・ハイドレーションの挙動までは制御しない。

## 既存機能と特殊対象

プロパティ以外の開く、切り取り、コピー、貼り付け、名前変更、削除、お気に入り、Shell extensions、サブメニューの実行処理は変更しない。お気に入りは元Clickへ転送する既存構造を使用する。

現行Open WithはIAssocHandlerの候補IDと登録コマンドを扱う別基盤であり、今回の反射コンストラクター失敗と直接の共通原因はない。専用回帰1280項目が成功した。従来の汎用数値InvokeCommandには、CMIC_MASK_UNICODE時にlpVerbWへ数値オフセットを表現できていない点や、HRESULTを無視する箇所が残っており、別途監査候補である。今回の汎用コマンド動作は変更していない。

ごみ箱は既存の専用メニュー（復元/削除）へ先に分岐するため、元パスから別ファイルのプロパティを開く経路を追加していない。仮想Shellフォルダーや検索結果の設計変更は今回行っていない。

## テスト結果

- 追加の専用回帰：246項目成功（その後、文字数/オフセットの2項目をLight/Darkに追加し、全回帰へ含めた）。
- 最終全回帰：450項目成功。実Shellの識別/QueryContextMenuまで実行し、最終Invokeをフックして構造体、STA、所有者、元の負のHRESULT、キャンセルを検査。通常のWPFメニューClickも確認。
- Open With専用回帰：1280項目成功。
- 最終アプリビルド：警告0、エラー0。
- テストビルドにはNuGet脆弱性フィードへ接続できないNU1900警告がある。パッケージやセキュリティ設定は変更していない。

実行コマンド：

```powershell
dotnet run --project Tests/ContextMenuRegression --no-restore -- --properties-only
dotnet run --project Tests/ContextMenuRegression --no-restore
dotnet run --project Tests/ContextMenuRegression --no-build --no-restore -- --open-with-only
dotnet build FastExplorer/FastExplorer.csproj --no-restore -v:q
```

ログはAGENTS.mdに従いリポジトリのlogs/へ保存した。

- properties-regression-20261028-204713-555d01fc.log
- properties-final-regression-20261028-205649-d1dc3406.log
- properties-open-with-regression-20261028-205014-27795b1c.log
- properties-final-build-20261028-210048-bffae9e4.log

## 実GUI検証

computer-useスキルを使用し、通常起動したDebugビルドFastExplorer.exeを実際のマウス/キー操作で確認した。専用の安全なテストファイル/フォルダーを使用した。

- Split左/Side：日本語・空白入りTXTの標準画面で名前、場所、サイズ一致。選択中のファイルから別フォルダーの右クリックに切り替えてFolder Aの標準画面を確認。
- フォルダープロパティ表示中もメイン画面で別項目を選択でき、閉鎖後も操作できた。
- Shift選択したTXT10件を右クリックして選択維持を確認。1画面で「ファイル数10、フォルダー数0」「430バイト」を確認。
- Split右/Side：ショートカット自身の標準画面とショートカットタブ/リンク先を確認。左の選択セットと混同しなかった。
- Single/Side：PNGの標準画面で名前、場所、68バイトを確認。
- Single/Top：従来のWindowsメニューからEXEの標準画面を確認。
- 最終Shell呼び出しでSingle/Topの15項目混在選択を確認。1画面に「ファイル数13、フォルダー数2」「複数の種類」、正しい場所が表示された。
- 最終ビルドのSplit右/Sideでフォルダー2件を選び、従来メニュー経由の1画面で「ファイル数0、フォルダー数2」と正しい場所を確認。
- 各画面が前面に開き、キャンセル/Escapeで閉じられ、別対象を繰り返し開けた。検証後は元のSide/Split設定へ戻した。

| 依頼No. | ケース | 結果 |
|---|---|---|
| 1–4 | TXT/EXE/PNG/フォルダー | 自動・GUI成功 |
| 5 | ショートカット | GUI成功、自身の標準画面 |
| 6–7 | 日本語名/空白 | 自動・GUI成功 |
| 8 | 長いパス | 自動成功、GUI未検証 |
| 9 | ファイル2件 | 自動成功、2件だけのGUI未検証 |
| 10 | ファイル10件 | 自動・GUI成功 |
| 11 | フォルダー2件 | 自動・GUI成功、最終ビルドの従来メニューで0ファイル/2フォルダー |
| 12 | ファイル/フォルダー混在 | 自動・GUI成功、13ファイル/2フォルダー |
| 13–17 | Single/Split左右/Top/Side | GUI成功（全組合せの直積検証ではない） |
| 18 | 検索結果 | GUI未検証、異なる親の明示拒否を自動確認 |
| 19 | 最大化 | 未検証 |
| 20 | 通常サイズ | GUI成功 |
| 21 | 複数モニター | 未検証 |
| 22–24 | OneDriveローカル/オンライン専用/UNC | 未検証 |
| 25 | ドライブ | 未検証 |
| 26 | ごみ箱 | 既存の専用メニュー仕様を維持、プロパティ未対応 |
| 27 | 右クリックから表示 | GUI成功、Custom/従来メニュー |
| 28–30 | 閉鎖/再表示/別対象 | GUI成功 |
| 31 | 表示中のアプリ操作 | GUI成功 |
| 32 | 失敗時処理 | 自動成功、実エラーUIは未検証 |

失敗時の実UI確認のためメニュー表示後にテストファイルを一時リネームしようとしたが、OSのAccess deniedで対象消失を再現できなかった。権限・属性の変更や強制操作は行っていない。欠損ファイル、E_ACCESSDENIED、通常キャンセルは自動テストで確認済み。

## 残る制約と調査履歴

OneDriveのローカル保存済み/オンライン専用/同期中/フォルダー、UNCのファイル/フォルダー/アクセス拒否/接続不可は実環境未検証。ドライブ、仮想Shell項目、検索画面、最大化、複数モニターの確認も残る。オンライン専用ファイルを実際に触っていないため、不要なダウンロードが発生しないとの実証は行っていない。

試作のCMF_NORMALで連続QueryContextMenuを行うテスト中、0xc0000374（ネイティブヒープ破損）がWindowsイベントログ上2回発生した。内部スタック/原因までは特定できていない。正規verb実行向けのCMF_OPTIMIZEFORINVOKEへ変更した最終版では、専用回帰、全回帰2回、通常起動GUIで再現していない。第三者Shell拡張を別プロセスへ隔離する大規模変更はしておらず、「全環境検証済み」とは扱わない。

## 参照した一次資料

- [InvokeCommandとHRESULT](https://learn.microsoft.com/en-us/windows/win32/api/shobjidl_core/nf-shobjidl_core-icontextmenu-invokecommand)
- [所有者HWNDとUnicode](https://learn.microsoft.com/en-us/windows/win32/api/shobjidl_core/ns-shobjidl_core-cminvokecommandinfoex)
- [QueryContextMenuと最適化フラグ](https://learn.microsoft.com/en-us/windows/win32/api/shobjidl_core/nf-shobjidl_core-icontextmenu-querycontextmenu)
- [ShellExecuteExの選択ハンドラー指定](https://learn.microsoft.com/en-us/windows/win32/api/shellapi/ns-shellapi-shellexecuteinfow)
- [SHObjectProperties](https://learn.microsoft.com/en-us/windows/win32/api/shlobj_core/nf-shlobj_core-shobjectproperties)
- [選択配列と単一親の制約](https://learn.microsoft.com/en-us/windows/win32/api/shobjidl_core/nf-shobjidl_core-ishellitemarray-bindtohandler)