# 「プログラムから開く」改善報告

## 1. 元の実装と原因

`FilesContextMenuWrapper.GetAssociatedPrograms` は、HKCU `FileExts/<拡張子>/OpenWithList` のMRU、HKCR `Applications/<exe>/shell/open/command`、HKCR `<拡張子>/OpenWithProgids`、HKCRの既定ProgIDを独自に読み、実行ファイルが存在する候補だけを取得していた。

関連付けの全体をShellへ問い合わせず、単純なコマンド文字列の解析に依存していたため、ユーザーのProgID登録やMSIX・委譲された起動方式などを十分に扱えない。また、実行ファイルパスによる重複排除で、同一exeの別ハンドラーも消していた。このPCの.txtではLibreOfficeの2候補が1候補になっていた。

表示名はアプリの表示名ではなく、まず実行ファイルの `IShellItem.GetDisplayName(NORMALDISPLAY)` を採用していた。そのため `Code.exe` 等が表示され、後段のFileDescriptionへ進まない。候補アイコンもなく、クリック時はexeにファイル名を付けてProcess.Startしていた。

## 2. 採用したAPIとSDKの確認

既存依存のVanara 5.0.7を利用し、[SHAssocEnumHandlers](https://learn.microsoft.com/en-us/windows/win32/api/shobjidl_core/nf-shobjidl_core-shassocenumhandlers) と `IEnumAssocHandlers.Next` で取得する。Windows SDK 10.0.26100.0の `shobjidl_core.h` で引数・COMのメソッド順・NONE=0／RECOMMENDED=1を照合した。独自のIAssocHandler定義は追加していない。

実装はNONEで一度取得し、`IsRecommended` がS_OKの候補を先に表示する。推奨外は「その他のプログラム」サブメニューへ配置する。同順位はShellの列挙順を維持する。候補・推奨状態はメニューを開くたびに取得し、古い関連付け情報を固定しない。

## 3. このPCでの拡張子別比較

Windows標準欄はユーザーが実際に確認した候補。旧実装は置き換え前に実行して保存した結果。Shell欄は2026-10-15に同じPCで実測した。順序ではなく候補集合を比較する。

| 拡張子 | Windows標準（ユーザー確認） | 旧Fast Explorer | Shellの推奨候補（実測順） | NONE／RECOMMENDED件数 |
| --- | --- | --- | --- | --- |
| .txt | Cursor、EmEditor、LibreOffice×2、The calibre e-book viewer、The main calibre program、メモ帳 | EmEditor.exe、Notepad.exe、calibre.exe、ebook-viewer.exe、Cursor.exe、soffice.exe | EmEditor、メモ帳、LibreOffice、The main calibre program、The calibre e-book viewer、Cursor、LibreOffice | 24／7 |
| .md | Cursor、The calibre e-book viewer、The main calibre program、Visual Studio Code | Code.exe、calibre.exe、ebook-viewer.exe、Cursor.exe | Visual Studio Code、The main calibre program、The calibre e-book viewer、Cursor | 21／4 |
| .csv | Cursor、Excel、LibreOffice | EXCEL.EXE、Cursor.exe、soffice.exe | Excel、LibreOffice、Cursor | 22／3 |

推奨候補の集合は3拡張子ともユーザーのWindows標準の観測と一致した。NONEではそれぞれ17／17／19件の推奨外候補も取得でき、Windows標準の短いメニューより多い。この追加分は別サブメニューに置く。詳細なGetName、UIName、アイコン場所、推奨状態、アイコン復号結果・画素ハッシュは [実測JSON](open-with-comparison.json) に保存した。

EmEditorは.txtのみで取得され、.md/.csvには取得されなかった。サクラエディタは3拡張子の実測候補にない。登録されていない候補を追加する処理はない。NONEで取得した候補の起動可否は一律に保証しない。

| 確認項目 | 実測結果 |
| --- | --- |
| 推奨候補の表示名 | 全14エントリーでWindowsのアプリ表示名を取得 |
| 推奨候補のアイコン | 全14エントリーでShellイメージリストから復号成功。LibreOffice×2は同じアイコン |
| MSIXのメモ帳 | 日本語UINameと `@{...ms-resource...}` のアイコン場所を取得・復号 |
| 実際の外部アプリ起動・ファイル内容表示 | 未検証。回帰テストはShellデータ作成と選択したハンドラーへの受け渡しを確認し、外部起動部分を差し替える |

## 4. 表示名・アイコン・重複

[GetUIName](https://learn.microsoft.com/en-us/windows/win32/api/shobjidl_core/nf-shobjidl_core-iassochandler-getuiname) を優先し、取得できない場合のみGetNameのファイル名を使う。アプリ名の変換表はない。

`GetIconLocation` の場所とインデックスを `Shell_GetCachedImageIndex` に渡し、既存の `ShellImageList` と `AsyncIconCache` で16pxのアイコンを取得する。UIへの反映・容量制限・背景STAでの復号は既存キャッシュを再利用する。取得不能時は既存の代替画像になる。

同じIUnknownのCOM同一性だけを列挙中の重複として除外する。名前・表示名・exeパスが同じでも別ハンドラーなら別項目とする。取得経路はNONEの1本だけなので、RECOMMENDEDとの二重追加もない。クリックはそのメニューで保持したハンドラーIDを使い、再列挙や名前検索で別候補へ置き換えない。

## 5. 起動とアプリ選択画面

単一ファイルを `ShellItemArray` の選択データ（IDataObject）に変換し、[IAssocHandler.Invoke](https://learn.microsoft.com/en-us/windows/win32/api/shobjidl_core/nf-shobjidl_core-iassochandler-invoke) に渡す。exeのコマンドラインを組み立てない。候補・選択データ・Invoke・解放は同じ背景STAで扱う。日本語・空白を含むパスのCF_HDROP表現を実際に読み戻して検証した。

当初の検証で、単一 `ShellItem.DataObject` の取得が「BHID value cannot retrieve requested type」で失敗した。単一IShellItemへのBindToHandlerではなく、選択を表すIShellItemArrayからデータを取得する方法へ修正済み。

起動の失敗は既存 `OpenWithProgramError` と中央表示・テーマ適用済みのMessageBoxで通知する。取得失敗はメニュー内に失敗表示を残し、「別のプログラムを選択...」は引き続き利用できる。

「別のプログラムを選択...」は [SHOpenWithDialog](https://learn.microsoft.com/en-us/windows/win32/api/shlobj_core/nf-shlobj_core-shopenwithdialog) に所有WindowのHWNDとOAIF_EXECを渡す。登録を要求するフラグやMakeDefaultは使わない。Windows 10以降のこのAPIは既定アプリを変更しない。キャンセルHRESULTはエラー扱いしない。

## 6. メニュー表示速度・キャンセル・COM

右クリックメニューの構築では関連付けを取得せず、サブメニューを開いてから遅延取得する。既存 `StaDispatcherWorker` を利用する専用STAで直列実行し、UIスレッドをブロックしない。閉じたメニューはキャンセルし、完了済みでも古い要求の結果は表示しない。再度開くと新しいセッションを取得する。

列挙器は列挙終了時に、ハンドラーはメニュー終了時に同じSTAで解放する。WPFがClick通知前にPopupを閉じる場合も、現在の入力処理が終わるまで解放予約を遅らせ、Invokeを先に送る。アイコンのSTAにはCOMオブジェクトを渡さず、文字列とインデックスだけを渡す。

候補取得には実測で214～1088msかかった（初回JIT等を含む）。WPFメニュー構築のみは最終検証実行で初回121ms、以降0～1ms。候補取得中も選択画面の項目は使える。ネイティブAPIの1呼び出し自体を途中中断する機能はなく、キャンセルは呼び出し間とUI反映時に判定する。取得済みアイコンの背景復号は共有キャッシュのため継続する。

## 7. 既存機能との関係

単一ファイルにだけ表示する従来の条件を維持する。複数選択・フォルダー・背景メニューへアプリ起動項目を追加していない。「開く」、Shell拡張の取得・実行、Single／Splitの選択処理には変更を加えていない。「EmEditorで編集」等の独立したShell操作から候補を追加しない。

既存のテーマ用ブラシとWPF-UIのImageIconを利用する。追加した3文言は既存RESW方式でja-JP、en-US、de-DE、es-ES、fr-FR、hi-IN、ko-KR、zh-Hansの8言語に翻訳した。WPF-UI本体は変更していない。

## 8. 変更ファイル

- `FastExplorer/Services/OpenWithService.cs`：関連付けのセッション、アイコン、Invoke、選択画面。
- `FastExplorer/ShellContextMenu/FilesContextMenuWrapper.cs`：遅延サブメニュー、キャンセル、起動エラー。使われなくなった旧候補取得・名前解析・独自IShellItem定義を削除。
- `FastExplorer/Strings/{ja-JP,en-US,de-DE,es-ES,fr-FR,hi-IN,ko-KR,zh-Hans}/Resources.resw`：追加文言。
- `Tests/ContextMenuRegression/Program.cs`：検証モードの入口。
- `Tests/ContextMenuRegression/OpenWithMenuRegression.cs`：実際の候補、同名ハンドラー、WPFのクリック・終了、キャンセル、テーマ、選択データの検証。
- `Tests/ContextMenuRegression/OpenWithProbe.cs`：NONE／RECOMMENDEDとアイコンの実機調査。
- `Tests/ContextMenuRegression/README.md`：検証方法と対象範囲。
- `docs/open-with-comparison.json`：旧実装とShellの比較スナップショット。
- 本報告書。

## 9. 回帰テストと未検証項目

テストは実ユーザー設定を使わず、専用一時領域にファイルを作成する。実アプリの起動部分のみテスト用に差し替え、実際のCOMハンドラーの同一性、STA、ShellのIDataObject、WPFのクリック経路を確認する。クリップボードや既定アプリは変更しない。

- 新規Open With回帰 `--open-with-only`：646項目成功。全候補のハンドラーID、Shell選択データ、STA、および実際のWPFクリック経路を含む。
- 既存ContextMenuRegression `--tag-create-only`：80項目成功。ファイル・フォルダー・複数選択・背景・Light／Darkを含む。
- 既存FailureRecoveryRegression：10監査・70項目成功。8言語の既存エラー書式も含む。
- アプリと関連テストのビルド成功。ContextMenuRegressionには、NuGet監査情報をネットワークから取得できないNU1900警告が1件ある。コードのコンパイルエラーはない。
- 8言語のRESWをXMLとして読み、追加3キーがそれぞれ1件だけ存在することを確認。`git diff --check` 成功。
- 既存ContextMenuRegression全体には、以前の実行で独立したお気に入り色選択テストの「Picker UI did not settle」があるため、今回の全体成功とはしていない。

未検証：各実アプリ（Win32／MSIX）での実際の文書表示、Windows標準選択画面の対話・キャンセル、UNC実共有、削除されたアプリ登録からの起動、Split画面での実操作、実Shell拡張を含む右クリック操作、各言語の目視表示。サクラエディタの登録済み環境はこのPCでは確認できない。推奨外候補には汎用登録アプリも含まれ、選択ファイルを実際に扱えるかはアプリ次第。Windows標準メニューの順序・追加候補・OS更新による差異は残る。
