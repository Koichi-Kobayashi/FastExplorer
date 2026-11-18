# 圧縮ファイルの展開メニュー

## Files のソース調査

参照先: `%USERPROFILE%\source\repos\Files`。以下はローカルソースから確認した仕様で、Files の実機操作による検証ではありません。

| 調査箇所 | 内容 |
| --- | --- |
| `src/Files.App/Data/Factories/ContentPageContextFlyoutFactory.cs` | `Extract` 親メニューに4コマンドを順番に追加。圧縮オプションの設定が有効かつ `CanDecompress` が真のとき表示。検索画面にも表示する指定。 |
| `src/Files.App/Services/Storage/StorageArchiveService.cs` | 選択が空でなく、全項目がアーカイブ、または全項目が対応拡張子のファイルなら展開可能。SevenZip エンジン、文字コード指定時には SharpZipLib を使用。 |
| `src/Files.App/Actions/Content/Archives/Decompress/DecompressArchive.cs` | 「ファイルを展開」/ Ctrl+E。単一選択のみ。保存先、暗号化時のパスワード、必要時の文字コード、完了後に開く設定をダイアログで指定。既定の保存先は拡張子を1つ除いた名前。 |
| `src/Files.App/ViewModels/Dialogs/DecompressArchiveDialogViewModel.cs` | 参照ボタンで選んだ既存フォルダーは再利用。既定値・手入力の場合は `DestinationFolder` が未設定で、新規フォルダーを生成。保存先履歴も使用する。 |
| `src/Files.App/Actions/Content/Archives/Decompress/BaseDecompressArchiveAction.cs` | 「ここに展開 (スマート)」/ Ctrl+Shift+E と「ここに展開」の共通処理。選択したアーカイブを順に処理。暗号化時だけパスワードダイアログを表示。 |
| `src/Files.App/Actions/Content/Archives/Decompress/DecompressArchiveToChildFolderAction.cs` | 常に圧縮ファイル名の新しいフォルダーを作成。複数選択時は `* へ展開`。 |
| `src/Files.App/Utils/Storage/StorageItems/SystemStorageFolder.cs` | 新規フォルダー作成を Windows Storage API に渡す。 |
| `src/Files.App/Strings/ja-JP/Resources.resw` | 最終表示名・動的なフォルダー名ラベルの翻訳。 |

最終メニュー（Files の日本語リソースに合わせた表示）:

```text
展開 ▶
  ファイルを展開          Ctrl+E
  ここに展開 (スマート)   Ctrl+Shift+E
  ここに展開
  Sample へ展開
```

- スマート展開は、各エントリー名を最初の `/` または `\` で区切り、その最初の要素が2種類以上あるときだけラッパーフォルダーを作る。ファイルの総数では判定しない。明示的な空ディレクトリーも判定対象。単一ファイル・単一ルートフォルダー・空アーカイブは直接展開。
- 名前付き展開とスマート展開のラッパーフォルダー、および保存先ダイアログの新規フォルダーは `CreationCollisionOption.GenerateUniqueName` を使用する。同名ファイル・同名フォルダーにはマージせず、`Sample (2)` のような一意名を作る。
- 「ここに展開」とスマート展開の直接展開では、保存先フォルダーをそのまま使用する。Files の SevenZip 経路は `ExtractArchiveAsync` を呼び、上位処理に競合確認ハンドラーの登録はない。SharpZipLib 経路は `File.Create` で既存ファイルを上書きする。異種のファイル・フォルダー衝突やその他の I/O エラーは失敗になる。Fast Explorer では依頼に従って既存の上書き確認と安全性検証を維持する。
- 即時展開の各アクションには、一覧の明示的な再読込・選択変更・自動フォルダー移動はない。通常の一覧更新に委ねる実装。「ファイルを展開」のみ、チェックされた場合に保存先へ移動する。
- Files はステータスセンターに進捗カードを出し、完了時に成功・失敗・キャンセルのカードに置き換える。例外はログにも記録する。完了メッセージボックスは使用しない。

## Fast Explorer の変更

このチェックアウトの組み込み展開UIは ZIP の「ここに展開」だけで、展開用ショートカット、パスワード入力、進捗・キャンセルの接続は未実装だった。既存の ZIP/SharpCompress エンジンと、CRC検証・パストラバーサル拒否・再解析ポイント拒否・ステージング・公開前の変更検証を再利用した。

| ファイル | 変更 |
| --- | --- |
| `FastExplorer/ShellContextMenu/FilesContextMenuWrapper.cs` | 単独項目をサブメニュー生成へ置換。成功ダイアログを削除。共通展開エンジンに進捗とキャンセルを追加。既存テストが利用するエントリーポイントは維持。 |
| `FastExplorer/ShellContextMenu/FilesContextMenuWrapper.Extraction.cs` | メニュー生成、4モードの共通実行、保存先・パスワード入力、進捗、上書き確認、エラー通知、生成フォルダーの記録。新規保存先を原子的に作成し、衝突時は一意名で再試行。 |
| `FastExplorer/Views/Pages/ExplorerPage.Extraction.cs` | Ctrl+E / Ctrl+Shift+E と共通処理の接続。文字入力中・名前変更中は動作させない。 |
| `FastExplorer/Views/Pages/ExplorerPage.xaml.cs` | ウィンドウの既存キー処理へ接続。 |
| `FastExplorer/Helpers/FileListDialogFocus.cs` | 可視の詳細表示・アイコン表示で、新規フォルダーを選択・スクロール・フォーカス。 |
| `FastExplorer/Strings/*/Resources.resw`（8言語） | 翻訳を追加。追加キーは更新履歴開始コメントより上に配置。 |
| `FastExplorer/AssemblyInfo.cs` | 専用回帰テストへの内部API公開。 |
| `Tests/ArchiveExtractionRegression/*` | 展開・衝突・中断・暗号化・UI・更新後の選択・ショートカットの回帰テスト。 |

### 更新と選択

展開前後の差とアーカイブ内のルート項目から、実際に新規生成したフォルダーを記録する。既存フォルダーは選択対象にしない。直接展開でファイルだけ作った場合も選択対象はない。スマート展開でアーカイブ内の単一ルートフォルダーを直接作る場合は、その新規フォルダーも対象に含む。

`FileOperationChanges.BeginBatch` で展開中の断片的な一覧反映を抑え、終了後に操作結果を通知する。既存の `AfterPasteRowsPublished` を再利用し、非同期の行反映と並べ替えが終わってから Dispatcher の ContextIdle で選択する。古いソート復元を無効にし、以後の更新には既存の選択保持処理を適用する。操作中に別の場所へ移動した場合はパスのリビジョンを検査して選択を中止する。画面に出ていないタブを強制的に開くこともない。

成功とキャンセルのメッセージボックスは表示しない。失敗は例外内容を含む既存方式のエラーダイアログで通知する。キャンセルはストリーム読み取り中にも確認し、公開開始前ならステージングを削除する。データ保全のため、ファイルの公開段階に入った後は公開を完了させる。

### Files と異なる点

- エンジンと対応形式は、このチェックアウトの既存 ZIP/SharpCompress の範囲を維持。Files の SevenZip、文字コード選択、展開先履歴、仮想アーカイブ内からの展開は移植しない。
- UIは既存の WPF メニュー、テーマ、進捗ウィンドウを使用する。Files の WinUI やステータスセンターには置き換えない。
- 完了後の通知なし・新規フォルダー選択・自動で開かない動作は、今回の依頼を優先する。
- 複数選択では全項目が対応 ZIP の場合に表示し、保存先指定コマンドだけ無効にする。他3項目は各アーカイブを順に展開する。これは Files の各コマンドの有効条件に合わせたもの。
- 既存の上書き確認・不正パス拒否・CRC検証・一時領域への展開後の公開を維持し、Files の直接書き込みには合わせない。

## 検証

実行手順・検証対象は `Tests/ArchiveExtractionRegression/README.md` を参照。実行ログはすべてリポジトリ直下の `logs/` に保存する。アプリ本体のエラーログ保存先は変更していない。

検証結果: アプリ・専用テストのビルドは警告0・エラー0。専用回帰テスト68項目、既存 FileOperationsRegression 2,221項目が成功。既存テストは検証用ジャンクション作成のためサンドボックス外で実行した。ショートカットは自動テストに加えて隔離GUIホストの実キー入力で検証。修正前に右クリックメニュー内の Ctrl+E が届かないことを再現し、修正後はメニュー／サブメニューを開いた状態で Ctrl+E の保存先ダイアログと Ctrl+Shift+E の展開・新規フォルダー選択を確認した。ショートカット文字の色とサイズも実画面およびライト・ダーク両テーマの自動テストで確認。実入力記録は logs/gui-e2e/1e7be6ae-3ac1-4083-93a9-817a22f8a51b/ に保存。

右クリックメニューは別の Popup キールートを持つため、ContextMenu 側にも共通展開処理へのキー受付を接続。通常画面はページとホストの両経路から受付し、IME処理済みキーの元のキーも判定する。InputGesture の表示だけを項目の Foreground / FontSize にバインドし、無効テキスト用の色と11px固定を解除した。

展開サブメニューの Popup 直下を独立した Grid.IsSharedSizeScope に設定し、親メニューの Shortcut 列との幅共有を解除した。長い圧縮ファイル名でも、初回表示・再表示で親メニューの幅が変わらないことを Light / Dark 両方で確認している。
