# ZIP・7z 作成と 7-Zip ネイティブ DLL

## 採用方式

| 方式 | 検討結果 |
| --- | --- |
| 公式 7z.dll | 採用。公式の x64、x86、ARM64 配布物から取得できる。ZIP ハンドラーに出力ストリームとファイル単位のコールバックを渡し、エラー、キャンセル、暗号化を同一プロセスで制御できる。アプリ側で Windows ABI の保守と回帰試験が必要。 |
| 7za.dll | 公式系の絞り込み構成で、ZIP に使う場合でも同系統の ABI を扱う。採用する場合は Extra 配布物の構成と全対象 CPU の入手経路を版ごとに確認する必要がある。 |
| SharpSevenZip | LGPL 系の C# ラッパー。呼び出しコードを減らせるが 7-Zip DLL の同梱は別途必要で、ストリームの寿命、並列 ZIP の進捗と中断、依存関係を検証する必要がある。同じ DLL を使うためラッパーそのものの速度優位は仮定しなかった。 |
| C++ の薄い DLL | C++ の RAII で COM 風インターフェースを隠せる。CPU ごとの追加ビルド、配布 DLL、.NET との境界が増える。 |
| System.IO.Compression / 7z.exe | 旧実装と比較する基準。ZipArchive の ZIP 作成には AES-256 がない。インストール済み 7z.exe は実行環境に依存する。 |

実装は 26.06 の ZIP ハンドラーを `CreateObject` から取得する。Windows の COM 登録は不要。C# の ABI 宣言は公開ヘッダーを参照して新規に実装した。7-Zip 由来の実装コードは移植していない。IStream の seek を実装し、入力と出力に 64 ビットの位置を使う。7-Zip のハンドラーが ZIP64 を生成する。UTF-8 ファイル名と Deflate を指定し、無圧縮選択時は Store を使う。AES-256 のパスワードはメモリ上で BSTR として渡し、ネイティブ側が解放する。

標準レベルは `x=3`、スレッド自動設定は論理 CPU 数と 4 の小さい方。7-Zip の ZIP 処理は複数ファイルを並列化する。単一ファイルの Deflate はこの設定で並列化されない。測定ではレベル 3 がレベル 5 と比べ、10,000 件で同じサイズの ZIP を 2.27 秒から 1.85 秒に短縮した。単一のテキストでは 4.86 秒から 0.68 秒に短縮し、アーカイブも 1.3% 小さかった。1,000 件の暗号化では、最終設定の DLL は 1 スレッドで 1.14 秒、4 スレッドで 0.37 秒だった。標準値は多数ファイルでの速度と並列処理のメモリ使用量を考慮して 4 スレッドを上限とした。

参照した版付きソースは [Client7z](https://github.com/ip7z/7zip/tree/26.06/CPP/7zip/UI/Client7z)、[IArchive.h](https://github.com/ip7z/7zip/blob/26.06/CPP/7zip/Archive/IArchive.h)、[IProgress.h](https://github.com/ip7z/7zip/blob/26.06/CPP/7zip/IProgress.h)、[IPassword.h](https://github.com/ip7z/7zip/blob/26.06/CPP/7zip/IPassword.h)、[IStream.h](https://github.com/ip7z/7zip/blob/26.06/CPP/7zip/IStream.h)、[ZipUpdate.cpp](https://github.com/ip7z/7zip/blob/26.06/CPP/7zip/Archive/Zip/ZipUpdate.cpp)。ラッパーと配布の比較資料は [SharpSevenZip](https://github.com/JeremyAnsel/SharpSevenZip) と [公式配布一覧](https://www.7-zip.org/download.html)。

## 進捗と出力の確定

- ZIP の `IProgress.SetTotal` と `SetCompleted` はローカル／中央ヘッダーの作業量を含む。フォルダーだけの場合の進捗率とキャンセル確認に使う。最大 99% に丸め、出力の確定後に 100% にする。
- `ICompressProgressInfo.SetRatioInfo` の入力／出力サイズはコーダーと進捗ミキサーの集計値。実装では `IArchiveUpdateCallback.GetStream` で提供した入力ストリームの `Read` 実績を使い、圧縮方式の選び直しなどで同じ先頭部分を読み直した場合は重複分を足さない。ZIP 出力サイズは進捗に使わない。[ICoder.h](https://github.com/ip7z/7zip/blob/26.06/CPP/7zip/ICoder.h)
- ZIP の並列処理では `SetOperationResult` が圧縮前にも呼ばれる。エラー判定に使い、ファイル数は入力ストリームの最終 `Release` で全バイト読み取り済みのものを数える。アクティブな入力が一つのときはその名前を表示し、複数のときは件数を表示する。
- 列挙、圧縮、フラッシュ、確定はワーカースレッドで実行する。UI は 150 ms ごとにスナップショットを読む。速度は指数平滑化し、グラフは 60 点の固定長バッファを 300 ms ごとに更新する。残り時間は入力の残りから算出する。列挙・中央ディレクトリー確定・確定先への移動時間は含まない。
- パスワードの有無で同じ ZIP 経路を使う。進捗画面はモデルレスで、完了すると自動で閉じる。ファイル一覧に変更を通知し、元のフォルダーの一覧が表示されていればアーカイブを選択する。フォーカスは維持する。
- キャンセルはネイティブの進捗・ストリームコールバックで `E_ABORT` として返す。元データのファイルハンドルは参照カウントに従って閉じる。ワーカーの終了を待って一時ファイルを削除する。OS の I/O 待ちやフラッシュ中はコールバックへ制御が戻るまで待つ。
- 出力先と同じフォルダーで GUID 付き一時ファイルを `CreateNew` で確保する。アーカイブを閉じてフラッシュした後、既存ファイルを上書きせず移動する。既存名には番号を付ける。列挙時にリパースポイントと作成用一時ファイルを除外し、ファイルを開いた時点で記録したサイズと更新日時を検証する。異なる時刻に開く複数ファイル全体を単一時点のスナップショットとしては扱わない。
- 7z の作成も同梱 DLL の 7z ハンドラーを使う。ZIP と同じ入力ストリーム集計とキャンセルを利用する。7z の空ファイルは入力ストリームを開かずに記録される場合があり、ネイティブ処理の成功後に件数を確定する。標準の自動スレッド・暗号化なしでは、従来の非ソリッド LZMA の辞書・単語サイズを引き継ぐ。スレッド指定や暗号化では LZMA2 を使い、パスワード指定時はヘッダーも暗号化する。両形式ともリパースポイントを列挙から除外する。[7zHandlerOut.cpp](https://github.com/ip7z/7zip/blob/26.06/CPP/7zip/Archive/7z/7zHandlerOut.cpp)

## 同梱と更新

[取得元・ハッシュ](../FastExplorer/ThirdParty/7-Zip/SOURCE.txt) に公式配布物、同梱 DLL、ソースの各 SHA-256 を記録した。Debug、Release、Publish は同じ MSBuild 項目を使う。RID を優先し、RID がないビルドでは PlatformTarget／Platform または SDK のアーキテクチャに対応する DLL を一つ選ぶ。MSIX のデスクトップブリッジはその publish 出力をアプリのフォルダーに置く。ローダーはアプリディレクトリから絶対パスを確定し、依存 DLL の検索場所を DLL 自身のディレクトリと System32 に絞る。ユーザーの作業フォルダー、PATH、インストール済み 7-Zip の探索は ZIP 作成に使わない。

版を更新するときは公式リリースの配布物ハッシュを確認し、各 DLL とライセンス文書、対応するソースを入れ替える。プロジェクトのソースアーカイブ名と `SOURCE.txt` も更新する。

| 変更箇所 | 内容 |
| --- | --- |
| [ArchiveCreation.cs](../FastExplorer/Services/ArchiveCreation.cs)、[SevenZipWriterNative.cs](../FastExplorer/Services/SevenZipWriterNative.cs)、[ArchiveCompressionProgress.cs](../FastExplorer/Services/ArchiveCompressionProgress.cs) | ZIP 作成、Windows ABI、入力の集計、キャンセル、出力確定 |
| [CreateArchiveDialog.cs](../FastExplorer/Views/Windows/CreateArchiveDialog.cs)、[ArchiveProgressDialog.cs](../FastExplorer/Views/Windows/ArchiveProgressDialog.cs)、`Strings/*/Resources.resw` | 設定、進捗表示、8 言語の表示文字列 |
| [FilesContextMenuWrapper.Compression.cs](../FastExplorer/ShellContextMenu/FilesContextMenuWrapper.Compression.cs)、[FileListDialogFocus.cs](../FastExplorer/Helpers/FileListDialogFocus.cs) | コンテキストメニュー、完了後の一覧更新と選択 |
| [FastExplorer.csproj](../FastExplorer/FastExplorer.csproj)、`.gitignore`、`FastExplorer/ThirdParty/7-Zip/`、[THIRD-PARTY-NOTICES.md](../THIRD-PARTY-NOTICES.md) | CPU 別 DLL、ソース、ライセンスの同梱 |
| [ArchiveCompressionRegression](../Tests/ArchiveCompressionRegression)、`AssemblyInfo.cs` | 動作確認、速度とリソース使用量の計測 |

### Store 配布とライセンス

同梱したライセンスの内訳は LGPL 2.1 以降、unRAR 制限付き LGPL、BSD 2-Clause、BSD 3-Clause。公式の通知・LGPL 全文・対応する公式ソースのアーカイブを DLL と一緒に配布する。[サードパーティー通知](../THIRD-PARTY-NOTICES.md) と [7-Zip FAQ](https://www.7-zip.org/faq.html)

Store 署名付き MSIX のインストールディレクトリは読み取り専用で、DLL の上書きは署名整合性を損なう。Store の配布物だけで利用者が差し替えられるとは扱わない。公開時は同じ版の実行可能なパッケージ外 Publish 一式（プライベートな署名鍵やユーザー設定を除く）と、対応する Fast Explorer のソース／ビルド情報を継続入手できる場所に公開し、Store 利用者にその場所を案内する。そこで利用者が互換 DLL に交換できることと、配布条件が LGPL 6 節のライブラリ改変・デバッグの許容と整合することをリリース前に確認する。この作業の範囲では Store 署名・認証試験や配布条件の個別確認を行っていない。[LGPL 2.1 §4、§6](https://www.gnu.org/licenses/old-licenses/lgpl-2.1.en.html) · [Microsoft の MSIX デスクトップアプリ動作](https://learn.microsoft.com/en-us/windows/msix/desktop/desktop-to-uwp-behind-the-scenes) · [MSIX 署名](https://learn.microsoft.com/windows/msix/package/signing-package-overview)

## 再現手順

テスト用ジャンクションを作るため、ジャンクション作成が許可されている Windows セッションで実行する。引数には未作成のフォルダーを指定する。検証用の入力・ZIP・ログは `logs/` に置く。

```powershell
./scripts/Invoke-LoggedCommand.ps1 -Name zip-regression -Command @('dotnet','run','-c','Release','--project','Tests/ArchiveCompressionRegression','--','logs/zip-regression-new')
./scripts/Invoke-LoggedCommand.ps1 -Name zip-benchmark -Command @('dotnet','run','-c','Release','--project','Tests/ArchiveCompressionRegression','--','logs/zip-benchmark-new','--benchmark')
./scripts/Invoke-LoggedCommand.ps1 -Name zip-ui -Command @('dotnet','run','-c','Release','--project','Tests/ArchiveCompressionRegression','--','logs/zip-ui-new','--ui')
./scripts/Invoke-LoggedCommand.ps1 -Name 7z-ui -Command @('dotnet','run','-c','Release','--project','Tests/ArchiveCompressionRegression','--','logs/7z-ui-new','--ui-7z')
```

性能比較は固定内容の 2 KiB ファイルを多階層に 1,000／10,000／100,000 件、単一テキスト、事前圧縮済みの単一ファイルで実施する。7-Zip は Deflate のレベル 3 を使用し、10,000 件と単一テキストでレベル 5 も計測する。ZipArchive は Optimal で、レベルは実装間で厳密に等価ではない。事前列挙した項目を .NET と DLL に共通で渡し、CLI はコマンド内で列挙する。CLI の暗号化測定には固定のテスト用パスワードを標準入力で渡す。ZipArchive は AES-256 がないため対象外。CPU 使用率は 1 コアを 100% としたプロセスの CPU 時間、メモリはサンプリングしたピークワーキングセット、GC は測定区間の .NET の割り当て量。CLI の GC 割り当ては対象外。単発計測で、ディスクキャッシュや OS のバックグラウンド負荷は統制していない。

## 計測結果

Windows 11 x64、論理 16 CPU。7-Zip DLL 26.06 とインストール済み CLI 24.09 は Deflate レベル 3、4 スレッドを指定した。表の単位は秒。

| 入力 | ZipArchive | 7z.exe | 7z.dll | 7z.exe AES | 7z.dll AES |
| --- | ---: | ---: | ---: | ---: | ---: |
| 1,000 件 | 0.36 | 0.34 | 0.34 | 0.52 | 0.37 |
| 10,000 件 | 3.06 | 1.62 | 1.62 | 2.90 | 2.77 |
| 100,000 件 | 36.84 | 16.48 | 17.81 | 29.25 | 28.28 |
| 単一テキスト 121 MiB | 0.77 | 0.90 | 0.67 | 0.78 | 0.68 |
| 圧縮済み ZIP 64 MiB | 3.73 | 7.47 | 4.06 | 4.92 | 5.35 |

100,000 件の非暗号化では、DLL は ZipArchive の 5.3 MiB/s に対して 11.0 MiB/s。出力は 68.7 MiB から 74.5 MiB に増加した。入力に対する出力の比率は 35.2% と 38.1%。GC 割り当ては 105.5 MiB から 30.7 MiB に減り、ホスト全体のピークワーキングセットは 130.2 MiB から 210.0 MiB に増加した。CPU は ZipArchive 131%、DLL 196%、CLI 170%。CLI のメモリは子プロセスのみを計測している。圧縮済み ZIP の非暗号化では ZipArchive の方が速かった。

10,000 件で進捗カウンターを集計した場合は 1.62 秒、省いた場合は 1.51 秒だった。単一テキストでは両方とも約 0.67 秒。1 回ずつ比較したため、差にはキャッシュや実行順序の影響が含まれる。

全体の時間・速度・出力サイズ・CPU・メモリ・GC の計測値は、作業フォルダー内の [CSV](../logs/zip-compression-benchmark.csv) に保存した。

## 動作確認と残る確認

- Windows x64 で通常 ZIP と AES-256 を作成した。混在選択、同名回避、空ファイル・空フォルダー、長い日本語・Unicode パス、単一／複数フォルダー、ジャンクション除外、分割、入力ロック後の再試行を回帰テストで確認した。Windows 標準の圧縮フォルダーでも通常 ZIP を展開し、ハッシュを照合した。7-Zip 24.09 は正しいパスワードを受け入れ、誤ったパスワードを拒否した。
- 7z の単一スレッド・並列圧縮で進捗とジャンクション除外を確認した。日本語パスワード、辞書・単語サイズ、分割を組み合わせた 7z を作成し、結合・展開後のハッシュが元のファイルと一致した。
- 上限を超える 4 GiB ＋ 1,234 バイトの入力を ZIP64 で圧縮し、展開した全バイトを検証した。ネイティブの読み取りが始まった後のキャンセルは 4.5 ms で戻った。途中 ZIP の削除、入力ファイルの排他再オープン、I/O エラー後の 10 回の再実行を確認した。
- WPF の 25 ms DispatcherTimer による 64 MiB 入力のウォームアップ後計測では、進捗グラフありの処理時間が 3.25 秒／3.15 秒、画面なしが 3.26 秒／3.06 秒。進捗ありのタイマーの最大遅延は 70.6 ms。自動で閉じることとウィンドウを閉じた場合のキャンセルも確認した。DPI 切り替えや支援技術での一連の操作、長時間のメモリリーク計測は未実施。
- 既存の ArchiveExtractionRegression は実行用 DLL の版をアプリに合わせて実施した。既存解凍およびアーカイブ作成の検証を通過した後、GUI 部の `Compression submenu opens` で中断した。変更前に生成されていた同版のローカル MSIX のバイナリでも同じアサーションで中断を再現した。
- Debug、Release と x64 MSIX の生成を確認した。MSIX には対象 CPU の DLL 一つ、ソース、ライセンス文書が含まれ、DLL とソースは記録済み SHA-256 と一致した。x86 は 32 ビットの独立テストで通常 ZIP と AES-256 ZIP を作成した。ARM64 は PE の構成と RID の選択を確認し、実機では未実施。
- 同じ MSIX の展開物を別 ID で開発用登録し、検証後に登録を解除した。パッケージ コンテキストで起動した検証プロセスから結果を取得できなかった。Store 署名済みパッケージでの起動と、7-Zip が入っていない別の Windows 環境での確認は残っている。
