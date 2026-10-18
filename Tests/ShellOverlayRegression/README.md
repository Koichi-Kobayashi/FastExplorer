# Windows Shellのオーバーレイアイコン・キャッシュ・変更通知の回帰テスト

Windows / .NET 10 SDKで実行します。

```powershell
dotnet build Tests/ShellOverlayRegression --disable-build-servers -m:1
dotnet run --no-build --project Tests/ShellOverlayRegression
```

テスト専用の一時フォルダーとWPFウィンドウを使います。既存リポジトリ、クラウドデータ、レジストリ、Shell拡張設定は変更しません。テスト自身が作成したファイルの変更・名前変更・削除を行うため、これらを許可する実行環境が必要です。

パス別状態、共有画像、負の結果と失敗のTTL、STA、キャンセル、失効後の古い結果破棄、コンテナー再利用、F5、ファイル監視、非表示時停止、通常アイコン共有、非同期WriteableBitmap更新、更新中の画像維持、1,000/10,000要素の非仮想化WrapPanel、キャッシュ上限、ネイティブHICON解放を確認します。性能テストのShell状態は注入したテスト用データです。実在する1万ファイルに第三者製Shell拡張を問い合わせた測定とは異なります。入力遅延は初回描画後に測定します。

任意の既存対象を読み取りだけで確認する方法：

```powershell
dotnet run --no-build --project Tests/ShellOverlayRegression -- --probe 'G:\マイドライブ\対象フォルダー' 'C:\任意の検証出力先'
```

`--probe` は成功・基本画像番号・Shellオーバーレイ番号を表示し、合成画像があればPNGを出力します。プロバイダーの同期状態の意味を独自判定しません。ショートカットの成功だけではGoogle Drive/TortoiseGitの成功とは扱いません。
