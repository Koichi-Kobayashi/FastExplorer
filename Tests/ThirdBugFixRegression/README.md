# 3回目の追加不具合10件の回帰確認

Windows / .NET 10 SDK と、本体プロジェクトが参照するローカルDLLが必要です。

```powershell
dotnet build Tests/ThirdBugFixRegression/ThirdBugFixRegression.csproj -m:1 -nr:false -p:UseSharedCompilation=false
dotnet Tests/ThirdBugFixRegression/bin/Debug/net10.0-windows10.0.22621.0/ThirdBugFixRegression.dll
```

10件・19アサーション。拡張子のないファイルの種類別グループ、言語変更後の見出し、
補助平面の文字・数字による名前別グループ、未来の変更日時、ホーム更新のキャッシュ分離、
指定タブの移動、ホームの移動、起動失敗時の保持、小数点にカンマを使う地域での位置引数、
仮想フォルダーの移動を確認します。位置引数の受信は非有限数や不正な形式の拒否も検証します。

起動処理は代替関数に差し替え、実際の新しいウィンドウは開きません。
設定・ファイルはこのプロジェクトのbin内の固有フォルダーへ隔離し、終了時に削除します。
クラウド状態の取得も代替関数を使います。実ユーザーの設定・タグDBは変更しません。

修正前のコードでは10件すべて失敗しました。起動処理だけは、既存の起動用テストフックを
旧実装にも一時的に接続して確認しました。この一時変更は最終実装には含めていません。
