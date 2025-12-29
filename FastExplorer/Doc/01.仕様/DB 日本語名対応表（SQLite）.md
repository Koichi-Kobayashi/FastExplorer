# DB 日本語名対応表（SQLite / 最終版）

本資料は、**SQLite DDL（最終版）**に対応する  
テーブル・カラムの **日本語名および意味** を整理したものです。

## 基本方針

- DB実装：英語名（固定）
- 設計・共有：日本語名（本資料）
- **file_row_id は必ず `files.id`（SQLite rowid）を参照**
- 時刻はすべて **UTC（Unix秒）**
- 表示は UI 側でローカル時間へ変換

---

## META（メタ情報）

### meta（DBメタ情報）

| カラム名 | 日本語名 | 説明 |
|---|---|---|
| key | メタキー | メタ情報のキー |
| value | メタ値 | メタ情報の値（例：schema_version） |

---

## FILES（ファイル実体）

| カラム名 | 日本語名 | 説明 |
|---|---|---|
| id | ファイル行ID | SQLite内部ID（rowid）。`file_row_id` の参照先 |
| volume_serial | ボリュームシリアル番号 | NTFSボリューム識別子 |
| file_id | ファイルID | NTFS File ID（128bit・不変） |
| current_path | 現在のパス | 現在のフルパス |
| size_bytes | ファイルサイズ | バイト数 |
| last_write_utc | 最終更新日時(UTC) | Unix秒 |
| created_utc | 登録日時(UTC) | DBに登録された時刻 |
| ext | 拡張子 | 小文字正規化（`.pdf` など） |
| display_name | 表示名 | UI表示用ファイル名 |
| is_deleted | 削除フラグ | 論理削除（1=削除） |
| last_seen_utc | 最終検出日時(UTC) | 監視・スキャンで確認した時刻 |

---

## FILE_PATHS（パス履歴）

| カラム名 | 日本語名 | 説明 |
|---|---|---|
| id | パス履歴ID | 主キー |
| file_row_id | ファイル行ID | `FILES.id` への外部キー |
| path | パス | 過去を含むフルパス |
| first_seen_utc | 初回検出日時(UTC) | |
| last_seen_utc | 最終検出日時(UTC) | |
| reason | 変更理由 | `move` / `rename` / `scan` など |

---

## TAGS（タグ定義）

| カラム名 | 日本語名 | 説明 |
|---|---|---|
| id | タグID | |
| name | タグ名 | 表示名 |
| color | 表示色 | UI用（例：`#RRGGBB`） |
| sort_order | 並び順 | UI表示順 |
| is_fixed | 固定タグ | 初期定義タグ |
| is_hidden | 非表示フラグ | UIに表示しない |

---

## FILE_TAGS（ファイル × タグ）

| カラム名 | 日本語名 | 説明 |
|---|---|---|
| file_row_id | ファイル行ID | `FILES.id` |
| tag_id | タグID | `TAGS.id` |
| assigned_utc | 付与日時(UTC) | |
| source | 付与元 | `user` / `auto` |

---

## FOLDER_STATS（保存先統計）

| カラム名 | 日本語名 | 説明 |
|---|---|---|
| id | 統計ID | |
| folder_path | フォルダパス | |
| ext | 拡張子 | |
| save_count_90d | 保存回数(90日) | |
| save_count_30d | 保存回数(30日) | |
| last_saved_utc | 最終保存日時(UTC) | |

---

## KEYWORD_RULES（キーワードルール）

| カラム名 | 日本語名 | 説明 |
|---|---|---|
| id | ルールID | |
| keyword | キーワード | ファイル名の部分一致 |
| target_type | 対象種別 | `folder` / `tag` |
| target_value | 対象値 | フォルダパス or タグ名 |
| weight | 重み | 推薦スコア |
| is_enabled | 有効フラグ | 1=有効 |

---

## RECOMMENDATION_LOGS（推薦ログ）

| カラム名 | 日本語名 | 説明 |
|---|---|---|
| id | ログID | |
| file_row_id | ファイル行ID | `FILES.id` |
| recommended_utc | 推薦日時(UTC) | |
| candidates_json | 候補JSON | 推薦候補・理由（デバッグ用） |
| chosen_folder | 選択フォルダ | |
| chosen_via | 選択方法 | `suggestion` / `browse` |

---

## MOVE_PENALTIES（移動ペナルティ）

| カラム名 | 日本語名 | 説明 |
|---|---|---|
| id | ペナルティID | |
| from_folder | 移動元フォルダ | |
| to_folder | 移動先フォルダ | |
| ext | 拡張子 | |
| moved_count_90d | 移動回数(90日) | |
| last_moved_utc | 最終移動日時(UTC) | |

---

## 設計上の重要ルール（再掲）

- 外部キーは **必ず `files.id` を参照**
- `(volume_serial, file_id)` は **同一ファイル判定用の不変キー**
- JOIN や FK に **不変キーを直接使わない**
- 日本語名・説明は  
  - 本MD  
  - `column_comments` / `table_comments`  
 で一元管理する
