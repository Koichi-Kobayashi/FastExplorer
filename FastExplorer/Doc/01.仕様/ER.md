```mermaid

erDiagram
    %% =========================
    %% meta（メタ情報）
    %% =========================
    META {
        %% key: キー（schema_version / created_utc など）
        TEXT key PK
        %% value: 値
        TEXT value
    }

    %% =========================
    %% TagKeys（タグ定義マスタ）
    %% =========================
    TAG_KEYS {
        %% tag_key_id: タグ定義ID
        INTEGER tag_key_id PK
        %% key: タグキー（内部識別子：home/work など）
        TEXT key UK
        %% display_name: 表示名
        TEXT display_name
        %% color: 表示色（#RRGGBB）
        TEXT color
        %% sort_order: 表示順
        INTEGER sort_order
        %% is_system: システムタグ区分（初期タグ/削除不可）
        INTEGER is_system
        %% created_utc: 作成日時（UTC）
        TEXT created_utc
    }

    %% =========================
    %% Tags（タグ実体：将来拡張用）
    %% =========================
    TAGS {
        %% tag_id: タグ実体ID
        INTEGER tag_id PK
        %% tag_key_id: タグ定義ID（TagKeys 参照）
        INTEGER tag_key_id FK
        %% owner: 所有者（NULL=共通、user:xxx / auto:rule など）
        TEXT owner
    }

    %% =========================
    %% TagAssignments（タグ付与情報：ファイル/フォルダとタグの紐付け）
    %% =========================
    TAG_ASSIGNMENTS {
        %% path: パス（ファイル/フォルダの実パス）
        TEXT path PK
        %% tag_id: タグ実体ID（Tags 参照）
        INTEGER tag_id PK
        %% assigned_utc: 付与日時（UTC）
        TEXT assigned_utc
    }

    %% =========================
    %% folder_stats（フォルダ統計）
    %% =========================
    FOLDER_STATS {
        %% path: パス（フォルダの実パス）
        TEXT path PK
        %% open_count: 開いた回数
        INTEGER open_count
        %% move_in_count: このフォルダに移動した回数
        INTEGER move_in_count
        %% move_out_count: このフォルダから移動した回数
        INTEGER move_out_count
        %% last_open_utc: 最終オープン日時（UTC）
        TEXT last_open_utc
    }

    %% =========================
    %% keyword_rules（キーワードルール）
    %% =========================
    KEYWORD_RULES {
        %% keyword: キーワード（例: invoice / photo）
        TEXT keyword PK
        %% tag_key_id: タグ定義ID（TagKeys 参照）
        INTEGER tag_key_id FK
        %% weight: 重み（スコア加算）
        INTEGER weight
    }

    %% =========================
    %% move_penalties（移動先抑制ペナルティ）
    %% =========================
    MOVE_PENALTIES {
        %% from_path: 移動元パス
        TEXT from_path PK
        %% to_path: 移動先パス
        TEXT to_path PK
        %% penalty: ペナルティ（スコア減算）
        INTEGER penalty
    }

    %% =========================
    %% Relations（関連）
    %% =========================
    TAG_KEYS ||--o{ TAGS : "定義→実体"
    TAGS ||--o{ TAG_ASSIGNMENTS : "実体→付与"
    TAG_KEYS ||--o{ KEYWORD_RULES : "定義→ルール"
```
