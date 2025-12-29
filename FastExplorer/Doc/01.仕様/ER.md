```mermaid

erDiagram

    META {
        TEXT key PK
        TEXT value
    }

    META_KEYS {
        TEXT key PK
        TEXT description
    }

    FILES {
        INTEGER id PK
        INTEGER volume_serial
        BLOB file_id
        TEXT current_path
        INTEGER size_bytes
        INTEGER last_write_utc
        INTEGER created_utc
        TEXT ext
        TEXT display_name
        INTEGER is_deleted
        INTEGER last_seen_utc
    }

    FILE_PATHS {
        INTEGER id PK
        INTEGER file_row_id FK
        TEXT path
        INTEGER first_seen_utc
        INTEGER last_seen_utc
        TEXT reason
    }

    TAGS {
        INTEGER id PK
        TEXT name
        TEXT color
        INTEGER sort_order
        INTEGER is_fixed
        INTEGER is_hidden
    }

    FILE_TAGS {
        INTEGER file_row_id FK
        INTEGER tag_id FK
        INTEGER assigned_utc
        TEXT source
    }

    FOLDER_STATS {
        INTEGER id PK
        TEXT folder_path
        TEXT ext
        INTEGER save_count_90d
        INTEGER save_count_30d
        INTEGER last_saved_utc
    }

    KEYWORD_RULES {
        INTEGER id PK
        TEXT keyword
        TEXT target_type
        TEXT target_value
        INTEGER weight
        INTEGER is_enabled
    }

    RECOMMENDATION_LOGS {
        INTEGER id PK
        INTEGER file_row_id FK
        INTEGER recommended_utc
        TEXT candidates_json
        TEXT chosen_folder
        TEXT chosen_via
    }

    MOVE_PENALTIES {
        INTEGER id PK
        TEXT from_folder
        TEXT to_folder
        TEXT ext
        INTEGER moved_count_90d
        INTEGER last_moved_utc
    }

    %% relationships
    META_KEYS ||--o{ META : describes
    FILES ||--o{ FILE_PATHS : has
    FILES ||--o{ FILE_TAGS : tagged
    TAGS  ||--o{ FILE_TAGS : assigned
    FILES ||--o{ RECOMMENDATION_LOGS : logged

```
