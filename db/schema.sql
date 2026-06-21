CREATE TABLE IF NOT EXISTS links (
    id           INTEGER PRIMARY KEY AUTOINCREMENT,
    url          TEXT    NOT NULL UNIQUE,          -- 중복 방지 키
    domain       TEXT,
    sent_at      TEXT,                             -- "YYYY-MM-DD HH:MM"
    original_text TEXT,
    category     TEXT,
    topic_tags   TEXT,
    title        TEXT,
    short_summary TEXT,
    created_at   TEXT    NOT NULL DEFAULT (datetime('now', 'localtime')),
    source_file  TEXT                              -- 어느 CSV에서 왔는지 추적
);

CREATE INDEX IF NOT EXISTS idx_links_url      ON links(url);
CREATE INDEX IF NOT EXISTS idx_links_category ON links(category);
CREATE INDEX IF NOT EXISTS idx_links_sent_at  ON links(sent_at);
