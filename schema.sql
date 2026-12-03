-- People who can be recognized.
CREATE TABLE IF NOT EXISTS persons (
    id          INTEGER PRIMARY KEY AUTOINCREMENT,
    student_no  TEXT    NOT NULL UNIQUE,
    full_name   TEXT    NOT NULL,
    section     TEXT    NOT NULL DEFAULT '',
    active      INTEGER NOT NULL DEFAULT 1 CHECK (active IN (0, 1)),
    created_at  TEXT    NOT NULL DEFAULT (datetime('now', 'localtime'))
);

-- One row per reference photo. The 128 value face encoding is stored as a BLOB.
CREATE TABLE IF NOT EXISTS face_samples (
    id          INTEGER PRIMARY KEY AUTOINCREMENT,
    person_id   INTEGER NOT NULL REFERENCES persons(id) ON DELETE CASCADE,
    image_path  TEXT    NOT NULL UNIQUE,
    encoding    BLOB    NOT NULL,
    created_at  TEXT    NOT NULL DEFAULT (datetime('now', 'localtime'))
);

CREATE INDEX IF NOT EXISTS idx_face_samples_person ON face_samples(person_id);

-- One row per person per day. The UNIQUE rule blocks duplicate check ins.
CREATE TABLE IF NOT EXISTS attendance (
    id           INTEGER PRIMARY KEY AUTOINCREMENT,
    person_id    INTEGER NOT NULL REFERENCES persons(id) ON DELETE CASCADE,
    attend_date  TEXT    NOT NULL,
    time_in      TEXT    NOT NULL,
    status       TEXT    NOT NULL CHECK (status IN ('Present', 'Late')),
    distance     REAL,
    UNIQUE (person_id, attend_date)
);

CREATE INDEX IF NOT EXISTS idx_attendance_date ON attendance(attend_date);

-- Editable rules.
CREATE TABLE IF NOT EXISTS settings (
    key    TEXT PRIMARY KEY,
    value  TEXT NOT NULL
);

INSERT OR IGNORE INTO settings (key, value) VALUES ('class_start', '08:00');
INSERT OR IGNORE INTO settings (key, value) VALUES ('grace_minutes', '15');
INSERT OR IGNORE INTO settings (key, value) VALUES ('tolerance', '0.5');

-- Readable attendance rows for reports and ad hoc queries.
CREATE VIEW IF NOT EXISTS v_attendance AS
SELECT a.attend_date, p.student_no, p.full_name, p.section, a.time_in, a.status, a.distance
FROM attendance a
JOIN persons p ON p.id = a.person_id;
