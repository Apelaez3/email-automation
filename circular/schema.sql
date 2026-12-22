PRAGMA journal_mode=WAL;

CREATE TABLE IF NOT EXISTS audits (
 id TEXT PRIMARY KEY, company TEXT NOT NULL, company_key TEXT NOT NULL, cutoff TEXT NOT NULL,
 sender TEXT NOT NULL, reply TEXT NOT NULL, wait_days INTEGER NOT NULL, interval_days INTEGER NOT NULL,
 require_signature INTEGER NOT NULL CHECK (require_signature IN (0,1)), created TEXT NOT NULL,
 UNIQUE(company_key, cutoff)
);

CREATE TABLE IF NOT EXISTS members (
 audit_id TEXT NOT NULL REFERENCES audits(id), person TEXT NOT NULL, label TEXT NOT NULL,
 role TEXT NOT NULL CHECK(role IN ('owner','reviewer','preparer')),
 PRIMARY KEY (audit_id, person)
);

CREATE TABLE IF NOT EXISTS audit_letter_settings (
 audit_id TEXT PRIMARY KEY REFERENCES audits(id), company_code TEXT NOT NULL, defaults TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS files (
 id TEXT PRIMARY KEY, name TEXT NOT NULL, mime TEXT NOT NULL, bytes BLOB NOT NULL,
 sha TEXT NOT NULL, at TEXT NOT NULL, actor TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS cases (
 id TEXT PRIMARY KEY, audit_id TEXT NOT NULL REFERENCES audits(id), case_key TEXT NOT NULL,
 ext_id TEXT NOT NULL, kind TEXT NOT NULL, third TEXT NOT NULL, email TEXT NOT NULL,
 internal_email TEXT NOT NULL, source TEXT NOT NULL, status TEXT NOT NULL, owner TEXT NOT NULL,
 letter TEXT REFERENCES files(id), selected TEXT REFERENCES files(id), signed INTEGER NOT NULL DEFAULT 0,
 approved_file TEXT REFERENCES files(id), approved_email TEXT, approved_actor TEXT, approved_by TEXT, approved_at TEXT,
 first_sent TEXT, due TEXT, next_due TEXT, revised_email TEXT,
 book TEXT, currency TEXT, informed TEXT, difference TEXT, notes TEXT, conclusion TEXT,
 missing TEXT, last_at TEXT NOT NULL, response_at TEXT,
 UNIQUE(audit_id,case_key)
);

CREATE TABLE IF NOT EXISTS events (
 id INTEGER PRIMARY KEY, case_id TEXT NOT NULL REFERENCES cases(id), at TEXT NOT NULL,
 actor TEXT NOT NULL, title TEXT NOT NULL, detail TEXT NOT NULL, file_id TEXT REFERENCES files(id)
);

CREATE TABLE IF NOT EXISTS outbox (
 id TEXT PRIMARY KEY, case_id TEXT NOT NULL REFERENCES cases(id), op TEXT NOT NULL, purpose TEXT NOT NULL,
 state TEXT NOT NULL, sender TEXT NOT NULL, reply TEXT NOT NULL, recipient TEXT NOT NULL,
 subject TEXT NOT NULL, body TEXT NOT NULL, actor TEXT NOT NULL, authorized_at TEXT NOT NULL,
 person TEXT NOT NULL, attachment TEXT REFERENCES files(id), eml TEXT REFERENCES files(id),
 requested TEXT NOT NULL, graph_id TEXT, message_id TEXT, sent_at TEXT, note TEXT,
 UNIQUE(case_id,op)
);

CREATE TABLE IF NOT EXISTS messages (
 id TEXT PRIMARY KEY, reply TEXT NOT NULL, transport_id TEXT NOT NULL,
 message_id TEXT, sender TEXT NOT NULL, subject TEXT NOT NULL, body TEXT NOT NULL,
 received TEXT NOT NULL, kind TEXT NOT NULL, case_id TEXT REFERENCES cases(id),
 manual TEXT, candidates TEXT NOT NULL DEFAULT '', eml TEXT NOT NULL REFERENCES files(id), UNIQUE(reply,transport_id)
);

CREATE TABLE IF NOT EXISTS message_files (
 message_id TEXT NOT NULL REFERENCES messages(id), file_id TEXT NOT NULL REFERENCES files(id),
 PRIMARY KEY(message_id,file_id)
);

CREATE TABLE IF NOT EXISTS demo_inbox (
 id TEXT PRIMARY KEY, reply TEXT NOT NULL, eml BLOB NOT NULL, at TEXT NOT NULL, done INTEGER NOT NULL DEFAULT 0
);

CREATE TABLE IF NOT EXISTS cursors (
 mailbox TEXT PRIMARY KEY, next_link TEXT NOT NULL
);

CREATE INDEX IF NOT EXISTS cases_audit ON cases(audit_id);
CREATE INDEX IF NOT EXISTS events_case ON events(case_id);
CREATE INDEX IF NOT EXISTS outbox_messages ON outbox(message_id);
CREATE INDEX IF NOT EXISTS messages_case ON messages(case_id);

CREATE TABLE IF NOT EXISTS imports (
 id TEXT PRIMARY KEY, audit_id TEXT NOT NULL REFERENCES audits(id), person TEXT NOT NULL,
 name TEXT NOT NULL, rows TEXT NOT NULL, at TEXT NOT NULL, committed INTEGER NOT NULL DEFAULT 0
);

CREATE TABLE IF NOT EXISTS dismissed_messages (
 message_id TEXT PRIMARY KEY REFERENCES messages(id), actor TEXT NOT NULL, at TEXT NOT NULL
);
