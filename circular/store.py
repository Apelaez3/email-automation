from contextlib import contextmanager
from datetime import datetime, timezone
from hashlib import sha256
from pathlib import Path
import fcntl
import json
import sqlite3
from uuid import uuid4


def now():
    return datetime.now(timezone.utc).isoformat(timespec="microseconds")


def uid():
    return uuid4().hex


def digest(raw):
    return sha256(raw).hexdigest()


class Store:
    def __init__(self, root, mode):
        root = Path(root)
        root.mkdir(mode=0o700, parents=True, exist_ok=True)
        self.path = root / f"{mode}.sqlite3"
        self.lock_path = root / f"{mode}.correo.lock"
        with self.tx() as db:
            db.executescript(Path(__file__).with_name("schema.sql").read_text())

    @contextmanager
    def tx(self, write=False):
        db = sqlite3.connect(self.path, timeout=30, isolation_level=None)
        db.row_factory = sqlite3.Row
        try:
            db.execute("PRAGMA foreign_keys=ON")
            db.execute("BEGIN IMMEDIATE" if write else "BEGIN")
            yield db
            db.commit()
        except BaseException:
            db.rollback()
            raise
        finally:
            db.close()

    @contextmanager
    def mail_lock(self):
        with self.lock_path.open("a") as lock:
            fcntl.flock(lock, fcntl.LOCK_EX)
            yield


def file_add(db, name, mime, raw, actor):
    ref = uid()
    db.execute("INSERT INTO files VALUES (?,?,?,?,?,?,?)",
               (ref, name, mime, raw, digest(raw), now(), actor))
    return ref


def event(db, case_id, actor, title, detail="", file_id=None):
    db.execute("INSERT INTO events(case_id,at,actor,title,detail,file_id) VALUES (?,?,?,?,?,?)",
               (case_id, now(), actor, title, detail, file_id))


def json_text(data):
    return json.dumps(data, ensure_ascii=False, sort_keys=True)


def case_row(db, case_id):
    return db.execute("""
        SELECT c.*, a.company, a.cutoff, a.sender, a.reply, a.wait_days, a.interval_days,
               a.require_signature FROM cases c JOIN audits a ON a.id=c.audit_id WHERE c.id=?
        """, (case_id,)).fetchone()
