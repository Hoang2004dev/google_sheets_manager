"""Local upload audit trail, isolated by spreadsheet ID."""
import sqlite3
import uuid
from contextlib import contextmanager
from datetime import datetime


class UploadHistory:
    def __init__(self, path):
        self.path = str(path)
        with self.connect() as db:
            db.execute('''CREATE TABLE IF NOT EXISTS events (
                id INTEGER PRIMARY KEY, sid TEXT, at TEXT, account TEXT,
                file TEXT, target TEXT, policy TEXT, status TEXT, detail TEXT)''')
            db.execute('CREATE INDEX IF NOT EXISTS history_sid ON events(sid)')
            if 'run_id' not in {row[1] for row in db.execute('PRAGMA table_info(events)')}:
                db.execute('ALTER TABLE events ADD COLUMN run_id TEXT')

    @contextmanager
    def connect(self):
        db = sqlite3.connect(self.path, timeout=15)
        try:
            with db:
                yield db
        finally:
            db.close()

    def add(self, sid, account, file, target, policy, status, detail='', run_id=None):
        with self.connect() as db:
            cursor = db.execute('INSERT INTO events(sid,at,account,file,target,policy,status,detail,run_id) VALUES (?,?,?,?,?,?,?,?,?)',
                (sid, datetime.now().astimezone().isoformat(timespec='seconds'), account, file, target, policy, status, detail,run_id or uuid.uuid4().hex))
            return cursor.lastrowid

    def finish(self, event_id, status, detail=''):
        with self.connect() as db:
            db.execute('UPDATE events SET status=?,detail=? WHERE id=?', (status, detail, event_id))

    def rows(self, sid):
        with self.connect() as db:
            return db.execute('SELECT at,account,file,target,policy,status,detail FROM events WHERE sid=? ORDER BY id DESC', (sid,)).fetchall()

    def summaries(self, sid):
        latest, runs = {}, {}
        with self.connect() as db:
            for file, status, run in db.execute(
                "SELECT file,status,COALESCE(run_id,CAST(id AS TEXT)) FROM events "
                "WHERE sid=? AND policy!='delete' ORDER BY id DESC", (sid,),
            ):
                filename = file.casefold()
                latest.setdefault(filename, status)
                if status == 'Thành công':
                    runs.setdefault(filename, set()).add(run)
        return {file: len(ids) for file, ids in runs.items()}, latest
