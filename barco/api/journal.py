"""Append-only action output; no command or filesystem browsing endpoints."""
import json
import os
import re
import sqlite3
from contextlib import contextmanager
from datetime import datetime, timezone
from pathlib import Path


def redact(text):
    for key, value in os.environ.items():
        if len(value) >= 4 and any(word in key.upper() for word in ('TOKEN', 'PASSWORD', 'SECRET', 'API_KEY')):
            text = text.replace(value, '[REDACTED]')
    text = re.sub(r'https?://[^\s\'"<>]+', '[URL REDACTED]', text)
    text = re.sub(r'\b\d{7,}:[\w-]{20,}|\b[0-9a-fA-F]{48,}\b', '[REDACTED]', text)
    text = re.sub(r'(?i)((?:password|token|secret|api[_-]?key|authorization)\s*[=:]\s*)[^\s,}\]]+', r'\1[REDACTED]', text)
    return text


class ActionJournal:
    def __init__(self, path):
        self.path = Path(path)

    @contextmanager
    def connect(self):
        self.path.parent.mkdir(parents=True, exist_ok=True)
        db = sqlite3.connect(self.path, timeout=15)
        db.execute('CREATE TABLE IF NOT EXISTS entries (seq INTEGER PRIMARY KEY AUTOINCREMENT, job TEXT NOT NULL, kind TEXT NOT NULL, payload TEXT NOT NULL)')
        try:
            with db:
                yield db
        finally:
            db.close()

    def append(self, job, kind, value):
        def clean(item):
            if isinstance(item, str):
                return redact(item)
            if isinstance(item, dict):
                return {k: clean(v) for k, v in item.items()}
            if isinstance(item, list):
                return [clean(v) for v in item]
            return item
        payload = json.dumps(clean({'at': datetime.now(timezone.utc).isoformat(), **value}), ensure_ascii=False)
        with self.connect() as db:
            db.execute('INSERT INTO entries(job,kind,payload) VALUES(?,?,?)', (job, kind, payload))

    def page(self, after=0, limit=100):
        with self.connect() as db:
            rows = db.execute('SELECT seq,job,kind,payload FROM entries WHERE seq>? ORDER BY seq LIMIT ?', (after, limit)).fetchall()
        return {'entries': [{'seq': seq, 'job_id': job, 'kind': kind, 'value': json.loads(payload)} for seq, job, kind, payload in rows],
                'cursor': rows[-1][0] if rows else after}
