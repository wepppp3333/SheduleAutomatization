"""Private observer state, deduplication and per-recipient Telegram outbox."""
import hashlib
from pathlib import Path
import sqlite3
import time
import unicodedata
from uuid import uuid4

from barco.paths import PROJECT_ROOT
from barco.observer.rules import classify, Decision
from barco.observer.policy import CINEMA_PROFILES, PROFILE_ACTIONS

DATABASE = PROJECT_ROOT / 'automation_artifacts' / 'max_observer' / 'state.sqlite3'


def safe_text(value):
    return ''.join(c for c in str(value) if not unicodedata.category(c).startswith('C') or c == '\n')


class ObserverStore:
    def __init__(self, path=DATABASE):
        path = Path(path)
        path.parent.mkdir(parents=True, exist_ok=True)
        self.db = sqlite3.connect(path, timeout=20)
        self.db.execute('PRAGMA journal_mode=WAL')
        self.db.executescript('''
            CREATE TABLE IF NOT EXISTS chats (chat TEXT PRIMARY KEY, checkpoint REAL NOT NULL);
            CREATE TABLE IF NOT EXISTS seen (
                chat TEXT, message TEXT, fingerprint TEXT, PRIMARY KEY(chat,message));
            CREATE TABLE IF NOT EXISTS notifications (id INTEGER PRIMARY KEY, text TEXT NOT NULL);
            CREATE TABLE IF NOT EXISTS delivered (
                event INTEGER, recipient INTEGER, PRIMARY KEY(event,recipient));
            CREATE TABLE IF NOT EXISTS proposals (
                token TEXT PRIMARY KEY, event INTEGER UNIQUE NOT NULL, chat TEXT NOT NULL,
                message TEXT NOT NULL, fingerprint TEXT NOT NULL, cinema TEXT NOT NULL,
                profile TEXT NOT NULL, action TEXT NOT NULL, status TEXT NOT NULL,
                created REAL NOT NULL, expires REAL NOT NULL, job_id TEXT, api_url TEXT,
                approved_by INTEGER, dry_run INTEGER NOT NULL DEFAULT 1);
        ''')
        columns = {row[1] for row in self.db.execute('PRAGMA table_info(proposals)')}
        if 'dry_run' not in columns:
            self.db.execute('ALTER TABLE proposals ADD COLUMN dry_run INTEGER NOT NULL DEFAULT 1')
        self.db.commit()

    def close(self):
        self.db.close()

    def ingest(self, chat, label, messages, now=None, max_age=300, limit=100, profile='lukoyanov', cinema=None, dry_run=True):
        """First snapshot is a baseline. No historical message ever becomes an action."""
        now = time.time() if now is None else now
        chat = str(chat)
        if cinema is not None and CINEMA_PROFILES.get(cinema) != profile:
            raise ValueError('Cinema/profile mismatch')
        previous = self.db.execute('SELECT checkpoint FROM chats WHERE chat=?', (chat,)).fetchone()
        rows = []
        for message in messages:
            if str(getattr(message, 'chat_id', '')) != chat:
                raise ValueError('History contains a different chat')
            stamp = getattr(message, 'time', None)
            if not isinstance(stamp, (int, float)) or isinstance(stamp, bool):
                continue
            stamp = stamp / 1000  # PyMax Message.time is Unix milliseconds.
            text = getattr(message, 'text', None) or ''
            if not isinstance(text, str):
                continue
            contextual = bool(getattr(message, 'link', None) or getattr(message, 'attaches', None))
            digest = hashlib.sha256((text + ('\0context' if contextual else '')).encode()).hexdigest()
            rows.append((message, stamp, text, digest))
        with self.db:
            gap = bool(previous and len(messages) >= limit and rows
                       and min(r[1] for r in rows) > previous[0])
            if gap:
                self._notify(f'Наблюдение MAX — {safe_text(label)}\nВозможен пропуск сообщений: '
                             'окно истории заполнено. Проверьте чат вручную.\nДействия НЕ выполнялись.')
            for message, stamp, text, digest in sorted(rows, key=lambda row: row[1]):
                mid = str(message.id)
                old = self.db.execute('SELECT fingerprint FROM seen WHERE chat=? AND message=?',
                                      (chat, mid)).fetchone()
                if old and old[0] == digest:
                    continue
                self.db.execute("UPDATE proposals SET status='superseded' WHERE chat=? AND message=? AND status='pending'",
                                (chat, mid))
                self.db.execute('INSERT OR REPLACE INTO seen VALUES(?,?,?)', (chat, mid, digest))
                decision = classify(text, profile=profile)
                if not previous or decision is None:
                    continue
                stale = stamp < now - max_age or stamp > now + 30
                contextual = bool(getattr(message, 'link', None) or getattr(message, 'attaches', None))
                if old or stale or contextual or gap:
                    decision = Decision('review')
                notes = []
                if old: notes.append('Сообщение изменено.')
                if stale: notes.append('Сообщение устарело или имеет некорректное время.')
                if contextual: notes.append('Есть цитата/пересылка/вложение.')
                confirmable = cinema is not None and decision.kind in PROFILE_ACTIONS[profile]
                if confirmable:
                    # The newest actionable message replaces earlier pending requests for this cinema.
                    self.db.execute("UPDATE proposals SET status='superseded' WHERE cinema=? AND status='pending'", (cinema,))
                event = self._notify(f'Наблюдение MAX — {safe_text(label)}\n'
                             f'Сообщение: {safe_text(text)[:1200]}\n'
                             + (' '.join(notes) + '\n' if notes else '')
                             + decision.description + '\nДействия на проекторе НЕ выполнялись.'
                             + ('\nТЕСТ: подтверждение не отправит команду управления.' if confirmable and dry_run else '')
                             + ('\nДля отправки команды требуется подтверждение в течение 5 минут.'
                                if confirmable else ''))
                if confirmable:
                    self.db.execute('''INSERT INTO proposals
                        (token,event,chat,message,fingerprint,cinema,profile,action,status,created,expires,dry_run)
                        VALUES(?,?,?,?,?,?,?,?,?,?,?,?)''',
                        (uuid4().hex, event, chat, mid, digest, cinema, profile, decision.kind,
                         'pending', now, min(now + 300, stamp + max_age), int(dry_run)))
            self.db.execute('INSERT OR REPLACE INTO chats VALUES(?,?)', (chat, now))

    def _notify(self, text):
        return self.db.execute('INSERT INTO notifications(text) VALUES(?)', (text,)).lastrowid

    def proposal(self, token=None, event=None):
        cursor = self.db.execute('SELECT * FROM proposals WHERE ' + ('token=?' if token else 'event=?'),
                                 (token if token else event,))
        row = cursor.fetchone()
        return dict(zip((item[0] for item in cursor.description), row)) if row else None

    def claim(self, token, recipient, cancel=False, api_url=None, now=None, check_only=False):
        """Durable at-most-one attempt, including across simultaneous button presses."""
        now = time.time() if now is None else now
        self.db.execute('BEGIN IMMEDIATE')
        try:
            row = self.proposal(token=token)
            delivered = row and self.db.execute('SELECT 1 FROM delivered WHERE event=? AND recipient=?',
                                                (row['event'], recipient)).fetchone()
            if not row or not delivered or row['status'] != 'pending':
                raise ValueError('Already handled or not delivered to this user')
            seen = self.db.execute('SELECT fingerprint FROM seen WHERE chat=? AND message=?',
                                   (row['chat'], row['message'])).fetchone()
            checkpoint = self.db.execute('SELECT checkpoint FROM chats WHERE chat=?', (row['chat'],)).fetchone()
            if row['expires'] <= now or not seen or seen[0] != row['fingerprint']:
                raise ValueError('Expired or source message changed')
            if not cancel and (not checkpoint or now - checkpoint[0] > 120):
                raise ValueError('Observer is not up to date; wait for its next check')
            if check_only:
                self.db.commit()
                return row
            status = 'cancelled' if cancel else 'submitting'
            self.db.execute('UPDATE proposals SET status=?,approved_by=?,api_url=? WHERE token=?',
                            (status, recipient, api_url, token))
            self.db.commit()
            return dict(row, status=status, approved_by=recipient, api_url=api_url)
        except BaseException:
            self.db.rollback()
            raise

    def finish_attempt(self, token, status, job_id=None):
        with self.db:
            self.db.execute('UPDATE proposals SET status=?,job_id=? WHERE token=? AND status=\'submitting\'',
                            (status, job_id, token))

    def accepted_jobs(self):
        cursor = self.db.execute("SELECT * FROM proposals WHERE status='accepted'")
        names = [item[0] for item in cursor.description]
        return [dict(zip(names, row)) for row in cursor.fetchall()]

    def recover_uncertain_attempts(self, now=None):
        now = time.time() if now is None else now
        with self.db:
            # A process may have crashed after POST but before storing its response.
            # Approval expires within 300 seconds; allow a further minute for in-flight I/O.
            self.db.execute("UPDATE proposals SET status='unknown' WHERE status='submitting' AND created<?", (now - 360,))

    def job_result(self, token, status, text):
        with self.db:
            updated = self.db.execute("UPDATE proposals SET status=? WHERE token=? AND status='accepted'", (status, token))
            if updated.rowcount:
                self._notify(text)

    def pending(self, recipient):
        return self.db.execute('''SELECT id,text FROM notifications WHERE NOT EXISTS
            (SELECT 1 FROM delivered WHERE event=notifications.id AND recipient=?)
            ORDER BY id LIMIT 20''', (recipient,)).fetchall()

    def acknowledge(self, event, recipient):
        with self.db:
            self.db.execute('INSERT OR IGNORE INTO delivered VALUES(?,?)', (event, recipient))
