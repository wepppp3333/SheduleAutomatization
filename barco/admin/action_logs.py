"""Read-only incremental replication from fixed configured cinema APIs."""
import asyncio
import json
import os
import sqlite3
from contextlib import contextmanager
from uuid import UUID

import httpx
from barco.api.journal import redact


@contextmanager
def connect(root):
    path = root / 'automation_artifacts/admin/action_logs.sqlite3'
    path.parent.mkdir(parents=True, exist_ok=True)
    db = sqlite3.connect(path, timeout=15)
    db.execute('CREATE TABLE IF NOT EXISTS entries (cinema TEXT, seq INTEGER, job TEXT, kind TEXT, payload TEXT, PRIMARY KEY(cinema,seq))')
    db.execute('CREATE TABLE IF NOT EXISTS sources (cinema TEXT PRIMARY KEY, url TEXT, cursor INTEGER, status TEXT)')
    db.execute('CREATE INDEX IF NOT EXISTS by_job ON entries(cinema,job,seq)')
    try:
        with db:
            yield db
    finally:
        db.close()


async def sync_site(root, cinema, cfg, client):
    url, token = cfg.get('api_url'), os.getenv(cfg.get('api_token_env', ''), '')
    if not url or not token:
        return
    with connect(root) as db:
        old = db.execute('SELECT url,cursor FROM sources WHERE cinema=?', (cinema,)).fetchone()
    # Never silently merge journals from a replacement host.
    if old and old[0] != url:
        return
    cursor = old[1] if old else 0
    status = 'up'
    try:
        for _ in range(5):
            response = await client.get(url.rstrip('/') + '/action-journal', params={'after': cursor, 'limit': 100}, headers={'X-API-Key': token})
            if response.status_code == 404:
                status = 'unsupported'
                break
            response.raise_for_status()
            if len(response.content) > 4_000_000:
                raise ValueError('Journal page too large')
            page = response.json()
            rows = page['entries']
            if not isinstance(rows, list) or len(rows) > 100:
                raise ValueError('Invalid journal page')
            checked = []
            for row in rows:
                seq = row['seq']
                if type(seq) is not int or seq <= cursor or row['kind'] not in ('state', 'output', 'timer'):
                    raise ValueError('Invalid journal entry')
                UUID(row['job_id'])
                if not isinstance(row['value'], dict):
                    raise ValueError('Invalid journal value')
                checked.append((cinema, seq, row['job_id'], row['kind'], json.dumps(row['value'], ensure_ascii=False)))
                cursor = seq
            if page['cursor'] != cursor:
                raise ValueError('Invalid cursor')
            with connect(root) as db:
                db.executemany('INSERT OR IGNORE INTO entries VALUES(?,?,?,?,?)', checked)
                db.execute('INSERT OR REPLACE INTO sources VALUES(?,?,?,?)', (cinema, url, cursor, status))
            if len(rows) < 100:
                break
    except (httpx.HTTPError, ValueError, KeyError, TypeError):
        status = 'unavailable'
    with connect(root) as db:
        # Only advance the durable cursor in the same transaction as its entries.
        saved = db.execute('SELECT cursor FROM sources WHERE cinema=?', (cinema,)).fetchone()
        db.execute('INSERT OR REPLACE INTO sources VALUES(?,?,?,?)', (cinema, url, saved[0] if saved else 0, status))


async def sync_all(root, configs):
    async with httpx.AsyncClient(timeout=8, trust_env=False, follow_redirects=False) as client:
        await asyncio.gather(*(sync_site(root, key, cfg, client) for key, cfg in configs.items()))


def jobs(root):
    with connect(root) as db:
        rows = db.execute("SELECT cinema,job,payload FROM entries WHERE kind='state' ORDER BY rowid").fetchall()
        sources = dict(db.execute('SELECT cinema,status FROM sources'))
    latest = {}
    for cinema, job, payload in rows:
        value = json.loads(payload)
        latest[(cinema, job)] = {**value, 'cinema': cinema, 'job_id': job}
    return {'jobs': sorted(latest.values(), key=lambda v: v.get('started_at') or '', reverse=True)[:200], 'sources': sources}


def log_page(root, cinema, job, after):
    with connect(root) as db:
        rows = db.execute('SELECT seq,kind,payload FROM entries WHERE cinema=? AND job=? AND seq>? ORDER BY seq LIMIT 200', (cinema, job, after)).fetchall()
    entries = []
    for seq, kind, payload in rows:
        value = json.loads(payload)
        text = value.get('text') if kind == 'output' else '\n' + json.dumps(value, ensure_ascii=False) + '\n'
        entries.append({'seq': seq, 'text': redact(text or '')})
    return {'entries': entries, 'cursor': rows[-1][0] if rows else after}
