"""Local dashboard data and narrowly scoped, revision-checked MAX settings."""
from contextlib import contextmanager
from datetime import datetime, timezone
import hashlib
import ipaddress
import json
import os
from pathlib import Path
import re
import shutil
import sqlite3
import tempfile
from uuid import uuid4
from urllib.parse import urlsplit

from barco.paths import config_path
from barco.observer.agent import load_config
from barco.observer.policy import CINEMA_PROFILES


def now():
    return datetime.now(timezone.utc).isoformat()


def projector_web_url(cfg):
    """Only a configured HTTPS link to this cinema's Tailscale computer."""
    try:
        value = urlsplit(cfg.get('projector_web_url', ''))
        expected = urlsplit(cfg.get('api_url', '')).hostname or cfg.get('tailscale_ip')
        host = ipaddress.ip_address(value.hostname)
        if (host.version != 4 or host not in ipaddress.ip_network('100.64.0.0/10')
                or str(host) != expected or value.scheme != 'https' or value.port != 43744
                or value.username or value.password or value.path not in ('', '/')
                or value.query or value.fragment):
            return None
        return f'https://{host}:43744/'
    except (ValueError, TypeError):
        return None


def revision(raw):
    return hashlib.sha256(raw).hexdigest()


def read_json(path, default=None):
    try:
        return json.loads(Path(path).read_text(encoding='utf-8-sig'))
    except (OSError, ValueError):
        return default


def settings(root):
    path = config_path('max_observer_config.json', root)
    raw = path.read_bytes()
    cfg = load_config(path)
    targets = cfg.get('chat_cinemas', {})
    return {'revision': revision(raw), 'enabled': cfg['confirmations_enabled'],
            'interval_seconds': cfg['interval_seconds'], 'rows': [
                {'chat': chat, 'label': label, 'cinema': targets.get(chat),
                 'profile': cfg.get('chat_profiles', {}).get(chat, 'lukoyanov'),
                 'mode': ('observe' if not targets.get(chat) else
                          'live' if not cfg['confirmation_dry_run'] or targets[chat] in cfg['confirmation_live_cinemas']
                          else 'test')}
                for chat, label in cfg['chats'].items()]}


def prepare_settings(root, change):
    path = config_path('max_observer_config.json', root)
    if revision(path.read_bytes()) != change['revision']:
        raise ValueError('Настройки уже изменились. Обновите страницу.')
    current = settings(root)
    cfg = json.loads(path.read_text(encoding='utf-8-sig'))
    rows = change['rows']
    if len({r['chat'] for r in rows}) != len(rows) or {r['chat'] for r in rows} != set(cfg['chats']):
        raise ValueError('Можно настраивать только существующие разрешённые чаты, без повторов.')
    modes, targets, live = {}, {}, set()
    profiles = dict(cfg.get('chat_profiles', {}))
    differences = []
    old = {r['chat']: r for r in current['rows']}
    for row in rows:
        chat, cinema, mode = row['chat'], row['cinema'], row['mode']
        if (cinema is None) != (mode == 'observe') or cinema is not None and cinema not in CINEMA_PROFILES:
            raise ValueError('Неверная привязка чата или режим.')
        if cinema:
            if cinema in modes and modes[cinema] != mode:
                raise ValueError('Все чаты одного кинотеатра должны иметь одинаковый режим.')
            modes[cinema] = mode
            targets[chat] = cinema
            profiles[chat] = CINEMA_PROFILES[cinema]
            if mode == 'live':
                live.add(cinema)
        if old[chat]['cinema'] != cinema or old[chat]['mode'] != mode:
            differences.append({'chat': chat, 'label': cfg['chats'][chat],
                                'before': {'cinema': old[chat]['cinema'], 'mode': old[chat]['mode']},
                                'after': {'cinema': cinema, 'mode': mode}})
    if cfg.get('confirmations_enabled') != change['enabled']:
        differences.append({'enabled_before': cfg.get('confirmations_enabled'), 'enabled_after': change['enabled']})
    cfg.update(chat_cinemas=targets, chat_profiles=profiles, confirmation_dry_run=True,
               confirmation_live_cinemas=sorted(live), confirmations_enabled=change['enabled'])
    # Validate exactly as the observer does, without touching the actual config/session.
    with tempfile.NamedTemporaryFile(mode='w', suffix='.tmp', dir=path.parent, encoding='utf-8') as file:
        json.dump(cfg, file, ensure_ascii=False)
        file.flush()
        load_config(file.name)
    return cfg, differences


@contextmanager
def settings_lock(path):
    path.parent.mkdir(parents=True, exist_ok=True, mode=0o700)
    with path.with_name(path.name + '.admin.lock').open('a+b') as handle:
        if os.name == 'nt':
            import msvcrt
            if handle.read(1) == b'':
                handle.write(b'0')
                handle.flush()
            handle.seek(0)
            msvcrt.locking(handle.fileno(), msvcrt.LK_LOCK, 1)
        else:
            import fcntl
            fcntl.flock(handle, fcntl.LOCK_EX)
        try:
            yield
        finally:
            if os.name == 'nt':
                handle.seek(0)
                msvcrt.locking(handle.fileno(), msvcrt.LK_UNLCK, 1)
            else:
                fcntl.flock(handle, fcntl.LOCK_UN)


def audit(root, kind, detail):
    path = root / 'automation_artifacts' / 'admin' / 'audit.sqlite3'
    path.parent.mkdir(parents=True, exist_ok=True, mode=0o700)
    with sqlite3.connect(path) as db:
        db.execute('CREATE TABLE IF NOT EXISTS events (created TEXT, kind TEXT, detail TEXT)')
        db.execute('INSERT INTO events VALUES(?,?,?)', (now(), kind, json.dumps(detail, ensure_ascii=False)))
    path.chmod(0o600)


def save_settings(root, change):
    path = config_path('max_observer_config.json', root)
    with settings_lock(root / 'automation_artifacts/admin/max-config'):
        cfg, differences = prepare_settings(root, change)
        if not differences:
            return settings(root)
        backup = path.with_name(path.name + '.backup-admin-' + uuid4().hex)
        shutil.copyfile(path, backup)
        backup.chmod(0o600)
        with tempfile.NamedTemporaryFile(mode='w', suffix='.tmp', dir=path.parent,
                                         encoding='utf-8', delete=False) as file:
            temporary = Path(file.name)
            json.dump(cfg, file, ensure_ascii=False, indent=2)
            file.write('\n')
        try:
            temporary.chmod(0o600)
            temporary.replace(path)
        finally:
            temporary.unlink(missing_ok=True)
        audit(root, 'max_settings', differences)
    return settings(root)


def observer_data(root):
    path = root / 'automation_artifacts' / 'max_observer' / 'state.sqlite3'
    if not path.is_file():
        return {'checkpoints': {}, 'jobs': [], 'messages': [], 'available': False}
    try:
        with sqlite3.connect(path.as_uri() + '?mode=ro', uri=True, timeout=2) as db:
            db.row_factory = sqlite3.Row
            checkpoints = dict(db.execute('SELECT chat,checkpoint FROM chats'))
            jobs = [dict(r) for r in db.execute('''SELECT created,cinema,action,status,job_id FROM proposals
                ORDER BY created DESC LIMIT 100''')]
            messages = [dict(r) for r in db.execute('SELECT id,text FROM notifications ORDER BY id DESC LIMIT 30')]
        return {'checkpoints': checkpoints, 'jobs': jobs, 'messages': messages, 'available': True}
    except sqlite3.Error:
        return {'checkpoints': {}, 'jobs': [], 'messages': [], 'available': False}


def safe_line(line):
    line = re.sub(r'https?://\S+', '[адрес скрыт]', line)
    line = re.sub(r'\b[0-9a-fA-F]{48,}\b|\b\d{7,}:[A-Za-z0-9_-]{20,}', '[секрет скрыт]', line)
    return line[:1200]


def history(root):
    obs = observer_data(root)
    errors = []
    # Explicit safe sources; never return raw .env, SDK/session or arbitrary log paths.
    for name in ['availability_monitor.log', 'connectivity.log']:
        path = root / 'automation_artifacts' / name
        if path.is_file():
            with path.open('rb') as file:
                file.seek(max(0, path.stat().st_size - 65536))
                lines = file.read().decode('utf-8', errors='replace').splitlines()
            errors.extend({'source': name, 'text': safe_line(line)} for line in lines[-60:])
    # SDK/raw exception payloads can contain private data: only export known
    # observer summary lines, never tracebacks or the rest of the service log.
    path = root / 'automation_artifacts/services/observer.log'
    if path.is_file():
        with path.open('rb') as file:
            file.seek(max(0, path.stat().st_size - 65536))
            for line in file.read().decode('utf-8', errors='replace').splitlines():
                if re.fullmatch(r'Observer stopped \([A-Za-z]+\)\. Check config/session/SDK; no projector actions were sent\.', line) or re.fullmatch(
                        r'MAX connection interrupted \([A-Za-z]+\); restore-only retry in \d+s\. No control requests\.', line):
                    errors.append({'source': 'MAX observer', 'text': line})
    events = []
    path = root / 'automation_artifacts' / 'admin' / 'audit.sqlite3'
    if path.exists():
        try:
            with sqlite3.connect(path.as_uri() + '?mode=ro', uri=True) as db:
                events = [{'created': t, 'kind': kind, 'detail': json.loads(d)}
                          for t, kind, d in db.execute('SELECT created,kind,detail FROM events ORDER BY rowid DESC LIMIT 60')]
        except (sqlite3.Error, ValueError):
            pass
    return {'jobs': obs['jobs'], 'messages': obs['messages'], 'errors': errors[-100:],
            'events': events, 'observer_available': obs['available']}
