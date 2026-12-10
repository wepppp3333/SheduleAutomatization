"""Hourly IMAP cinema delivery agent. Report-only unless --apply is supplied."""
from barco.paths import PROJECT_ROOT, config_path
import argparse
from contextlib import contextmanager
from datetime import datetime, timedelta, timezone
from email import policy
from email.parser import BytesParser
from email.utils import parseaddr
import hashlib
import imaplib
import json
import logging
from logging.handlers import RotatingFileHandler
import os
from pathlib import Path
import re
import shutil
import sqlite3
import sys
import time
from urllib.parse import urlsplit

import httpx

from barco.mail.content import MAX_ATTACHMENT, archive_kdms, safe_parts, torrent_metadata
from barco.ingest.browser import open_ingest

BASE_DIR = PROJECT_ROOT
ARTIFACTS = BASE_DIR / 'automation_artifacts' / 'mail_agent'
DATABASE = ARTIFACTS / 'state.sqlite3'
GIB = 1024**3
logger = logging.getLogger('barco-mail-agent')


class Store:
    def __init__(self, path=DATABASE):
        path = Path(path)
        path.parent.mkdir(parents=True, exist_ok=True)
        self.db = sqlite3.connect(path, timeout=20)
        self.db.execute('PRAGMA journal_mode=WAL')
        self.db.executescript('''
            CREATE TABLE IF NOT EXISTS processed (key TEXT PRIMARY KEY);
            CREATE TABLE IF NOT EXISTS events (
                id INTEGER PRIMARY KEY, event_key TEXT UNIQUE NOT NULL,
                text TEXT NOT NULL, created_at TEXT NOT NULL, acknowledged INTEGER NOT NULL DEFAULT 0);
            CREATE TABLE IF NOT EXISTS downloads (
                hash TEXT PRIMARY KEY, name TEXT NOT NULL, completed INTEGER NOT NULL DEFAULT 0);
            CREATE TABLE IF NOT EXISTS retries (
                identity TEXT NOT NULL, uid TEXT NOT NULL, PRIMARY KEY(identity,uid));
        ''')
        self.db.commit()

    def has(self, key):
        return self.db.execute('SELECT 1 FROM processed WHERE key=?', (key,)).fetchone() is not None

    def done(self, key):
        with self.db:
            self.db.execute('INSERT OR IGNORE INTO processed VALUES (?)', (key,))

    def event(self, key, text):
        # The outbox stays local until the central Telegram bot acknowledges delivery.
        with self.db:
            self.db.execute('INSERT OR IGNORE INTO events(event_key,text,created_at) VALUES(?,?,?)',
                            (key, text[:3000], datetime.now(timezone.utc).isoformat()))
        logger.info('%s', text)

    def close(self):
        self.db.close()


def pending_events(path=DATABASE):
    if not Path(path).exists():
        return []
    store = Store(path)
    try:
        return [dict(zip(('id', 'text', 'created_at'), row)) for row in store.db.execute(
            'SELECT id,text,created_at FROM events WHERE acknowledged=0 ORDER BY id LIMIT 20')]
    finally:
        store.close()


def acknowledge_event(event_id, path=DATABASE):
    if not Path(path).exists():
        return
    store = Store(path)
    try:
        with store.db:
            store.db.execute('UPDATE events SET acknowledged=1 WHERE id=?', (event_id,))
    finally:
        store.close()


def load_config(path):
    config = json.loads(Path(path).read_text(encoding='utf-8'))
    for key in ('cinema', 'imap_host', 'imap_username_env', 'imap_password_env',
                'qbit_url', 'qbit_username_env', 'qbit_password_env', 'films_dir', 'keys_dir', 'allowed_senders'):
        if not config.get(key):
            raise ValueError('Missing mail agent config field: ' + key)
    for key, default, minimum, maximum in (('interval_seconds', 3600, 60, 86400),
                                          ('lookback_days', 7, 1, 365),
                                          ('reserve_gib', 100, 1, 10000)):
        value = config.setdefault(key, default)
        if type(value) is not int or not minimum <= value <= maximum:
            raise ValueError('Invalid config field: ' + key)
    url = urlsplit(config['qbit_url'])
    if url.scheme != 'http' or url.hostname not in ('127.0.0.1', 'localhost') or url.username:
        raise ValueError('qBittorrent API must use a local HTTP address')
    config.setdefault('require_mail_auth', True)
    config.setdefault('trusted_authserv_pattern', r'^mail-nwsmtp-mxfront-[a-z0-9-]+$')
    config['allowed_senders'] = [s.lower().strip() for s in config['allowed_senders']]
    re.compile(config['trusted_authserv_pattern'])
    return config


def credentials(config, kind):
    username = os.getenv(config[f'{kind}_username_env'], '')
    password = os.getenv(config[f'{kind}_password_env'], '')
    if not username or not password:
        raise ValueError(f'Missing {kind} credentials in environment')
    return username, password


def sender_allowed(message, config):
    sender = parseaddr(str(message.get('From', '')))[1].lower()
    if sender not in config['allowed_senders']:
        return False
    if not config['require_mail_auth']:
        return True
    # Trust only the first Authentication-Results header added by the receiving provider.
    # These are provider assertions, not independent DKIM signature verification.
    headers = message.get_all('Authentication-Results', [])
    if not headers:
        return False
    auth = str(headers[0])
    authserv = auth.split(';', 1)[0].strip().lower()
    if not re.fullmatch(config['trusted_authserv_pattern'], authserv):
        return False
    domain = re.escape(sender.rsplit('@', 1)[-1])
    return bool(re.search(r'\bdkim=pass\b[^;]*\bheader\.(?:d|i)=(?:[^;\s@]*@)?' + domain + r'(?=[;\s]|$)', auth, re.I))


def contained(path, parent):
    try:
        Path(path).resolve().relative_to(Path(parent).resolve())
        return True
    except ValueError:
        return False


class Qbit:
    def __init__(self, config):
        self.client = httpx.Client(base_url=config['qbit_url'].rstrip('/') + '/api/v2/',
                                   timeout=30, trust_env=False,
                                   headers={'Referer': config['qbit_url'].rstrip('/') + '/'})
        try:
            username, password = credentials(config, 'qbit')
            response = self.client.post('auth/login', data={'username': username, 'password': password})
            response.raise_for_status()
            if response.text.strip() != 'Ok.':
                raise ValueError('qBittorrent login failed')
            version = self.client.get('app/version')
            version.raise_for_status()
            if not version.text.strip().lstrip('v').startswith('4.6.'):
                raise ValueError('This pilot requires qBittorrent 4.6.x; other API versions need validation')
        except Exception:
            self.client.close()
            raise

    def all(self):
        response = self.client.get('torrents/info')
        response.raise_for_status()
        return response.json()

    def files(self, torrent_hash):
        response = self.client.get('torrents/files', params={'hash': torrent_hash})
        response.raise_for_status()
        return response.json()

    def delete(self, torrent_hash):
        response = self.client.post('torrents/delete', data={'hashes': torrent_hash, 'deleteFiles': 'true'})
        response.raise_for_status()

    def add(self, name, data, destination):
        response = self.client.post('torrents/add', files={'torrents': (name, data, 'application/x-bittorrent')},
                                    data={'savepath': str(destination), 'paused': 'false',
                                          'autoTMM': 'false', 'sequentialDownload': 'false',
                                          'contentLayout': 'Original'})
        response.raise_for_status()
        if response.text.strip() != 'Ok.':
            raise ValueError('qBittorrent rejected torrent attachment')

    def close(self):
        self.client.close()


def torrent_paths(qbit, torrent):
    base = Path(torrent['save_path']).resolve()
    result = set()
    for entry in qbit.files(torrent['hash']):
        parts = safe_parts(entry['name'])
        result.add((base.joinpath(*parts)).resolve())
    if not result:
        raise ValueError('Torrent file list is empty')
    return result


def is_complete(torrent):
    return (torrent.get('progress') == 1 and torrent.get('amount_left') == 0
            and torrent.get('completion_on', 0) > 0
            and torrent.get('state') in ('uploading', 'stalledUP', 'pausedUP', 'queuedUP', 'forcedUP'))


def cleanup_candidates(qbit, torrents, films):
    candidates = []
    for torrent in torrents:
        if not is_complete(torrent) or torrent.get('added_on', 0) <= 0:
            continue
        if 'keep' in [t.strip().lower() for t in torrent.get('tags', '').split(',')]:
            continue
        if not contained(torrent.get('save_path', ''), films):
            continue
        paths = torrent_paths(qbit, torrent)
        if not all(contained(p, films) for p in paths):
            continue
        # Reject shared files, including files used by manually added torrents.
        shared = False
        for other in torrents:
            if other['hash'] != torrent['hash'] and paths & torrent_paths(qbit, other):
                shared = True
                break
        if not shared:
            candidates.append(torrent)
    return sorted(candidates, key=lambda t: (t['added_on'], t['hash']))


def required_space(torrents, films, size, reserve):
    drive = Path(films).resolve().anchor
    outstanding = 0
    for torrent in torrents:
        save = Path(torrent.get('save_path', '')).resolve()
        if save.anchor == drive:
            remaining = int(torrent.get('amount_left', 0))
            if remaining <= 0 and torrent.get('progress', 0) < 1:
                # A newly added/checking torrent may not have published amount_left yet.
                remaining = int(torrent.get('total_size') or torrent.get('size') or 0)
                if remaining <= 0:
                    raise ValueError('An unfinished torrent has unknown size; wait for its metadata')
            outstanding += max(0, remaining)
    return reserve + size + outstanding


def ensure_space(qbit, films, size, reserve, apply, store, key, mutation_guard=None):
    torrents = qbit.all()
    required = required_space(torrents, films, size, reserve)
    usage = shutil.disk_usage(films)
    free = usage.free
    if required > usage.total:
        store.event('impossible-space:' + key,
                    'Загрузка отложена: объём загрузок и резерв превышают ёмкость диска.')
        return False
    if free >= required:
        return True
    candidates = cleanup_candidates(qbit, torrents, films)
    if not apply:
        names = ', '.join(t['name'] for t in candidates) or 'нет безопасных кандидатов'
        store.event('space:' + key, f'ОТЧЁТ: нужно {required/GIB:.2f} ГиБ, свободно {free/GIB:.2f} ГиБ. '
                    f'Завершённые загрузки по возрасту: {names}')
        return False
    for candidate in candidates:
        # Re-read state immediately before each destructive call.
        current = qbit.all()
        required = required_space(current, films, size, reserve)
        if shutil.disk_usage(films).free >= required:
            return True
        safe = cleanup_candidates(qbit, current, films)
        if not safe or safe[0]['hash'] != candidate['hash']:
            raise ValueError('Torrent state changed during cleanup; retry next cycle')
        if mutation_guard is not None:
            mutation_guard()
        logger.warning('DELETE WITH FILES: hash=%s name=%s', candidate['hash'], candidate['name'])
        qbit.delete(candidate['hash'])
        # qBittorrent deletes asynchronously. Do not continue to another deletion until confirmed.
        deadline = time.monotonic() + 30
        while time.monotonic() < deadline:
            remaining = qbit.all()
            if not any(t['hash'] == candidate['hash'] for t in remaining):
                current_free = shutil.disk_usage(films).free
                if current_free > free:
                    free = current_free
                    break
            time.sleep(0.5)
        else:
            raise ValueError('Deletion/free-space change not confirmed; cleanup stopped')
        store.event('deleted:' + candidate['hash'] + ':' + str(candidate['added_on']),
                    f"Очистка: удалён старый торрент с файлами: {candidate['name']}")
    return shutil.disk_usage(films).free >= required_space(qbit.all(), films, size, reserve)


class Agent:
    def __init__(self, config, store, apply=False, qbit=None):
        self.config, self.store, self.apply, self.qbit = config, store, apply, qbit
        self.mode = 'apply' if apply else ('preview' if qbit is not None else 'report')

    def emit(self, key, text):
        self.store.event(self.mode + ':' + key, self.config['cinema'] + ': ' + text)

    def process(self, raw, message_key):
        if self.store.has(self.mode + ':message:' + message_key):
            return True
        if len(raw) > 40 * 1024 * 1024:
            raise ValueError('Email exceeds size limit')
        message = BytesParser(policy=policy.default).parsebytes(raw)
        if not sender_allowed(message, self.config):
            logger.info('Skipped email: sender/authentication not allowed')
            self.store.done(self.mode + ':message:' + message_key)
            return True
        subject = ' '.join(str(message.get('Subject', '')).split())[:180]
        logger.info('Inspecting email: %s', subject)
        link_hosts = set()
        delivery_hosts = {'drive.google.com', 'disk.yandex.ru', 'disk.360.yandex.ru',
                          'dropmefiles.com', 'f.straight.pro'}
        for body in message.walk():
            if body.get_content_type() not in ('text/plain', 'text/html') or body.get_filename():
                continue
            body_bytes = body.get_payload(decode=True) or b''
            try:
                content = body_bytes.decode(body.get_content_charset() or 'utf-8', errors='replace')
            except LookupError:
                content = body_bytes.decode('utf-8', errors='replace')
            for url in re.findall(r'https?://[^\s<>"\x27]+', content):
                try:
                    host = urlsplit(url).hostname
                except ValueError:
                    continue
                if host in delivery_hosts:
                    link_hosts.add(host)
        if link_hosts:
            self.emit('manual-links:' + hashlib.sha256(raw).hexdigest(),
                      f'В письме «{subject}» есть ссылки на дополнительные материалы '
                      f'({", ".join(sorted(link_hosts))}); проверьте вручную. Агент обрабатывает только вложения.')
        handled = 0
        failures = False
        for part in message.walk():
            if part.is_multipart():
                continue
            filename = part.get_filename() or ''
            suffix = Path(filename).suffix.lower()
            if suffix not in ('.torrent', '.zip', '.rar', '.7z'):
                continue
            handled += 1
            try:
                self.process_attachment(part, filename, suffix)
            except Exception as exc:
                failures = True
                self.emit('attachment-error:' + message_key + ':' + str(handled),
                          f'Вложение «{filename[:180]}» из письма «{subject}» не обработано: ' + safe_error(exc))
        if not handled:
            logger.info('Skipped ordinary email: no supported attachments')
        if not failures:
            self.store.done(self.mode + ':message:' + message_key)
        return not failures

    def process_attachment(self, part, filename, suffix):
        data = part.get_payload(decode=True) or b''
        if len(data) > MAX_ATTACHMENT:
            raise ValueError('Attachment exceeds size limit')
        digest = hashlib.sha256(data).hexdigest()
        item_key = self.mode + ':attachment:' + digest
        if self.store.has(item_key):
            logger.info('Duplicate attachment skipped: %s', filename)
            return
        if suffix == '.torrent':
            metadata = torrent_metadata(data)
            hash_key = self.mode + ':torrent:' + metadata['infohash']
            if self.store.has(hash_key):
                self.store.done(item_key)
                return
            size_text = f"{metadata['size']/GIB:.2f} ГиБ"
            if not self.apply:
                self.emit(digest, f"ОТЧЁТ: торрент {metadata['name']}, {size_text}, "
                          f"файлов: {metadata['file_count']}. Скачивание и очистка не выполнялись.")
                if self.qbit:
                    ensure_space(self.qbit, Path(self.config['films_dir']), metadata['size'],
                                 self.config['reserve_gib']*GIB, False, self.store, digest)
            else:
                if self.qbit is None:
                    raise ValueError('qBittorrent is not connected')
                if any(t['hash'].lower() == metadata['infohash'] for t in self.qbit.all()):
                    self.emit(digest, f"Уже есть в qBittorrent: {metadata['name']}")
                else:
                    films = Path(self.config['films_dir'])
                    # The report on disk is informational, never a download permit.
                    # Hold the same workstation lock future import workers must use.
                    with instance_lock(ARTIFACTS.parent / 'transfer.lock'), open_ingest(self.config) as ingest:
                        ingest.require_idle()
                        if not ensure_space(self.qbit, films, metadata['size'], self.config['reserve_gib']*GIB,
                                            True, self.store, digest, mutation_guard=ingest.require_idle):
                            self.emit('space-blocked:' + digest, f"Загрузка отложена: недостаточно места для {metadata['name']}")
                            raise ValueError('Not enough disk space; attachment will be retried')
                        ingest.require_idle()
                        destination = films / (metadata['name'][:60] + '_' + metadata['infohash'][:12])
                        self.qbit.add('delivery.torrent', data, destination)
                    deadline = time.monotonic() + 20
                    while not any(t['hash'].lower() == metadata['infohash'] for t in self.qbit.all()):
                        if time.monotonic() >= deadline:
                            raise ValueError('Torrent addition not confirmed; retry next cycle')
                        time.sleep(0.5)
                    self.emit(digest, f"Начата загрузка: {metadata['name']} ({size_text})")
                    with self.store.db:
                        self.store.db.execute('INSERT OR IGNORE INTO downloads(hash,name) VALUES(?,?)',
                                              (metadata['infohash'], metadata['name']))
            self.store.done(hash_key)
        else:
            keys = archive_kdms(data, filename, self.config.get('seven_zip'))
            for name, content, metadata in keys:
                if self.apply:
                    keys_root = Path(self.config['keys_dir'])
                    directory = keys_root / digest[:20]
                    if not contained(directory, keys_root):
                        raise ValueError('KDM destination escapes keys directory')
                    directory.mkdir(parents=True, exist_ok=True)
                    destination = directory / name
                    if destination.is_symlink() or not contained(destination, keys_root):
                        raise ValueError('KDM destination is linked outside the keys directory')
                    if destination.exists():
                        if destination.read_bytes() != content:
                            raise ValueError('KDM destination exists with different contents')
                    else:
                        # Exclusive creation prevents replacement of an existing key.
                        created = False
                        try:
                            with destination.open('xb') as output:
                                created = True
                                output.write(content)
                        except BaseException:
                            if created and destination.exists():
                                destination.unlink()
                            raise
                self.emit('kdm:' + hashlib.sha256(content).hexdigest(),
                          ('Сохранён KDM: ' if self.apply else 'ОТЧЁТ KDM: ')
                          + metadata['ContentTitleText'] + '\nСрок: '
                          + metadata['ContentKeysNotValidBefore'] + ' — ' + metadata['ContentKeysNotValidAfter'])
        self.store.done(item_key)

    def completion_events(self):
        if not self.apply or self.qbit is None:
            return
        current = {t['hash'].lower(): t for t in self.qbit.all()}
        for torrent_hash, name in self.store.db.execute('SELECT hash,name FROM downloads WHERE completed=0').fetchall():
            if torrent_hash in current and is_complete(current[torrent_hash]):
                self.emit('complete:' + torrent_hash, 'Загрузка завершена: ' + name)
                with self.store.db:
                    self.store.db.execute('UPDATE downloads SET completed=1 WHERE hash=?', (torrent_hash,))

    def check_mail(self):
        username, password = credentials(self.config, 'imap')
        with imaplib.IMAP4_SSL(self.config['imap_host'], self.config.get('imap_port', 993), timeout=30) as mailbox:
            mailbox.login(username, password)
            status, _ = mailbox.select(self.config.get('imap_folder', 'INBOX'), readonly=True)
            if status != 'OK':
                raise ValueError('Cannot select IMAP folder')
            uidvalidity = mailbox.response('UIDVALIDITY')[1]
            identity = ':'.join((self.mode, self.config['imap_host'], username,
                                 self.config.get('imap_folder', 'INBOX'), str(uidvalidity)))
            date = datetime.now() - timedelta(days=self.config['lookback_days'])
            months = ('Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec')
            since = f'{date.day:02d}-{months[date.month-1]}-{date.year}'
            status, result = mailbox.uid('search', None, 'SINCE', since)
            if status != 'OK':
                raise ValueError('IMAP search failed')
            retries = [row[0].encode('ascii') for row in self.store.db.execute(
                'SELECT uid FROM retries WHERE identity=? ORDER BY length(uid),uid', (identity,))]
            retry_set = set(retries)
            new = [uid for uid in result[0].split() if uid not in retry_set
                   and not self.store.has(self.mode + ':message:' + identity + ':' + uid.decode('ascii'))]
            success = True
            for uid in new[:100] + retries[:100]:
                message_key = identity + ':' + uid.decode('ascii')
                if self.store.has(self.mode + ':message:' + message_key):
                    with self.store.db:
                        self.store.db.execute('DELETE FROM retries WHERE identity=? AND uid=?',
                                              (identity, uid.decode('ascii')))
                    continue
                with self.store.db:
                    self.store.db.execute('INSERT OR IGNORE INTO retries VALUES(?,?)',
                                          (identity, uid.decode('ascii')))
                status, size_result = mailbox.uid('fetch', uid, '(RFC822.SIZE)')
                if status != 'OK':
                    raise ValueError('IMAP size fetch failed')
                match = re.search(rb'RFC822.SIZE (\d+)', b' '.join(x for x in size_result if isinstance(x, bytes)))
                if not match or int(match[1]) > 40*1024*1024:
                    self.emit('large:' + message_key, 'Письмо слишком большое или размер не определён; требуется проверка')
                    self.store.done(self.mode + ':message:' + message_key)
                    continue
                status, header_result = mailbox.uid('fetch', uid,
                    '(BODY.PEEK[HEADER.FIELDS (FROM AUTHENTICATION-RESULTS)])')
                if status != 'OK':
                    raise ValueError('IMAP header fetch failed')
                headers = next((entry[1] for entry in header_result if isinstance(entry, tuple)), None)
                if headers is None:
                    raise ValueError('IMAP returned no headers')
                if not sender_allowed(BytesParser(policy=policy.default).parsebytes(headers), self.config):
                    self.store.done(self.mode + ':message:' + message_key)
                    continue
                status, response = mailbox.uid('fetch', uid, '(BODY.PEEK[])')
                if status != 'OK':
                    raise ValueError('IMAP message fetch failed')
                raw = next((entry[1] for entry in response if isinstance(entry, tuple)), None)
                if raw is None:
                    raise ValueError('IMAP returned no message body')
                try:
                    if self.process(raw, message_key):
                        with self.store.db:
                            self.store.db.execute('DELETE FROM retries WHERE identity=? AND uid=?',
                                                  (identity, uid.decode('ascii')))
                    else:
                        success = False
                except Exception as exc:
                    success = False
                    logger.error('Message processing failed (%s)', type(exc).__name__)
                    self.emit('error:' + message_key + ':' + type(exc).__name__,
                              'Вложение не обработано; повторим проверку. Причина: ' + safe_error(exc))
            return success


def safe_error(error):
    # IMAP and HTTP exceptions may contain credentials/URLs. Never log their raw representation.
    if isinstance(error, ValueError):
        return str(error)[:300]
    return type(error).__name__ + '; see agent configuration/network'


@contextmanager
def instance_lock(path):
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open('a+b') as handle:
        handle.seek(0)
        if os.name == 'nt':
            import msvcrt
            if handle.read(1) == b'':
                handle.write(b'0')
                handle.flush()
            handle.seek(0)
            msvcrt.locking(handle.fileno(), msvcrt.LK_NBLCK, 1)
        else:
            import fcntl
            fcntl.flock(handle.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
        try:
            yield
        finally:
            handle.seek(0)
            if os.name == 'nt':
                msvcrt.locking(handle.fileno(), msvcrt.LK_UNLCK, 1)
            else:
                fcntl.flock(handle.fileno(), fcntl.LOCK_UN)


def main():
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, 'reconfigure'):
            stream.reconfigure(encoding='utf-8', errors='replace')
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--config', default=str(config_path('mail_agent_config.json', BASE_DIR)))
    parser.add_argument('--eml-dir', type=Path, help='Inspect local EML files without network access')
    parser.add_argument('--once', action='store_true')
    parser.add_argument('--apply', action='store_true', help='Enable downloads, KDM writes and automatic deletion')
    parser.add_argument('--check-qbit', action='store_true', help='Include live disk/qBittorrent checks in report mode')
    args = parser.parse_args()
    ARTIFACTS.mkdir(parents=True, exist_ok=True)
    logging.basicConfig(level=logging.INFO, format='%(asctime)s %(levelname)s %(message)s', handlers=[
        logging.StreamHandler(), RotatingFileHandler(ARTIFACTS / 'mail_agent.log', maxBytes=5*1024*1024,
                                                     backupCount=5, encoding='utf-8')])
    logging.getLogger('httpx').setLevel(logging.WARNING)
    try:
        config = load_config(args.config)
        if args.eml_dir and (args.apply or args.check_qbit):
            raise ValueError('Offline EML mode cannot use --apply or --check-qbit')
        if args.apply or args.check_qbit:
            films, keys = Path(config['films_dir']), Path(config['keys_dir'])
            if os.name != 'nt' or films.drive.upper() != 'D:' or keys.drive.upper() != 'D:':
                raise ValueError('Live disk operations require Windows paths on drive D:')
            if not Path('D:/').exists():
                raise ValueError('Drive D: is missing')
            if films.resolve().drive.upper() != 'D:' or keys.resolve().drive.upper() != 'D:':
                raise ValueError('Films and keys must resolve to drive D:, not links to another drive')
            if films.resolve() == keys.resolve() or contained(keys, films) or contained(films, keys):
                raise ValueError('Films and keys directories must be separate')
            films.mkdir(parents=True, exist_ok=True)
            keys.mkdir(parents=True, exist_ok=True)
        with instance_lock(ARTIFACTS / 'agent.lock'):
            store = Store()
            try:
                while True:
                    qbit = None
                    try:
                        if args.apply or args.check_qbit:
                            try:
                                qbit = Qbit(config)
                            except Exception as exc:
                                store.event('qbit-error:' + datetime.now().strftime('%Y-%m-%d'),
                                            config['cinema'] + ': qBittorrent недоступен; KDM обрабатываются отдельно. '
                                            + safe_error(exc))
                        agent = Agent(config, store, args.apply, qbit)
                        if args.eml_dir:
                            rejected = False
                            for path in sorted(args.eml_dir.glob('*.eml')):
                                try:
                                    raw = path.read_bytes()
                                    if not agent.process(raw, 'offline:' + hashlib.sha256(raw).hexdigest()):
                                        rejected = True
                                except Exception as exc:
                                    rejected = True
                                    logger.error('EML rejected: %s', safe_error(exc))
                            if rejected:
                                return 1
                        else:
                            success = agent.check_mail()
                            agent.completion_events()
                            if args.once and not success:
                                return 1
                        logger.info('Mail check completed (%s)', agent.mode)
                    except Exception as exc:
                        logger.error('Mail cycle failed: %s', safe_error(exc))
                        store.event('cycle-error:' + datetime.now().strftime('%Y-%m-%d') + ':' + type(exc).__name__,
                                    config['cinema'] + ': ошибка почтового агента: ' + safe_error(exc))
                        if args.once or args.eml_dir:
                            return 1
                    finally:
                        if qbit:
                            qbit.close()
                    if args.once or args.eml_dir:
                        break
                    time.sleep(config['interval_seconds'])
            finally:
                store.close()
        return 0
    except KeyboardInterrupt:
        return 0
    except Exception as exc:
        logger.error('Agent stopped: %s', safe_error(exc))
        return 1


if __name__ == '__main__':
    raise SystemExit(main())
