"""MAX observation only. No projector API, controls, sends or read acknowledgements."""
import argparse
import asyncio
from contextlib import contextmanager
import importlib.metadata
import json
import logging
import os
from pathlib import Path
import re
import shutil
import sys
from datetime import datetime
from types import SimpleNamespace
from uuid import uuid4

from barco.paths import PROJECT_ROOT, config_path
from barco.observer.rules import classify, PROFILES
from barco.observer.store import ObserverStore
from barco.observer.compat import observation_client, ADAPTER_VERSION
from barco.observer.labels import dialog_labels
from barco.observer.policy import CINEMA_PROFILES, configured_target, confirmation_is_dry_run

VERSION = '2.5.0'


def validation_summary(error):
    """Only schema identifiers and error codes; never input/context/raw error text."""
    if type(error).__name__ != 'ValidationError':
        return []
    def identifier(value):
        return value if isinstance(value, str) and re.fullmatch(r'[A-Za-z_][A-Za-z_0-9]{0,63}', value) else '*'
    try:
        entries = error.errors(include_input=False, include_context=False, include_url=False)
        result = ['Schema: ' + identifier(getattr(error, 'title', None))]
        for item in entries[:12]:
            fields = '.'.join(identifier(value) for value in item.get('loc', ())[:8]) or '(root)'
            result.append(fields + ': ' + identifier(item.get('type')))
        return result
    except Exception:
        return ['Schema details unavailable; raw error suppressed.']


def load_config(path):
    config = json.loads(Path(path).read_text(encoding='utf-8-sig'))
    if config.get('mode') != 'observe':
        raise ValueError('Only mode=observe is supported')
    chats = config.get('chats')
    if not isinstance(chats, dict):
        raise ValueError('chats must map signed chat IDs to cinema labels')
    for key, label in chats.items():
        if str(int(key)) != key or not isinstance(label, str) or not label.strip():
            raise ValueError('Invalid chat mapping')
    profiles = config.setdefault('chat_profiles', {})
    if not isinstance(profiles, dict) or set(profiles) - set(chats):
        raise ValueError('chat_profiles must refer only to allowed chats')
    if any(not isinstance(value, str) or value not in PROFILES for value in profiles.values()):
        raise ValueError('Invalid chat rules profile')
    if type(config.setdefault('confirmations_enabled', False)) is not bool:
        raise ValueError('confirmations_enabled must be boolean')
    if type(config.setdefault('confirmation_dry_run', True)) is not bool:
        raise ValueError('confirmation_dry_run must be boolean')
    targets = config.setdefault('chat_cinemas', {})
    if not isinstance(targets, dict) or set(targets) - set(chats):
        raise ValueError('chat_cinemas must refer only to allowed chats')
    for chat, cinema in targets.items():
        if not isinstance(cinema, str) or CINEMA_PROFILES.get(cinema) != profiles.get(chat, 'lukoyanov'):
            raise ValueError('Cinema and rules profile must match')
    live = config.setdefault('confirmation_live_cinemas', [])
    if (not isinstance(live, list) or any(not isinstance(item, str) or item not in CINEMA_PROFILES for item in live)
            or len(set(live)) != len(live) or set(live) - set(targets.values())):
        raise ValueError('Live confirmations must refer to explicitly configured cinemas')
    for key, default, low, high in [('interval_seconds', 30, 30, 3600),
                                   ('max_age_seconds', 300, 30, 3600)]:
        value = config.setdefault(key, default)
        if type(value) is not int or not low <= value <= high:
            raise ValueError('Invalid ' + key)
    directory = Path(config.get('session_dir', '')).expanduser()
    if not directory.is_absolute():
        raise ValueError('session_dir must be an absolute path to the existing Hub session')
    config['session_dir'] = directory
    return config


def check_library():
    if importlib.metadata.version('maxapi-python') != VERSION:
        raise ValueError('Expected maxapi-python ' + VERSION)
    from pymax import WebClient, ExtraConfig
    return observation_client(WebClient), ExtraConfig


class NoQR:
    async def show_qr(self, qr_url):
        raise RuntimeError('Restore only: authorize separately in Messenger Hub')


class LocalQR:
    async def show_qr(self, qr_url):
        import qrcode
        print('Отсканируйте QR в MAX на телефоне. Не пересылайте QR и не сохраняйте его в общий доступ.')
        qr = qrcode.QRCode(border=2)
        qr.add_data(qr_url)
        qr.make(fit=True)
        qr.print_ascii(tty=False)


def new_session_directory():
    path = PROJECT_ROOT / 'automation_artifacts' / 'max_observer' / 'sessions' / uuid4().hex
    path.mkdir(parents=True, mode=0o700, exist_ok=False)
    path.chmod(0o700)
    return path


def save_session_config(path, directory):
    """Only called after successful new login/list; preserve all other config fields."""
    path = Path(path)
    data = json.loads(path.read_text(encoding='utf-8-sig'))
    data['session_dir'] = str(directory)
    backup = path.with_name(path.name + '.backup-' + datetime.now().strftime('%Y%m%d-%H%M%S')
                            + '-' + uuid4().hex[:8])
    shutil.copyfile(path, backup)
    backup.chmod(0o600)
    temporary = path.with_name(path.name + '.tmp')
    temporary.write_text(json.dumps(data, ensure_ascii=False, indent=2) + '\n', encoding='utf-8')
    temporary.chmod(0o600)
    temporary.replace(path)


def history_message(raw, chat):
    # CHAT_HISTORY can omit chatId; bind only to the explicitly requested chat.
    actual = getattr(raw, 'chat_id', None)
    if actual is not None and actual != chat:
        raise ValueError('History response belongs to a different chat')
    return SimpleNamespace(id=raw.id, chat_id=chat, text=getattr(raw, 'text', ''),
                           time=getattr(raw, 'time', None), link=getattr(raw, 'link', None),
                           attaches=getattr(raw, 'attaches', None))


@contextmanager
def session_lock(directory):
    # Same lock as Hub: never let two processes use the same session concurrently.
    import fcntl
    with (directory / 'poc.lock').open('a+b') as handle:
        fcntl.flock(handle, fcntl.LOCK_EX | fcntl.LOCK_NB)
        try:
            yield
        finally:
            fcntl.flock(handle, fcntl.LOCK_UN)


def refreshed_config(config, path):
    fresh = load_config(path)
    if fresh['session_dir'] != config['session_dir'] or set(fresh['chats']) != set(config['chats']):
        raise ValueError('Session/chat allowlist changed; restart observer explicitly')
    return fresh


async def observe(config, once=False, list_chats=False, authorize=False, config_file=None):
    WebClient, ExtraConfig = check_library()
    directory = config['session_dir']
    if authorize and (directory / 'web.db').exists():
        raise ValueError('New authorization must use a new empty session directory')
    if not authorize and not (directory / 'web.db').is_file():
        raise ValueError('Existing Hub web.db session required; no automatic login')
    logging.getLogger('pymax').disabled = True
    client = WebClient(work_dir=str(directory), session_name='web.db',
                       qr_provider=LocalQR() if authorize else NoQR(),
                       extra_config=ExtraConfig(reconnect=False, relogin=False, telemetry=False,
                                               log_level='CRITICAL', request_timeout=20))
    client.observer_allowed_chats = None if list_chats else set(config['chats'])
    store = None
    try:
        print('MAX stage: QR authorization' if authorize else 'MAX stage: connect / restore session', flush=True)
        await asyncio.wait_for(client.connect(), timeout=120)
        if list_chats:
            print('MAX stage: fetch chat list', flush=True)
            print('Private terminal only: chat IDs and titles; do not paste this list publicly.')
            chats = await client.fetch_chats()
            labels = await dialog_labels(client, chats)
            for chat in chats:
                print(f'{chat.id}\t{labels[chat.id]}')
            print('This page may not include all chats.')
            return
        store = ObserverStore()
        for chat in config['chats']:
            print('MAX stage: validate selected chat', flush=True)
            selected = await client.get_chat(int(chat))
            if selected is None or selected.id != int(chat):
                raise ValueError('Selected chat not confirmed')
        while True:
            if config_file is not None:
                config = refreshed_config(config, config_file)
            for chat, label in config['chats'].items():
                print('MAX stage: fetch selected chat history', flush=True)
                raw = await client.fetch_history(chat_id=int(chat), backward=100, interactive=False)
                messages = [history_message(item, int(chat)) for item in raw]
                store.ingest(chat, label, messages, max_age=config['max_age_seconds'], limit=100,
                             profile=config.get('chat_profiles', {}).get(chat, 'lukoyanov'),
                             cinema=configured_target(config, chat),
                             dry_run=confirmation_is_dry_run(config, chat))
            print('Observation check completed; no projector actions. Telegram delivery requires the bot.')
            if once:
                return
            await asyncio.sleep(config['interval_seconds'])
    finally:
        if store:
            store.close()
        stats = getattr(client, 'observer_compat_stats', None)
        if stats is not None:
            print(f'MAX adapter v{ADAPTER_VERSION}: responses={stats["responses"]}, '
                  f'unsupported_keyboards={stats["keyboards"]}', flush=True)
        await asyncio.wait_for(client.close(), timeout=10)


def api_error_type():
    # Optional SDK: offline tests and the Telegram environment need not install it.
    try:
        from pymax.exceptions import ApiError
    except ImportError:
        return ()
    return ApiError


def recoverable_error(error):
    if isinstance(error, (ConnectionError, TimeoutError, OSError, EOFError)):
        return True
    if not isinstance(error, api_error_type()):
        return False
    # SDK explicitly identifies revoked tokens by these codes. Never reset a
    # session or retry authorization failures as if they were transport errors.
    fatal = {'FAIL_LOGIN_TOKEN', 'FAIL_LOGOUT_ALL', 'INVALID_TOKEN', 'TOKEN_EXPIRED',
             'SESSION_REVOKED', 'SESSION_EXPIRED', 'UNAUTHORIZED', 'AUTH_REQUIRED',
             'AUTH_FAILED', 'ACCESS_DENIED', 'FORBIDDEN'}
    codes = (getattr(error, 'error', None), getattr(error, 'message', None))
    return not any(isinstance(code, str) and code.upper() in fatal for code in codes)


async def observe_resilient(config, **kwargs):
    """Restore the same session after transport loss; never authorize or resend actions."""
    delay = 5
    while True:
        try:
            return await observe(config, **kwargs)
        except Exception as error:
            if not recoverable_error(error):
                raise
            print(f'MAX connection interrupted ({type(error).__name__}); '
                  f'restore-only retry in {delay}s. No control requests.', flush=True)
            await asyncio.sleep(delay)
            delay = min(delay * 2, 120)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--config', default=str(config_path('max_observer_config.json')))
    parser.add_argument('--check', action='store_true', help='SDK import/version only; no account or network')
    parser.add_argument('--preview', help='Classify one example offline, without account access')
    parser.add_argument('--profile', choices=sorted(PROFILES), default='lukoyanov',
                        help='Rules profile for offline --preview only')
    parser.add_argument('--allow-account-access', action='store_true')
    parser.add_argument('--service', action='store_true',
                        help='Background restore-only mode; requires installed local consent')
    parser.add_argument('--list-chats', action='store_true')
    parser.add_argument('--once', action='store_true')
    parser.add_argument('--authorize', action='store_true',
                        help='Explicit QR login in a NEW separate session, then list chat metadata')
    args = parser.parse_args()
    try:
        if args.preview is not None:
            decision = classify(args.preview, profile=args.profile)
            print(decision.description if decision else 'Не относится к разрешённым шаблонам.')
            print('Действия НЕ выполнялись.')
            return 0
        if args.check:
            check_library()
            print('PyMax 2.5.0 import/version OK; no account access or network.')
            return 0
        config = load_config(args.config)
        if not config['chats'] and not (args.list_chats or args.authorize):
            raise ValueError('Configure allowed chats first')
        if sys.platform != 'darwin':
            raise ValueError('This Hub session adapter currently supports macOS only')
        service = args.service
        if service and (config.get('background_account_access') is not True
                        or args.authorize or args.list_chats or args.once):
            raise PermissionError('Service requires explicit background consent; observation only')
        if not args.allow_account_access or (not service and
                                             (not sys.stdin.isatty() or not sys.stdout.isatty())):
            raise PermissionError('Interactive terminal and --allow-account-access required')
        print(f'MAX observer adapter v{ADAPTER_VERSION}. Unofficial MAX client. '
              'Reads selected chats; Telegram notices contain message text.')
        if args.authorize:
            print('Будет создана НОВАЯ QR-сессия. Сессия Hub не удаляется. '
                  'После успешного входа и списка чатов путь в конфиге переключится на новую сессию.')
        if not service and input('Для чтения аккаунта введите ПОДКЛЮЧИТЬ: ') != 'ПОДКЛЮЧИТЬ':
            return 1
        os.umask(0o077)
        if args.authorize:
            config['session_dir'] = new_session_directory()
        with session_lock(config['session_dir']):
            runner = observe if args.once or args.list_chats or args.authorize else observe_resilient
            asyncio.run(runner(config, once=args.once, list_chats=args.list_chats or args.authorize,
                               authorize=args.authorize, config_file=None if args.authorize or args.list_chats else args.config))
        if args.authorize:
            save_session_config(args.config, config['session_dir'])
            print('Новая сессия сохранена и выбрана в конфиге; резервная копия конфига создана. '
                  'Наблюдение не запущено, Hub не изменён.')
        return 0
    except KeyboardInterrupt:
        return 130
    except Exception as error:
        # Do not expose SDK errors: they can contain credentials or message contents.
        print(f'Observer stopped ({type(error).__name__}). Check config/session/SDK; '
              'no projector actions were sent.', file=sys.stderr)
        for line in validation_summary(error):
            print(line, file=sys.stderr)
        return 1


if __name__ == '__main__':
    sys.exit(main())
