"""Mac-side confirmed, one-shot guardian requests shared by admin and Telegram."""
import json
import os
import re
from pathlib import Path
import sqlite3
import time
from urllib.parse import urlsplit
from uuid import UUID, uuid4

import httpx

from barco.paths import PROJECT_ROOT, config_path
from barco.guardian.agent import tail_ip


def status_label(value):
    return {'idle': 'Готов к командам', 'running': 'Выполняется', 'waiting': 'Ожидание',
            'success': 'Завершено', 'failed': 'Ошибка', 'cancelled': 'Отменено',
            'interrupted': 'Прервано — нужна проверка', 'unknown': 'Не подтверждено',
            'starting': 'Запускается', 'already_running': 'Уже работает',
            'refused': 'Запрос отклонён'}.get(value, 'Неизвестное состояние')


def connection(root, cinema):
    path = config_path('guardian_connections.json', root)
    if not path.exists():
        raise ValueError('Агент восстановления ещё не подключён.')
    cfg = json.loads(path.read_text(encoding='utf-8-sig')).get(cinema)
    sites = json.loads(config_path('cinemas.json', root).read_text(encoding='utf-8'))
    if not cfg or cfg.get('enabled') is not True or cinema not in sites:
        raise ValueError('Агент восстановления ещё не подключён.')
    url = urlsplit(cfg.get('url', ''))
    host = tail_ip(url.hostname)
    if (url.scheme != 'http' or url.port != 8082 or url.path not in ('', '/') or url.query or url.fragment
            or url.username or url.password or host != urlsplit(sites[cinema]['api_url']).hostname):
        raise ValueError('Некорректный адрес агента восстановления.')
    token = os.getenv(cfg.get('token_env', ''), '')
    if len(token) != 64:
        raise ValueError('Отдельный токен агента восстановления не настроен на Mac.')
    return cfg['url'].rstrip('/'), token


async def remote_status(root, cinema):
    base, token = connection(root, cinema)
    async with httpx.AsyncClient(timeout=6, trust_env=False, follow_redirects=False) as client:
        response = await client.get(base + '/status', headers={'X-Guardian-Key': token})
        response.raise_for_status()
        value = response.json()
    if (value.get('protocol') != 1 or not isinstance(value.get('instance'), str)
            or type(value.get('api_reachable')) is not bool or type(value.get('managed')) is not bool
            or value.get('api_pid') is not None and type(value['api_pid']) is not int):
        raise ValueError('Агент не подтвердил поддерживаемый протокол.')
    # Explicit safe fields only: no forwarding of arbitrary remote payloads.
    if type(value.get('artifacts_writable')) is not bool:
        value['artifacts_writable'] = None
    candidate = value.get('update_candidate')
    if not (isinstance(candidate, dict) and set(candidate) == {'current','release','manifest_sha256'}
            and all(isinstance(candidate[k], str) and re.fullmatch(r'[A-Za-z0-9][A-Za-z0-9._-]{0,99}', candidate[k])
                    for k in ('current','release'))
            and isinstance(candidate['manifest_sha256'], str) and re.fullmatch(r'[0-9a-f]{64}', candidate['manifest_sha256'])):
        value['update_candidate'] = None
    rows = value.get('update_catalog')
    allowed = {'current': r'[A-Za-z0-9][A-Za-z0-9._-]{0,99}', 'release': r'[A-Za-z0-9][A-Za-z0-9._-]{0,99}',
               'commit': r'[0-9a-f]{40}', 'archive_sha256': r'[0-9a-f]{64}', 'manifest_sha256': r'[0-9a-f]{64}'}
    value['update_catalog'] = [
        row for row in rows if isinstance(row, dict) and set(row) == set(allowed)
        and all(isinstance(row[k], str) and re.fullmatch(pattern, row[k]) for k, pattern in allowed.items())
    ] if cinema == 'kozulka' and isinstance(rows, list) and len(rows) <= 20 else []
    return {k: value.get(k) for k in ('protocol','instance','api_reachable','api_status','api_pid',
                                      'managed','needs_review','blocked_reason','checked_at','artifacts_writable','update_candidate','update_catalog')}


def database(root):
    path = Path(root) / 'automation_artifacts' / 'guardian_control.sqlite3'
    path.parent.mkdir(parents=True, exist_ok=True)
    db = sqlite3.connect(path, timeout=5)
    db.row_factory = sqlite3.Row
    db.execute('''CREATE TABLE IF NOT EXISTS proposals (id TEXT PRIMARY KEY, cinema TEXT, action TEXT,
        recipient INTEGER, source TEXT, expires REAL, status TEXT, expected TEXT, result TEXT)''')
    db.commit()
    return db


async def propose(root, cinema, action, recipient, source, release=None):
    if action not in ('start', 'restart', 'update') or (action == 'update' and (cinema != 'kozulka' or source != 'admin')):
        raise ValueError('Неизвестная команда восстановления.')
    status = await remote_status(root, cinema)
    if action == 'update':
        package = (next((r for r in status['update_catalog'] if r['release'] == release), None)
                   if release else status.get('update_candidate'))
        if not package:
            raise ValueError('Выбранная версия недоступна на Guardian.')
        status['update_candidate'] = package
    elif release is not None:
        raise ValueError('Версия допустима только для обновления.')
    if action in ('restart', 'update') and (not status['managed'] or not status['api_reachable']
            or status['api_status'] not in ('idle','success','failed','cancelled') or status['needs_review']):
        raise ValueError('Перезапуск запрещён: API занят, не подтверждён или запущен не этим агентом.')
    identifier = uuid4().hex
    db = database(root)
    try:
        db.execute('INSERT INTO proposals VALUES(?,?,?,?,?,?,?,?,?)', (identifier, cinema, action,
                   recipient, source, time.time()+120, 'pending', json.dumps(status), None))
        db.commit()
    finally:
        db.close()
    if action == 'update':
        package = status['update_candidate']
        download = f" SHA-256 ZIP: {package['archive_sha256']}." if 'archive_sha256' in package else ''
        return {'id': identifier, 'cinema': cinema, 'action': action, 'expires_in': 120,
                'description': f"Обновление {package['current']} → {package['release']}. SHA-256 манифеста: {package['manifest_sha256']}.{download}"}
    return {'id': identifier, 'cinema': cinema, 'action': action, 'expires_in': 120,
            'description': 'Запустить API, только если он не работает.' if action == 'start' else
            'Перезапустить только свободный API. Выполняющиеся задания и таймеры блокируют перезапуск.'}


async def confirm(root, identifier, recipient, source, confirmation=None):
    db = database(root)
    try:
        db.execute('BEGIN IMMEDIATE')
        row = db.execute('SELECT * FROM proposals WHERE id=?', (identifier,)).fetchone()
        if (not row or row['recipient'] != recipient or row['source'] != source or row['status'] != 'pending'
                or row['expires'] < time.time()):
            raise ValueError('Подтверждение недоступно, устарело или уже использовано.')
        if source == 'admin':
            required = 'ОБНОВИТЬ API' if row['action'] == 'update' else 'ВОССТАНОВИТЬ API'
            if confirmation != required:
                raise ValueError('Неверная фраза подтверждения.')
        # Validate config before durable claim, then never retry the outbound POST.
        base, token = connection(root, row['cinema'])
        db.execute("UPDATE proposals SET status='submitting' WHERE id=?", (identifier,))
        db.commit()
        expected = json.loads(row['expected'])
        payload = {'request_id': str(UUID(identifier)), 'action': row['action'],
                   'expected_instance': expected['instance'], 'expected_pid': expected['api_pid']}
        if row['action'] == 'update':
            package = expected['update_candidate']
            payload.update(expected_release=package['release'], expected_current=package['current'],
                           expected_manifest=package['manifest_sha256'])
            if package.get('archive_sha256'):
                payload['expected_archive'] = package['archive_sha256']
        try:
            async with httpx.AsyncClient(timeout=160 if row['action'] == 'update' else 25, trust_env=False, follow_redirects=False) as client:
                response = await client.post(base + '/command', headers={'X-Guardian-Key': token}, json=payload)
                response.raise_for_status()
                value = response.json()
                if value.get('status') not in ('starting','already_running','refused','unknown','updated','rolled_back'):
                    raise ValueError('Unexpected guardian response')
                result = {k: value.get(k) for k in ('status','reason','retry_forbidden','commands_replayed')}
        except Exception:
            result = {'status': 'unknown', 'retry_forbidden': True,
                      'reason': 'Результат не подтверждён. Автоповтора нет; проверьте статус агента.'}
        with db:
            db.execute('UPDATE proposals SET status=?,result=? WHERE id=?',
                       (result['status'], json.dumps(result, ensure_ascii=False), identifier))
        return dict(result, cinema=row['cinema'], action=row['action'])
    except BaseException:
        db.rollback()
        raise
    finally:
        db.close()


async def telegram_callback(update, cinemas):
    from telegram import InlineKeyboardButton, InlineKeyboardMarkup
    query = update.callback_query
    user = update.effective_user
    if (not user or not query.message or query.message.chat.type != 'private'
            or query.message.chat.id != user.id):
        await query.answer('Только в личном чате', show_alert=True)
        return
    await query.answer()
    parts = query.data.split(':')
    try:
        if len(parts) != 3:
            raise ValueError('Неизвестная команда.')
        _, action, target = parts
        if action == 'confirm':
            result = await confirm(PROJECT_ROOT, target, user.id, 'telegram')
            await query.edit_message_text('Восстановление API: ' + json.dumps(result, ensure_ascii=False)
                                         + '\nЭто не подтверждение готовности проектора.')
            return
        if target not in cinemas:
            raise ValueError('Кинотеатр не найден.')
        if action == 'status':
            status = await remote_status(PROJECT_ROOT, target)
            await query.edit_message_text(f"Агент восстановления — {cinemas[target]['label']}\n"
                f"API: {status_label(status['api_status'])}\nУправляется агентом: {'да' if status['managed'] else 'нет'}\n"
                f"Требуется проверка: {'да' if status['needs_review'] else 'нет'}\nПричина: {status['blocked_reason'] or 'нет'}")
            return
        proposal = await propose(PROJECT_ROOT, target, action, user.id, 'telegram')
        await query.edit_message_text(f"Восстановление API — {cinemas[target]['label']}\n"
            + proposal['description'] + '\nПодтверждение действует 2 минуты. Команды проектору не повторяются.',
            reply_markup=InlineKeyboardMarkup([[InlineKeyboardButton('Подтвердить восстановление',
                callback_data='gc:confirm:' + proposal['id'])], [InlineKeyboardButton('Отмена', callback_data='main')]]))
    except ValueError as error:
        await query.edit_message_text(str(error))
    except Exception:
        await query.edit_message_text('Агент восстановления недоступен. Проверьте его установку, Tailscale и отдельный токен.')
