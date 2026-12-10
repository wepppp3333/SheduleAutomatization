"""Torrent/DCP/Ingest report with optional Storage scanning; never imports."""
from barco.paths import PROJECT_ROOT, config_path
import argparse
from datetime import datetime, timezone
import hashlib
import json
import logging
from logging.handlers import RotatingFileHandler
import os
import re
from pathlib import Path
import sys
import time
from urllib.parse import unquote, urlsplit
from uuid import UUID

from defusedxml import ElementTree as ET

from barco.ingest.browser import BUSY, IngestUnavailable, open_ingest, projector_url, require_idle
from barco.mail.agent import Qbit, Store, contained, instance_lock, is_complete
from barco.mail.content import safe_parts

BASE_DIR = PROJECT_ROOT
ARTIFACTS = BASE_DIR / 'automation_artifacts' / 'ingest_report'
logger = logging.getLogger('ingest-report')
MAX_XML = 4 * 1024 * 1024


def key_policy(storage_status=None):
    """KDM affects playback, never the transfer/queue interlock.

    An absent observation stays unknown, not missing or valid.
    """
    values = storage_status if isinstance(storage_status, list) else [storage_status]
    statuses = {' '.join(value.casefold().split()) for value in values if isinstance(value, str)}
    key_status = 'not_checked'
    warnings = []
    if 'missing key' in statuses:
        key_status = 'missing'
        warnings.append('Ключ отсутствует: это не блокирует импорт, но показ пока не готов.')
    elif 'not encrypted' in statuses:
        key_status = 'not_required'
    if 'missing asset' in statuses:
        warnings.append('Missing asset: предупреждение о зависимостях OV/VF, не блокирует импорт; показ не проверен.')
    return {'status': key_status, 'required_for_import': False,
            'playback_ready': False if key_status == 'missing' else None,
            'warnings': warnings}


def load_config(path):
    value = json.loads(Path(path).read_text(encoding='utf-8'))
    for key in ('cinema', 'qbit_url', 'qbit_username_env', 'qbit_password_env', 'films_dir'):
        if not isinstance(value.get(key), str) or not value[key].strip():
            raise ValueError('Missing report config field: ' + key)
    url = urlsplit(value['qbit_url'])
    if url.scheme != 'http' or url.hostname not in ('127.0.0.1', 'localhost') or url.username:
        raise ValueError('qBittorrent API must use a local HTTP address')
    interval = value.setdefault('interval_seconds', 60)
    if type(interval) is not int or not 30 <= interval <= 3600:
        raise ValueError('Invalid report interval')
    reserve = value.setdefault('projector_reserve_gib', 100)
    if type(reserve) is not int or reserve < 0:
        raise ValueError('projector_reserve_gib must be a non-negative integer')
    value.setdefault('import_enabled', False)
    if type(value['import_enabled']) is not bool:
        raise ValueError('import_enabled must be boolean')
    groups = value.setdefault('import_film_groups', {})
    if not isinstance(groups, dict):
        raise ValueError('import_film_groups must map CPL UUIDs to film labels')
    normalised = {}
    for cpl, label in groups.items():
        target = str(UUID(cpl.casefold().removeprefix('urn:uuid:')))
        if not isinstance(label, str) or not label.strip():
            raise ValueError('Empty import film group')
        if target in normalised:
            raise ValueError('Duplicate CPL in import film groups')
        normalised[target] = label.strip()
    value['import_film_groups'] = normalised
    batch_interval = value.setdefault('batch_import_interval_seconds', 7200)
    if type(batch_interval) is not int or not 60 <= batch_interval <= 86400:
        raise ValueError('batch_import_interval_seconds must be an integer between 60 and 86400')
    value.setdefault('browser_headless', False)
    if type(value['browser_headless']) is not bool:
        raise ValueError('Invalid browser_headless setting')
    value.setdefault('scan_storage', False)
    if type(value['scan_storage']) is not bool:
        raise ValueError('Invalid scan_storage setting')
    source = value.setdefault('storage_source_label', 'FTP NEW PC')
    if not isinstance(source, str) or not source.strip() or source.strip() in ('Select a source', '--- All locations ---'):
        raise ValueError('A specific Storage source label is required')
    value['storage_source_label'] = source.strip()
    scan_interval = value.setdefault('storage_scan_interval_seconds', 300)
    if type(scan_interval) is not int or scan_interval < 60:
        raise ValueError('Invalid Storage scan interval')
    return value


def xml_root(path):
    if path.stat().st_size > MAX_XML:
        raise ValueError('DCP XML exceeds report limit')
    return ET.fromstring(path.read_bytes())


def direct_text(root, name):
    return next((child.text.strip() for child in root
                 if child.tag.rsplit('}', 1)[-1] == name and child.text), '')


def local_packages(qbit, torrent, films):
    """Use actual file paths, not the torrent's editable display name."""
    save = Path(torrent.get('save_path', '')).resolve()
    if not contained(save, films):
        raise ValueError('Папка торрента находится вне films_dir')
    files = qbit.files(torrent['hash'])
    if not isinstance(files, list) or not files or len(files) > 20000:
        raise ValueError('Не удалось получить полный список файлов торрента')
    resolved = []
    for item in files:
        if item.get('progress') != 1 or item.get('priority', 1) == 0:
            raise ValueError('Есть недокачанные или исключённые из скачивания файлы')
        size = item.get('size')
        if type(size) is not int or size < 0:
            raise ValueError('Неизвестный размер файла')
        path = save.joinpath(*safe_parts(item['name'])).resolve()
        if not contained(path, films) or not contained(path, save):
            raise ValueError('Путь файла выходит за пределы папки скачивания')
        if not path.is_file() or path.stat().st_size != size:
            raise ValueError('Файл отсутствует или размер отличается от торрент-метаданных')
        resolved.append(path)
    assetmaps = [path for path in resolved if path.name.upper() in ('ASSETMAP', 'ASSETMAP.XML')]
    if not assetmaps:
        raise ValueError('DCP ASSETMAP не найден среди файлов торрента')
    packages = []
    budget = 16 * 1024 * 1024
    for assetmap in assetmaps:
        root = xml_root(assetmap)
        assetmap_id = direct_text(root, 'Id')
        if root.tag.rsplit('}', 1)[-1] != 'AssetMap' or not assetmap_id:
            raise ValueError('Некорректный DCP ASSETMAP')
        chunks = [node.text for node in root.iter()
                  if node.tag.rsplit('}', 1)[-1] == 'Path' and node.text]
        if not chunks:
            raise ValueError('В ASSETMAP нет списка файлов пакета')
        for chunk in chunks:
            target = assetmap.parent.joinpath(*safe_parts(unquote(chunk.strip()))).resolve()
            if not contained(target, assetmap.parent) or target not in resolved:
                raise ValueError('ASSETMAP ссылается на отсутствующий или внешний файл')
        pkl_ids, cpl_ids = [], []
        # Bounded metadata inspection only; no MXF hashing or full disk traversal.
        for path in resolved:
            if path.parent != assetmap.parent or path.suffix.lower() != '.xml' or path == assetmap:
                continue
            size = path.stat().st_size
            budget -= size
            if size > MAX_XML or budget < 0:
                raise ValueError('Превышен лимит XML-метаданных для отчёта')
            try:
                element = xml_root(path)
            except ET.ParseError:
                continue
            kind = element.tag.rsplit('}', 1)[-1]
            item_id = direct_text(element, 'Id')
            if kind == 'PackingList' and item_id:
                pkl_ids.append(item_id)
            elif kind == 'CompositionPlaylist' and item_id:
                cpl_ids.append(item_id)
        if not pkl_ids:
            raise ValueError('DCP PackingList не найден или не прочитан')
        packages.append({'folder': assetmap.parent.name, 'path': str(assetmap.parent),
                         'local_bytes': sum(path.stat().st_size for path in resolved
                                            if contained(path, assetmap.parent)),
                         'assetmap_id': assetmap_id, 'pkl_ids': sorted(set(pkl_ids)),
                         'cpl_ids': sorted(set(cpl_ids))})
    return packages


def build_report(qbit, films, snapshot, cinema, storage_observations=None):
    """Optional per-CPL UI observations annotate keys; never authorize an import."""
    torrents = qbit.all()
    if not isinstance(torrents, list):
        raise ValueError('Некорректный список торрентов')
    report = {'mode': 'report-only', 'cinema': cinema,
              'created_at': datetime.now(timezone.utc).isoformat(), 'ingest': snapshot,
              'storage_scanned': False, 'content_verified': False,
              'torrent_check_ok': True, 'queue_reason': None,
              'active_torrents': [], 'packages': [], 'rejected': []}
    queue_ok = False
    try:
        require_idle(snapshot)
        queue_ok = True
    except IngestUnavailable as error:
        report['queue_reason'] = str(error)
    for torrent in torrents:
        if not is_complete(torrent):
            report['active_torrents'].append({'hash': torrent.get('hash', ''),
                'name': torrent.get('name', ''), 'state': torrent.get('state', 'unknown')})
    no_downloads = not report['active_torrents']
    report['download_allowed'] = queue_ok
    report['ready_for_scan'] = queue_ok and no_downloads
    report['transfer_conflict'] = bool(snapshot and not queue_ok and report['active_torrents'])
    for torrent in torrents:
        if not is_complete(torrent):
            continue
        try:
            packages = local_packages(qbit, torrent, Path(films).resolve())
            for package in packages:
                package.update(torrent_hash=torrent['hash'],
                               status='ready_for_scan' if report['ready_for_scan'] else 'waiting')
                # Attach key information only to the exact composition, not by title.
                observations = {key.casefold().removeprefix('urn:uuid:'): value
                                for key, value in (storage_observations or {}).items()}
                package['compositions'] = [
                    {'cpl_id': cpl_id,
                     'visible_in_storage': cpl_id.casefold().removeprefix('urn:uuid:') in observations,
                     'key': key_policy(observations.get(cpl_id.casefold().removeprefix('urn:uuid:')))}
                    for cpl_id in package['cpl_ids']]
                package['key_required_for_import'] = False
                package['playback_ready'] = (
                    False if any(cpl['key']['status'] == 'missing'
                                 for cpl in package['compositions']) else None)
                # Queue history is not proof of current presence in Content.
                identities = set(package['cpl_ids'] + package['pkl_ids'])
                package['queue_matches'] = [
                    {'job_id': job['job_id'], 'state': job['state']}
                    for job in (snapshot or {}).get('jobs', [])
                    if job.get('item_id', '').removeprefix('urn:uuid:') in {
                        value.removeprefix('urn:uuid:') for value in identities}]
                if any(job['state'] in BUSY for job in package['queue_matches']):
                    package['status'] = 'already_in_ingest'
                elif storage_observations is not None and report['ready_for_scan']:
                    if not package['compositions'] or not all(cpl['visible_in_storage'] for cpl in package['compositions']):
                        package['status'] = 'not_fully_visible_in_storage'
                    else:
                        package['status'] = 'visible_in_storage_needs_content_and_space_check'
                report['packages'].append(package)
        except Exception as error:
            # Never include raw network exceptions or tracker URLs in a report.
            reason = str(error) if isinstance(error, ValueError) else type(error).__name__
            report['rejected'].append({'name': torrent.get('name', ''), 'reason': reason[:250]})
    return report


def annotate_content_space(report, observation, reserve_gib=100):
    """Display-space estimates are advisory; never an import authorization."""
    content = observation['content']
    ids = {value.casefold().removeprefix('urn:uuid:') for value in content['items']}
    complete = content.get('complete') is True
    report['content_verified'] = complete
    needed = 0
    sizes_known = True
    for package in report['packages']:
        compositions = package['compositions']
        for cpl in compositions:
            present = cpl['cpl_id'].casefold().removeprefix('urn:uuid:') in ids
            cpl['present_in_content'] = True if present else False if complete else None
        present = bool(compositions) and all(cpl['present_in_content'] is True for cpl in compositions)
        package['content_status'] = ('already_present' if present else
                                     'not_fully_present' if complete else 'unknown')
        if present:
            package['status'] = 'already_in_content'
        else:
            size = package.get('local_bytes')
            if type(size) is not int or size < 0:
                sizes_known = False
            else:
                needed += size
    match = re.fullmatch(r'\s*(\d+(?:[.,]\d+)?)\s*(GB|TB|GiB|TiB)\s*', observation['free_text'])
    free = None
    if match:
        scale = {'GB': 10**9, 'TB': 10**12, 'GiB': 2**30, 'TiB': 2**40}[match[2]]
        # Allow for display rounding; do not overstate the available capacity.
        free = max(0, int((float(match[1].replace(',', '.')) - .01) * scale))
    report['projector_space'] = {'free_bytes_lower_bound': free,
        'required_bytes_upper_bound': needed if sizes_known else None,
        'reserve_bytes': int(reserve_gib * 2**30),
        'status': 'unknown', 'estimate_only': True}
    if free is not None and sizes_known and complete:
        report['projector_space']['status'] = ('sufficient_estimate' if free >= needed + int(reserve_gib * 2**30)
                                                else 'insufficient_estimate')


def report_text(report):
    queue = report['ingest']
    lines = [f"Отчёт импорта — {report['cinema']}", 'Режим отчёта: импорт НЕ запускается.',
             'Missing key не блокирует импорт: KDM проверяется отдельно для показа.']
    if queue:
        lines.append('Ingest: ' + ', '.join(f'{key}={value}' for key, value in queue['counts'].items()))
        if not queue['jobs'] and queue.get('empty_confirmed') is True:
            lines.append('Пустая очередь Ingest подтверждена сообщением Barco и шестью нулевыми счётчиками.')
    else:
        lines.append('Ingest: состояние неизвестно.')
    lines.extend([
        (f"Незавершённых/неподтверждённых торрентов: {len(report['active_torrents'])}"
         if report.get('torrent_check_ok', True) else 'Торренты: состояние неизвестно'),
        'Новые скачивания агентом: ' + ('разрешены на момент проверки' if report['download_allowed'] else 'ЗАБЛОКИРОВАНЫ'),
        'Передача пакетов: ' + ('можно проверять Storage' if report['ready_for_scan'] else 'ожидание / блокировка'),
    ])
    if report.get('queue_reason'):
        lines.append('Причина блокировки: ' + report['queue_reason'])
    storage = report.get('storage')
    if storage:
        lines.append(f"Storage: {storage['source']}; проверка {storage['observed_at']}; "
                     + ('новое сканирование' if report.get('storage_scan_performed') else 'сохранённый результат'))
    else:
        lines.append('Storage не сканировался: ' + report.get('storage_reason', 'сканирование не включено'))
    if report.get('transfer_conflict'):
        lines.append('КОНФЛИКТ: импорт занят/не подтверждён и есть незавершённые торренты. '
                     'Уже запущенные вручную загрузки автоматически не останавливались.')
    lines.append('Content: ' + ('полный список CPL проверен по ID' if report.get('content_verified')
                               else 'полнота списка не подтверждена'))
    if report.get('content_space_reason'):
        lines.append(report['content_space_reason'])
    space = report.get('projector_space')
    if space:
        lines.append('Место на проекторе: ' + space['status'] + '; свободно не менее ' +
                     (f"{space['free_bytes_lower_bound'] / 2**30:.2f} ГиБ" if space['free_bytes_lower_bound'] is not None else 'неизвестно') +
                     f"; резерв {space['reserve_bytes'] / 2**30:.0f} ГиБ; оценка, не разрешение импорта.")
        if space['required_bytes_upper_bound'] is not None:
            lines.append(f"Объём новых/неподтверждённых пакетов: до {space['required_bytes_upper_bound'] / 2**30:.2f} ГиБ (без дедупликации).")
    for package in report['packages']:
        lines.append(f"{package['folder']}: {package['status']}")
        compositions = package.get('compositions', [])
        for cpl in compositions:
            key = cpl['key']
            if 'present_in_content' in cpl:
                presence = cpl['present_in_content']
                lines.append(f"  {cpl['cpl_id']}: Content — " +
                             ('найден' if presence is True else 'не найден в полном списке' if presence is False else 'наличие неизвестно'))
            if key['status'] == 'not_checked':
                lines.append(f"  {cpl['cpl_id']}: KDM не проверен; готовность к показу неизвестна.")
            elif key['status'] == 'not_required':
                lines.append(f"  {cpl['cpl_id']}: не зашифрован, KDM не нужен; готовность к показу не проверена.")
            for warning in key['warnings']:
                lines.append(f"  {cpl['cpl_id']}: {warning}")
        if not compositions:
            lines.append('  Статус KDM и готовность к показу не проверены.')
    for rejected in report['rejected']:
        lines.append(f"Не готов: {rejected['name']} — {rejected['reason']}")
    if not report['packages']:
        lines.append('Подтверждённых локальных DCP-пакетов нет.')
    lines.append('Целостность MXF и готовность к показу не подтверждены. Импорт не разрешён этим отчётом.')
    return '\n'.join(lines)


def write_report(report):
    ARTIFACTS.mkdir(parents=True, exist_ok=True)
    for name, content in [('report.json', json.dumps(report, ensure_ascii=False, indent=2)),
                          ('report.txt', report_text(report))]:
        path = ARTIFACTS / name
        temporary = path.with_suffix('.tmp')
        temporary.write_text(content, encoding='utf-8')
        temporary.replace(path)


def notify_report(report):
    text = report_text(report)
    semantic = dict(report, storage_scan_performed=False)
    if report.get('storage'):
        semantic['storage'] = dict(report['storage'], observed_at='время проверки')
    fingerprint = hashlib.sha256(report_text(semantic).encode()).hexdigest()
    destination = ARTIFACTS / 'notification.json'
    previous = json.loads(destination.read_text(encoding='utf-8')) if destination.exists() else {}
    if previous.get('fingerprint') == fingerprint:
        return
    sequence = previous.get('sequence', 0) + 1
    store = Store()
    try:
        # Bound the Telegram summary; keep the complete local report unchanged.
        summary = text[:2400] + '\nПолный отчёт: automation_artifacts/ingest_report/report.txt'
        store.event(f'ingest-report:{sequence}:{fingerprint}', report['cinema'] + ': ' + summary)
    finally:
        store.close()
    temporary = destination.with_suffix('.tmp')
    temporary.write_text(json.dumps({'sequence': sequence, 'fingerprint': fingerprint}), encoding='utf-8')
    temporary.replace(destination)


def run_once(config, scan_cache=None):
    qbit = Qbit(config)
    try:
        try:
            with open_ingest(config) as inspector:
                snapshot = inspector.snapshot()
                if not snapshot['jobs'] and snapshot.get('empty_confirmed') is not True:
                    # A new page may still be receiving its first queue response.
                    try:
                        snapshot = inspector.require_idle()
                    except IngestUnavailable:
                        snapshot = inspector.snapshot()
                if (config.get('scan_storage', False)
                        and snapshot.get('counters_verified', True) is not True
                        and not any(snapshot['counts'][key] for key in BUSY)):
                    # Tab switches can leave counters blank. Try one fresh queue read.
                    try:
                        snapshot = inspector.require_idle()
                    except IngestUnavailable:
                        snapshot = inspector.snapshot()
                report = build_report(qbit, Path(config['films_dir']), snapshot, config['cinema'])
                if not config.get('scan_storage', False):
                    return report
                if not report['ready_for_scan'] or not report['packages']:
                    report['storage_reason'] = 'Ingest занят/не подтверждён, есть незавершённые торренты или нет локальных пакетов'
                    return report
                source = config.get('storage_source_label', 'FTP NEW PC')
                signature = (projector_url(config), source,
                             tuple(sorted((p['torrent_hash'], p['assetmap_id']) for p in report['packages'])))
                cached = (scan_cache or {}).get('result')
                reusable = False
                if cached and scan_cache.get('signature') == signature:
                    age = (datetime.now(timezone.utc) - datetime.fromisoformat(cached['observed_at'])).total_seconds()
                    reusable = 0 <= age < config.get('storage_scan_interval_seconds', 300)
                try:
                    if reusable:
                        storage = cached
                    else:
                        with instance_lock(ARTIFACTS.parent / 'transfer.lock'):
                            # Re-read torrents after acquiring the lock: an agent may have added one.
                            if any(not is_complete(torrent) for torrent in qbit.all()):
                                raise IngestUnavailable('Появилась новая торрент-загрузка; сканирование отложено')
                            storage = inspector.scan_storage(source=source)
                        if scan_cache is not None:
                            scan_cache.update(signature=signature, result=storage)
                    observations = {}
                    for item in storage['items']:
                        if item['kind'] == 'cpl' and item['item_id']:
                            observations.setdefault(item['item_id'], []).extend(item['statuses'])
                    # Check torrent and queue states again; scanning is never a permit to import.
                    report = build_report(qbit, Path(config['films_dir']), inspector.snapshot(),
                                          config['cinema'], storage_observations=observations)
                    report.update(storage_scanned=True, storage_scan_performed=not reusable, storage=storage)
                except IngestUnavailable as error:
                    try:
                        snapshot = inspector.snapshot()
                    except IngestUnavailable:
                        snapshot = None
                    report = build_report(qbit, Path(config['films_dir']), snapshot, config['cinema'])
                    report['storage_reason'] = str(error)
                try:
                    annotate_content_space(report, inspector.content_and_space(),
                                           reserve_gib=config.get('projector_reserve_gib', 100))
                except IngestUnavailable as error:
                    report['content_space_reason'] = str(error)
                return report
        except IngestUnavailable as error:
            logger.warning('Ingest: %s', error)
            report = build_report(qbit, Path(config['films_dir']), None, config['cinema'])
            report['storage_reason'] = str(error)
            return report
    finally:
        qbit.close()


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--config', default=str(config_path('ingest_report_config.json', BASE_DIR)))
    parser.add_argument('--watch', action='store_true', help='Repeat report-only checks')
    parser.add_argument('--notify', action='store_true', help='Queue changed reports for the central Telegram bot')
    parser.add_argument('--scan-storage', action='store_true', help='Scan the configured FTP source when transfers are idle; no import')
    args = parser.parse_args()
    ARTIFACTS.mkdir(parents=True, exist_ok=True)
    logging.basicConfig(level=logging.INFO, format='%(asctime)s %(levelname)s %(message)s', handlers=[
        logging.StreamHandler(), RotatingFileHandler(ARTIFACTS / 'ingest_report.log',
            maxBytes=5*1024*1024, backupCount=3, encoding='utf-8')])
    logging.getLogger('httpx').setLevel(logging.WARNING)
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, 'reconfigure'):
            stream.reconfigure(encoding='utf-8', errors='replace')
    try:
        config = load_config(args.config)
        if args.scan_storage:
            config['scan_storage'] = True
        scan_cache = {}
        with instance_lock(ARTIFACTS / 'report.lock'):
            while True:
                try:
                    report = run_once(config, scan_cache)
                    write_report(report)
                    logger.info('%s', report_text(report))
                    if args.notify:
                        notify_report(report)
                except Exception as error:
                    logger.error('Отчёт не получен (%s); импорт запрещён', type(error).__name__)
                    failed_report = {'mode': 'report-only', 'cinema': config['cinema'],
                        'created_at': datetime.now(timezone.utc).isoformat(), 'ingest': None,
                        'storage_scanned': False, 'content_verified': False,
                        'torrent_check_ok': False, 'queue_reason': 'Проверка не завершена',
                        'download_allowed': False, 'ready_for_scan': False,
                        'active_torrents': [], 'packages': [],
                        'rejected': [{'name': 'Проверка', 'reason': type(error).__name__}]}
                    write_report(failed_report)
                    if args.notify:
                        notify_report(failed_report)
                    if not args.watch:
                        return 1
                if not args.watch:
                    return 0
                time.sleep(config['interval_seconds'])
    except KeyboardInterrupt:
        return 0
    except Exception as error:
        logger.error('Report stopped (%s)', type(error).__name__)
        return 1


if __name__ == '__main__':
    raise SystemExit(main())
