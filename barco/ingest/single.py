"""Single-CPL import pilot. Plan by default; never invoked by report or bot."""
from barco.paths import config_path
import argparse
from datetime import datetime, timezone
import hashlib
import json
import logging
from logging.handlers import RotatingFileHandler
import os
from pathlib import Path
from uuid import UUID

from barco.ingest.browser import IngestUnavailable, open_ingest, projector_url, require_idle
from barco.ingest.report import (ARTIFACTS, annotate_content_space, build_report, load_config,
                           local_packages, run_once)
from barco.mail.agent import Qbit, instance_lock, is_complete

logger = logging.getLogger('barco-import')


def identity(value):
    return str(UUID(value.casefold().removeprefix('urn:uuid:')))


def choose_candidate(report, cpl_id):
    target = identity(cpl_id)
    if report.get('mode') != 'report-only' or not report.get('ready_for_scan'):
        raise IngestUnavailable('Очередь/торренты не подтвердились')
    require_idle(report.get('ingest'))
    if not report.get('storage_scanned') or not report.get('content_verified'):
        raise IngestUnavailable('Нужны свежий Storage и полный Content')
    matches = [(package, cpl) for package in report['packages']
               for cpl in package['compositions'] if identity(cpl['cpl_id']) == target]
    if len(matches) != 1:
        raise IngestUnavailable('CPL не сопоставлен с единственным локальным пакетом')
    package, cpl = matches[0]
    if cpl.get('present_in_content') is True:
        return None
    if cpl.get('present_in_content') is not False or not cpl['visible_in_storage']:
        raise IngestUnavailable('Наличие выбранного CPL не подтверждено')
    if len(package['compositions']) != 1:
        raise IngestUnavailable('Пилот поддерживает только один CPL на локальный пакет')
    size = package.get('local_bytes')
    space = report.get('projector_space', {})
    free, reserve = space.get('free_bytes_lower_bound'), space.get('reserve_bytes')
    if any(type(value) is not int or value < 0 for value in (size, free, reserve)):
        raise IngestUnavailable('Размер пакета, место или резерв не подтверждены')
    if free < size + reserve:
        raise IngestUnavailable('Для выбранного пакета недостаточно места с учётом резерва')
    return package


class Journal:
    def __init__(self, path):
        self.path = Path(path)
        self.entries = json.loads(self.path.read_text(encoding='utf-8')) if self.path.exists() else {}
        if not isinstance(self.entries, dict):
            raise ValueError('Некорректный журнал импорта')

    def record(self, key, state, **fields):
        self.entries[key] = dict(state=state, updated_at=datetime.now(timezone.utc).isoformat(), **fields)
        self.path.parent.mkdir(parents=True, exist_ok=True)
        temporary = self.path.with_suffix('.tmp')
        with temporary.open('w', encoding='utf-8') as file:
            json.dump(self.entries, file, ensure_ascii=False, indent=2)
            file.flush()
            os.fsync(file.fileno())
        temporary.replace(self.path)


def check_torrents(qbit):
    torrents = qbit.all()
    if not isinstance(torrents, list) or any(not is_complete(item) for item in torrents):
        raise IngestUnavailable('Есть незавершённые или неизвестные торренты')
    return torrents


def journal_key(config, target):
    source = config.get('storage_source_label', 'FTP NEW PC')
    scope = json.dumps([projector_url(config), source, target], separators=(',', ':'))
    return hashlib.sha256(scope.encode()).hexdigest()


def observe_existing(inspector, journal, key, target, queue=None, content=None):
    """One read-only reconciliation; never scans Storage or submits another import."""
    entry = journal.entries[key]
    if not isinstance(entry, dict) or identity(entry.get('cpl_id', '')) != target:
        raise IngestUnavailable('Некорректная запись журнала; повтор запрещён')
    queue = inspector.wait_ready() if queue is None else queue
    jobs = [job for job in queue['jobs'] if job.get('item_id', '').casefold().removeprefix('urn:uuid:') == target
            and (not entry.get('job_id') or job['job_id'] == entry['job_id'])]
    if len(jobs) > 1:
        raise IngestUnavailable('Несколько задач для записи журнала; повтор запрещён')
    fields = {'cpl_id': target}
    fields.update({name: entry[name] for name in ('batch_id', 'film', 'folder', 'position') if name in entry})
    if entry.get('job_id'):
        fields['job_id'] = entry['job_id']
    if jobs:
        job = jobs[0]
        fields['job_id'] = job['job_id']
        if job['state'] != 'completed':
            journal.record(key, job['state'], **fields)
            return journal.entries[key]
    # A cleared queue is not proof of failure or completion. Check Content separately.
    content = inspector.content_and_space()['content'] if content is None else content
    present = target in {identity(item) for item in content['items']}
    fields['content_presence'] = 'present' if present else 'absent' if content.get('complete') is True else 'unknown'
    state = 'completed' if present else 'completed_unverified' if jobs else 'not_found'
    fields['previous_state'] = entry['state']
    journal.record(key, state, **fields)
    return journal.entries[key]


def check_status(config, cpl_id, journal_path=None):
    target = identity(cpl_id)
    key = journal_key(config, target)
    with instance_lock(ARTIFACTS.parent / 'transfer.lock'):
        journal = Journal(journal_path or ARTIFACTS / 'import_journal.json')
        if key not in journal.entries:
            return {'state': 'not_submitted', 'cpl_id': target}
        with open_ingest(config) as inspector:
            return observe_existing(inspector, journal, key, target)


def import_one(config, cpl_id, journal_path=None):
    """Submit once and exit; subsequent invocations only reconcile the saved job."""
    target = identity(cpl_id)
    source = config.get('storage_source_label', 'FTP NEW PC')
    key = journal_key(config, target)
    with instance_lock(ARTIFACTS.parent / 'transfer.lock'):
        journal = Journal(journal_path or ARTIFACTS / 'import_journal.json')
        if key in journal.entries:
            with open_ingest(config) as inspector:
                return observe_existing(inspector, journal, key, target)
        if config.get('import_enabled') is not True:
            raise IngestUnavailable('Импорт выключен в конфиге')
        qbit = Qbit(config)
        try:
            with open_ingest(config) as inspector:
                check_torrents(qbit)
                queue = inspector.require_idle()
                # This scan belongs to this run, never to the saved report/cache.
                storage = inspector.scan_storage(source=source)
                observations = {item['item_id']: item['statuses'] for item in storage['items']
                                if item['kind'] == 'cpl' and item['item_id']}
                report = build_report(qbit, Path(config['films_dir']), queue, config['cinema'], observations)
                report['storage_scanned'] = True
                annotate_content_space(report, inspector.content_and_space(),
                                       config.get('projector_reserve_gib', 100))
                package = choose_candidate(report, target)
                if package is None:
                    return {'state': 'already_in_content', 'cpl_id': target}

                def before_click():
                    torrents = check_torrents(qbit)
                    selected = [item for item in torrents if item.get('hash') == package['torrent_hash']]
                    if len(selected) != 1:
                        raise IngestUnavailable('Исходный торрент изменился')
                    fresh = local_packages(qbit, selected[0], Path(config['films_dir']).resolve())
                    if not any(item['assetmap_id'] == package['assetmap_id']
                               and item['cpl_ids'] == package['cpl_ids']
                               and item['pkl_ids'] == package['pkl_ids']
                               and item['local_bytes'] == package['local_bytes'] for item in fresh):
                        raise IngestUnavailable('Локальные метаданные пакета изменились')
                    # Durable intent precedes the click. A crash/timeout cannot cause a retry.
                    journal.record(key, 'submitting', cpl_id=target)
                    logger.info('Один клик импорта разрешён для CPL %s', target)

                job = inspector.submit_cpl(source, target, before_click)
                journal.record(key, 'accepted', cpl_id=target, job_id=job['job_id'],
                               observed_state=job['state'])
                logger.info('Пакет поставлен на импорт. Завершения не ждём; статус проверяется отдельным запуском.')
                return journal.entries[key]
        finally:
            qbit.close()


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--config', default=str(config_path('ingest_report_config.json')))
    parser.add_argument('--cpl-id', required=True, help='Exact CPL UUID, never a title')
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument('--apply', action='store_true', help='LIVE: submit once or check an existing journal entry')
    mode.add_argument('--status', action='store_true', help='Only reconcile a saved job; never submit or scan Storage')
    args = parser.parse_args()
    ARTIFACTS.mkdir(parents=True, exist_ok=True)
    logging.basicConfig(level=logging.INFO, format='%(asctime)s %(levelname)s %(message)s', handlers=[
        logging.StreamHandler(), RotatingFileHandler(ARTIFACTS / 'barco_import.log',
            maxBytes=5*1024*1024, backupCount=3, encoding='utf-8')])
    try:
        config = load_config(args.config)
        target = identity(args.cpl_id)
        if args.status:
            result = check_status(config, target)
            logger.info('Статус импорта (без повторной отправки): %s', json.dumps(result, ensure_ascii=False))
        elif args.apply:
            result = import_one(config, target)
            logger.info('Импорт: %s', json.dumps(result, ensure_ascii=False))
        else:
            config['scan_storage'] = True
            report = run_once(config)
            package = choose_candidate(report, target)
            logger.info('ТОЛЬКО ПЛАН, импорт НЕ запускался. CPL %s: %s', target,
                        'уже в Content' if package is None else 'кандидат для отдельного подтверждения')
        return 0
    except KeyboardInterrupt:
        logger.warning('Ожидание остановлено; задачи на проекторе не отменялись. Не повторяйте импорт вслепую.')
        return 130
    except Exception as error:
        reason = str(error) if isinstance(error, IngestUnavailable) else type(error).__name__
        logger.error('Импорт/план остановлен: %s', reason)
        return 1


if __name__ == '__main__':
    raise SystemExit(main())
