"""One Storage scan, ordered batch submission; report-only unless explicitly enabled."""
from barco.paths import config_path
import argparse
from datetime import datetime, timezone
import json
import hashlib
import logging
from logging.handlers import RotatingFileHandler
from pathlib import Path
import re
import time
from uuid import uuid4

from barco.ingest.single import Journal, check_torrents, identity, journal_key, observe_existing
from barco.ingest.browser import BUSY, IngestUnavailable, open_ingest, require_idle
from barco.ingest.report import ARTIFACTS, annotate_content_space, build_report, load_config, local_packages
from barco.mail.agent import Qbit, Store, instance_lock

logger = logging.getLogger('barco-batch-import')


def film_label(package, target, config):
    explicit = config.get('import_film_groups', {}).get(target)
    if explicit:
        return explicit
    # Ordering hint only. Actual matching/deduplication always uses exact CPL IDs.
    prefix = re.split(r'_FTR(?:[-_]|$)', package['folder'], maxsplit=1, flags=re.I)[0]
    prefix = re.sub(r'(?:[_-](?:wtlr(?:-w\d+)?|notrls|\d+tr))+$', '', prefix, flags=re.I)
    return prefix or package['folder']


def make_plan(report, journal, config, storage):
    if not report.get('ready_for_scan') or not report.get('content_verified'):
        raise IngestUnavailable('Для набора нужна свободная очередь, завершённые торренты и полный Content')
    require_idle(report['ingest'])
    if report.get('rejected'):
        raise IngestUnavailable('Есть непроверенные локальные пакеты; весь набор отложен')
    storage_ids = [identity(item['item_id']) for item in storage['items']
                   if item['kind'] == 'cpl' and item['item_id']]
    selected, seen = [], set()
    for package in report['packages']:
        for cpl in package['compositions']:
            target = identity(cpl['cpl_id'])
            if cpl.get('present_in_content') is True or journal_key(config, target) in journal.entries:
                continue
            if target in seen:
                raise IngestUnavailable('Один CPL найден в нескольких локальных пакетах')
            seen.add(target)
            if cpl.get('present_in_content') is not False or storage_ids.count(target) != 1:
                raise IngestUnavailable('Новый CPL отсутствует/неоднозначен в Storage или Content не подтверждён')
            size = package.get('local_bytes')
            if type(size) is not int or size < 0:
                raise IngestUnavailable('Размер пакета набора не подтверждён')
            upper = package['folder'].upper()
            rank = 0 if re.search(r'(?:^|_)OV(?:_|$)', upper) else 1 if re.search(r'(?:^|_)VF(?:[-_]|$)', upper) else 2
            selected.append(dict(cpl_id=target, film=film_label(package, target, config),
                                 rank=rank, package=package))
    selected.sort(key=lambda item: (item['film'].casefold(), item['rank'],
                                    item['package']['folder'].casefold(), item['cpl_id']))
    required = sum(item['package']['local_bytes'] for item in selected)
    space = report.get('projector_space', {})
    free, reserve = space.get('free_bytes_lower_bound'), space.get('reserve_bytes')
    if selected and any(type(value) is not int or value < 0 for value in (free, reserve)):
        raise IngestUnavailable('Свободное место или резерв для набора не подтверждены')
    if selected and free < required + reserve:
        raise IngestUnavailable(f'Недостаточно места на ВЕСЬ набор: пакеты {required / 2**30:.2f} ГиБ, '
                                f'резерв {reserve / 2**30:.2f} ГиБ, доступно {free / 2**30:.2f} ГиБ')
    return selected, required


def scoped_entries(journal, config):
    entries = []
    for key, entry in journal.entries.items():
        if not isinstance(entry, dict):
            raise IngestUnavailable('Повреждён журнал набора')
        target = identity(entry.get('cpl_id', ''))
        if key == journal_key(config, target):
            entries.append((key, target, entry))
    return entries


def run_batch(config, apply=False, status_only=False, journal_path=None):
    """One invocation: reconcile journal, then optionally submit one preflighted batch."""
    result = dict(state='checking', mode='status' if status_only else 'apply' if apply else 'plan',
                  cinema=config['cinema'], created_at=datetime.now(timezone.utc).isoformat(),
                  jobs=[], packages=[])
    with instance_lock(ARTIFACTS.parent / 'transfer.lock'):
        journal = Journal(journal_path or ARTIFACTS / 'import_journal.json')
        entries = scoped_entries(journal, config)
        if status_only and not entries:
            result['state'] = 'no_jobs'
            return result
        with open_ingest(config) as inspector:
            queue = inspector.wait_ready()
            # One Content/free-space observation for reconciliation and the whole plan.
            observation = None
            if entries or not any(queue['counts'][key] for key in BUSY):
                observation = inspector.content_and_space()
                queue = inspector.wait_ready()
            for key, target, entry in entries:
                if entry['state'] == 'completed':
                    result['jobs'].append(entry)
                    continue
                current = observe_existing(inspector, journal, key, target, queue=queue,
                                           content=observation['content'])
                result['jobs'].append(current)
            if status_only:
                result['state'] = 'status_checked'
                return result
            if any(entry['state'] != 'completed' for entry in result['jobs']):
                result.update(state='statuses_only', reason='Предыдущий набор ещё не завершён или требует проверки')
                return result
            try:
                require_idle(queue)
            except IngestUnavailable as error:
                result.update(state='blocked', reason=str(error))
                return result
            if apply and config.get('import_enabled') is not True:
                raise IngestUnavailable('Новые импорты выключены в конфиге')
            qbit = Qbit(config)
            try:
                original_torrents = check_torrents(qbit)
                torrent_ids = {item['hash'] for item in original_torrents}
                # Content was read BEFORE this scan. No main-page navigation after it.
                storage = inspector.scan_storage(source=config.get('storage_source_label', 'FTP NEW PC'),
                                                 leave_open=True)
                observations = {item['item_id']: item['statuses'] for item in storage['items']
                                if item['kind'] == 'cpl' and item['item_id']}
                report = build_report(qbit, Path(config['films_dir']), queue, config['cinema'], observations)
                annotate_content_space(report, observation, config.get('projector_reserve_gib', 100))
                selected, required = make_plan(report, journal, config, storage)
                plan_space = dict(report['projector_space'], required_bytes_upper_bound=required,
                                  status='sufficient_estimate' if selected else 'not_required')
                result.update(state='planned' if selected else 'nothing_new', required_bytes=required,
                              storage_scan_count=1, projector_space=plan_space,
                              packages=[dict(cpl_id=item['cpl_id'], film=item['film'],
                                             folder=item['package']['folder']) for item in selected])
                if not apply or not selected:
                    return result
                batch_id = str(uuid4())
                result['batch_id'] = batch_id
                # Reserve EVERY target durably before any click; a crash is not a retry permit.
                for position, item in enumerate(selected):
                    journal.record(journal_key(config, item['cpl_id']), 'planned',
                        batch_id=batch_id, cpl_id=item['cpl_id'], film=item['film'],
                        folder=item['package']['folder'], position=position)
                baseline_ids = {job['job_id'] for job in queue['jobs']}
                own_ids = set()
                for item in selected:
                    target, package = item['cpl_id'], item['package']
                    key = journal_key(config, target)
                    metadata = {name: journal.entries[key][name] for name in
                                ('batch_id', 'cpl_id', 'film', 'folder', 'position')}
                    def before_click():
                        torrents = check_torrents(qbit)
                        if {torrent['hash'] for torrent in torrents} != torrent_ids:
                            raise IngestUnavailable('Список торрентов изменился после общего сканирования')
                        matches = [torrent for torrent in torrents if torrent['hash'] == package['torrent_hash']]
                        if len(matches) != 1:
                            raise IngestUnavailable('Исходный торрент пакета не подтверждён')
                        fresh = local_packages(qbit, matches[0], Path(config['films_dir']).resolve())
                        if not any(all(candidate[field] == package[field] for field in
                                       ('assetmap_id', 'cpl_ids', 'pkl_ids', 'local_bytes')) for candidate in fresh):
                            raise IngestUnavailable('Локальные файлы пакета изменились')
                        journal.record(key, 'submitting', **metadata)
                    try:
                        job = inspector.submit_cached_cpl(config.get('storage_source_label', 'FTP NEW PC'),
                            target, before_click, baseline_ids=baseline_ids, own_ids=set(own_ids))
                        journal.record(key, 'accepted', job_id=job['job_id'],
                                       observed_state=job['state'], **metadata)
                        own_ids.add(job['job_id'])
                    except Exception as error:
                        result.update(state='interrupted', reason=str(error) if isinstance(error, IngestUnavailable)
                                      else type(error).__name__)
                        break
                else:
                    result['state'] = 'submitted'
                result['jobs'] = [journal.entries[journal_key(config, item['cpl_id'])] for item in selected]
                return result
            finally:
                qbit.close()


def save_result(result):
    path = ARTIFACTS / 'batch_report.json'
    temporary = path.with_name(path.name + '.' + str(uuid4()) + '.tmp')
    try:
        temporary.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding='utf-8')
        temporary.replace(path)
    finally:
        temporary.unlink(missing_ok=True)


def notify_result(result):
    """One durable digest per business-state change, not per timestamp/progress tick."""
    semantic = dict(cinema=result.get('cinema'), state=result['state'], mode=result.get('mode'),
        reason=result.get('reason'),
        jobs=sorted((entry.get('cpl_id'), entry.get('job_id'), entry['state']) for entry in result.get('jobs', [])),
        packages=[(item['cpl_id'], item['film']) for item in result.get('packages', [])])
    fingerprint = hashlib.sha256(json.dumps(semantic, ensure_ascii=False, sort_keys=True).encode()).hexdigest()
    path = ARTIFACTS / 'batch_notification.json'
    previous = json.loads(path.read_text(encoding='utf-8')) if path.exists() else {}
    if previous.get('fingerprint') == fingerprint:
        return
    sequence = previous.get('sequence', 0) + 1
    states = {}
    for entry in result.get('jobs', []):
        states[entry['state']] = states.get(entry['state'], 0) + 1
    text = f"{result.get('cinema', 'Barco')}: Импорт пакетов — {result['state']}\n"
    text += 'Статусы: ' + (', '.join(f'{key}: {value}' for key, value in sorted(states.items())) or 'нет задач')
    if result.get('packages'):
        text += '\nПакетов в плане/наборе: ' + str(len(result['packages']))
    if result.get('reason'):
        text += '\nПричина: ' + result['reason']
    text += '\nЖурнал: automation_artifacts/ingest_report/barco_batch_import.log'
    store = Store()
    try:
        store.event(f'batch-import:{sequence}:{fingerprint}', text)
    finally:
        store.close()
    temporary = path.with_suffix('.tmp')
    temporary.write_text(json.dumps(dict(fingerprint=fingerprint, sequence=sequence)), encoding='utf-8')
    temporary.replace(path)


def run_worker(config_path, apply=False, status_only=False, watch=False, notify=False):
    interval = 7200
    while True:
        started = time.monotonic()
        cinema = 'Barco'
        try:
            config = load_config(config_path)
            cinema = config['cinema']
            interval = config['batch_import_interval_seconds']
            result = run_batch(config, apply=apply, status_only=status_only)
        except Exception as error:
            reason = str(error) if isinstance(error, IngestUnavailable) else type(error).__name__
            result = dict(state='error', cinema=cinema, reason=reason,
                          created_at=datetime.now(timezone.utc).isoformat())
            logger.error('Набор остановлен: %s', reason)
        save_result(result)
        if not apply:
            logger.info('Импорт НЕ запускался: %s', 'проверка статусов' if status_only else 'только план')
        for position, item in enumerate(result.get('packages', []), 1):
            logger.info('%s. Фильм %s; пакет %s; CPL %s', position, item['film'], item['folder'], item['cpl_id'])
        logger.info('Набор: %s', json.dumps(result, ensure_ascii=False))
        if notify:
            try:
                notify_result(result)
            except Exception as error:
                logger.warning('Уведомление не поставлено в очередь (%s)', type(error).__name__)
        if not watch:
            return 1 if result['state'] in ('error', 'interrupted', 'blocked') else 0
        delay = max(0, interval - (time.monotonic() - started))
        logger.info('Следующая проверка через %.0f секунд; период %s секунд', delay, interval)
        time.sleep(delay)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--config', default=str(config_path('ingest_report_config.json')))
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument('--apply', action='store_true')
    mode.add_argument('--status', action='store_true')
    parser.add_argument('--watch', action='store_true', help='Repeat at configured interval (default 7200 seconds)')
    parser.add_argument('--notify', action='store_true', help='Queue changed summaries for the central Telegram bot')
    args = parser.parse_args()
    ARTIFACTS.mkdir(parents=True, exist_ok=True)
    logging.basicConfig(level=logging.INFO, format='%(asctime)s %(levelname)s %(message)s', handlers=[
        logging.StreamHandler(), RotatingFileHandler(ARTIFACTS / 'barco_batch_import.log',
            maxBytes=5*1024*1024, backupCount=3, encoding='utf-8')])
    logging.getLogger('httpx').setLevel(logging.WARNING)
    try:
        if args.watch:
            with instance_lock(ARTIFACTS / 'batch_watch.lock'):
                return run_worker(args.config, args.apply, args.status, True, args.notify)
        return run_worker(args.config, args.apply, args.status, False, args.notify)
    except KeyboardInterrupt:
        logger.warning('Постановка остановлена оператором; задачи на проекторе не отменялись, журнал сохранён')
        return 130
    except Exception as error:
        reason = str(error) if isinstance(error, IngestUnavailable) else type(error).__name__
        save_result(dict(state='error', reason=reason, created_at=datetime.now(timezone.utc).isoformat()))
        logger.error('Набор остановлен: %s', reason)
        return 1


if __name__ == '__main__':
    raise SystemExit(main())
