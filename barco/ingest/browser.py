"""Barco inspection/scanning plus an explicit single-CPL importer primitive."""
from barco.paths import PROJECT_ROOT, config_path
from contextlib import contextmanager
from datetime import datetime, timezone
import os
import logging
import re
from pathlib import Path
import time
from urllib.parse import urlsplit

from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support.ui import Select
from selenium.webdriver.common.by import By
from selenium.common.exceptions import ElementNotInteractableException

from barco.player.control import build_driver, login, DEFAULT_BARCO_URL


COUNTERS = ('pending', 'running', 'completed', 'failed', 'canceled', 'blocked')
BUSY = ('pending', 'running', 'blocked')


def disk_values_ready(free, used):
    pattern = r'\s*(\d+(?:[.,]\d+)?)\s*(GB|TB|GiB|TiB)\s*'
    numbers = [re.fullmatch(pattern, text) for text in (free, used)]
    return bool(all(numbers) and any(float(match[1].replace(',', '.')) > 0
                                    for match in numbers))


def capture_error(driver):
    """Keep local visual diagnostics without exporting HTML or FTP credentials."""
    try:
        directory = PROJECT_ROOT / 'automation_artifacts' / 'ingest_report'
        directory.mkdir(parents=True, exist_ok=True)
        name = 'ingest_error_' + datetime.now(timezone.utc).strftime('%Y%m%dT%H%M%S_%fZ') + '.png'
        path = directory / name
        if driver.save_screenshot(str(path)):
            logging.getLogger(__name__).warning('Скриншот ошибки Ingest: %s', path)
            return path
    except Exception as error:
        logging.getLogger(__name__).warning('Скриншот Ingest не сохранён (%s)', type(error).__name__)
    return None


class IngestUnavailable(ValueError):
    pass


class IngestBusy(IngestUnavailable):
    pass


def projector_url(config):
    value = os.getenv(config.get('projector_url_env', 'BARCO_URL')) or config.get(
        'projector_url', DEFAULT_BARCO_URL)
    parsed = urlsplit(value)
    if (parsed.scheme not in ('http', 'https') or not parsed.hostname
            or parsed.username or parsed.password or parsed.query or parsed.fragment):
        raise IngestUnavailable('Некорректный адрес Barco; скачивание отложено')
    return value.rstrip('/')


def validate_snapshot(snapshot):
    if not isinstance(snapshot, dict) or type(snapshot.get('loading')) is not bool:
        raise IngestUnavailable('Неизвестное состояние Ingest; скачивание отложено')
    if snapshot['loading']:
        raise IngestUnavailable('Ingest ещё загружается; скачивание отложено')
    counts = snapshot.get('counts', {})
    state_names = snapshot.get('state_names', {})
    jobs = snapshot.get('jobs')
    if (not isinstance(counts, dict) or not isinstance(state_names, dict)
            or any(not isinstance(value, str) for value in state_names.values())
            or set(counts) != set(COUNTERS) or set(state_names.values()) != set(COUNTERS)
            or any(type(value) is not int or value < 0 for value in counts.values())
            or not isinstance(jobs, list) or len(jobs) != sum(counts.values())):
        raise IngestUnavailable('Неполная очередь Ingest; скачивание отложено')
    actual = dict.fromkeys(COUNTERS, 0)
    ids = set()
    for job in jobs:
        if (not isinstance(job, dict) or not isinstance(job.get('job_id'), str)
                or not job['job_id'] or job['job_id'] in ids
                or job.get('state') not in COUNTERS):
            raise IngestUnavailable('Неизвестная задача Ingest; скачивание отложено')
        ids.add(job['job_id'])
        actual[job['state']] += 1
    if actual != counts:
        raise IngestUnavailable('Счётчики и задачи Ingest не совпадают; скачивание отложено. '
                                f'Счётчики: {counts}; состояния строк: {actual}')
    return snapshot


def reconcile_single_busy_job(value):
    """One visible task can inherit a verified busy counter, never an idle state."""
    if not isinstance(value, dict) or value.get('counters_verified') is not True:
        return value
    counts, jobs = value.get('counts'), value.get('jobs')
    if (not isinstance(counts, dict) or set(counts) != set(COUNTERS)
            or any(type(count) is not int or count < 0 for count in counts.values())
            or sum(counts.values()) != 1 or not isinstance(jobs, list) or len(jobs) != 1
            or not isinstance(jobs[0], dict) or jobs[0].get('state') not in COUNTERS):
        return value
    busy = next((state for state in BUSY if counts[state] == 1), None)
    if busy and jobs[0]['state'] != busy:
        job = dict(jobs[0], state=busy, reported_state=jobs[0].get('reported_state', jobs[0]['state']),
                   state_source='single_busy_counter')
        return dict(value, jobs=[job])
    return value


def resolve_job_states(value):
    """Barco updates visible progress/completion without updating row data-state."""
    if not isinstance(value, dict) or not isinstance(value.get('jobs'), list):
        return value
    jobs = []
    for item in value['jobs']:
        if not isinstance(item, dict):
            jobs.append(item)
            continue
        job = dict(item)
        complete = job.get('completed_marker_visible') is True
        running = job.get('running_progress_visible') is True
        if complete or running:
            job['reported_state'] = item['state']
            job['state'] = 'unknown' if complete and running else 'completed' if complete else 'running'
            job['state_source'] = 'visible_status'
        jobs.append(job)
    return dict(value, jobs=jobs)


def require_idle(snapshot):
    validate_snapshot(snapshot)
    if any(snapshot['counts'][key] for key in BUSY):
        raise IngestBusy('Идёт или ожидается импорт в проектор; скачивание и очистка отложены')
    if snapshot.get('counters_verified', True) is not True:
        raise IngestUnavailable('Счётчики Ingest не подтвердились; новые операции отложены')
    if not snapshot['jobs'] and snapshot.get('empty_confirmed') is not True:
        # A fresh UI with six default zeroes can also mean its data request failed.
        raise IngestUnavailable('Пустая очередь Ingest не подтверждена; скачивание отложено')
    return snapshot


def require_batch_queue(snapshot, baseline_ids, own_ids):
    validate_snapshot(snapshot)
    ids = {job['job_id'] for job in snapshot['jobs']}
    if not ids:
        require_idle(snapshot)
    if ids - baseline_ids - own_ids or not own_ids.issubset(ids):
        raise IngestUnavailable('Очередь изменена вне текущего набора; постановка остановлена')
    for job in snapshot['jobs']:
        if job['job_id'] in own_ids:
            if job['state'] not in ('pending', 'running', 'completed'):
                raise IngestUnavailable('Задача текущего набора остановлена; дальнейшая постановка запрещена')
        elif job['state'] in BUSY:
            raise IngestBusy('В очереди появилась чужая активная задача')
    if snapshot.get('counters_verified', True) is not True:
        raise IngestUnavailable('Счётчики очереди набора не подтверждены')
    return snapshot


class IngestInspector:
    def __init__(self, driver):
        self.driver = driver

    def click_queue_navigation(self, element):
        try:
            element.click()
        except ElementNotInteractableException:
            # Only these two read-only navigation targets may bypass hit testing.
            clicked = self.driver.execute_script('''
const link = arguments[0];
const href = link.getAttribute('href') || '';
if (link.tagName !== 'A' ||
    !(href === '#tabs-ingestview' || /#sms\\/ingest$/.test(href))) return false;
link.click();
return true;
''', element)
            if clicked is not True:
                raise IngestUnavailable('Не удалось нажать ссылку навигации Ingest') from None

    def snapshot(self):
        # Return only allowlisted UI fields; data-json can contain FTP credentials.
        try:
            raw = self.driver.execute_script(r'''
const container = document.getElementById('ingestContent');
if (!container || !container.getClientRects().length) return {inspection_error: 'queue_hidden'};
const names = ['pending','running','completed','failed','canceled','blocked'];
const counts = {}, stateNames = {};
let countersVerified = true;
for (const name of names) {
    const labels = Array.from(document.querySelectorAll('#ingestStateLegend p.categoryFilter'));
    const label = labels.find(el => el.getAttribute('data-tr') === name.toUpperCase()
        || el.textContent.trim().toLowerCase() === name);
    if (!label) return {inspection_error: 'missing_counter_label', counter: name};
    const item = label.closest('li');
    if (!item) return {inspection_error: 'missing_counter_container', counter: name};
    const count = item.querySelector('.leftPaneRightP');
    const state = item.getAttribute('data-state');
    if (state === null) return {inspection_error: 'missing_counter_state', counter: name};
    if (!count || !/^\d+$/.test(count.textContent.trim())) {
        countersVerified = false;
        counts[name] = null;
    } else { counts[name] = Number(count.textContent.trim()); }
    stateNames[state] = name;
}
const visible = el => !!el && !!el.getClientRects().length
    && getComputedStyle(el).visibility !== 'hidden';
const jobs = Array.from(container.querySelectorAll('.rowItem')).map(row => {
    let item = {};
    try { item = JSON.parse(row.getAttribute('data-json') || '{}'); } catch (_) {}
    const jobId = row.getAttribute('data-jobid');
    const completed = Array.from(row.querySelectorAll('.ingestState')).some(el =>
        el.id === 'ingestComplete' + jobId && visible(el)
        && !!el.querySelector('img[src="images/ingest/ingest_complete.png"]'));
    const bar = row.querySelector('.progress.active .bar');
    const progress = row.querySelector('.progressInfo');
    const percent = bar ? parseFloat(bar.style.width) : NaN;
    const running = visible(progress) && visible(bar) && visible(row.querySelector('.cancelProgress'))
        && Number.isFinite(percent) && percent > 0 && percent <= 100;
    return {job_id: jobId,
        state: stateNames[row.getAttribute('data-state')] || 'unknown',
        completed_marker_visible: completed, running_progress_visible: running,
        title: String(item.title || row.querySelector('[title]')?.getAttribute('title') || ''),
        item_id: String(item.itemId || '')};
});
for (const name of names) {
    if (counts[name] === null) counts[name] = jobs.filter(job => job.state === name).length;
}
const loading = Array.from(document.querySelectorAll('.spinContainer')).some(el =>
    el.getClientRects().length && getComputedStyle(el).visibility !== 'hidden');
const emptyMessage = container.querySelector('#noIngestJobsMessage[data-tr="NO_INGEST_JOB_PENDING"]');
const search = document.getElementById('ingestSearch');
const emptyConfirmed = !loading && countersVerified && jobs.length === 0
 && Object.values(counts).every(count => count === 0)
 && !!emptyMessage && !!emptyMessage.getClientRects().length
 && getComputedStyle(emptyMessage).visibility !== 'hidden'
 && !!emptyMessage.textContent.trim() && !!search && !search.value.trim();
return {counts, state_names: stateNames, jobs, loading, counters_verified: countersVerified,
 empty_confirmed: emptyConfirmed};
''')
            if isinstance(raw, dict) and raw.get('inspection_error') in (
                    'queue_hidden', 'missing_counter_label',
                    'missing_counter_container', 'missing_counter_state'):
                counter = raw.get('counter')
                suffix = ': ' + counter if counter in COUNTERS else ''
                raise IngestUnavailable('Диагностика Ingest: ' + raw['inspection_error'] + suffix)
            snapshot = validate_snapshot(reconcile_single_busy_job(resolve_job_states(raw)))
            snapshot['observed_at'] = datetime.now(timezone.utc).isoformat()
            return snapshot
        except IngestUnavailable:
            raise
        except Exception as error:
            raise IngestUnavailable('Не удалось прочитать Ingest (' + type(error).__name__
                                    + '); скачивание отложено') from None

    def require_idle(self):
        # A stale SPA screen is not permission to mutate downloads.
        value = self.snapshot()
        if any(value['counts'][key] for key in BUSY):
            raise IngestBusy('Идёт или ожидается импорт в проектор; новые операции отложены')
        try:
            self.driver.refresh()
            return require_idle(self.wait_ready())
        except IngestUnavailable:
            raise
        except Exception:
            raise IngestUnavailable('Свежая проверка Ingest не удалась; скачивание отложено') from None

    def wait_ready(self):
        stable = {'signature': None, 'since': 0, 'reason': 'Ожидание стабильной очереди'}
        def ready(_):
            try:
                # Barco can restore Storage instead of the queue after navigation.
                containers = self.driver.find_elements(By.ID, 'ingestContent')
                if not any(element.is_displayed() for element in containers):
                    stable['reason'] = 'Контейнер ingestContent не виден; ожидается вкладка Ingest jobs'
                    tabs = self.driver.find_elements(
                        By.CSS_SELECTOR, "a[href='#tabs-ingestview']")
                    selected_tab = False
                    for tab in tabs:
                        if tab.is_displayed() and tab.is_enabled():
                            self.click_queue_navigation(tab)
                            selected_tab = True
                            break
                    if not selected_tab:
                        # Login may finish by redirecting to Dashboard after driver.get().
                        # Follow only the navigation link, never an import control.
                        links = self.driver.find_elements(
                            By.CSS_SELECTOR, "a[href$='#sms/ingest']")
                        for link in links:
                            if link.is_displayed() and link.is_enabled():
                                self.click_queue_navigation(link)
                                stable['reason'] = 'Нажат пункт меню Ingest; ожидается очередь'
                                break
                    stable['signature'] = None
                    return False
                value = self.snapshot()
                if not value['jobs'] and value.get('empty_confirmed') is not True:
                    stable['signature'] = None
                    stable['reason'] = 'Ожидается явное сообщение Barco о пустой очереди Ingest'
                    return False
            except IngestUnavailable as error:
                stable['reason'] = str(error)
                stable['signature'] = None
                return False
            except Exception as error:
                stable['reason'] = 'Переход к очереди: ' + type(error).__name__
                stable['signature'] = None
                return False
            signature = (tuple(value['counts'].items()),
                         tuple((j['job_id'], j['state']) for j in value['jobs']))
            if signature != stable['signature']:
                stable.update(signature=signature, since=time.monotonic())
                return False
            return value if time.monotonic() - stable['since'] >= 2 else False
        try:
            return WebDriverWait(self.driver, 60, poll_frequency=0.5).until(ready)
        except Exception:
            capture_error(self.driver)
            raise IngestUnavailable('Очередь Ingest не подтвердилась; скачивание отложено. '
                                    + stable['reason']) from None

    def storage_snapshot(self):
        """Only DOM-backed fields. Never expose source URLs or trigger an action."""
        result = self.driver.execute_script('''
const select = document.getElementById('selectSourceIngest');
const content = document.getElementById('scanContent');
if (!select || !content || !select.getClientRects().length) return null;
const visible = el => !!el && !!el.getClientRects().length
    && getComputedStyle(el).visibility !== 'hidden';
return {source: select.selectedOptions[0]?.textContent.trim(),
    scanning: visible(document.getElementById('scanSpinner')),
    quick_scan: !!document.getElementById('quickScanCheckbox')?.checked,
    error: content.innerText.includes('Failed to parse external storage'),
    items: Array.from(content.querySelectorAll('.rowItem')).map(row => ({
        item_id: row.getAttribute('data-itemid') || '',
        kind: row.id.startsWith('cplRow') ? 'cpl' : row.id.startsWith('kdmRow') ? 'kdm' : 'unknown',
        title: row.querySelector('a[title]')?.getAttribute('title') || '',
        statuses: ['Missing key','Missing asset','Not encrypted'].filter(value => row.innerText.includes(value))
    }))};
''')
        if not isinstance(result, dict):
            raise IngestUnavailable('Не удалось прочитать Storage')
        return result

    def wait_for_job(self, cpl_id, job_id=None, excluded_ids=(), timeout=60):
        """Observe only: tolerate asynchronous counters/rows, never resubmit a job."""
        target = cpl_id.casefold().removeprefix('urn:uuid:')
        last_reason = {'value': 'Задача ещё не появилась в очереди', 'logged': False}
        def observed(_):
            try:
                queue = self.snapshot()
            except IngestUnavailable as error:
                last_reason['value'] = str(error)
                if not last_reason['logged']:
                    logging.getLogger(__name__).info(
                        'Ожидаем согласованного обновления Ingest; повторный клик не выполняется')
                    last_reason['logged'] = True
                return False
            jobs = [job for job in queue['jobs']
                    if job['job_id'] not in excluded_ids
                    and (job_id is None or job['job_id'] == job_id)
                    and job.get('item_id', '').casefold().removeprefix('urn:uuid:') == target]
            if len(jobs) > 1:
                raise IngestUnavailable('Несколько задач для CPL; требуется ручная проверка, повтор запрещён')
            if not jobs:
                last_reason['value'] = 'Задача временно отсутствует в списке Ingest'
                return False
            return jobs[0]
        try:
            return WebDriverWait(self.driver, timeout, poll_frequency=0.5).until(observed)
        except IngestUnavailable:
            raise
        except Exception:
            capture_error(self.driver)
            raise IngestUnavailable('Задача Ingest не подтвердилась за время ожидания; '
                                    'повторный импорт запрещён. ' + last_reason['value']) from None

    def content_and_space(self):
        """Read Content/Clips and Dashboard only; never select a film or import."""
        def navigate(href, marker):
            def ready(_):
                elements = self.driver.find_elements(By.ID, marker)
                if any(element.is_displayed() for element in elements):
                    return True
                for link in self.driver.find_elements(By.CSS_SELECTOR, f"a[href$='{href}']"):
                    if link.is_displayed():
                        try:
                            link.click()
                        except ElementNotInteractableException:
                            self.driver.execute_script('arguments[0].click()', link)
                        break
                return False
            WebDriverWait(self.driver, 60, poll_frequency=0.5).until(ready)

        try:
            navigate('#sms/content', 'contentBrowserTabContainer')
            navigate('#tabs-clips', 'divClipTable')
            stable = {'value': None, 'since': 0}
            def content_ready(_):
                value = self.driver.execute_script('''
const table = document.getElementById('divClipTable');
if (!table || !table.getClientRects().length) return null;
const filters = Array.from(document.querySelectorAll('#validFilter li'));
const counts = filters.map(el => {
 const match = el.innerText.trim().match(/(\\d+)$/);
 return match ? Number(match[1]) : null;
});
const search = document.getElementById('contentbrowserSearch');
const items = Array.from(table.querySelectorAll('.rowItem')).map(el => el.getAttribute('data-itemid'));
const loading = Array.from(document.querySelectorAll('.spinContainer')).some(el => el.getClientRects().length);
return {items, complete: filters.length === 3 && counts.every(n => n !== null)
 && filters.every(el => el.classList.contains('legendItemNeutral'))
 && !!search && !search.value && !loading
 && counts.reduce((a,b) => a+b, 0) === items.length};
''')
                if not isinstance(value, dict) or not isinstance(value.get('items'), list):
                    return False
                if (not value['items'] or len(set(value['items'])) != len(value['items'])
                        or any(not isinstance(item, str) or not item for item in value['items'])):
                    return False
                if value != stable['value']:
                    stable.update(value=value, since=time.monotonic())
                    return False
                return value if time.monotonic() - stable['since'] >= 2 else False
            content = WebDriverWait(self.driver, 60, poll_frequency=0.5).until(content_ready)
            navigate('#sms/dashboard', 'dashStorageFree')
            disk_stable = {'value': None, 'since': 0}
            def disk_ready(_):
                free = self.driver.find_element(By.ID, 'dashStorageFree').text
                used = self.driver.find_element(By.ID, 'dashStorageUsed').text
                # Dashboard renders zero placeholders before receiving disk statistics.
                if not disk_values_ready(free, used):
                    disk_stable['value'] = None
                    return False
                value = (free, used)
                if value != disk_stable['value']:
                    disk_stable.update(value=value, since=time.monotonic())
                    return False
                return free if time.monotonic() - disk_stable['since'] >= 3 else False
            try:
                free_text = WebDriverWait(self.driver, 60, poll_frequency=0.5).until(disk_ready)
            except Exception:
                free_text = ''  # Unknown, never report an unconfirmed placeholder as full disk.
            result = {'content': content, 'free_text': free_text,
                      'observed_at': datetime.now(timezone.utc).isoformat()}
            return result
        except Exception as error:
            capture_error(self.driver)
            raise IngestUnavailable('Проверка Content/места не завершена (' + type(error).__name__ + ')') from None
        finally:
            # Future queue checks must observe the queue, not Dashboard.
            self.wait_ready()

    def panel_locked(self):
        value = self.driver.execute_script('''
const lock = document.getElementById('lockApp');
return lock ? lock.classList.contains('lockAppRed') : null;
''')
        if type(value) is not bool:
            raise IngestUnavailable('Неизвестно состояние блокировки панели')
        return value

    def set_panel_locked(self, target):
        if self.panel_locked() == target:
            return
        self.driver.find_element(By.ID, 'lockApp').click()
        WebDriverWait(self.driver, 10).until(lambda _: self.panel_locked() == target)

    def scan_storage(self, source='FTP NEW PC', timeout=120, leave_open=False):
        """One scan only, never touch an Ingest or Open in player control."""
        if not isinstance(source, str) or not source.strip() or source.strip() in ('Select a source', '--- All locations ---'):
            raise IngestUnavailable('Для сканирования нужен конкретный FTP-источник')
        self.require_idle()
        original_lock = self.panel_locked()
        try:
            if original_lock:
                self.set_panel_locked(False)
            self.driver.find_element(By.CSS_SELECTOR, "a[href='#tabs-storageview']").click()
            select = WebDriverWait(self.driver, 10).until(
                lambda d: d.find_element(By.ID, 'selectSourceIngest')
                if d.find_element(By.ID, 'selectSourceIngest').is_displayed() else False)
            chooser = Select(select)
            if source not in [option.text.strip() for option in chooser.options]:
                raise IngestUnavailable('Настроенный FTP-источник Storage отсутствует')
            started = {'seen': False}
            if chooser.first_selected_option.text.strip() != source:
                # Choosing a source may itself start its scan. Do not double-click refresh.
                chooser.select_by_visible_text(source)
                initial = self.storage_snapshot()
                if initial['source'] != source:
                    raise IngestUnavailable('Не подтвердился выбранный источник Storage')
                started['seen'] = initial['scanning']
                if not initial['scanning']:
                    self.driver.find_element(By.ID, 'refreshStorage').click()
            else:
                self.driver.find_element(By.ID, 'refreshStorage').click()
            stable = {'signature': None, 'since': 0}
            def completed(_):
                value = self.storage_snapshot()
                if value['source'] != source:
                    raise IngestUnavailable('Источник Storage изменился во время сканирования')
                if value['scanning']:
                    started['seen'] = True
                    stable['signature'] = None
                    return False
                if value['error']:
                    raise IngestUnavailable('Storage сообщил об ошибке сканирования')
                if not started['seen']:
                    return False  # Never mistake an old cached list for a new scan.
                signature = tuple((item['item_id'], item['kind'], tuple(item['statuses']))
                                  for item in value['items'])
                if signature != stable['signature']:
                    stable.update(signature=signature, since=time.monotonic())
                    return False
                return value if time.monotonic() - stable['since'] >= 2 else False
            result = WebDriverWait(self.driver, timeout, poll_frequency=0.1).until(completed)
            result['observed_at'] = datetime.now(timezone.utc).isoformat()
            if leave_open:
                return result
            self.driver.find_element(By.CSS_SELECTOR, "a[href='#tabs-ingestview']").click()
            self.wait_ready()
            self.require_idle()
            return result
        except IngestUnavailable:
            raise
        except Exception:
            raise IngestUnavailable('Завершение сканирования Storage не подтверждено') from None
        finally:
            if original_lock:
                self.set_panel_locked(True)

    def submit_cpl(self, source, cpl_id, before_click):
        """Explicit importer only. One native click; never retry an uncertain submission."""
        from uuid import UUID
        target = str(UUID(cpl_id.casefold().removeprefix('urn:uuid:')))
        scanned = self.scan_storage(source=source, leave_open=True)
        matches = [item for item in scanned['items'] if item['kind'] == 'cpl'
                   and item['item_id'].casefold().removeprefix('urn:uuid:') == target]
        if len(matches) != 1:
            raise IngestUnavailable('CPL не найден однозначно в свежем Storage')
        self.click_queue_navigation(self.driver.find_element(
            By.CSS_SELECTOR, "a[href='#tabs-ingestview']"))
        self.wait_ready()
        queue = require_idle(self.snapshot())
        old_ids = {job['job_id'] for job in queue['jobs']}
        self.driver.find_element(By.CSS_SELECTOR, "a[href='#tabs-storageview']").click()
        WebDriverWait(self.driver, 60).until(lambda _: self.storage_snapshot())
        original_lock = self.panel_locked()
        try:
            if original_lock:
                self.set_panel_locked(False)
            current = self.storage_snapshot()
            if current['source'] != source or current['scanning'] or current['error']:
                raise IngestUnavailable('Storage изменился перед импортом')
            rows = self.driver.find_elements(By.CSS_SELECTOR, '#scanContent .rowItem')
            rows = [row for row in rows if (row.get_attribute('id') or '').startswith('cplRow')
                    and (row.get_attribute('data-itemid') or '').casefold().removeprefix('urn:uuid:') == target]
            if len(rows) != 1:
                raise IngestUnavailable('Строка CPL неоднозначна; импорт запрещён')
            buttons = rows[0].find_elements(By.CSS_SELECTOR, '.btnIngest')
            if (len(buttons) != 1 or not buttons[0].is_displayed()
                    or not buttons[0].is_enabled()
                    or 'disabled' in (buttons[0].get_attribute('class') or '').split()):
                raise IngestUnavailable('Кнопка импорта выбранного CPL недоступна')
            before_click()  # Persist intent and re-check torrents BEFORE the only mutation.
            buttons[0].click()
            self.click_queue_navigation(self.driver.find_element(
                By.CSS_SELECTOR, "a[href='#tabs-ingestview']"))
            self.wait_ready()
            return self.wait_for_job(target, excluded_ids=old_ids)
        except Exception:
            capture_error(self.driver)
            raise
        finally:
            if original_lock:
                self.set_panel_locked(True)

    def submit_cached_cpl(self, source, cpl_id, before_click, baseline_ids, own_ids):
        """One item of an already checked batch. Never refresh or scan Storage here."""
        from uuid import UUID
        target = str(UUID(cpl_id.casefold().removeprefix('urn:uuid:')))
        self.click_queue_navigation(self.driver.find_element(
            By.CSS_SELECTOR, "a[href='#tabs-ingestview']"))
        require_batch_queue(self.wait_ready(), set(baseline_ids), set(own_ids))
        self.driver.find_element(By.CSS_SELECTOR, "a[href='#tabs-storageview']").click()
        WebDriverWait(self.driver, 60).until(lambda _: self.storage_snapshot())
        original_lock = self.panel_locked()
        try:
            if original_lock:
                self.set_panel_locked(False)
            def cached_button():
                current = self.storage_snapshot()
                if current['source'] != source or current['scanning'] or current['error']:
                    raise IngestUnavailable('Storage изменился после общего сканирования')
                rows = [row for row in self.driver.find_elements(By.CSS_SELECTOR, '#scanContent .rowItem')
                        if (row.get_attribute('id') or '').startswith('cplRow')
                        and (row.get_attribute('data-itemid') or '').casefold().removeprefix('urn:uuid:') == target]
                if len(rows) != 1:
                    raise IngestUnavailable('CPL отсутствует или неоднозначен в отсканированном списке')
                buttons = rows[0].find_elements(By.CSS_SELECTOR, '.btnIngest')
                if (len(buttons) != 1 or not buttons[0].is_displayed() or not buttons[0].is_enabled()
                        or 'disabled' in (buttons[0].get_attribute('class') or '').split()):
                    raise IngestUnavailable('Кнопка импорта пакета недоступна')
                return buttons[0]
            cached_button()
            before_click()
            # File checks/network IO above can take time. Recheck queue afterwards,
            # then re-query the cached row rather than clicking a stale element.
            self.click_queue_navigation(self.driver.find_element(
                By.CSS_SELECTOR, "a[href='#tabs-ingestview']"))
            queue = require_batch_queue(self.wait_ready(), set(baseline_ids), set(own_ids))
            old_ids = {job['job_id'] for job in queue['jobs']}
            self.driver.find_element(By.CSS_SELECTOR, "a[href='#tabs-storageview']").click()
            WebDriverWait(self.driver, 60).until(lambda _: self.storage_snapshot())
            cached_button().click()
            self.click_queue_navigation(self.driver.find_element(
                By.CSS_SELECTOR, "a[href='#tabs-ingestview']"))
            self.wait_ready()
            return self.wait_for_job(target, excluded_ids=old_ids)
        except Exception:
            capture_error(self.driver)
            raise
        finally:
            if original_lock:
                self.set_panel_locked(True)


@contextmanager
def open_ingest(config):
    driver = None
    try:
        try:
            url = projector_url(config)
            driver = build_driver(headless=config.get('browser_headless', True))
            driver.set_page_load_timeout(60)
            login(driver, url)
            driver.get(url + '/#sms/ingest')
            inspector = IngestInspector(driver)
            inspector.wait_ready()
        except IngestUnavailable:
            raise
        except Exception:
            raise IngestUnavailable('Barco недоступен для проверки Ingest; скачивание отложено') from None
        yield inspector
    except Exception:
        if driver is not None:
            capture_error(driver)
        raise
    finally:
        if driver is not None:
            try:
                driver.quit()
            except Exception:
                pass
