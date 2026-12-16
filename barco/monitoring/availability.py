"""Read-only cinema availability monitoring and durable Telegram notifications."""
from barco.paths import PROJECT_ROOT, config_path
import asyncio
from asyncio import sleep
from datetime import datetime, timezone
import ipaddress
import json
import logging
import os
import platform
from pathlib import Path
import re
import shutil
from urllib.parse import urlsplit

import httpx

BASE_DIR = PROJECT_ROOT
STATES = {
    'up': 'доступен',
    'down': 'не отвечает',
    'unknown': 'проверка недоступна',
    'unsupported': 'обновите API для проверки проектора',
    'auth_error': 'неверный или отсутствующий API-токен',
    'not_configured': 'проверка не настроена',
}
COMPONENTS = {'network': 'Сеть Mac / Tailscale', 'computer': 'Компьютер / Tailscale',
              'api': 'API', 'projector': 'Проектор (TCP)'}


def state_badge(value):
    return '🟢' if value == 'up' else '🔴' if value in ('down', 'auth_error') else '🟡'


def load_config():
    config = json.loads(config_path('availability_config.json', BASE_DIR).read_text(encoding='utf-8'))
    for key, minimum in [('interval_seconds', 30), ('failure_checks', 1), ('recovery_checks', 1)]:
        if type(config.get(key)) is not int or config[key] < minimum:
            raise ValueError(f'Invalid monitoring setting: {key}')
    return config


async def command(*args, timeout=5):
    """Bound subprocess lifetime; do not include output or secrets in errors."""
    process = None
    try:
        process = await asyncio.create_subprocess_exec(
            *args, stdout=asyncio.subprocess.PIPE, stderr=asyncio.subprocess.DEVNULL)
        output, _ = await asyncio.wait_for(process.communicate(), timeout)
        return process.returncode, output.decode('utf-8', errors='replace')
    except (OSError, asyncio.TimeoutError):
        return -1, ''
    finally:
        if process is not None and process.returncode is None:
            try:
                process.kill()
            except ProcessLookupError:
                pass
            await process.wait()


def tailscale_executable():
    return shutil.which('tailscale') or '/Applications/Tailscale.app/Contents/MacOS/Tailscale'


async def local_network_health(hosts):
    code, raw = await command(tailscale_executable(), 'status', '--json')
    try:
        data = json.loads(raw)
        if code != 0 or data.get('BackendState') != 'Running':
            return 'down'
        self_ips = data['Self']['TailscaleIPs']
    except (ValueError, KeyError, TypeError):
        return 'unknown'
    # This central installation runs on macOS, where VPSUS can override routes.
    if platform.system() != 'Darwin':
        return 'unknown'
    code, interfaces = await command('/sbin/ifconfig')
    interface = None
    current = None
    for line in interfaces.splitlines():
        if line and not line[0].isspace():
            current = line.split(':', 1)[0]
        if any(f'inet {ip} ' in line for ip in self_ips):
            interface = current
    if code != 0 or not interface:
        return 'unknown'
    for host in hosts:
        code, route = await command('/sbin/route', '-n', 'get', host)
        match = re.search(r'interface:\s*(\S+)', route)
        if code != 0 or not match:
            return 'unknown'
        if match[1] != interface:
            return 'down'
    return 'up'


async def computer_reachable(host):
    # Validate an actual Tailscale IP, never pass arbitrary callback/user text to CLI.
    address = ipaddress.ip_address(host)
    if address not in ipaddress.ip_network('100.64.0.0/10'):
        return 'unknown'
    code, _ = await command(tailscale_executable(), 'ping', '--timeout=3s', '--c=1',
                            str(address), timeout=5)
    return 'up' if code == 0 else ('unknown' if code == -1 else 'down')


async def probe_cinema(client, config):
    base = config.get('api_url', '').rstrip('/')
    host = config.get('tailscale_ip') or urlsplit(base).hostname
    if not base:
        return {'computer': await computer_reachable(host), 'api': 'not_configured',
                'projector': 'not_configured'}
    api_up = False
    try:
        response = await client.get(base + '/health')
        api_up = response.status_code == 200 and response.json().get('status') == 'ok'
    except (httpx.HTTPError, ValueError, AttributeError):
        pass
    if not api_up:
        return {'computer': await computer_reachable(host), 'api': 'down',
                'projector': 'unknown'}
    token = os.getenv(config['api_token_env'], '')
    if not token:
        return {'computer': 'up', 'api': 'auth_error', 'projector': 'unknown'}
    try:
        response = await client.get(base + '/monitor', headers={'X-API-Key': token})
        if response.status_code in (401, 403):
            api = 'auth_error'
            projector = 'unknown'
        elif response.status_code == 404:
            api, projector = 'up', 'unsupported'
        else:
            response.raise_for_status()
            value = response.json()['projector_reachable']
            if type(value) is not bool:
                raise ValueError('Invalid probe result')
            api, projector = 'up', 'up' if value else 'down'
    except (httpx.HTTPError, ValueError, KeyError, TypeError):
        api, projector = 'up', 'unknown'
    return {'computer': 'up', 'api': api, 'projector': projector}


class MonitorStore:
    """Persist debounced states and an outbox with per-recipient acknowledgments."""
    def __init__(self, path):
        self.path = Path(path)
        self.path.parent.mkdir(parents=True, exist_ok=True)
        if self.path.exists():
            # Do not silently discard an unreadable outbox and repeat old alerts.
            self.data = json.loads(self.path.read_text(encoding='utf-8'))
        else:
            self.data = {'states': {}, 'outbox': [], 'last_check': None}

    def save(self):
        temporary = self.path.with_suffix('.tmp')
        temporary.write_text(json.dumps(self.data, ensure_ascii=False), encoding='utf-8')
        temporary.replace(self.path)

    def observe(self, snapshots, labels, recipients, config):
        changes = []
        for site, snapshot in snapshots.items():
            for component, observed in snapshot.items():
                key = site + ':' + component
                item = self.data['states'].setdefault(key, {
                    'stable': None, 'candidate': None, 'count': 0})
                if item['candidate'] == observed:
                    item['count'] += 1
                else:
                    item.update(candidate=observed, count=1)
                threshold = config['recovery_checks'] if observed == 'up' else config['failure_checks']
                previous = item['stable']
                if item['count'] < threshold or previous == observed:
                    continue
                item['stable'] = observed
                if previous is None and observed == 'up':
                    continue  # Healthy first run sets a baseline without spam.
                prefix = 'Восстановление' if observed == 'up' else 'Проблема'
                text = f"{state_badge(observed)} {prefix}: {labels[site]} — {COMPONENTS[component]}: {STATES[observed]}."
                if observed == 'up' and previous not in (None, 'up'):
                    text += ' Связь восстановлена / проверка снова доступна.'
                elif component == 'network':
                    text += ' Проверьте Tailscale и маршруты на Mac.'
                elif component == 'api' and observed == 'down' and snapshot.get('computer') == 'up':
                    text += ' На ПК кинотеатра запустите Start Barco API.cmd.'
                elif component == 'computer' and observed == 'down':
                    text += ' Проверьте питание ПК, Интернет и Tailscale.'
                elif component == 'projector' and observed == 'down':
                    text += ' Проверьте локальную сеть и адрес проектора на ПК кинотеатра.'
                changes.append(text)
        self.data['last_check'] = datetime.now(timezone.utc).isoformat()
        if changes and recipients:
            text = 'Мониторинг кинотеатров\n' + '\n'.join(changes)
            text += '\nКомпьютер «не отвечает» означает недоступность через Tailscale, не обязательно выключение.'
            self.data['outbox'].append({'text': text, 'pending': sorted(recipients)})
        self.save()
        return changes

    async def deliver(self, bot, recipients):
        for event in list(self.data['outbox']):
            for user in list(event['pending']):
                if user not in recipients:
                    event['pending'].remove(user)
                    self.save()
                    continue
                try:
                    await bot.send_message(user, event['text'])
                except Exception as error:
                    logging.getLogger('barco-monitor').warning(
                        'Notification delivery failed (%s)', type(error).__name__)
                    continue
                event['pending'].remove(user)
                self.save()
            if not event['pending']:
                self.data['outbox'].remove(event)
                self.save()


def monitor_logger():
    logger = logging.getLogger('barco-monitor')
    if not any(isinstance(handler, logging.FileHandler) for handler in logger.handlers):
        path = BASE_DIR / 'automation_artifacts' / 'availability_monitor.log'
        path.parent.mkdir(parents=True, exist_ok=True)
        handler = logging.FileHandler(path, encoding='utf-8')
        handler.setFormatter(logging.Formatter('%(asctime)s %(levelname)s %(message)s'))
        logger.addHandler(handler)
    logger.setLevel(logging.INFO)
    return logger


async def poll_availability(application, cinemas, recipients):
    logger = monitor_logger()
    config = load_config()
    if not config.get('enabled', True):
        logger.info('Monitoring disabled')
        return
    sites = {key: value for key, value in cinemas.items()
             if value.get('monitoring_enabled', True)}
    sites.update(config.get('extra_computers', {}))
    labels = {key: value['label'] for key, value in sites.items()}
    labels['local'] = 'Mac мониторинга'
    hosts = [value.get('tailscale_ip') or urlsplit(value['api_url']).hostname
             for value in sites.values()]
    store = MonitorStore(BASE_DIR / 'automation_artifacts' / 'availability_state.json')
    logger.info('Monitoring started: interval=%s sites=%s', config['interval_seconds'], list(sites))
    async with httpx.AsyncClient(timeout=5, trust_env=False, follow_redirects=False) as client:
        while True:
            try:
                local = await local_network_health(hosts)
                snapshots = {'local': {'network': local}}
                if local == 'up':
                    results = await asyncio.gather(*(probe_cinema(client, value) for value in sites.values()))
                    snapshots.update(zip(sites, results))
                else:
                    # Break failure streaks; do not announce remote recovery without a probe.
                    for key, item in store.data['states'].items():
                        if not key.startswith('local:'):
                            item.update(candidate=None, count=0)
                changes = store.observe(snapshots, labels, recipients, config)
                for change in changes:
                    logger.warning('%s', change)
                await store.deliver(application.bot, recipients)
            except Exception as error:
                logger.error('Monitoring cycle failed (%s)', type(error).__name__)
            await sleep(config['interval_seconds'])
