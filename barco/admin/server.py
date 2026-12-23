"""Loopback-only admin panel. Remote cinema access is GET probes only."""
import argparse
import asyncio
import hashlib
import hmac
import json
import os
from pathlib import Path
import plistlib
import re
import secrets
import sqlite3
import subprocess
import time
import webbrowser
from urllib.parse import urlsplit

import httpx
from fastapi import FastAPI, HTTPException, Request, Query
from uuid import UUID
from barco.admin import action_logs
from fastapi.responses import FileResponse, JSONResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel, ConfigDict
from typing import Literal
from starlette.middleware.trustedhost import TrustedHostMiddleware

from barco.paths import PROJECT_ROOT, config_path
from barco.monitoring.availability import command, local_network_health, probe_cinema
from barco.admin import data
from barco.guardian import control as guardian_control
from barco.pairing import mac as pairing

PORT = 8877
LABEL = 'local.barco.admin'


class ChatSetting(BaseModel):
    model_config = ConfigDict(extra='forbid', strict=True)
    chat: str
    cinema: str | None
    mode: Literal['observe', 'test', 'live']


class SettingsChange(BaseModel):
    model_config = ConfigDict(extra='forbid', strict=True)
    revision: str
    enabled: bool
    rows: list[ChatSetting]


class ApplyChange(BaseModel):
    model_config = ConfigDict(extra='forbid', strict=True)
    change: SettingsChange
    preview: str
    expires: int
    confirmation: Literal['ПРИМЕНИТЬ']
    acknowledge_live: bool


class GuardianAction(BaseModel):
    model_config = ConfigDict(extra='forbid', strict=True)
    action: Literal['start', 'restart', 'update']
    release: str | None = None


class GuardianConfirmation(BaseModel):
    model_config = ConfigDict(extra='forbid', strict=True)
    id: str
    confirmation: Literal['ВОССТАНОВИТЬ API', 'ОБНОВИТЬ API']


class PairingRequest(BaseModel):
    model_config = ConfigDict(extra='forbid', strict=True)
    cinema: str
    confirmation: Literal['СОПРЯЧЬ']
    label: str | None = None
    tailscale_ip: str | None = None


def get_token(root):
    folder = root / 'automation_artifacts' / 'admin'
    folder.mkdir(parents=True, exist_ok=True, mode=0o700)
    folder.chmod(0o700)
    path = folder / 'access.key'
    try:
        fd = os.open(path, os.O_CREAT | os.O_EXCL | os.O_WRONLY, 0o600)
    except FileExistsError:
        token = path.read_text().strip()
        if not re.fullmatch(r'[0-9a-f]{64}', token):
            raise RuntimeError('Invalid admin key; refusing to replace it')
        path.chmod(0o600)
        return token
    token = secrets.token_hex(32)
    with os.fdopen(fd, 'w') as file:
        file.write(token + '\n')
    return token


def sign_preview(token, change, expires):
    raw = json.dumps([change, expires], sort_keys=True, ensure_ascii=False).encode()
    return hmac.new(token.encode(), raw, hashlib.sha256).hexdigest()


async def services():
    result = {}
    for kind, label in [('bot', 'local.barco.telegram'), ('observer', 'local.barco.max-observer'),
                        ('admin', LABEL)]:
        code, output = await command('/bin/launchctl', 'print', f'gui/{os.getuid()}/{label}', timeout=2)
        match = re.search(r'^\s*state = ([^\n]+)', output, re.M)
        result[kind] = match[1].strip() if code == 0 and match else 'unknown'
    return result


def cinema_configs(root):
    cinemas = data.read_json(config_path('cinemas.json', root), {})
    extra = data.read_json(config_path('availability_config.json', root), {}).get('extra_computers', {})
    return {**cinemas, **{k: v for k, v in extra.items() if k not in cinemas}}


def create_app(root=PROJECT_ROOT, token=None):
    root = Path(root).resolve()
    token = token or get_token(root)
    app = FastAPI(docs_url=None, redoc_url=None, openapi_url=None)
    app.add_middleware(TrustedHostMiddleware, allowed_hosts=['127.0.0.1', 'localhost', 'testserver'])
    check_lock = asyncio.Lock()
    pairing_lock = asyncio.Lock()
    last_probe = 0.0
    static = Path(__file__).parent / 'static'
    log_task = None

    async def collect_action_logs():
        while True:
            await asyncio.sleep(30)
            try:
                await action_logs.sync_all(root, cinema_configs(root))
            except (OSError, ValueError, sqlite3.Error):
                # Keep the last replica available during a temporary collection failure.
                pass

    @app.on_event('startup')
    async def start_log_collection():
        nonlocal log_task
        log_task = asyncio.create_task(collect_action_logs())

    @app.on_event('shutdown')
    async def stop_log_collection():
        if log_task:
            log_task.cancel()
            await asyncio.gather(log_task, return_exceptions=True)


    @app.on_event('startup')
    def recover_pairing():
        pairing.recover_sessions(root)

    @app.middleware('http')
    async def security(request: Request, call_next):
        if request.url.path.startswith('/api/'):
            supplied = request.headers.get('authorization', '')
            if not hmac.compare_digest(supplied.encode(), ('Bearer ' + token).encode()):
                return JSONResponse({'detail': 'Нужен ключ доступа к админке.'}, status_code=401)
            if request.method != 'GET':
                origin = request.headers.get('origin')
                if (request.headers.get('x-admin-request') != '1'
                        or origin and origin != str(request.base_url).rstrip('/')):
                    return JSONResponse({'detail': 'Запрос из другого источника запрещён.'}, status_code=403)
                try:
                    length = int(request.headers.get('content-length', '0'))
                except ValueError:
                    return JSONResponse({'detail': 'Некорректный размер запроса.'}, status_code=400)
                if length > 32768 or length < 0:
                    return JSONResponse({'detail': 'Слишком большой запрос.'}, status_code=413)
        response = await call_next(request)
        response.headers.update({'Cache-Control': 'no-store', 'X-Content-Type-Options': 'nosniff',
                                 'Referrer-Policy': 'no-referrer',
                                 'Content-Security-Policy': "default-src 'self'; script-src 'self'; style-src 'self'; "
                                 "connect-src 'self'; img-src 'self'; frame-ancestors 'none'; base-uri 'none'; form-action 'none'"})
        return response

    @app.exception_handler(ValueError)
    async def invalid(request, error):
        # ValueErrors here are deliberate validation messages, not SDK/network responses.
        return JSONResponse({'detail': str(error)}, status_code=409)

    @app.get('/')
    def index():
        return FileResponse(static / 'index.html')

    app.mount('/static', StaticFiles(directory=static), name='static')

    @app.get('/api/overview')
    async def overview():
        configs = cinema_configs(root)
        stored = data.read_json(root / 'automation_artifacts' / 'availability_state.json', {})
        manual = data.read_json(root / 'automation_artifacts' / 'admin' / 'probes.json', {})
        sites = []
        guardians = data.read_json(config_path('guardian_connections.json', root), {})
        for key, cfg in configs.items():
            components = {component: (stored.get('states', {}).get(key + ':' + component, {}).get('stable')
                                      or stored.get('states', {}).get(key + ':' + component, {}).get('candidate')
                                      or 'unknown') for component in ['computer', 'api', 'projector']}
            stamp = stored.get('last_check')
            if manual.get('checked_at', '') > (stamp or '') and key in manual.get('sites', {}):
                components = manual['sites'][key]
                stamp = manual['checked_at']
            sites.append({'id': key, 'label': cfg['label'], 'api_url': cfg.get('api_url'),
                          'components': components, 'checked_at': stamp,
                          'token_configured': bool(os.getenv(cfg.get('api_token_env', ''), ''))})
            sites[-1]['guardian_configured'] = guardians.get(key, {}).get('enabled') is True
            sites[-1]['projector_web_url'] = data.projector_web_url(cfg)
        obs = data.observer_data(root)
        monitor = data.read_json(config_path('availability_config.json', root), {})
        return {'cinemas': sites, 'services': await services(), 'checkpoints': obs['checkpoints'],
                'monitor_interval_seconds': monitor.get('interval_seconds'),
                'local_network': manual.get('local_network'), 'control_enabled': False,
                'server_time': data.now()}

    @app.post('/api/check')
    async def check():
        nonlocal last_probe
        if check_lock.locked() or time.monotonic() - last_probe < 15:
            raise HTTPException(429, 'Проверка уже запущена или выполнялась недавно. Подождите 15 секунд.')
        async with check_lock:
            last_probe = time.monotonic()
            configs = cinema_configs(root)
            hosts = [v.get('tailscale_ip') or urlsplit(v.get('api_url', '')).hostname for v in configs.values()]
            network = await local_network_health(hosts)
            if network == 'up':
                async with httpx.AsyncClient(timeout=5, trust_env=False, follow_redirects=False) as client:
                    results = await asyncio.gather(*(probe_cinema(client, cfg) for cfg in configs.values()))
                snapshots = dict(zip(configs, results))
            else:
                snapshots = {key: {'computer': 'unknown', 'api': 'unknown', 'projector': 'unknown'} for key in configs}
            result = {'checked_at': data.now(), 'local_network': network, 'sites': snapshots}
            folder = root / 'automation_artifacts' / 'admin'
            folder.mkdir(parents=True, exist_ok=True, mode=0o700)
            temporary = folder / 'probes.tmp'
            temporary.write_text(json.dumps(result), encoding='utf-8')
            temporary.replace(folder / 'probes.json')
            data.audit(root, 'read_only_check', result)
            return result

    @app.get('/api/history')
    def history():
        return data.history(root)

    @app.get('/api/action-journal')
    def action_history():
        return action_logs.jobs(root)

    @app.get('/api/action-journal/{cinema}/{job_id}')
    def action_output(cinema: str, job_id: UUID, after: int = Query(0, ge=0)):
        if cinema not in cinema_configs(root):
            raise HTTPException(404, 'Unknown cinema')
        return action_logs.log_page(root, cinema, str(job_id), after)

    @app.post('/api/pairing')
    async def begin_pairing(body: PairingRequest):
        async with pairing_lock:
            return pairing.begin(root,body.cinema,body.label,body.tailscale_ip)

    @app.post('/api/pairing/{identifier}/check')
    async def check_pairing(identifier: str):
        async with pairing_lock:
            value=await pairing.check(root,identifier)
            if value['state']=='completed' and pairing.claim_bot_reload(root,identifier):
                # Fixed local service only; never forwards a command to a cinema.
                code,_=await command('/bin/launchctl','kickstart','-k',f"gui/{getattr(os,'getuid',lambda:0)()}/local.barco.telegram",timeout=10)
                value['bot_reload_ok']=code==0
                pairing.record_bot_reload(root,identifier,code==0)
                data.audit(root,'cinema_paired',{'cinema':value['cinema'],'bot_reload_ok':code==0})
            return value

    @app.post('/api/pairing/{identifier}/cancel')
    async def cancel_pairing(identifier: str):
        async with pairing_lock:
            return pairing.cancel(root,identifier)

    @app.get('/api/guardian/{cinema}')
    async def guardian_status(cinema: str):
        try:
            return await guardian_control.remote_status(root, cinema)
        except ValueError as error:
            raise HTTPException(503, str(error))
        except Exception:
            raise HTTPException(503, 'Агент восстановления недоступен. Проверьте Tailscale, установку и отдельный токен.')

    @app.post('/api/guardian/{cinema}/preview')
    async def guardian_preview(cinema: str, action: GuardianAction):
        try:
            if action.release is not None:
                return await guardian_control.propose(root, cinema, action.action, 0, 'admin', release=action.release)
            return await guardian_control.propose(root, cinema, action.action, 0, 'admin')
        except ValueError as error:
            raise HTTPException(409, str(error))
        except Exception:
            raise HTTPException(503, 'Агент восстановления не отвечает. Запрос не отправлен.')

    @app.post('/api/guardian/confirm')
    async def guardian_confirm(body: GuardianConfirmation):
        try:
            result = await guardian_control.confirm(root, body.id, 0, 'admin', confirmation=body.confirmation)
        except ValueError as error:
            raise HTTPException(409, str(error))
        data.audit(root, 'guardian_command', result)
        return result

    @app.get('/api/max')
    def max_settings():
        try:
            return data.settings(root)
        except (OSError, ValueError):
            raise HTTPException(503, 'Конфиг MAX недоступен или некорректен; изменения заблокированы.')

    @app.post('/api/max/preview')
    def preview(change: SettingsChange):
        payload = change.model_dump()
        _, differences = data.prepare_settings(root, payload)
        expires = int(time.time()) + 120
        return {'preview': sign_preview(token, payload, expires), 'expires': expires,
                'differences': differences, 'requires_live_ack': any(r['mode'] == 'live' for r in payload['rows'])}

    @app.post('/api/max/apply')
    def apply(change: ApplyChange):
        payload = change.change.model_dump()
        if change.expires < time.time() or change.expires > time.time() + 120:
            raise HTTPException(409, 'Предпросмотр устарел. Повторите проверку изменений.')
        expected = sign_preview(token, payload, change.expires)
        if not hmac.compare_digest(change.preview, expected):
            raise HTTPException(409, 'Настройки не совпадают с предпросмотром.')
        if any(r['mode'] == 'live' for r in payload['rows']) and not change.acknowledge_live:
            raise HTTPException(409, 'Подтвердите режим реальных команд после кнопки в Telegram.')
        return data.save_settings(root, payload)

    return app


def install_service():
    root = PROJECT_ROOT
    folder = root / 'automation_artifacts' / 'admin'
    get_token(root)
    definition = {'Label': LABEL, 'ProgramArguments': ['/bin/bash', str(root / 'scripts/macos/run_admin_service.sh')],
                  'WorkingDirectory': str(root), 'RunAtLoad': True, 'KeepAlive': True,
                  'ThrottleInterval': 60, 'Umask': 0o077,
                  'EnvironmentVariables': {'PYTHONUNBUFFERED': '1'},
                  'StandardOutPath': str(folder / 'server.log'), 'StandardErrorPath': str(folder / 'server.log')}
    target = Path.home() / 'Library/LaunchAgents' / (LABEL + '.plist')
    target.parent.mkdir(parents=True, exist_ok=True)
    if target.exists() and plistlib.loads(target.read_bytes()).get('WorkingDirectory') != str(root):
        raise RuntimeError('Admin service belongs to another checkout')
    target.write_bytes(plistlib.dumps(definition))
    target.chmod(0o600)
    domain = f'gui/{os.getuid()}'
    subprocess.run(['launchctl', 'bootout', domain + '/' + LABEL], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    subprocess.run(['launchctl', 'enable', domain + '/' + LABEL], check=True)
    subprocess.run(['launchctl', 'bootstrap', domain, str(target)], check=True)
    print('Admin service installed: http://127.0.0.1:8877')


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--open', action='store_true', help='Open the existing local service with its private access key')
    parser.add_argument('--install-service', action='store_true')
    args = parser.parse_args()
    os.umask(0o077)
    token = get_token(PROJECT_ROOT)
    if args.install_service:
        install_service()
    elif args.open:
        webbrowser.open(f'http://127.0.0.1:{PORT}/#key={token}')
    else:
        import uvicorn
        uvicorn.run(create_app(PROJECT_ROOT, token), host='127.0.0.1', port=PORT, access_log=False)


if __name__ == '__main__':
    main()
