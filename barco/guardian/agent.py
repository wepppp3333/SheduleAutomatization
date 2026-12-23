"""Independent Windows API guardian. Fixed commands only; never projector actions."""
import argparse
from contextlib import asynccontextmanager, contextmanager
from datetime import datetime, timezone
import hmac
import ipaddress
import json
import logging
import os
from pathlib import Path
import socket
import sqlite3
import subprocess
import sys
import threading
import time
from uuid import UUID, uuid4

from fastapi import FastAPI, Header, HTTPException, Request
from pydantic import BaseModel, ConfigDict
from typing import Literal
import httpx

from barco.paths import PROJECT_ROOT, config_path
from barco.guardian import catalog, update

logger = logging.getLogger('barco-guardian')


def tail_ip(value):
    ip = ipaddress.ip_address(value)
    if ip.version != 4 or ip not in ipaddress.ip_network('100.64.0.0/10'):
        raise ValueError('Tailscale IPv4 required')
    return str(ip)


def load_config(path):
    cfg = json.loads(Path(path).read_text(encoding='utf-8-sig'))
    if cfg.get('enabled') is not True:
        raise ValueError('Guardian must be explicitly installed/enabled')
    cfg['bind_host'] = tail_ip(cfg['bind_host'])
    ips = cfg.get('controller_ips')
    if not isinstance(ips, list) or not ips:
        raise ValueError('Explicit controller Tailscale IPs required')
    cfg['controller_ips'] = [tail_ip(ip) for ip in ips]
    for key, default, low, high in [('poll_seconds', 15, 5, 120), ('failure_checks', 3, 2, 10),
                                   ('startup_grace_seconds', 45, 20, 120), ('max_starts', 3, 1, 5)]:
        value = cfg.setdefault(key, default)
        if type(value) is not int or not low <= value <= high:
            raise ValueError('Invalid guardian setting: ' + key)
    return cfg


class Command(BaseModel):
    model_config = ConfigDict(extra='forbid', strict=True)
    request_id: str
    action: Literal['start', 'restart', 'update']
    expected_release: str | None = None
    expected_current: str | None = None
    expected_manifest: str | None = None
    expected_archive: str | None = None
    expected_instance: str
    expected_pid: int | None


class Guardian:
    def __init__(self, root, cfg, api_token, guardian_token):
        self.root, self.cfg = Path(root), cfg
        self.api_token, self.token = api_token, guardian_token
        self.instance = uuid4().hex
        self.process = None
        self.started = 0.0
        self.failures = 0
        self.reported_probe = None
        self.snapshot = {'api_reachable': False, 'api_status': 'unknown', 'needs_review': False,
                         'blocked_reason': 'awaiting_first_check', 'checked_at': None}
        self.lock = threading.RLock()
        self.directory = self.root / 'automation_artifacts' / 'guardian'
        self.directory.mkdir(parents=True, exist_ok=True)
        self.db_path = self.directory / 'guardian.sqlite3'
        with self.db() as db:
            db.executescript('''CREATE TABLE IF NOT EXISTS requests
                (id TEXT PRIMARY KEY, action TEXT, status TEXT, result TEXT, created REAL);
                CREATE TABLE IF NOT EXISTS events (created REAL, kind TEXT, detail TEXT);
                CREATE TABLE IF NOT EXISTS pairing_claims (id TEXT PRIMARY KEY, created REAL);''')

    @contextmanager
    def db(self):
        connection = sqlite3.connect(self.db_path, timeout=5)
        try:
            with connection:
                yield connection
        finally:
            connection.close()

    def owned_alive(self):
        return self.process is not None and self.process.poll() is None

    def artifacts_writable(self):
        # Use the Guardian's actual process identity and the API's data folder.
        probe = self.directory.parent / f'.guardian-write-{uuid4().hex}.tmp'
        target = probe.with_suffix('.check')
        try:
            with probe.open('x', encoding='ascii') as handle:
                handle.write('ok')
            probe.replace(target)
            target.unlink()
            return True
        except OSError:
            return False
        finally:
            for path in (probe, target):
                try:
                    path.unlink(missing_ok=True)
                except OSError:
                    pass

    def status(self):
        writable = self.artifacts_writable()
        with self.lock:
            return dict(self.snapshot, protocol=1, instance=self.instance,
                        pairing_protocol=1, artifacts_writable=writable,
                        update_candidate=update.candidate(self.root, self.cfg),
                        update_catalog=catalog.entries(self.root, self.cfg),
                        managed=self.owned_alive(), api_pid=self.process.pid if self.owned_alive() else None)

    def pairing_offer(self, identifier, auth):
        import re
        if not re.fullmatch(r'[0-9a-f]{32}',identifier) or not re.fullmatch(r'[0-9a-f]{64}',auth):
            raise HTTPException(403,'Pairing authorization required')
        path=self.directory/'pairing_offer.json'
        if not path.exists():raise HTTPException(404,'Pairing offer not prepared')
        if path.stat().st_size>16384:raise HTTPException(503,'Invalid pairing offer')
        try:
            offer=json.loads(path.read_text(encoding='utf-8'))
            if not isinstance(offer,dict) or offer.get('version')!=1 or not all(isinstance(offer.get(k),str) for k in ('nonce','ciphertext','auth_digest')):
                raise HTTPException(503,'Invalid pairing offer')
            if offer.get('id')!=identifier:raise HTTPException(404,'Pairing offer not prepared')
            import hashlib
            if not hmac.compare_digest(offer.get('auth_digest',''),hashlib.sha256(auth.encode()).hexdigest()):
                raise HTTPException(403,'Pairing authorization required')
            if type(offer.get('expires')) is not int or not time.time()<offer['expires']<=time.time()+330:
                raise HTTPException(410,'Pairing offer expired')
        except (ValueError,TypeError):raise HTTPException(503,'Invalid pairing offer')
        if not self.probe()['api_reachable']:
            raise HTTPException(425,'API not ready for pairing yet')
        with self.db() as db:
            try:db.execute('INSERT INTO pairing_claims VALUES(?,?)',(identifier,time.time()))
            except sqlite3.IntegrityError:raise HTTPException(410,'Pairing offer already consumed')
        return {key:offer[key] for key in ('version','id','expires','nonce','ciphertext')}

    def local(self, method, path):
        # Not a proxy: every caller supplies a hard-coded local API route.
        with httpx.Client(timeout=3, trust_env=False) as client:
            return client.request(method, 'http://127.0.0.1:8080' + path,
                                  headers={'X-API-Key': self.api_token, 'X-Guardian-Key': self.token})

    def probe(self):
        try:
            response = self.local('GET', '/status')
            response.raise_for_status()
            payload = response.json()
            status = payload['status']
            if status not in ('idle', 'running', 'waiting', 'success', 'failed', 'cancelled', 'interrupted'):
                raise ValueError('Unknown API state')
            return {'api_reachable': True, 'api_status': status, 'needs_review': status == 'interrupted',
                    'blocked_reason': 'operator_review_required' if status == 'interrupted' else None}
        except (httpx.HTTPError, ValueError, KeyError, TypeError):
            return {'api_reachable': False, 'api_status': 'unknown', 'needs_review': False,
                    'blocked_reason': 'api_unavailable'}

    def port_free(self):
        try:
            # Allow the local TCP stack time to report an explicit refusal.
            # A timeout remains unknown, never permission to start another API.
            with socket.create_connection(('127.0.0.1', 8080), timeout=3):
                return False
        except ConnectionRefusedError:
            return True
        except OSError as error:
            logger.warning('Local API port check unconfirmed: %s (errno=%s, winerror=%s)',
                           type(error).__name__, error.errno, getattr(error, 'winerror', None))
            return False  # Unknown is not proof that the port is free.

    def event(self, kind, detail):
        with self.db() as db:
            db.execute('INSERT INTO events VALUES(?,?,?)', (time.time(), kind, detail))

    def check_budget(self, manual=False):
        with self.db() as db:
            count, last = db.execute("SELECT count(*),max(created) FROM events WHERE kind='start_intent' AND created>?",
                                     (time.time()-600,)).fetchone()
        if count >= self.cfg['max_starts']:
            raise ValueError('restart_budget_exhausted')
        if not manual and last and time.time()-last < min(120, 30 * 2 ** max(0, count-1)):
            raise ValueError('restart_backoff')

    def start_api(self, manual=False, *, release=None, update_fenced=False, rollback=False):
        if self.owned_alive() or not self.port_free():
            raise ValueError('api_running_or_port_occupied')
        if not rollback:
            self.check_budget(manual)
        self.event('start_intent', 'manual' if manual else 'automatic')
        env = dict(os.environ, BARCO_API_TOKEN=self.api_token, BARCO_GUARDIAN_TOKEN=self.token,
                   BARCO_MANAGED_API='1')
        executable, cwd = sys.executable, self.root
        if os.getenv('BARCO_PACKAGED') == '1':
            if release is None:
                release = json.loads((self.root / 'current.json').read_text(encoding='utf-8-sig'))['release_id']
            import re
            if not isinstance(release, str) or not re.fullmatch(r'[A-Za-z0-9][A-Za-z0-9._-]{0,99}', release):
                raise ValueError('invalid_release_pointer')
            cwd = self.root / 'releases' / release
            executable = str(cwd / 'runtime/python.exe')
        env.pop('BARCO_UPDATE_FENCED', None)
        if update_fenced:
            env['BARCO_UPDATE_FENCED'] = '1'
        # Interactive logged-in Windows user, not SYSTEM/session 0. No shell or user command text.
        with (self.directory / 'api.log').open('ab') as log:
            flags = ['-B'] if os.getenv('BARCO_PACKAGED') == '1' else []
            self.process = subprocess.Popen([executable, *flags, '-m', 'uvicorn', 'barco.api.server:app',
                '--host', '0.0.0.0', '--port', '8080', '--no-access-log'], cwd=cwd, env=env,
                stdin=subprocess.DEVNULL, stdout=log, stderr=subprocess.STDOUT)
        self.started = time.monotonic()
        self.failures = 0
        logger.info('API process started: pid=%s; no commands replayed', self.process.pid)
        return {'status': 'starting', 'api_pid': self.process.pid, 'commands_replayed': False}

    def tick(self):
        with self.lock:
            self.snapshot = dict(self.probe(), checked_at=datetime.now(timezone.utc).isoformat())
            observed = (self.snapshot['api_reachable'], self.snapshot['api_status'])
            if observed != self.reported_probe:
                if observed[0]:
                    logger.info('API confirmed reachable on port 8080: status=%s', observed[1])
                else:
                    logger.warning('API not confirmed reachable on port 8080; checking before any start')
                self.reported_probe = observed
            if self.snapshot['api_reachable']:
                self.failures = 0
                return
            self.failures += 1
            if self.owned_alive():
                # Never kill a hung/busy process just because a health probe timed out.
                self.snapshot['blocked_reason'] = ('starting' if time.monotonic()-self.started < self.cfg['startup_grace_seconds']
                                                    else 'api_alive_but_unconfirmed')
                return
            if self.failures < self.cfg['failure_checks']:
                return
            try:
                self.start_api()
                self.snapshot['blocked_reason'] = 'starting'
            except ValueError as error:
                self.snapshot['blocked_reason'] = str(error)
                logger.warning('API start deferred: %s', error)
            except OSError:
                self.snapshot['blocked_reason'] = 'launch_failed'
                self.event('launch_failed', 'OSError')

    def execute(self, command):
        UUID(command.request_id)
        with self.lock:
            with self.db() as db:
                prior = db.execute('SELECT action,status,result FROM requests WHERE id=?', (command.request_id,)).fetchone()
                if prior:
                    if prior[0] != command.action:
                        raise ValueError('request_action_mismatch')
                    return json.loads(prior[2]) if prior[2] else {'status': 'unknown', 'retry_forbidden': True}
            current = self.status()
            if command.expected_instance != self.instance or command.expected_pid != current['api_pid']:
                raise ValueError('guardian_or_api_changed_refresh_confirmation')
            with self.db() as db:
                db.execute('INSERT INTO requests VALUES(?,?,?,?,?)', (command.request_id, command.action,
                           'pending', None, time.time()))  # Persist before spawn/terminate.
            try:
                observed = self.probe()
                if command.action == 'start':
                    result = {'status': 'already_running'} if observed['api_reachable'] else self.start_api(manual=True)
                elif command.action == 'update':
                    expected = (next((r for r in current['update_catalog']
                                      if r['release'] == command.expected_release), None)
                                if command.expected_archive else current['update_candidate'])
                    if (not expected or command.expected_release != expected['release']
                            or command.expected_current != expected['current']
                            or command.expected_manifest != expected['manifest_sha256']
                            or command.expected_archive != expected.get('archive_sha256')
                            or not observed['api_reachable']
                            or observed['api_status'] not in ('idle','success','failed','cancelled')):
                        raise ValueError('update_candidate_changed_or_api_busy')
                    if command.expected_archive:
                        catalog.download_and_stage(self.root, expected)
                        if expected not in catalog.entries(self.root, self.cfg):
                            raise ValueError('update_catalog_changed')
                    result = update.execute(self, expected)
                else:
                    if not self.owned_alive():
                        raise ValueError('not_managed_process_restart_refused')
                    if not observed['api_reachable'] or observed['api_status'] not in ('idle','success','failed','cancelled'):
                        raise ValueError('busy_or_unknown_state_restart_refused')
                    self.check_budget(manual=True)
                    drained = self.local('POST', '/maintenance/drain')
                    if drained.status_code != 200 or drained.json().get('status') != 'draining':
                        raise ValueError('api_restart_guard_not_confirmed')
                    self.process.terminate()  # Only the Popen object created by THIS guardian.
                    self.process.wait(timeout=10)
                    result = self.start_api(manual=True)
                self.event('confirmed_' + command.action, result['status'])
            except Exception as error:
                result = {'status': 'refused' if isinstance(error, ValueError) else 'unknown',
                          'reason': str(error) if isinstance(error, ValueError) else type(error).__name__,
                          'retry_forbidden': True}
                if command.action == 'restart' and self.owned_alive():
                    try:
                        self.local('POST', '/maintenance/cancel')
                    except Exception:
                        pass
            with self.db() as db:
                db.execute('UPDATE requests SET status=?,result=? WHERE id=?',
                           (result['status'], json.dumps(result), command.request_id))
            return result


def create_app(manager):
    stop = threading.Event()
    def watch():
        while not stop.is_set():
            try:
                manager.tick()
            except Exception as error:
                logger.exception('Guardian check failed')
                manager.event('watch_error', type(error).__name__)
            stop.wait(manager.cfg['poll_seconds'])

    @asynccontextmanager
    async def lifespan(app):
        worker = threading.Thread(target=watch, daemon=True)
        worker.start()
        yield
        stop.set()
        worker.join(timeout=12)

    app = FastAPI(docs_url=None, redoc_url=None, openapi_url=None, lifespan=lifespan)

    @app.middleware('http')
    async def guard(request: Request, call_next):
        from fastapi.responses import JSONResponse
        if not request.client or request.client.host not in manager.cfg['controller_ips']:
            return JSONResponse({'detail': 'Controller address not allowed'}, status_code=403)
        if request.method=='GET' and request.url.path.startswith('/pairing/'):
            # Separate encrypted, one-use enrollment; never authorizes /command.
            return await call_next(request)
        key = request.headers.get('x-guardian-key', '')
        if not hmac.compare_digest(key.encode(), manager.token.encode()):
            return JSONResponse({'detail': 'Guardian authorization required'}, status_code=401)
        return await call_next(request)

    @app.get('/status')
    def status():
        return manager.status()

    @app.get('/pairing/{identifier}')
    def pairing(identifier: str, x_pairing_auth: str = Header(default='')):
        return manager.pairing_offer(identifier,x_pairing_auth)

    @app.post('/command')
    def run(body: Command):
        try:
            return manager.execute(body)
        except ValueError as error:
            raise HTTPException(409, str(error))

    return app


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--config', default=str(config_path('guardian_config.json')))
    args = parser.parse_args()
    if sys.platform != 'win32':
        raise RuntimeError('Guardian agent is Windows-only; use offline tests on Mac')
    cfg = load_config(args.config)
    api_token, token = os.getenv('BARCO_API_TOKEN', ''), os.getenv('BARCO_GUARDIAN_TOKEN', '')
    if len(api_token) < 32 or len(token) != 64 or hmac.compare_digest(api_token, token):
        raise RuntimeError('Distinct API and guardian tokens must be configured')
    from barco.mail.agent import instance_lock
    import uvicorn
    with instance_lock(PROJECT_ROOT / 'automation_artifacts/guardian/instance.lock'):
        manager = Guardian(PROJECT_ROOT, cfg, api_token, token)
        from logging.handlers import RotatingFileHandler
        logging.basicConfig(level=logging.INFO, format='%(asctime)s %(levelname)s %(message)s', handlers=[
            logging.StreamHandler(), RotatingFileHandler(
            manager.directory / 'agent.log', maxBytes=2_000_000, backupCount=3, encoding='utf-8')])
        uvicorn.run(create_app(manager), host=cfg['bind_host'], port=8082, access_log=False,
                    proxy_headers=False, log_config=None)


if __name__ == '__main__':
    main()
