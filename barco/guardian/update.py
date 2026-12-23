"""Kozulka pilot: activate a locally approved, already staged release."""
import json
import os
import re
import time

from barco.installer.package import digest, atomic_json, verify


def current_version(root, cfg):
    if (os.getenv('BARCO_PACKAGED') != '1' or cfg.get('bind_host') != '100.82.240.85'
            or cfg.get('kozulka_update_pilot') is not True):
        return None
    try:
        current = json.loads((root / 'current.json').read_text(encoding='utf-8-sig'))['release_id']
        return current if isinstance(current, str) and re.fullmatch(r'[A-Za-z0-9][A-Za-z0-9._-]{0,99}', current) else None
    except (OSError, ValueError, KeyError, TypeError):
        return None


def candidate(root, cfg):
    current = current_version(root, cfg)
    if not current:
        return None
    try:
        approved = json.loads((root / 'config/update_candidate.json').read_text(encoding='utf-8-sig'))
        release, sha = approved['release_id'], approved['manifest_sha256']
        if (not all(isinstance(v, str) and re.fullmatch(r'[A-Za-z0-9][A-Za-z0-9._-]{0,99}', v)
                    for v in (release, current))
                or release == current or not isinstance(sha, str) or not re.fullmatch(r'[0-9a-f]{64}', sha)):
            return None
        return {'current': current, 'release': release, 'manifest_sha256': sha}
    except (OSError, ValueError, KeyError, TypeError):
        return None


def wait_ready(manager, timeout=30):
    deadline = time.monotonic() + timeout
    while manager.owned_alive() and time.monotonic() < deadline:
        status = manager.probe()
        if status['api_reachable'] and status['api_status'] == 'idle' and manager.owned_alive():
            return True
        time.sleep(0.5)
    return False


def execute(manager, expected):
    root = manager.root
    release = root / 'releases' / expected['release']
    manifest_path = release / 'manifest.json'
    if (digest(manifest_path) != expected['manifest_sha256']
            or verify(release)['release_id'] != expected['release']
            or not (release / 'runtime/python.exe').is_file()
            or digest(manifest_path) != expected['manifest_sha256']):
        raise ValueError('approved_package_integrity_failed')
    if not manager.owned_alive():
        raise ValueError('api_not_managed')
    manager.check_budget(manual=True)
    response = manager.local('POST', '/maintenance/drain-for-update')
    if response.status_code != 200 or response.json().get('status') != 'draining':
        raise ValueError('api_busy_or_update_fence_refused')
    previous = manager.process
    try:
        previous.terminate()
        previous.wait(timeout=10)
        manager.start_api(manual=True, release=expected['release'], update_fenced=True)
        if not wait_ready(manager):
            raise RuntimeError('candidate_api_not_ready')
        fenced = manager.local('GET', '/status')
        if fenced.status_code != 200 or fenced.json().get('maintenance') is not True:
            raise RuntimeError('candidate_api_fence_not_confirmed')
        atomic_json(root / 'current.json', {'schema': 1, 'release_id': expected['release']})
    except Exception:
        if previous.poll() is None:
            return {'status': 'unknown', 'retry_forbidden': True, 'reason': 'previous_api_exit_unconfirmed'}
        try:
            if manager.owned_alive():
                manager.process.terminate()
                manager.process.wait(timeout=10)
            manager.start_api(manual=True, release=expected['current'], rollback=True)
            if wait_ready(manager):
                return {'status': 'rolled_back', 'commands_replayed': False}
        except Exception:
            pass
        return {'status': 'unknown', 'retry_forbidden': True, 'reason': 'rollback_not_confirmed'}
    try:
        response = manager.local('POST', '/maintenance/cancel')
        if response.status_code == 200 and response.json().get('status') == 'released':
            return {'status': 'updated', 'commands_replayed': False}
    except Exception:
        pass
    return {'status': 'unknown', 'retry_forbidden': True, 'reason': 'new_api_fence_not_released'}
