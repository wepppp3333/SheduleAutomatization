"""Locally approved release catalog and bounded GitHub artifact downloads."""
import hashlib
import hmac
import json
from pathlib import Path, PurePosixPath
import re
import stat
import tempfile
import time
import zipfile

import httpx

from barco.installer.package import digest, stage

BASE = 'https://raw.githubusercontent.com/wepppp3333/SheduleAutomatization/'
ARCHIVE_LIMIT = 96 * 1024**2
EXTRACT_LIMIT = 384 * 1024**2


def entries(root, cfg):
    from barco.guardian.update import current_version
    current = current_version(root, cfg)
    if not current:
        return []
    try:
        path = root / 'config/update_catalog.json'
        with path.open('rb') as stream:
            catalog = json.loads(stream.read(16385).decode('utf-8-sig'))
        rows = catalog['releases']
        if catalog['schema'] != 1 or not isinstance(rows, list) or len(rows) > 20:
            return []
        result = []
        seen = set()
        for row in rows:
            limits = {'release': r'[A-Za-z0-9][A-Za-z0-9._-]{0,99}', 'commit': r'[0-9a-f]{40}',
                      'archive_sha256': r'[0-9a-f]{64}', 'manifest_sha256': r'[0-9a-f]{64}'}
            if not isinstance(row, dict) or set(row) != set(limits) or any(
                not isinstance(row[k], str) or not re.fullmatch(pattern, row[k]) for k, pattern in limits.items()
            ) or row['release'] in seen:
                return []
            seen.add(row['release'])
            if row['release'] != current:
                result.append({**row, 'current': current})
        return result
    except (OSError, ValueError, KeyError, TypeError):
        return []


def download_and_stage(root, expected):
    url = BASE + expected['commit'] + '/installers/windows/BarcoAutomationUpdate-Kozulka-Pilot.zip'
    with tempfile.TemporaryDirectory(prefix='barco-download-') as folder:
        directory = Path(folder)
        archive = directory / 'release.zip'
        payload = directory / 'payload'
        sha = hashlib.sha256()
        total = 0
        deadline = time.monotonic() + 50
        with httpx.Client(timeout=8, follow_redirects=False, trust_env=False) as client:
            with client.stream('GET', url) as response:
                response.raise_for_status()
                with archive.open('xb') as out:
                    for part in response.iter_bytes(65536):
                        total += len(part)
                        if total > ARCHIVE_LIMIT or time.monotonic() > deadline:
                            raise ValueError('release_download_limit')
                        sha.update(part)
                        out.write(part)
        if not hmac.compare_digest(sha.hexdigest(), expected['archive_sha256']):
            raise ValueError('release_archive_hash_mismatch')
        with zipfile.ZipFile(archive) as bundle:
            members = bundle.infolist()
            if len(members) > 20000 or sum(item.file_size for item in members) > EXTRACT_LIMIT:
                raise ValueError('release_extract_limit')
            seen = set()
            for item in members:
                name = item.filename
                path = PurePosixPath(name)
                parts = name.split('/')
                if (item.is_dir() or path.is_absolute() or any(
                        not re.fullmatch(r'[A-Za-z0-9_.+@ -]+', p) or p in ('.', '..')
                        or p.endswith(('.', ' ')) or p.split('.')[0].upper() in
                        {'CON', 'PRN', 'AUX', 'NUL', *(f'COM{i}' for i in range(1, 10)), *(f'LPT{i}' for i in range(1, 10))}
                        for p in parts)
                        or stat.S_ISLNK(item.external_attr >> 16) or name.casefold() in seen):
                    raise ValueError('invalid_release_archive_path')
                seen.add(name.casefold())
            bundle.extractall(payload)
        manifest = payload / 'manifest.json'
        if digest(manifest) != expected['manifest_sha256']:
            raise ValueError('release_manifest_hash_mismatch')
        value = json.loads(manifest.read_text(encoding='utf-8'))
        if value.get('release_id') != expected['release']:
            raise ValueError('release_version_mismatch')
        stage(payload, root)
