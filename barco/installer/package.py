"""Offline package integrity and versioned deployment. No HTTP or hardware calls."""
import argparse
from datetime import datetime, timezone
import hashlib
import json
from pathlib import Path, PurePosixPath
import re
import shutil
from uuid import uuid4


def digest(path):
    with Path(path).open('rb') as stream:
        return hashlib.file_digest(stream, 'sha256').hexdigest()


def atomic_json(path, value):
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    temp = path.with_name(path.name + '.tmp-' + uuid4().hex)
    temp.write_text(json.dumps(value, ensure_ascii=False, indent=2), encoding='utf-8')
    temp.replace(path)


def verify(payload):
    payload = Path(payload)
    manifest = json.loads((payload/'manifest.json').read_text(encoding='utf-8'))
    if manifest.get('schema') != 1 or not re.fullmatch(r'[a-zA-Z0-9][a-zA-Z0-9._-]{0,99}', manifest.get('release_id', '')):
        raise ValueError('Unsupported package manifest')
    files = manifest.get('files')
    if not isinstance(files, dict) or not files:
        raise ValueError('Empty package')
    expected = set(files) | {'manifest.json'}
    actual = {p.relative_to(payload).as_posix() for p in payload.rglob('*') if p.is_file()}
    if actual != expected:
        raise ValueError('Package file list differs')
    for name, checksum in files.items():
        part = PurePosixPath(name)
        if part.is_absolute() or '..' in part.parts or '\\' in name or ':' in name:
            raise ValueError('Unsafe package path')
        target = payload.joinpath(*part.parts)
        chain = [payload.joinpath(*part.parts[:i]) for i in range(len(part.parts)+1)]
        if any(p.is_symlink() or (hasattr(p, 'is_junction') and p.is_junction()) for p in chain) or digest(target) != checksum:
            raise ValueError('Package integrity failed: ' + name)
    return manifest


def stage(payload, root):
    payload, root = Path(payload), Path(root)
    manifest = verify(payload)
    root.mkdir(parents=True, exist_ok=True)
    marker = root/'bundle_install.json'
    if root.is_symlink() or (hasattr(root, 'is_junction') and root.is_junction()):
        raise ValueError('Installation root cannot be a link')
    if not marker.exists():
        if any(root.iterdir()):
            raise ValueError('Nonempty unmanaged directory: no automatic migration')
        atomic_json(marker, {'schema':1, 'created_at':datetime.now(timezone.utc).isoformat()})
    elif json.loads(marker.read_text()).get('schema') != 1:
        raise ValueError('Unknown existing installation')
    releases = root/'releases'
    if releases.is_symlink() or (hasattr(releases, 'is_junction') and releases.is_junction()):
        raise ValueError('Release directory cannot be a link')
    releases.mkdir(exist_ok=True)
    destination = releases/manifest['release_id']
    if destination.exists():
        if verify(destination) != manifest:
            raise ValueError('Release ID already used for different content')
        return manifest
    temporary = releases/('.staging-' + uuid4().hex)
    try:
        shutil.copytree(payload, temporary)
        verify(temporary)
        temporary.rename(destination)
    finally:
        if temporary.exists():
            shutil.rmtree(temporary)
    return manifest


def activate(root, release_id):
    root = Path(root)
    if not re.fullmatch(r'[a-zA-Z0-9][a-zA-Z0-9._-]{0,99}', release_id):
        raise ValueError('Invalid release ID')
    manifest = verify(root/'releases'/release_id)
    current = root/'current.json'
    if current.exists():
        # Never back up or restore runtime databases as part of a code update.
        backup = root/'automation_artifacts/setup'/('current.backup-' + uuid4().hex + '.json')
        backup.parent.mkdir(parents=True, exist_ok=True)
        shutil.copyfile(current, backup)
    atomic_json(current, {'schema':1,'release_id':manifest['release_id']})
    return manifest


def main():
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('action',choices=['verify','stage','activate'])
    parser.add_argument('--payload',type=Path)
    parser.add_argument('--root',type=Path)
    parser.add_argument('--release-id')
    args=parser.parse_args()
    if args.action=='verify': value=verify(args.payload)
    elif args.action=='stage': value=stage(args.payload,args.root)
    else: value=activate(args.root,args.release_id)
    print(json.dumps({'release_id':value['release_id']}))


if __name__=='__main__': main()
