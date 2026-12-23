"""Build an offline Windows x64 pilot installer on macOS/Linux/Windows with makensis."""
import argparse
import hashlib
import email
import json
import re
from pathlib import Path, PurePosixPath
import shutil
import subprocess
import sys
import urllib.request
import zipfile
from pip._vendor.packaging.requirements import Requirement
from pip._vendor.packaging.markers import default_environment
from pip._vendor.packaging.utils import canonicalize_name

ROOT=Path(__file__).resolve().parents[2]
PYTHON_VERSION='3.13.12'
PYTHON_SHA256='76f238f606250c87c6beac75dccd35ee99070a13490555936abb6cb64ecce3d0'


def sha(path):
    with path.open('rb') as stream: return hashlib.file_digest(stream,'sha256').hexdigest()


def write_update_archive(payload, output, release):
    archive = output / f'BarcoAutomationUpdate-{release}-x64.zip'
    # Archive only the verified build payload, never the workstation data root.
    with zipfile.ZipFile(archive, 'w', compression=zipfile.ZIP_DEFLATED) as bundle:
        for path in sorted(payload.rglob('*')):
            if path.is_file():
                bundle.write(path, path.relative_to(payload).as_posix())
    checksum = sha(archive)
    archive.with_suffix('.zip.sha256').write_text(checksum + '  ' + archive.name + '\n', encoding='ascii')
    return {'archive': str(archive), 'sha256': checksum, 'release_id': release}


def extract(archive,destination,wheel=False):
    with zipfile.ZipFile(archive) as zip_file:
        for item in zip_file.infolist():
            part=PurePosixPath(item.filename)
            if part.is_absolute() or '..' in part.parts or '\\' in item.filename or ':' in item.filename:
                raise ValueError('Unsafe archive entry')
            if item.is_dir(): continue
            parts=part.parts
            if wheel and parts[0].endswith('.data'):
                if len(parts)<3 or parts[1] not in ('purelib','platlib'): continue
                parts=parts[2:]
            target=destination.joinpath(*parts)
            target.parent.mkdir(parents=True,exist_ok=True)
            target.write_bytes(zip_file.read(item))


def verify_windows_dependencies(wheels):
    environment=default_environment()
    environment.update(os_name='nt',sys_platform='win32',platform_system='Windows',
        platform_machine='AMD64',platform_python_implementation='CPython',
        python_version='3.13',python_full_version=PYTHON_VERSION,
        implementation_name='cpython',implementation_version=PYTHON_VERSION,extra='')
    metadata={}
    for wheel in wheels.glob('*.whl'):
        with zipfile.ZipFile(wheel) as archive:
            name=next(n for n in archive.namelist() if n.endswith('.dist-info/METADATA'))
            value=email.message_from_bytes(archive.read(name))
        name=canonicalize_name(value['Name'])
        if name in metadata: raise ValueError('Duplicate dependency in wheel cache: '+name)
        metadata[name]=value
    extras={name:{''} for name in metadata}
    changed=True
    while changed:
        changed=False
        for name, value in metadata.items():
            for raw in value.get_all('Requires-Dist',[]):
                req=Requirement(raw)
                if req.marker and not any(req.marker.evaluate(dict(environment,extra=e)) for e in extras[name]):continue
                target=canonicalize_name(req.name)
                if target not in metadata or not req.specifier.contains(metadata[target]['Version']):
                    raise ValueError('Missing/incompatible Windows dependency: '+raw)
                before=len(extras[target]);extras[target].update(req.extras)
                changed |= len(extras[target])!=before


def main():
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--version',default='0.1.1-pilot.1')
    parser.add_argument('--update-only', action='store_true', help='Build a versioned payload ZIP without NSIS')
    args=parser.parse_args()
    if not re.fullmatch(r'[a-zA-Z0-9][a-zA-Z0-9._-]{0,59}',args.version):
        raise ValueError('Unsafe version label')
    build=ROOT/'build/windows';build.mkdir(parents=True,exist_ok=True)
    payload=build/'payload'
    if payload.exists():shutil.rmtree(payload)
    payload.mkdir()
    cache=build/f'python-{PYTHON_VERSION}-embed-amd64.zip'
    if not cache.exists():
        urllib.request.urlretrieve(f'https://www.python.org/ftp/python/{PYTHON_VERSION}/{cache.name}',cache)
    if sha(cache)!=PYTHON_SHA256: raise ValueError('Official Python archive checksum mismatch')
    runtime=payload/'runtime';runtime.mkdir()
    extract(cache,runtime)
    (runtime/'python313._pth').write_text('python313.zip\n.\nLib/site-packages\n..\nimport site\n',encoding='ascii')
    wheels=build/'wheels';wheels.mkdir(exist_ok=True)
    # Never accidentally combine old versions with a newly resolved dependency set.
    for cached in wheels.glob('*.whl'): cached.unlink()
    subprocess.run([sys.executable,'-m','pip','download','--only-binary=:all:',
        '--platform','win_amd64','--python-version','3.13','--dest',str(wheels),
        '--require-hashes','--no-deps','-r',str(ROOT/'packaging/windows/requirements-win64.lock')],check=True)
    verify_windows_dependencies(wheels)
    deps=[]
    for wheel in sorted(wheels.glob('*.whl')):
        extract(wheel,runtime/'Lib/site-packages',wheel=True)
        deps.append({'file':wheel.name,'sha256':sha(wheel)})
    for directory in ['barco','drivers']:
        shutil.copytree(ROOT/directory,payload/directory,ignore=shutil.ignore_patterns('__pycache__','*.pyc','node_modules','frontend'))
    for name in ['barco_open_chrome.py','barco_player_control.py','ingest_report.py']:
        shutil.copyfile(ROOT/name,payload/name)
    shutil.copytree(ROOT/'scripts/windows',payload/'scripts/windows')
    shutil.copytree(ROOT/'packaging/windows',payload/'setup',ignore=shutil.ignore_patterns('build.py','installer.nsi','__pycache__'))
    shutil.copyfile(ROOT/'requirements.txt',payload/'requirements.txt')
    for script in payload.rglob('*.ps1'):
        script.write_text(script.read_text(encoding='utf-8-sig'),encoding='utf-8-sig')
    (payload/'THIRD_PARTY.json').write_text(json.dumps({'python':PYTHON_VERSION,'python_sha256':PYTHON_SHA256,'wheels':deps},indent=2))
    files={p.relative_to(payload).as_posix():sha(p) for p in sorted(payload.rglob('*')) if p.is_file()}
    content=hashlib.sha256(json.dumps(files,sort_keys=True).encode()).hexdigest()[:12]
    release=args.version+'-'+content
    (payload/'manifest.json').write_text(json.dumps({'schema':1,'version':args.version,'release_id':release,'files':files},indent=2))
    output=ROOT/'dist';output.mkdir(exist_ok=True)
    if args.update_only:
        print(json.dumps(write_update_archive(payload, output, release), indent=2))
        return
    installer=output/f'BarcoAutomationSetup-{release}-x64.exe'
    match=re.match(r'(\d+)\.(\d+)\.(\d+)',args.version)
    numeric='.'.join(match.groups())+'.0' if match else '0.0.0.0'
    subprocess.run(['makensis','-V2',f'-DPAYLOAD={payload}',f'-DOUTPUT={installer}',
                    f'-DVERSION={args.version}',f'-DNUMERIC_VERSION={numeric}',str(ROOT/'packaging/windows/installer.nsi')],check=True)
    checksum=sha(installer)
    installer.with_suffix('.exe.sha256').write_text(checksum+'  '+installer.name+'\n')
    print(json.dumps({'installer':str(installer),'sha256':checksum,'release_id':release},indent=2))


if __name__=='__main__': main()
