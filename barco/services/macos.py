"""Install current-user launchd agents without storing credentials in plists."""
import argparse
from datetime import datetime
import json
import os
from pathlib import Path
import plistlib
import shutil
import subprocess
import sys

from barco.paths import PROJECT_ROOT, config_path

LABELS = {'bot': 'local.barco.telegram', 'observer': 'local.barco.max-observer'}


def definitions(root):
    root = Path(root)
    logs = root / 'automation_artifacts' / 'services'
    result = {}
    for kind, label in LABELS.items():
        script = root / 'scripts' / 'macos' / ('run_bot_service.sh' if kind == 'bot'
                                             else 'run_max_service.sh')
        result[kind] = dict(Label=label, ProgramArguments=['/bin/bash', str(script)],
                            WorkingDirectory=str(root), RunAtLoad=True, KeepAlive=True,
                            ThrottleInterval=60, ExitTimeOut=20, Umask=0o077,
                            EnvironmentVariables={'PYTHONUNBUFFERED': '1'},
                            StandardOutPath=str(logs / (kind + '.log')),
                            StandardErrorPath=str(logs / (kind + '.log')))
    return result


def install():
    if sys.platform != 'darwin':
        raise RuntimeError('macOS only')
    for relative in ['.env', '.venv/bin/python', '.venv-max/bin/python']:
        if not (PROJECT_ROOT / relative).is_file():
            raise RuntimeError('Missing prerequisite: ' + relative)
    from barco.observer.agent import load_config
    path = config_path('max_observer_config.json')
    cfg = load_config(path)
    if not (cfg['session_dir'] / 'web.db').is_file():
        raise RuntimeError('Existing authorized MAX session required')
    # Consent is local only; preserve all routing, live-mode and session settings.
    raw = json.loads(path.read_text(encoding='utf-8-sig'))
    backup = path.with_name(path.name + '.backup-services-' + datetime.now().strftime('%Y%m%d-%H%M%S%f'))
    shutil.copyfile(path, backup)
    backup.chmod(0o600)
    raw['background_account_access'] = True
    temporary = path.with_name(path.name + '.tmp')
    temporary.write_text(json.dumps(raw, ensure_ascii=False, indent=2) + '\n', encoding='utf-8')
    temporary.chmod(0o600)
    temporary.replace(path)
    agents = Path.home() / 'Library' / 'LaunchAgents'
    agents.mkdir(parents=True, exist_ok=True)
    logs = PROJECT_ROOT / 'automation_artifacts' / 'services'
    logs.mkdir(parents=True, exist_ok=True, mode=0o700)
    logs.chmod(0o700)
    domain = f'gui/{os.getuid()}'
    for kind, definition in definitions(PROJECT_ROOT).items():
        target = agents / (definition['Label'] + '.plist')
        if target.exists():
            existing = plistlib.loads(target.read_bytes())
            if existing.get('WorkingDirectory') != str(PROJECT_ROOT):
                raise RuntimeError('Existing service belongs to another checkout: ' + str(target))
        target.write_bytes(plistlib.dumps(definition))
        target.chmod(0o600)
        subprocess.run(['launchctl', 'bootout', domain + '/' + definition['Label']],
                       stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        subprocess.run(['launchctl', 'enable', domain + '/' + definition['Label']], check=True)
        subprocess.run(['launchctl', 'bootstrap', domain, str(target)], check=True)
        print('Installed:', definition['Label'])


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--install', action='store_true', required=True,
                        help='Explicitly authorize background MAX session access and install services')
    parser.parse_args()
    os.umask(0o077)
    install()


if __name__ == '__main__':
    main()
