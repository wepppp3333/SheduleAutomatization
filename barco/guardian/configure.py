"""Private Mac enrollment for an already-installed guardian. Never prints tokens."""
import argparse
from datetime import datetime
import getpass
import json
import os
import re
import shutil
from urllib.parse import urlsplit

from barco.paths import PROJECT_ROOT, config_path
from barco.guardian.agent import tail_ip


def configure(root, cinema, token):
    if not re.fullmatch(r'[0-9a-f]{64}', token):
        raise ValueError('Expected the separate 64-hex guardian token, not an API token')
    sites = json.loads(config_path('cinemas.json', root).read_text(encoding='utf-8'))
    site = sites[cinema]
    host = tail_ip(urlsplit(site['api_url']).hostname)
    name = cinema.upper() + '_GUARDIAN_TOKEN'
    stamp = datetime.now().strftime('%Y%m%d-%H%M%S%f')
    env_path = root / '.env'
    lines = env_path.read_text(encoding='utf-8').splitlines()
    # Do not silently reuse the more widely deployed cinema API credential.
    api_name = site['api_token_env']
    for line in lines:
        if re.match(r'^(?:export\s+)?' + re.escape(api_name) + r'=', line) and line.partition('=')[2].strip().strip('"\'') == token:
            raise ValueError('Guardian and API tokens must differ')
    path = config_path('guardian_connections.json', root)
    cfg = json.loads(path.read_text(encoding='utf-8')) if path.exists() else {}
    if not isinstance(cfg, dict):
        raise ValueError('Invalid guardian connections configuration')
    for path in [env_path, config_path('guardian_connections.json', root)]:
        if path.exists():
            backup = path.with_name(path.name + '.backup-' + stamp)
            shutil.copyfile(path, backup)
            backup.chmod(0o600)
    lines = [line for line in lines if not re.match(r'^(?:export\s+)?' + re.escape(name) + r'=', line)]
    lines.append(name + '=' + token)
    temporary = env_path.with_name('.env.tmp')
    temporary.write_text('\n'.join(lines)+'\n', encoding='utf-8')
    temporary.chmod(0o600)
    temporary.replace(env_path)
    cfg[cinema] = {'enabled': True, 'url': f'http://{host}:8082', 'token_env': name}
    path.parent.mkdir(parents=True, exist_ok=True)
    temporary = path.with_suffix('.tmp')
    temporary.write_text(json.dumps(cfg, ensure_ascii=False, indent=2)+'\n', encoding='utf-8')
    temporary.chmod(0o600)
    temporary.replace(path)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    sites = json.loads(config_path('cinemas.json').read_text(encoding='utf-8'))
    parser.add_argument('--cinema', required=True, choices=sorted(sites))
    args = parser.parse_args()
    os.umask(0o077)
    token = getpass.getpass('Separate guardian token (hidden; do not send in chat): ').strip()
    configure(PROJECT_ROOT, args.cinema, token)
    print('Connection saved with backups. Restart Mac bot/admin services to load the new environment.')


if __name__ == '__main__':
    main()
