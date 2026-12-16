"""Local Windows pairing preparation. Reads user registry; never calls cinema APIs."""
import argparse
import json
from pathlib import Path
import re
import sys

from barco.installer.package import atomic_json
from barco.guardian.agent import tail_ip
from barco.pairing.protocol import material,seal


def prepare(root,code,api_token,guardian_token):
    root=Path(root)
    cfg=json.loads((root/'config/workstation.json').read_text(encoding='utf-8-sig'))
    bind=tail_ip(cfg['bind_ip'])
    if not all(re.fullmatch(r'[0-9a-f]{64}',v) for v in (api_token,guardian_token)) or api_token==guardian_token:
        raise ValueError('Нужны два отдельных настроенных токена API и агента.')
    material(code)
    offer=seal(code,{'bind_ip':bind,'api_token':api_token,'guardian_token':guardian_token})
    atomic_json(root/'automation_artifacts/guardian/pairing_offer.json',offer)
    return {'status':'prepared','expires_in':300}


def main():
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--root',required=True,type=Path)
    args=parser.parse_args()
    if sys.platform!='win32':raise RuntimeError('Local Windows preparation only')
    import winreg
    try:
        code=sys.stdin.readline().strip()
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER,'Environment') as registry:
            api=winreg.QueryValueEx(registry,'BARCO_API_TOKEN')[0]
            guardian=winreg.QueryValueEx(registry,'BARCO_GUARDIAN_TOKEN')[0]
        print(json.dumps(prepare(args.root,code,api,guardian)))
    except Exception:
        print('Pairing preparation failed. Check the code and local account; no hardware commands were sent.',file=sys.stderr)
        raise SystemExit(1)


if __name__=='__main__':main()
