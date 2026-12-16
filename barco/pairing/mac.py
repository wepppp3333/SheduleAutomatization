"""Private Mac pairing registry. Fixed GET to a known cinema; no hardware calls."""
from contextlib import contextmanager
import asyncio
import hashlib
import json
import os
from pathlib import Path
import re
import secrets
import sqlite3
import time
from urllib.parse import urlsplit

import httpx

from barco.guardian.agent import tail_ip
from barco.installer.package import atomic_json
from barco.paths import config_path
from barco.pairing.protocol import material,new_code,unseal


def sites(root):
    cinemas=json.loads(config_path('cinemas.json',root).read_text(encoding='utf-8-sig'))
    availability=config_path('availability_config.json',root)
    extras=json.loads(availability.read_text(encoding='utf-8-sig')).get('extra_computers',{}) if availability.exists() else {}
    return {**extras,**cinemas}


def read_env(raw,name):
    for line in raw.splitlines():
        if re.match(r'^\s*(?:export\s+)?'+re.escape(name)+r'\s*=',line):
            return line.partition('=')[2].strip().strip('"\'')
    return ''


@contextmanager
def database(root):
    directory=Path(root)/'automation_artifacts/admin/pairing'
    directory.mkdir(parents=True,exist_ok=True,mode=0o700);directory.chmod(0o700)
    path=directory/'pairing.sqlite3'
    db=sqlite3.connect(path,timeout=5);db.row_factory=sqlite3.Row
    path.chmod(0o600)
    db.execute('PRAGMA secure_delete=ON')
    db.execute('''CREATE TABLE IF NOT EXISTS sessions (id TEXT PRIMARY KEY, cinema TEXT,
        host TEXT, label TEXT, code TEXT, expires REAL, state TEXT, message TEXT,
        result TEXT, reload_claimed INTEGER DEFAULT 0)''')
    if 'new_cinema' not in {row[1] for row in db.execute('PRAGMA table_info(sessions)')}:
        db.execute('ALTER TABLE sessions ADD COLUMN new_cinema INTEGER DEFAULT 0')
    db.commit()
    try:
        with db:yield db
    finally:db.close()


def begin(root,cinema,label=None,tailscale_ip=None):
    if not re.fullmatch(r'[a-z][a-z0-9_]{0,40}',cinema):raise ValueError('Некорректный ID кинотеатра.')
    known=sites(root);cfg=known.get(cinema);is_new=cfg is None
    if is_new:
        if not label or not label.strip() or len(label)>100 or not tailscale_ip:
            raise ValueError('Укажите название и Tailscale IPv4 нового кинотеатра.')
        cfg={'label':label.strip(),'tailscale_ip':tail_ip(tailscale_ip)}
        if any((urlsplit(s.get('api_url','')).hostname or s.get('tailscale_ip'))==cfg['tailscale_ip'] for s in known.values()):
            raise ValueError('Этот компьютер уже есть в списке. Откройте его карточку.')
    elif label is not None or tailscale_ip is not None:
        raise ValueError('Адрес существующего кинотеатра менять через сопряжение нельзя.')
    host=tail_ip(urlsplit(cfg.get('api_url','')).hostname or cfg.get('tailscale_ip'))
    env=(Path(root)/'.env').read_text(encoding='utf-8')
    for name in (cfg.get('api_token_env',cinema.upper()+'_API_TOKEN'),cinema.upper()+'_GUARDIAN_TOKEN'):
        if read_env(env,name) or os.getenv(name):
            raise ValueError('Токены уже настроены. Автоматическая замена существующего подключения запрещена.')
    code=new_code();identifier,_,_=material(code);expires=time.time()+600
    with database(root) as db:
        if db.execute("SELECT 1 FROM sessions WHERE state IN ('fetching','applying')").fetchone():
            raise ValueError('Предыдущее сопряжение ещё выполняется или требует проверки после перезапуска.')
        db.execute("UPDATE sessions SET state='cancelled',code=NULL,message='Создан новый код' WHERE cinema=? AND state='pending'",(cinema,))
        db.execute('INSERT INTO sessions(id,cinema,host,label,code,expires,state,new_cinema) VALUES(?,?,?,?,?,?,?,?)',
                   (identifier,cinema,host,cfg['label'],code,expires,'pending',int(is_new)))
    return {'id':identifier,'code':code,'expires_at':expires,'host':host,'label':cfg['label']}


def public(row):
    return {'id':row['id'],'cinema':row['cinema'],'state':row['state'],'message':row['message'] or '',
            'expires_at':row['expires'],**(json.loads(row['result']) if row['result'] else {})}


def cancel(root,identifier):
    with database(root) as db:
        db.execute("UPDATE sessions SET state='cancelled',code=NULL,message='Сопряжение отменено' WHERE id=? AND state='pending'",(identifier,))
        row=db.execute('SELECT * FROM sessions WHERE id=?',(identifier,)).fetchone()
        if not row:raise ValueError('Сопряжение не найдено.')
        return public(row)


def apply_credentials(root,row,payload):
    root=Path(root)
    if row['expires']<time.time():raise ValueError('Код сопряжения истёк до сохранения.')
    if set(payload)!={'bind_ip','api_token','guardian_token'} or payload['bind_ip']!=row['host']:
        raise ValueError('Адрес Windows-компьютера не совпал с выбранным кинотеатром.')
    if not all(re.fullmatch(r'[0-9a-f]{64}',payload[k]) for k in ('api_token','guardian_token')) or payload['api_token']==payload['guardian_token']:
        raise ValueError('Некорректные данные сопряжения.')
    cfg=sites(root).get(row['cinema'])
    if row['new_cinema']:
        if cfg:raise ValueError('Новый кинотеатр уже добавлен другим способом. Создайте новый код.')
        cfg={'label':row['label'],'tailscale_ip':row['host']}
    if not cfg or (urlsplit(cfg.get('api_url','')).hostname or cfg.get('tailscale_ip'))!=row['host']:
        raise ValueError('Конфигурация кинотеатра изменилась. Создайте новый код.')
    cinema=row['cinema'];api_name=cfg.get('api_token_env',cinema.upper()+'_API_TOKEN');guard_name=cinema.upper()+'_GUARDIAN_TOKEN'
    if any(not re.fullmatch(r'[A-Z][A-Z0-9_]{0,80}',name) for name in (api_name,guard_name)):
        raise ValueError('Некорректное имя переменной токена.')
    env_path=root/'.env';cinemas_path=config_path('cinemas.json',root);guardian_path=config_path('guardian_connections.json',root)
    paths=[env_path,cinemas_path,guardian_path]
    before={p:p.read_bytes() if p.exists() else None for p in paths}
    env=before[env_path].decode('utf-8')
    if read_env(env,api_name) or read_env(env,guard_name) or os.getenv(api_name) or os.getenv(guard_name):raise ValueError('Существующие токены не заменены.')
    lines=[line for line in env.splitlines() if not any(re.match(r'^\s*(?:export\s+)?'+re.escape(name)+r'\s*=',line) for name in (api_name,guard_name))]
    lines += [api_name+'='+payload['api_token'],guard_name+'='+payload['guardian_token']]
    cinemas=json.loads(before[cinemas_path].decode('utf-8-sig'))
    site=dict(cinemas.get(cinema,{}));site.update(label=row['label'],api_url=f"http://{row['host']}:8080",api_token_env=api_name,projector_web_url=f"https://{row['host']}:43744/")
    cinemas[cinema]=site
    guardians=json.loads(before[guardian_path].decode('utf-8-sig')) if before[guardian_path] else {}
    if cinema in guardians:raise ValueError('Подключение агента уже существует; замена запрещена.')
    guardians[cinema]={'enabled':True,'url':f"http://{row['host']}:8082",'token_env':guard_name}
    after={env_path:('\n'.join(lines)+'\n').encode(),cinemas_path:(json.dumps(cinemas,ensure_ascii=False,indent=2)+'\n').encode(),
           guardian_path:(json.dumps(guardians,ensure_ascii=False,indent=2)+'\n').encode()}
    backup=root/'automation_artifacts/admin/pairing'/('backup-'+row['id'])
    backup.mkdir(mode=0o700,parents=True,exist_ok=False)
    for i,path in enumerate(paths):
        if before[path] is not None:
            copy=backup/str(i);copy.write_bytes(before[path]);copy.chmod(0o600)
    plan={str(p):{'before':hashlib.sha256(before[p]).hexdigest() if before[p] is not None else None,
                  'after':hashlib.sha256(after[p]).hexdigest()} for p in paths}
    atomic_json(backup/'plan.json',plan);(backup/'plan.json').chmod(0o600)
    written=[]
    try:
        for path in paths:
            current=path.read_bytes() if path.exists() else None
            if current!=before[path]:raise ValueError('Настройки изменились во время сопряжения.')
            path.parent.mkdir(parents=True,exist_ok=True)
            temporary=path.with_name(path.name+'.pairing-'+secrets.token_hex(8))
            temporary.write_bytes(after[path]);temporary.chmod(0o600);temporary.replace(path);written.append(path)
    except Exception:
        for path in reversed(written):
            if path.read_bytes()==after[path]:
                if before[path] is None:path.unlink()
                else:
                    temp=path.with_name(path.name+'.rollback-'+secrets.token_hex(8));temp.write_bytes(before[path]);temp.chmod(0o600);temp.replace(path)
        raise
    os.environ[api_name]=payload['api_token'];os.environ[guard_name]=payload['guardian_token']


async def check(root,identifier):
    with database(root) as db:
        db.execute('BEGIN IMMEDIATE')
        row=db.execute('SELECT * FROM sessions WHERE id=?',(identifier,)).fetchone()
        if not row:raise ValueError('Сопряжение не найдено.')
        if row['state']!='pending':return public(row)
        if row['expires']<time.time():
            db.execute("UPDATE sessions SET state='expired',code=NULL,message='Код истёк' WHERE id=?",(identifier,))
            return dict(public(row),state='expired',message='Код истёк')
        db.execute("UPDATE sessions SET state='fetching' WHERE id=?",(identifier,))
    _,auth,_=material(row['code'])
    state,message='pending','Ожидаем ввод кода на Windows.'
    offered=False
    try:
        async with httpx.AsyncClient(timeout=5,trust_env=False,follow_redirects=False) as client:
            response=await client.get(f"http://{row['host']}:8082/pairing/{identifier}",headers={'X-Pairing-Auth':auth})
        if response.status_code==404:pass
        elif response.status_code==425:message='Ожидаем готовность API Windows после запуска.'
        elif response.status_code in (401,403):message='Ожидаем обновление Windows-агента с сопряжением; проверьте разрешённый IP Mac.'
        elif response.status_code==410:state,message='uncertain','Код уже использован или истёк. Создайте новый код.'
        elif response.status_code!=200:state,message='uncertain','Ответ агента не подтверждён. Создайте новый код после проверки.'
        else:
            offered=True
            if len(response.content)>16384:raise ValueError('Слишком большой ответ агента.')
            payload=unseal(row['code'],response.json())
            if payload.get('bind_ip')!=row['host']:raise ValueError('Wrong cinema')
            async with httpx.AsyncClient(timeout=5,trust_env=False,follow_redirects=False) as client:
                api=await client.get(f"http://{row['host']}:8080/status",headers={'X-API-Key':payload.get('api_token','')})
                guardian=await client.get(f"http://{row['host']}:8082/status",headers={'X-Guardian-Key':payload.get('guardian_token','')})
            if (api.status_code!=200 or guardian.status_code!=200
                    or api.json().get('status') not in ('idle','running','waiting','success','failed','cancelled','interrupted')
                    or guardian.json().get('protocol')!=1 or guardian.json().get('pairing_protocol')!=1):
                raise ValueError('Read-only credential verification failed')
            with database(root) as db:db.execute("UPDATE sessions SET state='applying' WHERE id=?",(identifier,))
            apply_credentials(root,row,payload)
            state,message='completed','Кинотеатр подключён. Команды проектору не отправлялись.'
    except asyncio.CancelledError:
        with database(root) as db:
            db.execute("UPDATE sessions SET state='uncertain',code=NULL,message='Запрос прерван. Создайте новый код после проверки.' WHERE id=?",(identifier,))
        raise
    except (httpx.ConnectError,httpx.ConnectTimeout):
        if offered:state,message='uncertain','Проверка полученных токенов не завершилась. Создайте новый код.'
        else:message='Ожидаем запуск Windows-агента. Проверьте Tailscale и обновление установщика.'
    except Exception:
        state,message='uncertain','Сопряжение не подтверждено. Автоматической повторной передачи нет; проверьте установку и создайте новый код.'
    with database(root) as db:
        db.execute('UPDATE sessions SET state=?,message=?,code=CASE WHEN ?=\'pending\' THEN code ELSE NULL END WHERE id=?',
                   (state,message,state,identifier))
        value=public(db.execute('SELECT * FROM sessions WHERE id=?',(identifier,)).fetchone())
    return value


def claim_bot_reload(root,identifier):
    with database(root) as db:
        cursor=db.execute("UPDATE sessions SET reload_claimed=1 WHERE id=? AND state='completed' AND reload_claimed=0",(identifier,))
        return cursor.rowcount==1


def record_bot_reload(root,identifier,ok):
    with database(root) as db:
        db.execute('UPDATE sessions SET result=? WHERE id=?',(json.dumps({'bot_reload_ok':ok}),identifier))


def recover_sessions(root):
    """Never re-fetch a consumed Windows offer after an interrupted request."""
    with database(root) as db:
        rows=db.execute("SELECT * FROM sessions WHERE state IN ('fetching','applying')").fetchall()
        for row in rows:
            state='uncertain';message='Сопряжение прервано. Проверьте конфиги и создайте новый код; повторной передачи нет.'
            plan=Path(root)/'automation_artifacts/admin/pairing'/('backup-'+row['id'])/'plan.json'
            if row['state']=='applying' and plan.exists():
                try:
                    paths=json.loads(plan.read_text())
                    allowed={str(Path(root)/'.env'),str(config_path('cinemas.json',root)),str(config_path('guardian_connections.json',root))}
                    if set(paths)==allowed and all(Path(p).is_file() and hashlib.sha256(Path(p).read_bytes()).hexdigest()==v['after'] for p,v in paths.items()):
                        state='completed';message='Сохранение сопряжения подтверждено после перезапуска. Команды не повторялись.'
                except (OSError,ValueError,TypeError,KeyError):pass
            db.execute('UPDATE sessions SET state=?,message=?,code=NULL WHERE id=?',(state,message,row['id']))
        db.execute("UPDATE sessions SET state='expired',code=NULL,message='Код истёк' WHERE state='pending' AND expires<?",(time.time(),))
