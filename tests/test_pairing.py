import json
import asyncio
import os
from pathlib import Path
import tempfile
import time
import unittest
from unittest.mock import AsyncMock,Mock,patch

from fastapi.testclient import TestClient
import httpx

from barco.guardian.agent import Guardian,create_app
from barco.pairing import protocol,windows,mac

API='a'*64
GUARD='b'*64
HOST='100.82.240.85'
CFG={'bind_host':HOST,'controller_ips':['100.120.123.116'],'poll_seconds':15,'failure_checks':3,'startup_grace_seconds':45,'max_starts':3}

class ProtocolTests(unittest.TestCase):
    def test_roundtrip_nonce_and_wrong_code(self):
        code=protocol.new_code();payload={'bind_ip':HOST,'api_token':API,'guardian_token':GUARD}
        first=protocol.seal(code,payload);second=protocol.seal(code,payload)
        self.assertNotEqual(first['nonce'],second['nonce'])
        self.assertNotIn(API,json.dumps(first));self.assertNotIn(GUARD,json.dumps(first))
        self.assertEqual(protocol.unseal(code,first),payload)
        with self.assertRaises(ValueError):protocol.unseal(protocol.new_code(),first)
        self.assertEqual(protocol.material(code.lower().replace('-',' ')),protocol.material(code))

    def test_expiry_tampering_and_bad_code(self):
        code=protocol.new_code();offer=protocol.seal(code,{'x':1},now=1000)
        with self.assertRaises(ValueError):protocol.unseal(code,offer,now=1400)
        with self.assertRaises(ValueError):protocol.unseal(code,dict(offer,expires=1301),now=1000)
        with self.assertRaises(ValueError):protocol.material('BC1-1234')
        with self.assertRaises(ValueError):protocol.material('X'*1000)


class WindowsPairingTests(unittest.TestCase):
    def setUp(self):
        self.tmp=tempfile.TemporaryDirectory();self.addCleanup(self.tmp.cleanup);self.root=Path(self.tmp.name)
        (self.root/'config').mkdir();(self.root/'config/workstation.json').write_text(json.dumps({'bind_ip':HOST}))
        self.code=protocol.new_code()
        windows.prepare(self.root,self.code,API,GUARD)
        self.manager=Guardian(self.root,CFG,API,GUARD)
        self.manager.probe=Mock(return_value={'api_reachable':True})
        p=patch('barco.guardian.agent.subprocess.Popen');self.spawn=p.start();self.addCleanup(p.stop)
        self.client=TestClient(create_app(self.manager),client=('100.120.123.116',123))
        self.identifier,self.auth,_=protocol.material(self.code)
        self.path='/pairing/'+self.identifier;self.headers={'X-Pairing-Auth':self.auth}

    def test_encrypted_one_use_offer_never_authorizes_commands(self):
        r=self.client.get(self.path,headers=self.headers)
        self.assertEqual(r.status_code,200)
        self.assertNotIn(API,r.text);self.assertNotIn(GUARD,r.text);self.assertNotIn('auth_digest',r.text)
        self.assertEqual(protocol.unseal(self.code,r.json())['api_token'],API)
        self.assertEqual(self.client.get(self.path,headers=self.headers).status_code,410)
        other=Guardian(self.root,CFG,API,GUARD);other.probe=self.manager.probe
        client=TestClient(create_app(other),client=('100.120.123.116',123))
        self.assertEqual(client.get(self.path,headers=self.headers).status_code,410)
        self.assertEqual(client.post('/command',headers=self.headers,json={}).status_code,401)
        self.spawn.assert_not_called()

    def test_wrong_code_and_source_do_not_consume_offer(self):
        self.assertEqual(self.client.get(self.path).status_code,403)
        outsider=TestClient(create_app(self.manager),client=('100.118.9.80',123))
        self.assertEqual(outsider.get(self.path,headers=self.headers).status_code,403)
        self.assertEqual(self.client.get(self.path,headers=self.headers).status_code,200)
        self.spawn.assert_not_called()

    def test_api_not_ready_does_not_consume(self):
        self.manager.probe.return_value={'api_reachable':False}
        self.assertEqual(self.client.get(self.path,headers=self.headers).status_code,425)
        self.manager.probe.return_value={'api_reachable':True}
        self.assertEqual(self.client.get(self.path,headers=self.headers).status_code,200)
        self.spawn.assert_not_called()

    def test_expired_offer_rejected(self):
        with patch('barco.guardian.agent.time.time',return_value=time.time()+1000):
            self.assertEqual(self.client.get(self.path,headers=self.headers).status_code,410)


class MacPairingTests(unittest.IsolatedAsyncioTestCase):
    def setUp(self):
        self.tmp=tempfile.TemporaryDirectory();self.addCleanup(self.tmp.cleanup);self.root=Path(self.tmp.name)
        (self.root/'config').mkdir()
        (self.root/'.env').write_text('TELEGRAM_BOT_TOKEN=preserve\nOTHER=keep\n')
        (self.root/'cinemas.json').write_text(json.dumps({'shikhazany':{'label':'Other','api_url':'http://100.68.45.107:8080','api_token_env':'SHIKHAZANY_API_TOKEN'}}))
        (self.root/'availability_config.json').write_text(json.dumps({'extra_computers':{'kozulka':{'label':'Козулька','tailscale_ip':HOST}}}))
        self.guard_path=self.root/'config/guardian_connections.json'
        self.guard_path.write_text(json.dumps({'shikhazany':{'enabled':True,'token_env':'KEEP_ENV'}}))
        p=patch.dict(os.environ,{},clear=True);p.start();self.addCleanup(p.stop)
        self.session=mac.begin(self.root,'kozulka')
        self.payload={'bind_ip':HOST,'api_token':API,'guardian_token':GUARD}

    def client(self,responses):
        client=AsyncMock();client.get.side_effect=responses
        factory=patch.object(mac.httpx,'AsyncClient')
        mock=factory.start();self.addCleanup(factory.stop)
        mock.return_value.__aenter__.return_value=client
        return client

    def offer(self):return protocol.seal(self.session['code'],self.payload)

    async def test_complete_registration_no_control_post_or_exposed_tokens(self):
        client=self.client([httpx.Response(200,json=self.offer()),httpx.Response(200,json={'status':'idle'}),httpx.Response(200,json={'protocol':1,'pairing_protocol':1})])
        result=await mac.check(self.root,self.session['id'])
        self.assertEqual(result['state'],'completed')
        self.assertNotIn(API,json.dumps(result));self.assertNotIn(GUARD,json.dumps(result))
        self.assertEqual(client.get.await_count,3);client.post.assert_not_called()
        env=(self.root/'.env').read_text();self.assertIn('OTHER=keep',env);self.assertIn('KOZULKA_API_TOKEN='+API,env)
        sites=json.loads((self.root/'cinemas.json').read_text());self.assertEqual(sites['kozulka']['api_url'],f'http://{HOST}:8080');self.assertIn('shikhazany',sites)
        guardians=json.loads(self.guard_path.read_text());self.assertEqual(guardians['shikhazany']['token_env'],'KEEP_ENV')
        with mac.database(self.root) as db:self.assertIsNone(db.execute('SELECT code FROM sessions').fetchone()[0])
        self.assertEqual((await mac.check(self.root,self.session['id']))['state'],'completed')
        self.assertEqual(client.get.await_count,3)
        self.assertTrue(mac.claim_bot_reload(self.root,self.session['id']));self.assertFalse(mac.claim_bot_reload(self.root,self.session['id']))
        if os.name!='nt':self.assertEqual((self.root/'.env').stat().st_mode&0o777,0o600)

    async def test_waiting_missing_offer_and_connect_error_retry_only_read(self):
        client=self.client([httpx.Response(404),httpx.ConnectError('not connected'),httpx.Response(425)])
        for _ in range(3):self.assertEqual((await mac.check(self.root,self.session['id']))['state'],'pending')
        client.post.assert_not_called()
        self.assertNotIn('KOZULKA',(self.root/'.env').read_text())

    async def test_timeout_unknown_never_automatically_repeats_fetch(self):
        client=self.client([httpx.ReadTimeout('may have been consumed')])
        self.assertEqual((await mac.check(self.root,self.session['id']))['state'],'uncertain')
        self.assertEqual((await mac.check(self.root,self.session['id']))['state'],'uncertain')
        client.get.assert_awaited_once()

    async def test_cancelled_request_does_not_leave_pairing_stuck_or_replay(self):
        client=self.client([asyncio.CancelledError()])
        with self.assertRaises(asyncio.CancelledError):await mac.check(self.root,self.session['id'])
        self.assertEqual((await mac.check(self.root,self.session['id']))['state'],'uncertain')
        client.get.assert_awaited_once()

    async def test_wrong_cinema_ciphertext_does_not_register(self):
        self.payload['bind_ip']='100.78.107.67'
        self.client([httpx.Response(200,json=self.offer())])
        self.assertEqual((await mac.check(self.root,self.session['id']))['state'],'uncertain')
        self.assertNotIn('kozulka',json.loads((self.root/'cinemas.json').read_text()))

    def test_existing_tokens_and_duplicate_host_not_replaced(self):
        (self.root/'.env').write_text('KOZULKA_API_TOKEN='+API)
        with self.assertRaises(ValueError):mac.begin(self.root,'kozulka')
        with self.assertRaises(ValueError):mac.begin(self.root,'another','Other',HOST)
        self.assertEqual((self.root/'.env').read_text(),'KOZULKA_API_TOKEN='+API)

    def test_new_cinema_and_invalid_hosts(self):
        session=mac.begin(self.root,'new_cinema','New cinema','100.100.100.10')
        with mac.database(self.root) as db:row=db.execute('SELECT * FROM sessions WHERE id=?',(session['id'],)).fetchone()
        mac.apply_credentials(self.root,row,dict(self.payload,bind_ip='100.100.100.10'))
        self.assertIn('new_cinema',json.loads((self.root/'cinemas.json').read_text()))
        with self.assertRaises(ValueError):mac.begin(self.root,'bad_cinema','Bad','192.168.1.1')
        with self.assertRaises(ValueError):mac.begin(self.root,'bad-id','Bad','100.100.100.11')

    def test_cancel_expiry_and_crash_never_resume_fetch(self):
        mac.cancel(self.root,self.session['id'])
        with mac.database(self.root) as db:self.assertIsNone(db.execute('SELECT code FROM sessions').fetchone()[0])
        session=mac.begin(self.root,'kozulka')
        with mac.database(self.root) as db:db.execute("UPDATE sessions SET state='fetching' WHERE id=?",(session['id'],))
        mac.recover_sessions(self.root)
        with mac.database(self.root) as db:
            row=db.execute('SELECT * FROM sessions WHERE id=?',(session['id'],)).fetchone()
            self.assertEqual(row['state'],'uncertain');self.assertIsNone(row['code'])
        session=mac.begin(self.root,'kozulka')
        with mac.database(self.root) as db:db.execute('UPDATE sessions SET expires=0 WHERE id=?',(session['id'],))
        mac.recover_sessions(self.root)
        with mac.database(self.root) as db:self.assertEqual(db.execute('SELECT state FROM sessions WHERE id=?',(session['id'],)).fetchone()[0],'expired')

    def test_atomic_save_failure_rolls_back_without_resetting_any_journal(self):
        before={p:p.read_bytes() for p in (self.root/'.env',self.root/'cinemas.json',self.guard_path)}
        journal=self.root/'automation_artifacts/import_journal.json';journal.write_text('keep')
        with mac.database(self.root) as db:row=db.execute('SELECT * FROM sessions WHERE id=?',(self.session['id'],)).fetchone()
        original=Path.replace
        def fail(path,target):
            if Path(target)==self.guard_path:raise OSError('fixture write failure')
            return original(path,target)
        with patch.object(Path,'replace',fail),self.assertRaises(OSError):mac.apply_credentials(self.root,row,self.payload)
        for p,value in before.items():self.assertEqual(p.read_bytes(),value)
        self.assertEqual(journal.read_text(),'keep')
