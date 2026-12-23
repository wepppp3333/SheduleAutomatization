import json
import os
from pathlib import Path
import tempfile
import time
import unittest
from unittest.mock import AsyncMock, patch

from fastapi.testclient import TestClient

from barco.admin import data, server
from barco.observer.agent import load_config, refreshed_config
from barco.observer.store import ObserverStore


class AdminTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        (self.root / 'config').mkdir()
        self.path = self.root / 'config/max_observer_config.json'
        self.cfg = {'mode': 'observe', 'chats': {'-1': 'Test chat'},
                    'chat_profiles': {'-1': 'lukoyanov'}, 'chat_cinemas': {'-1': 'lukoyanov'},
                    'confirmations_enabled': True, 'confirmation_dry_run': True,
                    'confirmation_live_cinemas': [], 'session_dir': str(self.root / 'private-session'),
                    'interval_seconds': 30, 'max_age_seconds': 300, 'background_account_access': True,
                    'untouched_private_setting': 'PRIVATE_SENTINEL'}
        self.path.write_text(json.dumps(self.cfg))
        (self.root / 'cinemas.json').write_text(json.dumps({'lukoyanov': {
            'label': 'Test cinema', 'api_url': 'http://100.118.9.80:8080', 'api_token_env': 'TEST_SECRET_ENV'}}))
        (self.root / 'availability_config.json').write_text(json.dumps({'interval_seconds': 1800}))
        self.app = server.create_app(self.root, token='test-admin-key')
        self.client = TestClient(self.app)
        self.headers = {'Authorization': 'Bearer test-admin-key', 'X-Admin-Request': '1'}

    def change(self, mode='live'):
        current = data.settings(self.root)
        return {'revision': current['revision'], 'enabled': True,
                'rows': [{'chat': '-1', 'cinema': 'lukoyanov', 'mode': mode}]}

    def preview(self, change):
        response = self.client.post('/api/max/preview', json=change, headers=self.headers)
        self.assertEqual(response.status_code, 200, response.text)
        return response.json()

    def apply(self, change, preview, **kwargs):
        body = {'change': change, 'preview': preview['preview'], 'expires': preview['expires'],
                'confirmation': 'ПРИМЕНИТЬ', 'acknowledge_live': True}
        body.update(kwargs)
        return self.client.post('/api/max/apply', json=body, headers=self.headers)

    def test_api_requires_key_and_no_hardware_routes_exist(self):
        for path in ['/api/overview', '/api/history', '/api/max']:
            self.assertEqual(self.client.get(path).status_code, 401)
        for path in ['/player/stop', '/api/player/stop', '/api/jobs/start']:
            self.assertEqual(self.client.post(path, headers=self.headers).status_code, 404)

    def test_origin_host_and_explicit_request_guard(self):
        payload = self.change()
        self.assertEqual(self.client.post('/api/max/preview', json=payload,
            headers={'Authorization': 'Bearer test-admin-key'}).status_code, 403)
        self.assertEqual(self.client.post('/api/max/preview', json=payload,
            headers=dict(self.headers, Origin='http://attacker.example')).status_code, 403)
        self.assertEqual(self.client.get('/', headers={'Host': 'attacker.example'}).status_code, 400)

    def test_guardian_confirmation_requires_auth_and_explicit_phrase(self):
        body = {'id': 'fixture', 'confirmation': 'ВОССТАНОВИТЬ API'}
        with patch.object(server.guardian_control, 'confirm', AsyncMock(return_value={'status':'starting'})) as send:
            self.assertEqual(self.client.post('/api/guardian/confirm', json=body).status_code, 401)
            self.assertEqual(self.client.post('/api/guardian/confirm', json=body,
                headers={'Authorization':'Bearer test-admin-key'}).status_code, 403)
            self.assertEqual(self.client.post('/api/guardian/confirm', json=dict(body,confirmation='yes'),
                headers=self.headers).status_code, 422)
            send.assert_not_called()
            response = self.client.post('/api/guardian/confirm', json=body, headers=self.headers)
            self.assertEqual(response.status_code, 200)
            send.assert_awaited_once_with(self.root.resolve(), 'fixture', 0, 'admin', confirmation='ВОССТАНОВИТЬ API')

    def test_pairing_requires_auth_csrf_confirmation_and_no_remote_controls(self):
        body={'cinema':'kozulka','confirmation':'СОПРЯЧЬ'}
        with patch.object(server.pairing,'begin',return_value={'id':'fixture','code':'BC1-TEST'}) as begin:
            self.assertEqual(self.client.post('/api/pairing',json=body).status_code,401)
            self.assertEqual(self.client.post('/api/pairing',json=body,headers={'Authorization':'Bearer test-admin-key'}).status_code,403)
            self.assertEqual(self.client.post('/api/pairing',json=dict(body,confirmation='yes'),headers=self.headers).status_code,422)
            begin.assert_not_called()
            self.assertEqual(self.client.post('/api/pairing',json=body,headers=self.headers).status_code,200)
            begin.assert_called_once_with(self.root.resolve(),'kozulka',None,None)

    def test_completed_pairing_reloads_only_fixed_local_bot_service(self):
        with patch.object(server.pairing,'check',AsyncMock(return_value={'id':'fixture','cinema':'kozulka','state':'completed'})), \
             patch.object(server.pairing,'claim_bot_reload',return_value=True), \
             patch.object(server.pairing,'record_bot_reload') as record, \
             patch.object(server,'command',AsyncMock(return_value=(0,''))) as command:
            response=self.client.post('/api/pairing/fixture/check',json={},headers=self.headers)
            self.assertEqual(response.status_code,200)
            self.assertTrue(response.json()['bot_reload_ok'])
            self.assertEqual(command.await_count,1)
            self.assertEqual(command.await_args.args[:3],('/bin/launchctl','kickstart','-k'))
            self.assertTrue(command.await_args.args[3].endswith('/local.barco.telegram'))
            record.assert_called_once_with(self.root.resolve(),'fixture',True)

    def test_static_shell_has_security_headers(self):
        response = self.client.get('/')
        self.assertEqual(response.status_code, 200)
        self.assertIn("frame-ancestors 'none'", response.headers['Content-Security-Policy'])
        self.assertEqual(response.headers['Cache-Control'], 'no-store')
        self.assertNotIn('test-admin-key', response.text)

    def test_settings_do_not_expose_session_or_secrets(self):
        response = self.client.get('/api/max', headers=self.headers)
        self.assertEqual(response.status_code, 200)
        for secret in ['private-session', 'PRIVATE_SENTINEL', 'session_dir', 'background_account_access']:
            self.assertNotIn(secret, response.text)

    def test_preview_has_no_side_effects_and_apply_preserves_config(self):
        raw = self.path.read_bytes()
        change = self.change()
        preview = self.preview(change)
        self.assertEqual(self.path.read_bytes(), raw)
        self.assertTrue(preview['requires_live_ack'])
        self.assertEqual(self.apply(change, preview).status_code, 200)
        saved = json.loads(self.path.read_text())
        self.assertEqual(saved['confirmation_live_cinemas'], ['lukoyanov'])
        self.assertEqual(saved['session_dir'], self.cfg['session_dir'])
        self.assertEqual(saved['untouched_private_setting'], 'PRIVATE_SENTINEL')
        self.assertTrue(saved['background_account_access'])
        backup = next(self.path.parent.glob('*.backup-admin-*'))
        self.assertEqual(backup.read_bytes(), raw)
        if os.name != 'nt':
            self.assertEqual(self.path.stat().st_mode & 0o777, 0o600)
        self.assertEqual(self.apply(change, preview).status_code, 409)

    def test_live_requires_ack_and_exact_confirmation(self):
        change = self.change()
        preview = self.preview(change)
        self.assertEqual(self.apply(change, preview, acknowledge_live=False).status_code, 409)
        self.assertEqual(self.apply(change, preview, confirmation='YES').status_code, 422)
        self.assertEqual(data.settings(self.root)['rows'][0]['mode'], 'test')

    def test_tampered_expired_preview_and_stale_revision_rejected(self):
        change = self.change()
        preview = self.preview(change)
        self.assertEqual(self.apply(change, dict(preview, preview='forged')).status_code, 409)
        self.assertEqual(self.apply(change, dict(preview, expires=int(time.time()) - 1)).status_code, 409)
        modified = dict(change, enabled=False)
        self.assertEqual(self.apply(modified, preview).status_code, 409)
        self.path.write_text(json.dumps(dict(self.cfg, interval_seconds=60)))
        self.assertEqual(self.apply(change, preview).status_code, 409)

    def test_unknown_chats_targets_and_extra_fields_rejected(self):
        for row in [{'chat': '-2', 'cinema': 'lukoyanov', 'mode': 'live'},
                    {'chat': '-1', 'cinema': 'kinel', 'mode': 'live'},
                    {'chat': '-1', 'cinema': None, 'mode': 'live'}]:
            response = self.client.post('/api/max/preview', json=dict(self.change(), rows=[row]), headers=self.headers)
            self.assertEqual(response.status_code, 409)
        self.assertEqual(self.client.post('/api/max/preview', json=dict(self.change(), session_dir='/other'),
                                         headers=self.headers).status_code, 422)

    def test_disabling_mapping_preserves_other_config(self):
        change = dict(self.change(), rows=[{'chat': '-1', 'cinema': None, 'mode': 'observe'}])
        preview = self.preview(change)
        self.assertEqual(self.apply(change, preview, acknowledge_live=False).status_code, 200)
        saved = load_config(self.path)
        self.assertEqual(saved['chat_cinemas'], {})
        self.assertEqual(saved['confirmation_live_cinemas'], [])
        self.assertEqual(saved['chats'], self.cfg['chats'])

    def test_root_config_precedence(self):
        legacy = self.root / 'max_observer_config.json'
        legacy.write_text(json.dumps(dict(self.cfg, interval_seconds=60)))
        self.assertEqual(data.settings(self.root)['interval_seconds'], 60)

    def test_probe_uses_existing_read_only_monitor_and_throttles(self):
        snapshot = {'computer': 'up', 'api': 'up', 'projector': 'up'}
        with patch.object(server, 'local_network_health', AsyncMock(return_value='up')), \
             patch.object(server, 'probe_cinema', AsyncMock(return_value=snapshot)) as probe:
            response = self.client.post('/api/check', json={}, headers=self.headers)
            self.assertEqual(response.status_code, 200)
            self.assertEqual(response.json()['sites']['lukoyanov'], snapshot)
            probe.assert_awaited_once()
            self.assertEqual(self.client.post('/api/check', json={}, headers=self.headers).status_code, 429)
        self.assertTrue((self.root / 'automation_artifacts/admin/probes.json').exists())
        self.assertFalse((self.root / 'automation_artifacts/availability_state.json').exists())

    def test_bad_local_network_does_not_probe_remote(self):
        with patch.object(server, 'local_network_health', AsyncMock(return_value='down')), \
             patch.object(server, 'probe_cinema', AsyncMock()) as probe:
            response = self.client.post('/api/check', json={}, headers=self.headers)
            self.assertEqual(response.json()['sites']['lukoyanov']['api'], 'unknown')
            probe.assert_not_awaited()

    def test_history_is_read_only_and_excludes_proposal_tokens(self):
        path = self.root / 'automation_artifacts/max_observer/state.sqlite3'
        store = ObserverStore(path)
        with store.db:
            store.db.execute('''INSERT INTO proposals (token,event,chat,message,fingerprint,cinema,
                profile,action,status,created,expires) VALUES(?,?,?,?,?,?,?,?,?,?,?)''',
                ('PRIVATE_PROPOSAL_TOKEN', 1, '-1', 'm1', 'PRIVATE_FINGERPRINT', 'lukoyanov',
                 'lukoyanov', 'current', 'success', time.time(), time.time()+60))
        store.close()
        response = self.client.get('/api/history', headers=self.headers)
        self.assertEqual(response.status_code, 200)
        self.assertEqual(response.json()['jobs'][0]['status'], 'success')
        self.assertNotIn('PRIVATE_PROPOSAL_TOKEN', response.text)
        self.assertNotIn('PRIVATE_FINGERPRINT', response.text)

    def test_overview_excludes_env_names_and_uses_saved_snapshot(self):
        with patch.object(server, 'services', AsyncMock(return_value={'bot': 'running'})):
            response = self.client.get('/api/overview', headers=self.headers)
        self.assertEqual(response.status_code, 200)
        self.assertFalse(response.json()['control_enabled'])
        self.assertNotIn('TEST_SECRET_ENV', response.text)

    def test_projector_links_are_restricted_to_cinema_tail_ip(self):
        cfg = {'api_url':'http://100.118.9.80:8080', 'projector_web_url':'https://100.118.9.80:43744/'}
        self.assertEqual(data.projector_web_url(cfg), cfg['projector_web_url'])
        for url in ['javascript:alert(1)', 'https://example.com:43744/',
                    'https://192.168.100.2:43744/', 'https://100.78.107.67:43744/',
                    'https://user:secret@100.118.9.80:43744/', 'http://100.118.9.80:43744/',
                    'https://100.118.9.80:8080/', 'https://100.118.9.80:43744/?token=secret',
                    'https://100.118.9.80:43744/action', 'https://100.118.9.80:43744/#action']:
            with self.subTest(url=url):
                self.assertIsNone(data.projector_web_url(dict(cfg,projector_web_url=url)))
        self.assertIsNone(data.projector_web_url({'api_url':cfg['api_url']}))
        self.assertEqual(data.projector_web_url({'tailscale_ip':'100.82.240.85',
            'projector_web_url':'https://100.82.240.85:43744/'}), 'https://100.82.240.85:43744/')

    def test_overview_returns_link_without_contacting_projector(self):
        path=self.root/'cinemas.json'
        cfg=json.loads(path.read_text())
        cfg['lukoyanov']['projector_web_url']='https://100.118.9.80:43744/'
        path.write_text(json.dumps(cfg))
        with patch.object(server,'services',AsyncMock(return_value={})), patch.object(server.httpx,'AsyncClient') as client:
            response=self.client.get('/api/overview',headers=self.headers)
        self.assertEqual(response.status_code,200)
        self.assertEqual(response.json()['cinemas'][0]['projector_web_url'],'https://100.118.9.80:43744/')
        client.assert_not_called()

    def test_token_stable_and_private(self):
        token = server.get_token(self.root)
        self.assertEqual(len(token), 64)
        self.assertEqual(server.get_token(self.root), token)
        if os.name != 'nt':
            self.assertEqual((self.root / 'automation_artifacts/admin/access.key').stat().st_mode & 0o777, 0o600)

    def test_service_history_excludes_raw_sdk_payloads(self):
        folder = self.root / 'automation_artifacts/services'
        folder.mkdir(parents=True)
        (folder / 'observer.log').write_text('PRIVATE_SDK_PAYLOAD\nObserver stopped (ApiError). '
            'Check config/session/SDK; no projector actions were sent.\n', encoding='utf-8')
        response = self.client.get('/api/history', headers=self.headers)
        self.assertNotIn('PRIVATE_SDK_PAYLOAD', response.text)
        self.assertIn('ApiError', response.text)

    def test_observer_reload_preserves_session_and_allowlist(self):
        cfg = load_config(self.path)
        self.path.write_text(json.dumps(dict(self.cfg, confirmation_live_cinemas=['lukoyanov'])))
        self.assertEqual(refreshed_config(cfg, self.path)['confirmation_live_cinemas'], ['lukoyanov'])
        for modification in [{'session_dir': str(self.root / 'different')}, {'chats': {'-2': 'Other'},
                              'chat_profiles': {}, 'chat_cinemas': {}, 'confirmation_live_cinemas': []}]:
            self.path.write_text(json.dumps(dict(self.cfg, **modification)))
            with self.assertRaises(ValueError):
                refreshed_config(cfg, self.path)
