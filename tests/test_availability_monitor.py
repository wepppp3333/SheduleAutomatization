import asyncio
import json
from pathlib import Path
import tempfile
from types import SimpleNamespace
import unittest
from unittest.mock import AsyncMock, Mock, patch

from fastapi.testclient import TestClient
import httpx

import barco.api.server as api
import barco.monitoring.availability as monitor
import barco.bot.telegram as bot


CONFIG = dict(failure_checks=3, recovery_checks=2)
LABELS = {'site': 'Test cinema', 'local': 'Mac'}


class ProjectorProbeTests(unittest.TestCase):
    def test_auth_required_and_successful_tcp_probe(self):
        client = TestClient(api.app)
        with patch.object(api, 'API_TOKEN', 'test'), \
             patch.object(api.socket, 'create_connection') as connect, \
             patch.dict(api.os.environ, {'BARCO_MONITOR_PROJECTOR_URL': 'https://192.168.88.4:43744'}):
            self.assertEqual(client.get('/monitor').status_code, 401)
            connect.assert_not_called()
            response = client.get('/monitor', headers={'X-API-Key': 'test'})
            self.assertTrue(response.json()['projector_reachable'])
            connect.assert_called_once_with(('192.168.88.4', 43744), timeout=3)

    def test_closed_port_reports_down_not_api_failure(self):
        with patch.object(api, 'API_TOKEN', 'test'), \
             patch.object(api.socket, 'create_connection', side_effect=TimeoutError):
            response = TestClient(api.app).get('/monitor', headers={'X-API-Key': 'test'})
        self.assertEqual(response.status_code, 200)
        self.assertFalse(response.json()['projector_reachable'])

    def test_invalid_target_does_not_connect(self):
        with patch.object(api, 'API_TOKEN', 'test'), \
             patch.dict(api.os.environ, {'BARCO_MONITOR_PROJECTOR_URL': 'not-a-url'}), \
             patch.object(api.socket, 'create_connection') as connect:
            self.assertEqual(TestClient(api.app).get('/monitor',
                headers={'X-API-Key': 'test'}).status_code, 503)
            connect.assert_not_called()


class MonitorStoreTests(unittest.IsolatedAsyncioTestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.path = Path(self.temp.name) / 'state.json'
        self.store = monitor.MonitorStore(self.path)

    def observe(self, value):
        return self.store.observe({'site': {'api': value}}, LABELS, {123, 456}, CONFIG)

    def test_initial_healthy_baseline_has_no_alert(self):
        self.observe('up')
        self.observe('up')
        self.assertEqual(self.store.data['outbox'], [])

    def test_alerts_include_status_colors(self):
        for _ in range(3): self.observe('down')
        self.assertIn('🔴', self.store.data['outbox'][-1]['text'])
        for _ in range(2): self.observe('up')
        self.assertIn('🟢', self.store.data['outbox'][-1]['text'])

    def test_availability_groups_cinemas_and_displays_interval(self):
        root = Path(self.temp.name)
        folder = root / 'automation_artifacts'
        folder.mkdir()
        data = {'last_check': '2026-12-16T12:00:00Z', 'states': {
            'site:computer': {'stable': 'up', 'candidate': 'up'},
            'site:api': {'stable': 'down', 'candidate': 'down'},
            'site:projector': {'stable': 'unknown', 'candidate': 'unknown'},
            'local:network': {'stable': 'up', 'candidate': 'up'}}}
        (folder / 'availability_state.json').write_text(json.dumps(data), encoding='utf-8')
        with patch.object(bot, 'BASE_DIR', root), \
             patch.object(bot, 'CINEMAS', {'site': {'label': 'Test cinema'}}), \
             patch.object(bot, 'load_config', return_value={'interval_seconds': 1800}):
            text = bot.availability_text()
        self.assertEqual(text.count('Test cinema'), 1)
        self.assertIn('30 мин.', text)
        for badge in ('🟢', '🔴', '🟡'):
            self.assertIn(badge, text)

    def test_failure_threshold_no_spam_and_recovery(self):
        self.observe('up'); self.observe('up')
        self.assertEqual(self.observe('down'), [])
        self.assertEqual(self.observe('down'), [])
        self.assertEqual(len(self.observe('down')), 1)
        self.assertEqual(self.observe('down'), [])
        self.assertEqual(self.observe('up'), [])
        self.assertEqual(len(self.observe('up')), 1)
        self.assertEqual(len(self.store.data['outbox']), 2)

    def test_flapping_does_not_trigger_failure(self):
        for value in ('down', 'down', 'up', 'down', 'up', 'up'):
            self.observe(value)
        self.assertEqual(self.store.data['outbox'], [])

    def test_initial_failure_alerts_once_across_restart(self):
        for _ in range(3): self.observe('down')
        self.store = monitor.MonitorStore(self.path)
        self.assertEqual(self.observe('down'), [])
        self.assertEqual(len(self.store.data['outbox']), 1)

    async def test_failed_delivery_retried_without_repeating_successful_recipient(self):
        for _ in range(3): self.observe('down')
        async def send(user, text):
            if user == 456: raise RuntimeError('private token not logged')
        telegram = SimpleNamespace(send_message=AsyncMock(side_effect=send))
        await self.store.deliver(telegram, {123, 456})
        self.assertEqual(self.store.data['outbox'][0]['pending'], [456])
        restored = monitor.MonitorStore(self.path)
        telegram.send_message = AsyncMock()
        await restored.deliver(telegram, {123, 456})
        telegram.send_message.assert_awaited_once()
        self.assertEqual(telegram.send_message.call_args.args[0], 456)
        self.assertEqual(restored.data['outbox'], [])

    async def test_removed_user_does_not_receive_queued_alert(self):
        for _ in range(3): self.observe('down')
        telegram = SimpleNamespace(send_message=AsyncMock())
        await self.store.deliver(telegram, set())
        telegram.send_message.assert_not_awaited()
        self.assertEqual(self.store.data['outbox'], [])


class ProbeTests(unittest.IsolatedAsyncioTestCase):
    async def probe(self, health=200, remote=200, reachable=True, token='test'):
        def handler(request):
            self.assertEqual(request.method, 'GET')
            if request.url.path == '/health':
                return httpx.Response(health, json={'status': 'ok'})
            return httpx.Response(remote, json={'projector_reachable': reachable})
        config = dict(api_url='http://100.78.107.67:8080', api_token_env='TEST_MONITOR')
        async with httpx.AsyncClient(transport=httpx.MockTransport(handler)) as client:
            with patch.dict(monitor.os.environ, {'TEST_MONITOR': token}), \
                 patch.object(monitor, 'computer_reachable', new=AsyncMock(return_value='up')):
                return await monitor.probe_cinema(client, config)

    async def test_old_api_requires_update_not_projector_alarm(self):
        result = await self.probe(remote=404)
        self.assertEqual(result, dict(computer='up', api='up', projector='unsupported'))

    async def test_api_down_does_not_claim_projector_down(self):
        result = await self.probe(health=503)
        self.assertEqual(result, dict(computer='up', api='down', projector='unknown'))

    async def test_auth_failure_is_not_projector_failure(self):
        result = await self.probe(remote=401)
        self.assertEqual(result['api'], 'auth_error')
        self.assertEqual(result['projector'], 'unknown')

    async def test_remote_probe_up_and_down(self):
        self.assertEqual((await self.probe())['projector'], 'up')
        self.assertEqual((await self.probe(reachable=False))['projector'], 'down')
        self.assertEqual((await self.probe(reachable=None))['projector'], 'unknown')

    async def test_missing_token(self):
        self.assertEqual((await self.probe(token=''))['api'], 'auth_error')

    async def test_local_routes_wrong_is_local_fault(self):
        status = json.dumps({'BackendState': 'Running', 'Self': {'TailscaleIPs': ['100.120.123.116']}})
        responses = [(0, status), (0, 'utun4: flags=1\n\tinet 100.120.123.116 --> 100.120.123.116\n'),
                     (0, 'interface: en0\n')]
        with patch.object(monitor.platform, 'system', return_value='Darwin'), \
             patch.object(monitor, 'command', new=AsyncMock(side_effect=responses)):
            self.assertEqual(await monitor.local_network_health(['100.78.107.67']), 'down')

    async def test_local_failure_suppresses_remote_probes(self):
        config = dict(CONFIG, enabled=True, interval_seconds=60, extra_computers={})
        with tempfile.TemporaryDirectory() as folder, \
             patch.object(monitor, 'monitor_logger', return_value=Mock()), \
             patch.object(monitor, 'BASE_DIR', Path(folder)), \
             patch.object(monitor, 'load_config', return_value=config), \
             patch.object(monitor, 'local_network_health', new=AsyncMock(return_value='down')), \
             patch.object(monitor, 'probe_cinema', new=AsyncMock()) as probe, \
             patch.object(monitor, 'sleep', side_effect=asyncio.CancelledError):
            app = SimpleNamespace(bot=SimpleNamespace(send_message=AsyncMock()))
            with self.assertRaises(asyncio.CancelledError):
                await monitor.poll_availability(app, {'site': dict(label='Test', api_url='http://100.78.107.67:8080')}, {123})
            probe.assert_not_awaited()

    async def test_non_mac_local_health_does_not_probe_mac_routes(self):
        status = json.dumps({'BackendState': 'Running', 'Self': {'TailscaleIPs': ['100.1.2.3']}})
        with patch.object(monitor.platform, 'system', return_value='Windows'), \
             patch.object(monitor, 'command', new=AsyncMock(return_value=(0, status))) as command:
            self.assertEqual(await monitor.local_network_health(['100.78.107.67']), 'unknown')
        command.assert_awaited_once()

    async def test_cancelled_subprocess_is_reaped(self):
        process = Mock(returncode=None)
        process.communicate = AsyncMock(side_effect=asyncio.CancelledError)
        process.wait = AsyncMock()
        with patch.object(monitor.asyncio, 'create_subprocess_exec', new=AsyncMock(return_value=process)):
            with self.assertRaises(asyncio.CancelledError):
                await monitor.command('test')
        process.kill.assert_called_once()
        process.wait.assert_awaited_once()


if __name__ == '__main__': unittest.main()
