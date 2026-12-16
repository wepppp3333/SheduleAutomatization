import asyncio
import json
from pathlib import Path
import plistlib
import tempfile
import unittest
from unittest.mock import AsyncMock, Mock, patch

from barco.observer import agent
from barco.services import macos


class FakeApiError(Exception):
    def __init__(self, error=None, message=None):
        super().__init__('private SDK payload')
        self.error, self.message = error, message


class ReconnectTests(unittest.IsolatedAsyncioTestCase):
    async def test_api_error_reconnects_without_exposing_payload(self):
        cfg = {'session_dir': '/private/existing-session'}
        with patch.object(agent, 'api_error_type', return_value=FakeApiError), \
             patch.object(agent, 'observe', AsyncMock(side_effect=[FakeApiError('unknown_error'), None])) as observe, \
             patch.object(agent.asyncio, 'sleep', AsyncMock()) as sleep, \
             patch('builtins.print') as output:
            await agent.observe_resilient(cfg, authorize=False)
        sleep.assert_awaited_once_with(5)
        self.assertEqual(observe.await_count, 2)
        self.assertTrue(all(c.args[0] is cfg and c.kwargs == {'authorize': False}
                            for c in observe.call_args_list))
        self.assertNotIn('private SDK payload', str(output.call_args_list))
        self.assertNotIn('unknown_error', str(output.call_args_list))

    async def test_revoked_session_errors_are_not_retried(self):
        for error in [FakeApiError('FAIL_LOGIN_TOKEN'), FakeApiError(message='FAIL_LOGOUT_ALL'),
                      FakeApiError('UNAUTHORIZED'), FakeApiError('SESSION_EXPIRED')]:
            with patch.object(agent, 'api_error_type', return_value=FakeApiError), \
                 patch.object(agent, 'observe', AsyncMock(side_effect=error)), \
                 patch.object(agent.asyncio, 'sleep', AsyncMock()) as sleep:
                with self.assertRaises(FakeApiError):
                    await agent.observe_resilient({})
                sleep.assert_not_awaited()

    async def test_repeated_api_errors_back_off_and_remain_cancellable(self):
        with patch.object(agent, 'api_error_type', return_value=FakeApiError), \
             patch.object(agent, 'observe', AsyncMock(side_effect=FakeApiError())), \
             patch.object(agent.asyncio, 'sleep', AsyncMock(side_effect=[None] * 6 + [asyncio.CancelledError])) as sleep:
            with self.assertRaises(asyncio.CancelledError):
                await agent.observe_resilient({})
        self.assertEqual([c.args[0] for c in sleep.call_args_list], [5, 10, 20, 40, 80, 120, 120])

    async def test_transport_retries_same_config_with_bounded_backoff(self):
        cfg = {'session_dir': '/private/session'}
        failures = [ConnectionError(), TimeoutError(), OSError()] * 3
        with patch.object(agent, 'observe', AsyncMock(side_effect=failures + [None])) as observe, \
             patch.object(agent.asyncio, 'sleep', AsyncMock()) as sleep:
            await agent.observe_resilient(cfg, authorize=False)
        self.assertEqual(observe.await_count, 10)
        self.assertTrue(all(call.args[0] is cfg and call.kwargs == {'authorize': False}
                            for call in observe.call_args_list))
        self.assertEqual([c.args[0] for c in sleep.call_args_list],
                         [5, 10, 20, 40, 80, 120, 120, 120, 120])

    async def test_schema_or_auth_error_not_retried(self):
        for error in [ValueError('schema'), RuntimeError('authentication')]:
            with patch.object(agent, 'observe', AsyncMock(side_effect=error)), \
                 patch.object(agent.asyncio, 'sleep', AsyncMock()) as sleep:
                with self.assertRaises(type(error)):
                    await agent.observe_resilient({})
                sleep.assert_not_awaited()

    async def test_shutdown_cancels_retry(self):
        with patch.object(agent, 'observe', AsyncMock(side_effect=ConnectionError())), \
             patch.object(agent.asyncio, 'sleep', AsyncMock(side_effect=asyncio.CancelledError)):
            with self.assertRaises(asyncio.CancelledError):
                await agent.observe_resilient({})


class ServiceTests(unittest.TestCase):
    def test_plists_use_absolute_paths_keepalive_and_no_credentials(self):
        root = Path('/Users/example/My Project')
        for item in macos.definitions(root).values():
            self.assertEqual(plistlib.loads(plistlib.dumps(item)), item)
            self.assertEqual(item['WorkingDirectory'], str(root))
            self.assertEqual(item['ThrottleInterval'], 60)
            self.assertTrue(item['KeepAlive'])
            self.assertTrue(item['RunAtLoad'])
            self.assertTrue(Path(item['ProgramArguments'][1]).is_absolute())
            self.assertEqual(item['EnvironmentVariables'], {'PYTHONUNBUFFERED': '1'})

    def test_install_preserves_live_policy_and_session_with_backup(self):
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            for name in ['.env', '.venv/bin/python', '.venv-max/bin/python', 'session/web.db']:
                p = root / name
                p.parent.mkdir(parents=True, exist_ok=True)
                p.touch()
            path = root / 'config.json'
            data = {'session_dir': str(root / 'session'), 'confirmation_dry_run': True,
                    'confirmation_live_cinemas': ['shikhazany']}
            path.write_text(json.dumps(data))
            with patch.object(macos.sys, 'platform', 'darwin'), \
                 patch.object(macos, 'PROJECT_ROOT', root), \
                 patch.object(macos, 'config_path', return_value=path), \
                 patch.object(agent, 'load_config', return_value={'session_dir': root / 'session'}), \
                 patch.object(macos.Path, 'home', return_value=root), \
                 patch.object(macos.subprocess, 'run', return_value=Mock(returncode=0)) as run:
                macos.install()
            updated = json.loads(path.read_text())
            self.assertEqual(updated, dict(data, background_account_access=True))
            backup = next(root.glob('config.json.backup-services-*'))
            self.assertEqual(json.loads(backup.read_text()), data)
            self.assertEqual(len(list((root / 'Library/LaunchAgents').glob('*.plist'))), 2)
            self.assertEqual(run.call_count, 6)

    def test_service_requires_consent_and_cannot_authorize(self):
        for cfg, flags in [({}, []), ({'background_account_access': True}, ['--authorize']),
                           ({'background_account_access': True}, ['--list-chats'])]:
            cfg = dict(cfg, chats={'1': 'Test'})
            with patch('sys.argv', ['agent', '--service', '--allow-account-access'] + flags), \
                 patch.object(agent.sys, 'platform', 'darwin'), \
                 patch.object(agent, 'load_config', return_value=cfg), \
                 patch.object(agent, 'session_lock') as lock:
                self.assertEqual(agent.main(), 1)
                lock.assert_not_called()
