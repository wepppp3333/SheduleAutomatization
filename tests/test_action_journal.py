import asyncio
import io
import json
import os
from pathlib import Path
import tempfile
import unittest
from unittest.mock import Mock, patch
from uuid import uuid4

import httpx
from fastapi.testclient import TestClient
from barco.api.journal import ActionJournal, redact
from barco.api import server
from barco.admin import action_logs
from barco.admin.server import create_app


class ActionJournalTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        self.journal = ActionJournal(self.root / 'journal.sqlite3')
        self.job = str(uuid4())

    def test_persistence_pagination_and_redaction(self):
        with patch.dict(os.environ, {'BARCO_API_TOKEN': 'private-fixture-token'}):
            self.journal.append(self.job, 'output', {'text': 'private-fixture-token https://host/private token=secret\nПривет'})
        self.journal.append(self.job, 'state', {'status': 'success'})
        page = ActionJournal(self.journal.path).page(limit=1)
        self.assertNotIn('private-fixture-token', json.dumps(page))
        self.assertNotIn('host/private', json.dumps(page))
        self.assertNotIn('token=secret', json.dumps(page))
        self.assertIn('Привет', page['entries'][0]['value']['text'])
        self.assertEqual(len(self.journal.page(page['cursor'])['entries']), 1)

    def test_api_auth_and_bounds(self):
        with patch.object(server, 'API_TOKEN', 'fixture'), patch.object(server, 'action_journal', return_value=self.journal):
            client = TestClient(server.app)
            self.assertEqual(client.get('/action-journal').status_code, 401)
            for params in ('after=-1', 'limit=201'):
                self.assertEqual(client.get('/action-journal?' + params, headers={'X-API-Key': 'fixture'}).status_code, 422)
            self.assertEqual(client.get('/action-journal', headers={'X-API-Key': 'fixture'}).status_code, 200)

    def test_capture_merges_stderr_and_waits_without_hardware(self):
        proc = Mock(stdout=io.StringIO('step one\nstep two\n'))
        proc.wait.return_value = 0
        with patch.object(server.subprocess, 'Popen', return_value=proc) as spawn, patch.object(server, 'action_journal', return_value=self.journal):
            self.assertEqual(server.run_logged_process(self.job, ['fixture-only'], {}), 0)
        self.assertEqual(len(self.journal.page()['entries']), 2)
        self.assertEqual(spawn.call_args.kwargs['stderr'], server.subprocess.STDOUT)
        server.process = None

    def test_replication_idempotent_and_offline_cache(self):
        self.journal.append(self.job, 'state', {'status': 'running', 'action': 'fixture', 'started_at': '2026-01-01'})
        self.journal.append(self.job, 'output', {'text': 'hello\n'})
        def handler(request):
            self.assertEqual(request.method, 'GET')
            return httpx.Response(200, json=self.journal.page(int(request.url.params['after'])))
        async def run():
            with patch.dict(os.environ, {'FIXTURE_TOKEN': 'test'}):
                async with httpx.AsyncClient(transport=httpx.MockTransport(handler)) as client:
                    cfg = {'api_url': 'http://100.64.0.1:8080', 'api_token_env': 'FIXTURE_TOKEN'}
                    await action_logs.sync_site(self.root, 'fixture', cfg, client)
                    await action_logs.sync_site(self.root, 'fixture', cfg, client)
                    client.get = Mock(side_effect=httpx.ConnectError('offline'))
                    await action_logs.sync_site(self.root, 'fixture', cfg, client)
        asyncio.run(run())
        self.assertEqual(len(action_logs.jobs(self.root)['jobs']), 1)
        self.assertEqual(len(action_logs.log_page(self.root, 'fixture', self.job, 0)['entries']), 2)
        self.assertEqual(action_logs.jobs(self.root)['sources']['fixture'], 'unavailable')

    def test_admin_requires_key_and_cannot_traverse(self):
        (self.root / 'cinemas.json').write_text(json.dumps({'fixture': {}}))
        client = TestClient(create_app(self.root, 'test-key'))
        self.assertEqual(client.get('/api/action-journal').status_code, 401)
        headers = {'Authorization': 'Bearer test-key'}
        self.assertEqual(client.get('/api/action-journal', headers=headers).status_code, 200)
        self.assertEqual(client.get('/api/action-journal/fixture/not-a-uuid', headers=headers).status_code, 422)

    def test_denied_recovery_write_is_logged_without_starting_worker(self):
        with patch.object(server, 'action_journal', return_value=self.journal), \
             patch.object(server.recovery, 'begin', side_effect=PermissionError), \
             patch.object(server.recovery, 'read', return_value={}), \
             patch.object(server, 'state', {'status': 'idle'}), \
             patch.object(server.threading, 'Thread') as worker:
            from fastapi import HTTPException
            with self.assertRaises(HTTPException) as result:
                server.start_job('fixture', ['never-executed'])
            self.assertEqual(result.exception.status_code, 503)
            worker.assert_not_called()
        self.assertEqual(self.journal.page()['entries'][-1]['value']['status'], 'failed')

    def test_guardian_checks_artifact_folder_without_touching_runtime_files(self):
        from barco.guardian.agent import Guardian
        guardian = Guardian.__new__(Guardian)
        guardian.directory = self.root / 'guardian'
        guardian.directory.mkdir()
        self.assertTrue(guardian.artifacts_writable())
        self.assertEqual(list(self.root.iterdir()), [guardian.directory])
        with patch.object(Path, 'open', side_effect=PermissionError):
            self.assertFalse(guardian.artifacts_writable())
