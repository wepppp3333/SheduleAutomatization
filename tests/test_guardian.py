import json
import os
from pathlib import Path
import tempfile
import time
import unittest
from unittest.mock import AsyncMock, Mock, patch
from uuid import uuid4

from fastapi import HTTPException
from fastapi.testclient import TestClient
import httpx

from barco.guardian import agent, control
from barco.api import server as api
from barco.api.recovery import RecoveryJournal


CFG = dict(bind_host='100.68.45.107', controller_ips=['100.120.123.116'], poll_seconds=15,
           failure_checks=3, startup_grace_seconds=45, max_starts=3)
API_TOKEN = 'a' * 64
GUARD_TOKEN = 'b' * 64


class GuardianTests(unittest.TestCase):
    def test_idle_status_has_readable_label(self):
        self.assertEqual(control.status_label('idle'), 'Готов к командам')
        self.assertEqual(control.status_label('unknown'), 'Не подтверждено')
        self.assertEqual(control.status_label('unrecognized'), 'Неизвестное состояние')

    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        self.manager = agent.Guardian(self.root, CFG, API_TOKEN, GUARD_TOKEN)
        self.popen = patch.object(agent.subprocess, 'Popen')
        self.spawn = self.popen.start()
        self.addCleanup(self.popen.stop)
        self.proc = Mock(pid=1234)
        self.proc.poll.return_value = None
        self.spawn.return_value = self.proc
        self.manager.port_free = Mock(return_value=True)
        self.manager.probe = Mock(return_value={'api_reachable': False, 'api_status': 'unknown',
                                               'needs_review': False, 'blocked_reason': 'api_unavailable'})

    def command(self, action='start', **kwargs):
        return agent.Command(request_id=str(uuid4()), action=action, expected_instance=self.manager.instance,
                             expected_pid=self.manager.status()['api_pid'], **kwargs)

    def test_auto_starts_only_after_threshold_and_fixed_command(self):
        self.manager.tick(); self.manager.tick()
        self.spawn.assert_not_called()
        self.manager.tick()
        self.spawn.assert_called_once()
        args, kwargs = self.spawn.call_args
        self.assertIn('barco.api.server:app', args[0])
        self.assertNotIn('shell', kwargs)
        self.assertEqual(kwargs['env']['BARCO_MANAGED_API'], '1')
        self.assertEqual(kwargs['env']['BARCO_GUARDIAN_TOKEN'], GUARD_TOKEN)
        self.assertFalse(any('player' in part for part in args[0]))

    def test_api_readiness_output_requires_successful_probe(self):
        self.manager.probe.return_value.update(api_reachable=True, api_status='idle')
        with self.assertLogs('barco-guardian', level='INFO') as logs:
            self.manager.tick()
        self.assertIn('API confirmed reachable on port 8080: status=idle', '\n'.join(logs.output))
        self.spawn.assert_not_called()
        with self.assertNoLogs('barco-guardian', level='INFO'):
            self.manager.tick()

    def test_alive_but_unconfirmed_never_killed(self):
        self.manager.process = self.proc
        self.manager.started = time.monotonic()-100
        for _ in range(4): self.manager.tick()
        self.spawn.assert_not_called()
        self.proc.terminate.assert_not_called()
        self.assertEqual(self.manager.snapshot['blocked_reason'], 'api_alive_but_unconfirmed')

    def test_port_check_allows_only_explicit_refusal(self):
        # Exercise the real check, not the setup's mock. No network connections.
        for error, expected in [(ConnectionRefusedError(), True),
                                (TimeoutError(), False), (OSError(), False)]:
            with self.subTest(error=type(error).__name__), patch.object(agent.socket, 'create_connection', side_effect=error) as connect:
                self.assertEqual(agent.Guardian.port_free(self.manager), expected)
                connect.assert_called_once_with(('127.0.0.1', 8080), timeout=3)
        with patch.object(agent.socket, 'create_connection'):
            self.assertFalse(agent.Guardian.port_free(self.manager))

    def test_occupied_port_and_budget_do_not_spawn(self):
        self.manager.port_free.return_value = False
        for _ in range(4): self.manager.tick()
        self.spawn.assert_not_called()
        self.manager.port_free.return_value = True
        for _ in range(CFG['max_starts']): self.manager.event('start_intent', 'fixture')
        self.manager.tick()
        self.spawn.assert_not_called()
        self.assertEqual(self.manager.snapshot['blocked_reason'], 'restart_budget_exhausted')

    def test_durable_request_is_not_replayed(self):
        command = self.command()
        result = self.manager.execute(command)
        self.assertEqual(result['status'], 'starting')
        self.assertEqual(self.manager.execute(command), result)
        other = agent.Guardian(self.root, CFG, API_TOKEN, GUARD_TOKEN)
        self.assertEqual(other.execute(command), result)
        self.spawn.assert_called_once()

    def test_pending_crash_request_is_unknown_not_retried(self):
        command = self.command()
        with self.manager.db() as db:
            db.execute('INSERT INTO requests VALUES(?,?,?,?,?)', (command.request_id,'start','pending',None,time.time()))
        self.assertEqual(self.manager.execute(command)['status'], 'unknown')
        self.spawn.assert_not_called()

    def test_instance_or_process_change_invalidates_confirmation(self):
        command = self.command()
        self.manager.process = self.proc
        with self.assertRaises(ValueError): self.manager.execute(command)
        self.spawn.assert_not_called()

    def test_restart_requires_owned_idle_process_and_drain(self):
        self.manager.process = self.proc
        self.manager.probe.return_value.update(api_reachable=True, api_status='running')
        self.assertEqual(self.manager.execute(self.command('restart'))['status'], 'refused')
        self.proc.terminate.assert_not_called()
        self.manager.probe.return_value['api_status'] = 'idle'
        self.manager.local = Mock(return_value=Mock(status_code=409))
        self.assertEqual(self.manager.execute(self.command('restart'))['status'], 'refused')
        self.proc.terminate.assert_not_called()
        self.manager.local.return_value = Mock(status_code=200, json=Mock(return_value={'status':'draining'}))
        self.proc.terminate.side_effect = lambda: setattr(self.proc.poll, 'return_value', 0)
        self.assertEqual(self.manager.execute(self.command('restart'))['status'], 'starting')
        self.proc.terminate.assert_called_once()
        self.manager.local.assert_called_with('POST', '/maintenance/drain')

    def test_external_process_never_terminated(self):
        self.manager.probe.return_value.update(api_reachable=True, api_status='idle')
        self.assertEqual(self.manager.execute(self.command('restart'))['status'], 'refused')
        self.spawn.assert_not_called()

    def test_budget_exhaustion_does_not_stop_healthy_api(self):
        self.manager.process = self.proc
        self.manager.probe.return_value.update(api_reachable=True, api_status='idle')
        for _ in range(CFG['max_starts']):
            self.manager.event('start_intent', 'fixture')
        self.manager.local = Mock()
        result = self.manager.execute(self.command('restart'))
        self.assertEqual(result['reason'], 'restart_budget_exhausted')
        self.proc.terminate.assert_not_called()
        self.spawn.assert_not_called()
        self.assertNotIn('drain', str(self.manager.local.call_args_list))

    def test_agent_auth_ip_and_schema(self):
        app = agent.create_app(self.manager)
        denied = TestClient(app, client=('127.0.0.1', 123))
        self.assertEqual(denied.get('/status', headers={'X-Guardian-Key':GUARD_TOKEN}).status_code,403)
        client = TestClient(app, client=('100.120.123.116',123))
        self.assertEqual(client.get('/status').status_code,401)
        headers = {'X-Guardian-Key':GUARD_TOKEN}
        self.assertEqual(client.get('/status', headers=headers).status_code,200)
        self.assertEqual(client.post('/command', json=dict(self.command().model_dump(), command='calc.exe'), headers=headers).status_code,422)
        self.assertEqual(client.post('/player/stop', headers=headers).status_code,404)
        self.spawn.assert_not_called()

    def test_disabled_or_public_config_rejected(self):
        path=self.root/'config.json'
        for cfg in [dict(CFG,enabled=False),dict(CFG,enabled=True,bind_host='0.0.0.0'),
                    dict(CFG,enabled=True,controller_ips=[])]:
            path.write_text(json.dumps(cfg))
            with self.assertRaises(ValueError): agent.load_config(path)


class RecoveryTests(unittest.TestCase):
    def setUp(self):
        self.temp=tempfile.TemporaryDirectory();self.addCleanup(self.temp.cleanup)
        self.saved=dict(api.state); self.timer=dict(api.timer_state); self.until=api.maintenance_until
        self.addCleanup(self.restore)
        api.state.update(status='idle',job_id=None);api.timer_state.update(status='idle');api.maintenance_until=0
        self.journal=RecoveryJournal(Path(self.temp.name)/'recovery.json')
        for patcher in [patch.object(api,'action_journal',return_value=Mock()),
                        patch.object(api,'recovery',self.journal),
                        patch.dict(os.environ,{'BARCO_MANAGED_API':'1','BARCO_GUARDIAN_TOKEN':GUARD_TOKEN})]:
            patcher.start();self.addCleanup(patcher.stop)

    def restore(self):
        api.state.clear();api.state.update(self.saved);api.timer_state.clear();api.timer_state.update(self.timer)
        api.maintenance_until=self.until

    def test_intent_written_before_thread_and_interrupted_job_blocked(self):
        with patch.object(api.threading,'Thread') as thread:
            result=api.start_job('fixture', ['never-executed'])
            self.assertEqual(self.journal.read()['job_id'],result['job_id'])
            thread.assert_called_once()
        api.recover_interrupted_operation()
        self.assertEqual(api.state['status'],'interrupted')
        with patch.object(api.threading,'Thread') as thread:
            with self.assertRaises(HTTPException): api.start_job('fixture', [])
            thread.assert_not_called()

    def test_drain_blocks_new_jobs_and_busy_timer_blocks_drain(self):
        api.prepare_restart(GUARD_TOKEN)
        with self.assertRaises(HTTPException): api.start_job('fixture',[])
        api.cancel_restart(GUARD_TOKEN)
        api.timer_state['status']='waiting'
        with self.assertRaises(HTTPException): api.prepare_restart(GUARD_TOKEN)

    def test_update_fence_blocks_new_jobs_without_spawning(self):
        with patch.object(api.subprocess,'Popen') as spawn:
            self.assertEqual(api.prepare_update(GUARD_TOKEN)['expires_in'],600)
            with self.assertRaises(HTTPException):api.start_job('fixture',[])
            spawn.assert_not_called()

    def test_unknown_worker_exit_preserves_active_marker(self):
        self.journal.begin('fixture-job', 'fixture')
        api.state.update(status='running', job_id='fixture-job', action='fixture')
        proc = Mock(stdout=__import__("io").StringIO())
        proc.wait.side_effect = OSError('fixture wait failure')
        proc.poll.return_value = None
        old_process = api.process
        self.addCleanup(setattr, api, 'process', old_process)
        with patch.object(api.subprocess, 'Popen', return_value=proc), patch.object(api, 'STATUS_PATH', Path(self.temp.name)/'status.json'):
            api.run_automation('fixture-job', ['not-executed'])
        self.assertEqual(self.journal.read()['status'], 'active')
        self.assertEqual(api.state['status'], 'interrupted')
        with self.assertRaises(HTTPException):
            api.acknowledge_interrupted(api.ReviewedJob(job_id='fixture-job', confirmation='REVIEWED_INTERRUPTED_JOB'), GUARD_TOKEN)

    def test_explicit_recovery_review_never_replays_commands(self):
        self.journal.begin('fixture-job','fixture')
        api.recover_interrupted_operation()
        with patch.object(api.subprocess,'Popen') as spawn:
            result=api.acknowledge_interrupted(api.ReviewedJob(job_id='fixture-job',confirmation='REVIEWED_INTERRUPTED_JOB'),GUARD_TOKEN)
            self.assertFalse(result['commands_replayed'])
            self.assertEqual(self.journal.read()['status'],'reviewed')
            spawn.assert_not_called()
        with self.assertRaises(HTTPException): api.prepare_restart(API_TOKEN)


class ControllerTests(unittest.IsolatedAsyncioTestCase):
    def setUp(self):
        self.temp=tempfile.TemporaryDirectory();self.addCleanup(self.temp.cleanup);self.root=Path(self.temp.name)
        (self.root/'config').mkdir()
        (self.root/'cinemas.json').write_text(json.dumps({'shikhazany':{'api_url':'http://100.68.45.107:8080'}}))
        (self.root/'config/guardian_connections.json').write_text(json.dumps({'shikhazany':{'enabled':True,'url':'http://100.68.45.107:8082','token_env':'FIXTURE_GUARDIAN_TOKEN'}}))
        p=patch.dict(os.environ,{'FIXTURE_GUARDIAN_TOKEN':GUARD_TOKEN});p.start();self.addCleanup(p.stop)
        self.status={'protocol':1,'instance':'fixture-instance','api_reachable':False,'api_status':'unknown','api_pid':None,'managed':False,'needs_review':False}

    async def propose(self):
        with patch.object(control,'remote_status',AsyncMock(return_value=self.status)):
            return await control.propose(self.root,'shikhazany','start',123,'telegram')

    async def test_confirmation_bound_to_recipient_and_source(self):
        proposal=await self.propose()
        with patch.object(control.httpx,'AsyncClient') as client:
            with self.assertRaises(ValueError): await control.confirm(self.root,proposal['id'],456,'telegram')
            with self.assertRaises(ValueError): await control.confirm(self.root,proposal['id'],123,'admin')
            client.assert_not_called()

    async def test_timeout_durably_claimed_and_no_retry(self):
        proposal=await self.propose()
        async def send(*args,**kwargs):
            db=control.database(self.root)
            try: self.assertEqual(db.execute('select status from proposals').fetchone()[0],'submitting')
            finally: db.close()
            raise httpx.ReadTimeout('private raw network details')
        client=AsyncMock();client.post.side_effect=send
        with patch.object(control.httpx,'AsyncClient') as factory:
            factory.return_value.__aenter__.return_value=client
            result=await control.confirm(self.root,proposal['id'],123,'telegram')
            self.assertEqual(result['status'],'unknown')
            self.assertNotIn('private raw',str(result))
            with self.assertRaises(ValueError): await control.confirm(self.root,proposal['id'],123,'telegram')
            client.post.assert_awaited_once()

    def test_arbitrary_remote_address_rejected(self):
        p=self.root/'config/guardian_connections.json'
        cfg=json.loads(p.read_text());cfg['shikhazany']['url']='http://127.0.0.1:8082';p.write_text(json.dumps(cfg))
        with self.assertRaises(ValueError):control.connection(self.root,'shikhazany')
