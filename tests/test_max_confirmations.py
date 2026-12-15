import asyncio
import json
from pathlib import Path
import tempfile
from types import SimpleNamespace
import unittest
from unittest.mock import AsyncMock, Mock, patch
from uuid import uuid4

import httpx
from fastapi.testclient import TestClient
from barco.api import server as api
from barco.player import control
from barco.bot import max_actions
from barco.observer.store import ObserverStore
from barco.observer.notifications import deliver
from barco.observer.agent import load_config
from barco.observer.policy import confirmation_is_dry_run
from test_max_observer import message


class FakeAPI:
    def __init__(self):
        self.posts = []
        self.gets = []
        self.job = str(uuid4())
        self.action = 'shutdown-and-schedule'
        self.capabilities_code = 200
        self.busy = False
        self.timeout = False
        self.result = None

    async def __aenter__(self): return self
    async def __aexit__(self, *args): pass
    async def get(self, url, **kwargs):
        self.gets.append(url)
        if url.endswith('/capabilities'):
            return httpx.Response(self.capabilities_code, request=httpx.Request('GET', url), json={
                'manual_confirmation_protocol': 1,
                'actions': ['enable-schedule', 'shutdown-and-schedule',
                            'stop-and-disable-schedule', 'stop-and-resume-later']})
        return httpx.Response(200, request=httpx.Request('GET', url),
                              json=self.result or {'status': 'running' if self.busy else 'idle'})
    async def post(self, url, **kwargs):
        self.posts.append(url)
        if self.timeout:
            raise httpx.ReadTimeout('PRIVATE_TOKEN')
        return httpx.Response(202, request=httpx.Request('POST', url),
                              json={'job_id': self.job, 'action': self.action})


class ConfirmationTests(unittest.IsolatedAsyncioTestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.path = Path(self.temp.name) / 'state.sqlite3'
        self.store = ObserverStore(self.path)
        self.addCleanup(self.store.close)
        self.config = {'mode': 'observe', 'confirmations_enabled': True,
                       'confirmation_dry_run': False,
                       'chats': {'-10': 'Test'}, 'chat_profiles': {'-10': 'lukoyanov'},
                       'chat_cinemas': {'-10': 'lukoyanov'}}
        self.api = FakeAPI()
        self.credentials = Mock(return_value=({'label': 'Test', 'api_url': 'http://fake-api'}, 'fake-token'))

    def seed(self, text='Никого', cinema='lukoyanov', profile='lukoyanov'):
        self.config['chat_profiles']['-10'] = profile
        self.config['chat_cinemas']['-10'] = cinema
        self.store.ingest(-10, 'Test', [], now=1000, profile=profile, cinema=cinema)
        self.store.ingest(-10, 'Test', [message('new', text, stamp=1001)], now=1002,
                          profile=profile, cinema=cinema, dry_run=confirmation_is_dry_run(self.config, '-10'))
        event = self.store.pending(123)[-1][0]
        proposal = self.store.proposal(event=event)
        self.store.acknowledge(event, 123)
        return proposal['token']

    def update(self, token, user=123, decision='yes'):
        query = SimpleNamespace(data=f'mx:{decision}:{token}', answer=AsyncMock(),
                                edit_message_text=AsyncMock(),
                                message=SimpleNamespace(chat=SimpleNamespace(id=user, type='private')))
        return SimpleNamespace(effective_user=SimpleNamespace(id=user), callback_query=query)

    async def handle(self, update, now=1003, allowed=None):
        with patch.object(max_actions, 'load_config', return_value=self.config), \
             patch.object(max_actions.httpx, 'AsyncClient', return_value=self.api), \
             patch('barco.observer.store.time.time', return_value=now):
            await max_actions.handle_confirmation(update, self.credentials, allowed or {123}, self.path)

    async def test_confirmation_sends_exactly_one_post_even_after_second_click(self):
        token = self.seed()
        update = self.update(token)
        await self.handle(update)
        await self.handle(update)
        self.assertEqual(self.api.posts, ['http://fake-api/player/shutdown-and-schedule'])
        self.assertEqual(self.store.proposal(token=token)['status'], 'accepted')
        self.assertIn('не подтверждено', update.callback_query.edit_message_text.call_args_list[0].args[0])

    async def test_concurrent_confirmations_cannot_double_submit(self):
        token = self.seed()
        await asyncio.gather(self.handle(self.update(token)), self.handle(self.update(token)))
        self.assertEqual(len(self.api.posts), 1)

    async def test_cancel_never_contacts_api(self):
        token = self.seed()
        await self.handle(self.update(token, decision='no'))
        self.assertEqual(self.api.gets, [])
        self.assertEqual(self.api.posts, [])
        self.assertEqual(self.store.proposal(token=token)['status'], 'cancelled')

    async def test_dry_run_confirmation_never_even_opens_http_client(self):
        self.config['confirmation_dry_run'] = True
        token = self.seed()
        update = self.update(token)
        await self.handle(update)
        self.assertEqual(self.api.gets, [])
        self.assertEqual(self.api.posts, [])
        self.credentials.assert_not_called()
        self.assertEqual(self.store.proposal(token=token)['status'], 'simulated')
        self.assertIn('НЕ отправлялась', update.callback_query.edit_message_text.call_args.args[0])

    async def test_switching_test_to_live_never_reuses_old_test_button(self):
        self.config['confirmation_dry_run'] = True
        token = self.seed()
        self.config['confirmation_dry_run'] = False
        await self.handle(self.update(token))
        self.assertEqual(self.api.posts, [])
        self.assertEqual(self.api.gets, [])

    async def test_only_allowlisted_cinema_is_live(self):
        self.config['confirmation_dry_run'] = True
        self.config['confirmation_live_cinemas'] = ['shikhazany']
        token = self.seed('Можно выключить', 'shikhazany', 'shikhazany')
        await self.handle(self.update(token))
        self.assertEqual(len(self.api.posts), 1)
        for cinema, profile, text in [('lukoyanov', 'lukoyanov', 'Никого'),
                                      ('novospasskoye', 'novospasskoye', 'Выключила')]:
            self.store.db.execute('DELETE FROM seen')
            self.store.db.execute('DELETE FROM chats')
            self.store.db.commit()
            token = self.seed(text, cinema, profile)
            await self.handle(self.update(token))
            self.assertEqual(self.store.proposal(token=token)['status'], 'simulated')
        self.assertEqual(len(self.api.posts), 1)

    async def test_old_test_button_is_not_activated_by_cinema_override(self):
        self.config['confirmation_dry_run'] = True
        token = self.seed('Можно выключить', 'shikhazany', 'shikhazany')
        self.config['confirmation_live_cinemas'] = ['shikhazany']
        await self.handle(self.update(token))
        self.assertEqual(self.api.posts, [])

    async def test_unauthorized_or_not_notified_user_cannot_confirm(self):
        token = self.seed()
        await self.handle(self.update(token, user=456))
        await self.handle(self.update(token, user=456), allowed={456})
        self.assertEqual(self.api.gets, [])
        self.assertEqual(self.api.posts, [])

    async def test_non_private_chat_cannot_confirm(self):
        update = self.update(self.seed())
        update.callback_query.message.chat.type = 'group'
        await self.handle(update)
        self.assertEqual(self.api.posts, [])

    async def test_expired_source_and_stopped_observer_cannot_submit(self):
        token = self.seed()
        await self.handle(self.update(token), now=1400)
        await self.handle(self.update(token), now=1130)
        self.assertEqual(self.api.gets, [])
        self.assertEqual(self.api.posts, [])

    async def test_source_edit_without_matching_rule_invalidates_old_button(self):
        token = self.seed()
        self.store.ingest(-10, 'Test', [message('new', 'Добрый день', stamp=1001)],
                          now=1003, cinema='lukoyanov')
        await self.handle(self.update(token))
        self.assertEqual(self.store.proposal(token=token)['status'], 'superseded')
        self.assertEqual(self.api.posts, [])

    async def test_new_request_supersedes_older_pending_request(self):
        token = self.seed()
        self.store.ingest(-10, 'Test', [message('later', 'На 13:20 никого', stamp=1003)],
                          now=1004, cinema='lukoyanov')
        await self.handle(self.update(token), now=1005)
        self.assertEqual(self.api.posts, [])
        self.assertEqual(self.store.proposal(token=token)['status'], 'superseded')

    async def test_adding_quote_to_unchanged_text_invalidates_old_button(self):
        token = self.seed()
        self.store.ingest(-10, 'Test', [message('new', 'Никого', stamp=1001, link=object())],
                          now=1003, cinema='lukoyanov')
        await self.handle(self.update(token))
        self.assertEqual(self.api.posts, [])

    async def test_config_disable_or_target_change_cannot_submit(self):
        token = self.seed()
        self.config['confirmations_enabled'] = False
        await self.handle(self.update(token))
        self.config['confirmations_enabled'] = True
        self.config['chat_cinemas']['-10'] = 'shikhazany'
        await self.handle(self.update(token))
        self.assertEqual(self.api.posts, [])

    async def test_old_api_or_busy_api_does_not_consume_or_send_proposal(self):
        token = self.seed()
        self.api.capabilities_code = 404
        await self.handle(self.update(token))
        self.api.capabilities_code = 200
        self.api.busy = True
        await self.handle(self.update(token))
        self.assertEqual(self.api.posts, [])
        self.assertEqual(self.store.proposal(token=token)['status'], 'pending')

    async def test_timeout_marks_unknown_and_never_retries(self):
        token = self.seed()
        self.api.timeout = True
        update = self.update(token)
        await self.handle(update)
        await self.handle(update)
        self.assertEqual(len(self.api.posts), 1)
        self.assertEqual(self.store.proposal(token=token)['status'], 'unknown')
        self.assertNotIn('PRIVATE_TOKEN', str(update.callback_query.edit_message_text.call_args_list))

    async def test_each_profile_routes_to_its_approved_operation(self):
        cases = [('На 13:20 никого', 'lukoyanov', 'lukoyanov', '/player/stop-and-resume-later', 'stop-and-resume-later'),
                 ('Включите в 10 00', 'novospasskoye', 'novospasskoye', '/player/enable-schedule', 'enable-schedule'),
                 ('Выключила', 'novospasskoye', 'novospasskoye', '/player/stop-and-disable-schedule', 'stop-and-disable-schedule'),
                 ('Можно выключить', 'shikhazany', 'shikhazany', '/player/shutdown-and-schedule', 'shutdown-and-schedule')]
        for i, (text, cinema, profile, route, action) in enumerate(cases):
            # Separate chats/messages for independent source proposals.
            self.store.db.execute('DELETE FROM seen')
            self.store.db.execute('DELETE FROM chats')
            self.store.db.commit()
            token = self.seed(text, cinema, profile)
            self.api.action = action
            await self.handle(self.update(token))
            self.assertEqual(self.api.posts[-1], 'http://fake-api' + route)

    async def test_result_waits_for_terminal_state_and_notifies_only_once(self):
        token = self.seed('На 13:20 никого')
        self.api.action = 'stop-and-resume-later'
        await self.handle(self.update(token))
        self.api.result = {'job_id': self.api.job, 'action': self.api.action, 'status': 'waiting'}
        with patch.object(max_actions.httpx, 'AsyncClient', return_value=self.api):
            await max_actions.poll_results_once(self.credentials, self.path)
            self.assertEqual(self.store.proposal(token=token)['status'], 'accepted')
            self.api.result.update(status='success', exit_code=0)
            await max_actions.poll_results_once(self.credentials, self.path)
            count = len(self.store.pending(123))
            await max_actions.poll_results_once(self.credentials, self.path)
            self.assertEqual(len(self.store.pending(123)), count)
        self.assertEqual(self.store.proposal(token=token)['status'], 'success')
        self.assertEqual(len(self.api.posts), 1)

    async def test_api_restart_does_not_resubmit(self):
        token = self.seed()
        await self.handle(self.update(token))
        self.api.result = {'status': 'idle', 'job_id': None, 'action': None}
        with patch.object(max_actions.httpx, 'AsyncClient', return_value=self.api):
            await max_actions.poll_results_once(self.credentials, self.path)
        self.assertEqual(self.store.proposal(token=token)['status'], 'interrupted')
        self.assertEqual(len(self.api.posts), 1)

    async def test_buttons_are_not_execution_and_observe_events_have_no_buttons(self):
        self.store.ingest(-10, 'Test', [], now=1000)
        self.store.ingest(-10, 'Test', [message('one')], now=1001)
        event = self.store.pending(123)[0][0]
        self.assertIsNone(self.store.proposal(event=event))
        app = SimpleNamespace(bot=SimpleNamespace(send_message=AsyncMock()))
        await deliver(app, {123}, self.path)
        self.assertIsNone(app.bot.send_message.call_args.kwargs['reply_markup'])
        self.assertEqual(self.api.posts, [])

    async def test_delivery_adds_buttons_without_calling_control_api(self):
        token = self.seed()
        app = SimpleNamespace(bot=SimpleNamespace(send_message=AsyncMock()))
        with patch('barco.observer.notifications.time.time', return_value=1003):
            await deliver(app, {456}, self.path)
        markup = app.bot.send_message.call_args.kwargs['reply_markup']
        self.assertEqual(markup.inline_keyboard[0][0].callback_data, 'mx:yes:' + token)
        self.assertEqual(markup.inline_keyboard[0][1].callback_data, 'mx:no:' + token)
        self.assertEqual(self.api.posts, [])
        await self.handle(self.update(token, user=456), allowed={456})
        await self.handle(self.update(token))
        self.assertEqual(len(self.api.posts), 1)

    async def test_restart_recovers_uncertain_attempt_without_sending(self):
        token = self.seed()
        self.store.claim(token, 123, now=1003, api_url='http://fake-api')
        self.store.recover_uncertain_attempts(now=1100)
        self.assertEqual(self.store.proposal(token=token)['status'], 'submitting')
        self.store.recover_uncertain_attempts(now=1400)
        await self.handle(self.update(token), now=1401)
        self.assertEqual(self.store.proposal(token=token)['status'], 'unknown')
        self.assertEqual(self.api.posts, [])


class EnableQueueTests(unittest.TestCase):
    def test_api_requires_token_and_only_starts_expected_subprocess(self):
        with patch.object(api, 'API_TOKEN', 'test'), patch.object(api, 'start_job', return_value={'job_id': 'fake'}) as start:
            client = TestClient(api.app)
            self.assertEqual(client.post('/player/enable-schedule').status_code, 401)
            self.assertEqual(client.get('/capabilities').status_code, 401)
            self.assertEqual(client.get('/capabilities', headers={'X-API-Key': 'test'}).status_code, 200)
            self.assertEqual(client.post('/player/enable-schedule', headers={'X-API-Key': 'test'}).status_code, 202)
            self.assertEqual(start.call_args.args[0], 'enable-schedule')
            self.assertEqual(start.call_args.args[1][-1], 'enable-schedule')

    def test_queue_enable_does_not_touch_playback_lamp_or_dowser(self):
        active = dict(playerMode=1, playerState=1, lampOn=True, dowserClosed=False)
        with patch.object(control, 'prepare_control', return_value=active), \
             patch.object(control, 'main_status', return_value=active), \
             patch.object(control, 'send_sms_command') as send:
            control.enable_schedule_only('fake')
            send.assert_not_called()
        off = dict(active, playerMode=0)
        with patch.object(control, 'prepare_control', return_value=off), \
             patch.object(control, 'main_status', return_value=off), \
             patch.object(control, 'wait_for_status', return_value=active), \
             patch.object(control, 'send_sms_command') as send:
            control.enable_schedule_only('fake')
            send.assert_called_once_with('fake', 'changeMode', 1)

    def test_confirmation_config_rejects_mismatched_cinema(self):
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / 'config.json'
            data = {'mode': 'observe', 'session_dir': folder, 'chats': {'-10': 'Test'},
                    'chat_profiles': {'-10': 'novospasskoye'}, 'chat_cinemas': {'-10': 'lukoyanov'}}
            path.write_text(json.dumps(data), encoding='utf-8')
            with self.assertRaises(ValueError):
                load_config(path)

    def test_live_cinema_allowlist_is_validated(self):
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / 'config.json'
            data = {'mode': 'observe', 'session_dir': folder, 'chats': {'300': 'Test'},
                    'chat_profiles': {'300': 'shikhazany'}, 'chat_cinemas': {'300': 'shikhazany'},
                    'confirmations_enabled': True, 'confirmation_dry_run': True,
                    'confirmation_live_cinemas': ['shikhazany']}
            path.write_text(json.dumps(data), encoding='utf-8')
            self.assertFalse(confirmation_is_dry_run(load_config(path), '300'))
            for value in ('shikhazany', ['unknown'], ['lukoyanov'], ['shikhazany', 'shikhazany'], [True]):
                path.write_text(json.dumps(dict(data, confirmation_live_cinemas=value)), encoding='utf-8')
                with self.assertRaises(ValueError):
                    load_config(path)
