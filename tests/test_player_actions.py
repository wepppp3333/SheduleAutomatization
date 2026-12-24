import json
import io
from datetime import datetime, timedelta
from pathlib import Path
import tempfile
import threading
import unittest
from unittest.mock import Mock, patch

from fastapi.testclient import TestClient
import barco.api.server as api
import barco.player.control as player
import barco.bot.telegram as bot


SAFE = dict(playerMode=0, playerState=4, lampOn=False, dowserClosed=True)


class PlayerTests(unittest.TestCase):
    def test_queue_only_enable_ignores_initial_page_defaults(self):
        enabled = dict(SAFE, playerMode=1)
        with patch.object(player, 'fresh_main_status', side_effect=[SAFE, enabled]) as fresh, \
             patch.object(player, 'main_status', return_value=enabled) as cached, \
             patch.object(player, 'send_sms_command') as send, \
             patch.object(player, 'wait_for_status', return_value=enabled):
            player.enable_schedule_only('driver')
        self.assertEqual(fresh.call_count, 2)
        cached.assert_not_called()
        send.assert_called_once_with('driver', 'changeMode', 1)

    def test_queue_only_enable_is_noop_when_fresh_state_is_enabled(self):
        with patch.object(player, 'fresh_main_status', return_value=dict(SAFE, playerMode=1)), \
             patch.object(player, 'send_sms_command') as send:
            player.enable_schedule_only('driver')
        send.assert_not_called()

    def test_queue_only_enable_fails_closed_without_fresh_state(self):
        with patch.object(player, 'fresh_main_status', side_effect=RuntimeError('No fresh state')), \
             patch.object(player, 'send_sms_command') as send:
            with self.assertRaises(RuntimeError):
                player.enable_schedule_only('driver')
        send.assert_not_called()

    def test_queue_only_enable_requires_fresh_final_confirmation(self):
        for final in (SAFE, RuntimeError('No fresh state')):
            with self.subTest(final=final), \
                 patch.object(player, 'fresh_main_status', side_effect=[SAFE, final]), \
                 patch.object(player, 'send_sms_command') as send, \
                 patch.object(player, 'wait_for_status', return_value=dict(SAFE, playerMode=1)):
                with self.assertRaises(RuntimeError):
                    player.enable_schedule_only('driver')
                send.assert_called_once_with('driver', 'changeMode', 1)

    def test_fresh_read_rejects_defaults_without_server_confirmation(self):
        driver=Mock();driver.execute_async_script.return_value=False
        with patch.object(player,'wait_for_model'), patch.object(player,'main_status') as read:
            with self.assertRaises(RuntimeError):player.fresh_main_status(driver)
            read.assert_not_called()

    def test_fresh_read_validates_reply_without_cached_model(self):
        driver = Mock()
        driver.execute_async_script.return_value = SAFE
        with patch.object(player, 'wait_for_model'), patch.object(player, 'main_status') as cached:
            self.assertEqual(player.fresh_main_status(driver), SAFE)
            cached.assert_not_called()
            driver.execute_async_script.return_value = {'playerMode': 1}
            with self.assertRaises(RuntimeError):
                player.fresh_main_status(driver)

    def test_native_status_rpc_requires_complete_successful_response(self):
        import shutil
        import subprocess
        node = shutil.which('node')
        if not node:
            self.skipTest('Node is needed for the browser-script fixture')
        driver = Mock()
        driver.execute_async_script.return_value = SAFE
        with patch.object(player, 'wait_for_model'):
            player.fresh_main_status(driver)
        script = driver.execute_async_script.call_args.args[0]
        fixture = """
const VM = require('node:vm');
const script = process.argv[1];
const state = {playerMode: 0, playerState: 4, isProjectorLampOn: false, isProjectorDowserClosed: true};
function check(response, expected) {
    let output, requestCount = 0;
    const window = {g_MainStatusModel: {}, SmsComm: {
      getMainStatus(request) { requestCount++; request.callback(JSON.stringify(response)); }
    }};
    VM.runInNewContext('(function(){' + script + '})(1, done)', {
      window, done: value => output = value,
      setTimeout: (callback, ms) => ms === 1000 ? (check.deadline = callback) : null,
      clearTimeout() {}
    });
    if (output === undefined) check.deadline();
    if (requestCount !== 1 || (expected === true ? output.playerMode !== 0 : output !== expected)) {
      throw Error('Unexpected outcome: ' + JSON.stringify(output));
    }
}
check({success:true, command:{name:'getMainStatus',parameters:{mainstatus:state}}}, true);
check({success:true, command:{name:'getMainStatus',parameters:{mainstatus:{playerMode:1}}}}, 'incomplete_mainstatus');
check({success:false,errorcode:1}, 'session_not_authenticated');
"""
        subprocess.run([node, '-e', fixture, script], check=True, timeout=5)

    def test_unknown_status_fails_closed(self):
        for status in (None, {}, dict(SAFE, lampOn=None), dict(SAFE, playerMode=99),
                       dict(SAFE, playerState=6), dict(SAFE, playerState=-1),
                       dict(SAFE, playerState=True)):
            with self.subTest(status=status), patch.object(player, 'wait_for_model'):
                driver = Mock()
                driver.execute_script.return_value = status
                with self.assertRaises(RuntimeError):
                    player.main_status(driver)

    def test_observed_state_5_is_valid_but_not_stopped(self):
        state = dict(SAFE, playerState=5)
        driver = Mock()
        driver.execute_script.return_value = state
        with patch.object(player, 'wait_for_model'):
            self.assertEqual(player.main_status(driver), state)
            with patch.object(player, 'send_sms_command') as send, \
                 patch.object(player, 'wait_for_status', return_value=SAFE) as wait:
                player.stop_player(driver, state)
                send.assert_called_once_with(driver, 'stop')
                predicate = wait.call_args.args[1]
                self.assertFalse(predicate(state))
                self.assertTrue(predicate(SAFE))

    def test_state_5_after_mode_change_completes_shutdown_in_order(self):
        state = dict(playerMode=1, playerState=1, lampOn=True, dowserClosed=False)
        commands = []
        driver = Mock()
        driver.execute_script.side_effect = lambda *args: dict(state)

        def send(current, method, *args):
            commands.append((method, args))
            if method == 'changeMode':
                state['playerMode'] = args[0]
                if args[0] == 0:
                    state['playerState'] = 5
            else:
                field = {'stop': 'playerState', 'setDowser': 'dowserClosed',
                         'setLamp': 'lampOn'}[method]
                state[field] = 4 if method == 'stop' else args[0]

        with patch.object(player, 'wait_for_model'), \
             patch.object(player, 'prepare_control', side_effect=lambda d: dict(state)), \
             patch.object(player, 'send_sms_command', side_effect=send):
            player.shutdown_and_schedule(driver)
        self.assertEqual(commands, [('changeMode', (0,)), ('stop', ()),
                                   ('setDowser', (True,)), ('setLamp', (False,)),
                                   ('changeMode', (1,))])

    def test_state_5_does_not_allow_guarded_timer_resume(self):
        with patch.object(player, 'fresh_main_status', return_value=dict(SAFE, playerState=5)), \
             patch.object(player, 'unlock_controls_if_needed'), \
             patch.object(player, 'send_sms_command') as enable:
            with self.assertRaises(RuntimeError):
                player.resume_scheduler('driver')
            enable.assert_not_called()

    def test_unconfirmed_stop_never_closes_equipment_or_resumes_queue(self):
        from selenium.common.exceptions import TimeoutException
        state = dict(SAFE, playerState=5, lampOn=True, dowserClosed=False)
        with patch.object(player, 'prepare_control', return_value=state), \
             patch.object(player, 'main_status', return_value=state), \
             patch.object(player, 'send_sms_command') as send, \
             patch.object(player, 'wait_for_status', side_effect=TimeoutException):
            with self.assertRaises(TimeoutException):
                player.shutdown_and_schedule('driver')
            send.assert_called_once_with('driver', 'stop')

    def test_already_in_target_state_sends_nothing(self):
        for function, status in (
            (player.disable_scheduler, SAFE), (player.stop_player, SAFE),
            (player.close_dowser, SAFE), (player.turn_lamp_off, SAFE),
            (player.enable_scheduler, dict(SAFE, playerMode=1)),
        ):
            with patch.object(player, 'main_status', return_value=status), \
                 patch.object(player, 'send_sms_command') as send:
                function('driver', dict(SAFE, lampOn=True))
                send.assert_not_called()

    def test_lamp_only_does_not_change_queue_or_player(self):
        with patch.object(player, 'prepare_control', return_value=SAFE), \
             patch.object(player, 'main_status', return_value=SAFE), \
             patch.object(player, 'send_sms_command') as send:
            player.lamp_and_dowser_off('driver')
            send.assert_not_called()

    def test_lamp_only_sends_only_needed_equipment_commands(self):
        on = dict(SAFE, playerMode=1, playerState=1, lampOn=True, dowserClosed=False)
        closed = dict(on, dowserClosed=True)
        off = dict(closed, lampOn=False)
        with patch.object(player, 'prepare_control', return_value=on), \
             patch.object(player, 'main_status', side_effect=[on, closed, off]), \
             patch.object(player, 'wait_for_status', side_effect=[closed, off]), \
             patch.object(player, 'send_sms_command') as send:
            player.lamp_and_dowser_off('driver')
        self.assertEqual([call.args[1:] for call in send.call_args_list],
                         [('setDowser', True), ('setLamp', False)])

    def test_resume_rejected_after_manual_restart(self):
        with patch.object(player, 'fresh_main_status', return_value=dict(SAFE, lampOn=True)), \
             patch.object(player, 'unlock_controls_if_needed'), \
             patch.object(player, 'send_sms_command') as enable:
            with self.assertRaises(RuntimeError):
                player.resume_scheduler('driver')
            enable.assert_not_called()

    def test_timer_resume_already_enabled_never_unlocks_or_sends_commands(self):
        state=dict(SAFE,playerMode=1,playerState=1,dowserClosed=False)
        with patch.object(player,'fresh_main_status',return_value=state), \
             patch.object(player,'unlock_controls_if_needed') as prepare, \
             patch.object(player,'send_sms_command') as send:
            self.assertEqual(player.resume_scheduler('driver'),state)
            prepare.assert_not_called();send.assert_not_called()

    def test_timer_resume_rechecks_mode_after_preparation(self):
        state=dict(SAFE,playerMode=1,lampOn=True,dowserClosed=False)
        with patch.object(player,'fresh_main_status',side_effect=[SAFE, state]), \
             patch.object(player,'unlock_controls_if_needed'), \
             patch.object(player,'send_sms_command') as send:
            self.assertEqual(player.resume_scheduler('driver'),state)
            send.assert_not_called()

    def test_stop_sequence_and_confirmation(self):
        state = dict(playerMode=1, playerState=1, lampOn=True, dowserClosed=False)
        commands = []
        def send(driver, method, *args):
            commands.append((method, args))
            field = {'changeMode': 'playerMode', 'stop': 'playerState',
                     'setDowser': 'dowserClosed', 'setLamp': 'lampOn'}[method]
            state[field] = 4 if method == 'stop' else args[0]
        def wait(driver, predicate, description, **kwargs):
            self.assertTrue(predicate(state))
            return dict(state)
        with patch.object(player, 'prepare_control', side_effect=lambda d: dict(state)), \
             patch.object(player, 'main_status', side_effect=lambda d: dict(state)), \
             patch.object(player, 'send_sms_command', side_effect=send), \
             patch.object(player, 'wait_for_status', side_effect=wait):
            player.stop_and_disable_schedule('driver')
        self.assertEqual(commands, [('changeMode', (0,)), ('stop', ()),
                                    ('setDowser', (True,)), ('setLamp', (False,))])


class TimerTests(unittest.TestCase):
    def setUp(self):
        self.folder = tempfile.TemporaryDirectory()
        self.addCleanup(self.folder.cleanup)
        self.saved_state = dict(api.state)
        self.saved_timer = dict(api.timer_state)
        self.old_event = api.timer_cancel
        journal_patch = patch.object(api, 'action_journal', return_value=Mock())
        journal_patch.start()
        self.addCleanup(journal_patch.stop)
        self.addCleanup(self.restore)
        api.state.update(job_id='job', action='stop-and-resume-later', status='running')
        api.timer_state.update(status='preparing', resume_at=None)
        api.timer_cancel = threading.Event()
        for name, value in [('TIMER_PATH', Path(self.folder.name) / 'timer.json'),
                            ('STATUS_PATH', Path(self.folder.name) / 'status.json'),
                            ('API_TOKEN', 'test')]:
            patcher = patch.object(api, name, value)
            patcher.start()
            self.addCleanup(patcher.stop)

    def restore(self):
        api.state.clear()
        api.state.update(self.saved_state)
        api.timer_state.clear()
        api.timer_state.update(self.saved_timer)
        api.timer_cancel = self.old_event
        api.process = None

    def test_shutdown_failure_never_enables(self):
        process = Mock(stdout=io.StringIO())
        process.wait.return_value = 1
        with patch.object(api.subprocess, 'Popen', return_value=process) as popen:
            api.run_automation('job', ['stop'], api.timer_cancel)
        self.assertEqual(popen.call_count, 1)
        self.assertEqual(api.timer_state['status'], 'failed')

    def test_timer_enables_only_after_success_and_delay(self):
        process = Mock()
        process.stdout = []
        process.wait.return_value = 0
        event = Mock()
        event.is_set.return_value = False
        event.wait.return_value = False
        def spawn(*args, **kwargs):
            process.stdout = io.StringIO()
            return process
        with patch.object(api.subprocess, 'Popen', side_effect=spawn) as popen:
            api.run_automation('job', ['stop'], event)
        event.wait.assert_called_once_with(900)
        self.assertEqual(popen.call_count, 2)
        self.assertEqual(popen.call_args.args[0][-1], 'resume-scheduler')
        self.assertEqual(api.timer_state['status'], 'completed')

    def test_cancellation_prevents_resume(self):
        process = Mock(stdout=io.StringIO())
        process.wait.return_value = 0
        api.timer_cancel.set()
        with patch.object(api.subprocess, 'Popen', return_value=process) as popen:
            api.run_automation('job', ['stop'], api.timer_cancel)
        self.assertEqual(popen.call_count, 1)
        self.assertEqual(api.state['status'], 'cancelled')

    def test_new_job_cancels_waiting_timer(self):
        api.state['status'] = 'waiting'
        api.timer_state['status'] = 'waiting'
        event = api.timer_cancel
        with patch.object(api.threading, 'Thread'):
            api.start_job('lamp-and-dowser-off', ['lamp'])
        self.assertTrue(event.is_set())
        self.assertEqual(api.timer_state['status'], 'cancelled')
        self.assertEqual(api.state['action'], 'lamp-and-dowser-off')

    def test_old_cancelled_worker_cannot_overwrite_new_job(self):
        process = Mock(stdout=io.StringIO())
        process.wait.return_value = 0
        event = Mock()
        event.is_set.side_effect = [False, True]
        def replacement(seconds):
            api.state.update(job_id='new', action='lamp-and-dowser-off', status='running')
            return True
        event.wait.side_effect = replacement
        with patch.object(api.subprocess, 'Popen', return_value=process) as popen:
            api.run_automation('job', ['stop'], event)
        self.assertEqual(popen.call_count, 1)
        self.assertEqual(api.state['job_id'], 'new')
        self.assertEqual(api.state['status'], 'running')

    def test_overdue_timer_never_enables(self):
        process = Mock(stdout=io.StringIO())
        process.wait.return_value = 0
        event = Mock()
        event.is_set.return_value = False
        def late_wake(seconds):
            api.timer_state['resume_at'] = (
                datetime.now().astimezone() - timedelta(minutes=2)).isoformat()
            return False
        event.wait.side_effect = late_wake
        with patch.object(api.subprocess, 'Popen', return_value=process) as popen:
            api.run_automation('job', ['stop'], event)
        self.assertEqual(popen.call_count, 1)
        self.assertEqual(api.timer_state['status'], 'expired')

    def test_restart_does_not_resume_persisted_timer(self):
        api.TIMER_PATH.write_text(json.dumps({'status': 'waiting', 'resume_at': 'past'}))
        with patch.object(api.subprocess, 'Popen') as popen:
            api.recover_timer()
        popen.assert_not_called()
        self.assertEqual(api.timer_state['status'], 'interrupted')

    def test_api_authentication_and_action_dispatch(self):
        client = TestClient(api.app)
        with patch.object(api, 'start_job', return_value={'status': 'started'}) as start:
            for endpoint in ('lamp-and-dowser-off', 'stop-and-resume-later'):
                self.assertEqual(client.post('/player/' + endpoint).status_code, 401)
                self.assertEqual(client.post('/player/' + endpoint,
                    headers={'X-API-Key': 'test'}).status_code, 202)
            self.assertEqual(start.call_count, 2)
        self.assertEqual(client.post('/player/cancel-resume').status_code, 401)

    def test_cancel_endpoint_records_cancellation(self):
        api.timer_state['status'] = 'waiting'
        client = TestClient(api.app)
        response = client.post('/player/cancel-resume', headers={'X-API-Key': 'test'})
        self.assertEqual(response.json()['status'], 'cancelled')
        self.assertTrue(api.timer_cancel.is_set())
        self.assertEqual(json.loads(api.TIMER_PATH.read_text(encoding='utf-8'))['status'], 'cancelled')

    def test_menu_exposes_requested_actions(self):
        data = [row[0].callback_data for row in bot.main_keyboard().inline_keyboard]
        self.assertIn('lamp_off_menu', data)
        self.assertIn('resume_later_menu', data)
        self.assertIn('cancel_resume_menu', data)
        self.assertEqual(len(bot.MENU_ACTIONS), 5)


if __name__ == '__main__':
    unittest.main()
