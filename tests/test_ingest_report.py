from contextlib import contextmanager
from copy import deepcopy
from email import policy
from email.parser import BytesParser
from pathlib import Path
import tempfile
import json
import unittest
from unittest.mock import Mock, patch
from selenium.common.exceptions import ElementNotInteractableException
from fastapi.testclient import TestClient
import barco.api.server as api

from barco.ingest.browser import (COUNTERS, IngestBusy, IngestInspector, IngestUnavailable,
                          disk_values_ready, open_ingest, reconcile_single_busy_job,
                          require_idle, resolve_job_states, validate_snapshot)
import barco.ingest.report as report
from barco.mail.agent import Agent, Store, ensure_space
from test_mail_agent import email, torrent
from barco.mail.content import torrent_metadata


def snapshot(state=None):
    value = {'counts': dict.fromkeys(COUNTERS, 0), 'loading': False,
             'state_names': dict(enumerate(COUNTERS)), 'jobs': []}
    if state:
        value['counts'][state] = 1
        value['jobs'].append(dict(job_id='job', state=state, item_id='id', title='Film'))
    return value


class QueueTests(unittest.TestCase):
    def test_observed_running_to_completed_without_attribute_redraw(self):
        frames = json.loads((Path(__file__).parent / 'fixtures' / 'ingest_visual_states.json').read_text(encoding='utf-8'))
        for frame in frames:
            with self.subTest(phase=frame['phase']):
                value = snapshot(frame['count_state'])
                value['counters_verified'] = True
                value['jobs'][0].update(state=frame['row_state'],
                    completed_marker_visible=frame['completed_marker_visible'],
                    running_progress_visible=frame['running_progress_visible'])
                driver = Mock()
                driver.execute_script.return_value = value
                result = IngestInspector(driver).snapshot()
                self.assertEqual(result['jobs'][0]['state'], frame['expected'])
                self.assertEqual(result['jobs'][0]['reported_state'], frame['row_state'])
                if frame['expected'] == 'running':
                    with self.assertRaises(IngestBusy): require_idle(result)
                else:
                    require_idle(result)

    def test_hidden_completion_template_does_not_override_running(self):
        value = snapshot('running')
        value['jobs'][0].update(completed_marker_visible=False, running_progress_visible=False)
        self.assertEqual(resolve_job_states(value)['jobs'][0]['state'], 'running')

    def test_conflicting_visible_markers_fail_closed(self):
        value = snapshot('running')
        value['jobs'][0].update(completed_marker_visible=True, running_progress_visible=True)
        with self.assertRaises(IngestUnavailable):
            validate_snapshot(reconcile_single_busy_job(resolve_job_states(value)))

    def test_busy_counter_still_blocks_even_when_completion_marker_appears_early(self):
        value = snapshot('running')
        value['counters_verified'] = True
        value['jobs'][0].update(completed_marker_visible=True, running_progress_visible=False)
        fixed = validate_snapshot(reconcile_single_busy_job(resolve_job_states(value)))
        with self.assertRaises(IngestBusy): require_idle(fixed)

    def test_single_running_counter_can_correct_stale_pending_row(self):
        value = snapshot('running')
        value['counters_verified'] = True
        value['jobs'][0]['state'] = 'pending'
        driver = Mock()
        driver.execute_script.return_value = value
        result = IngestInspector(driver).snapshot()
        self.assertEqual(result['jobs'][0]['state'], 'running')
        self.assertEqual(result['jobs'][0]['reported_state'], 'pending')
        with self.assertRaises(IngestBusy): require_idle(result)
        self.assertEqual(value['jobs'][0]['state'], 'pending')

    def test_counter_reconciliation_never_turns_busy_into_idle(self):
        value = snapshot('completed')
        value['counters_verified'] = True
        value['jobs'][0]['state'] = 'running'
        with self.assertRaises(IngestUnavailable):
            validate_snapshot(reconcile_single_busy_job(value))

    def test_ambiguous_or_unverified_row_states_are_not_inferred(self):
        value = snapshot('running')
        value.update(counters_verified=False)
        value['jobs'][0]['state'] = 'pending'
        with self.assertRaises(IngestUnavailable): validate_snapshot(reconcile_single_busy_job(value))
        value['counters_verified'] = True
        value['counts']['completed'] = 1
        value['jobs'].append(dict(job_id='other', item_id='other', state='pending'))
        with self.assertRaises(IngestUnavailable): validate_snapshot(reconcile_single_busy_job(value))

    def test_projector_reserve_config_default_and_validation(self):
        config = dict(cinema='Test', qbit_url='http://127.0.0.1:8081',
                      qbit_username_env='USER', qbit_password_env='PASS', films_dir='D:/')
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / 'config.json'
            path.write_text(json.dumps(config))
            self.assertEqual(report.load_config(path)['projector_reserve_gib'], 100)
            for value in (0, 25, 100):
                path.write_text(json.dumps(dict(config, projector_reserve_gib=value)))
                self.assertEqual(report.load_config(path)['projector_reserve_gib'], value)
            for value in (-1, True, None, '25', 25.5):
                path.write_text(json.dumps(dict(config, projector_reserve_gib=value)))
                with self.subTest(value=value), self.assertRaises(ValueError):
                    report.load_config(path)

    def test_batch_worker_interval_defaults_to_two_hours_and_validates(self):
        config = dict(cinema='Test', qbit_url='http://127.0.0.1:8081',
                      qbit_username_env='USER', qbit_password_env='PASS', films_dir='D:/')
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / 'config.json'
            path.write_text(json.dumps(config))
            self.assertEqual(report.load_config(path)['batch_import_interval_seconds'], 7200)
            for value in (0, -1, True, 7200.5, '7200', 86401):
                path.write_text(json.dumps(dict(config, batch_import_interval_seconds=value)))
                with self.subTest(value=value), self.assertRaises(ValueError): report.load_config(path)

    def test_projector_reserve_is_independent_of_download_reserve(self):
        observation = {'content': {'items': ['other'], 'complete': True}, 'free_text': '265.23 GB'}
        statuses = []
        for reserve in (25, 100):
            value = {'packages': [{'compositions': [{'cpl_id': 'abc'}], 'local_bytes': 202 * 2**30}]}
            report.annotate_content_space(value, observation, reserve_gib=reserve)
            self.assertEqual(value['projector_space']['reserve_bytes'], reserve * 2**30)
            statuses.append(value['projector_space']['status'])
        self.assertEqual(statuses, ['sufficient_estimate', 'insufficient_estimate'])

    def test_dashboard_disk_placeholders_are_not_measurements(self):
        self.assertFalse(disk_values_ready('0 GB', '0 GB'))
        self.assertFalse(disk_values_ready('265 GB', ''))
        self.assertTrue(disk_values_ready('265.23 GB', '1654.70 GB'))
        self.assertTrue(disk_values_ready('0 GB', '2000 GB'))

    def test_content_matching_and_space_are_report_only(self):
        value = {'packages': [{'compositions': [{'cpl_id': 'urn:uuid:ABC'}],
                               'local_bytes': 100, 'status': 'ready_for_scan'}]}
        report.annotate_content_space(value, {'content': {'items': ['abc'], 'complete': True},
                                              'free_text': '500 GB'})
        self.assertEqual(value['packages'][0]['status'], 'already_in_content')
        self.assertEqual(value['projector_space']['required_bytes_upper_bound'], 0)
        self.assertEqual(value['projector_space']['status'], 'sufficient_estimate')

    def test_filtered_content_never_proves_absence_or_space_sufficiency(self):
        value = {'packages': [{'compositions': [{'cpl_id': 'abc'}], 'local_bytes': 100}]}
        report.annotate_content_space(value, {'content': {'items': ['other'], 'complete': False},
                                              'free_text': '500 GB'})
        self.assertIsNone(value['packages'][0]['compositions'][0]['present_in_content'])
        self.assertEqual(value['projector_space']['status'], 'unknown')

    def test_insufficient_or_unknown_projector_capacity(self):
        for text, expected in [('1 GB', 'insufficient_estimate'), ('?', 'unknown')]:
            value = {'packages': [{'compositions': [{'cpl_id': 'abc'}], 'local_bytes': 100}]}
            report.annotate_content_space(value, {'content': {'items': ['other'], 'complete': True},
                                                  'free_text': text})
            self.assertEqual(value['projector_space']['status'], expected)
            self.assertFalse(value['packages'][0]['compositions'][0]['present_in_content'])

    def test_non_interactable_navigation_uses_restricted_dom_click(self):
        driver, link = Mock(), Mock()
        link.click.side_effect = ElementNotInteractableException()
        driver.execute_script.return_value = True
        IngestInspector(driver).click_queue_navigation(link)
        script, target = driver.execute_script.call_args.args
        self.assertIs(target, link)
        self.assertIn("link.tagName !== 'A'", script)
        self.assertIn("href === '#tabs-ingestview'", script)
        self.assertIn('return false', script)

    def test_dom_navigation_rejection_fails_closed(self):
        driver, link = Mock(), Mock()
        link.click.side_effect = ElementNotInteractableException()
        driver.execute_script.return_value = False
        with self.assertRaises(IngestUnavailable):
            IngestInspector(driver).click_queue_navigation(link)

    def test_dashboard_redirect_recovered_by_ingest_navigation_only(self):
        driver = Mock()
        link, container = Mock(), Mock()
        driver.find_elements.side_effect = [[], [], [link], [container], [container]]
        inspector = IngestInspector(driver)
        value = snapshot('completed')

        def poll(callback):
            self.assertFalse(callback(driver))
            self.assertFalse(callback(driver))
            return callback(driver)

        with patch('barco.ingest.browser.WebDriverWait') as wait, \
             patch.object(inspector, 'snapshot', return_value=value), \
             patch('barco.ingest.browser.time.monotonic', side_effect=[10, 13]):
            wait.return_value.until.side_effect = poll
            self.assertEqual(inspector.wait_ready(), value)
        link.click.assert_called_once()
        self.assertIn("a[href$='#sms/ingest']", [call.args[1] for call in driver.find_elements.call_args_list])
        driver.find_element.assert_not_called()

    def test_snapshot_reports_missing_counter_without_dumping_dom(self):
        driver = Mock()
        driver.execute_script.return_value = {
            'inspection_error': 'missing_counter_state', 'counter': 'running',
            'private_url': 'secret'}
        with self.assertRaises(IngestUnavailable) as caught:
            IngestInspector(driver).snapshot()
        self.assertIn('missing_counter_state: running', str(caught.exception))
        self.assertNotIn('secret', str(caught.exception))

    def test_wait_ready_selects_jobs_tab_when_storage_is_restored(self):
        driver = Mock()
        container = Mock()
        tab = Mock()
        driver.find_elements.side_effect = [[], [tab], [container], [container]]
        inspector = IngestInspector(driver)
        value = snapshot('completed')

        def poll(callback):
            self.assertFalse(callback(driver))
            self.assertFalse(callback(driver))
            return callback(driver)

        with patch('barco.ingest.browser.WebDriverWait') as wait, \
             patch.object(inspector, 'snapshot', return_value=value), \
             patch('barco.ingest.browser.time.monotonic', side_effect=[10, 13]):
            wait.return_value.until.side_effect = poll
            self.assertEqual(inspector.wait_ready(), value)
        tab.click.assert_called_once()
        driver.refresh.assert_not_called()

    def test_empty_ui_not_used_as_idle_permit(self):
        with self.assertRaises(IngestUnavailable): require_idle(snapshot())

    def test_ui_confirmed_empty_queue_is_idle(self):
        value = snapshot()
        value.update(empty_confirmed=True, counters_verified=True)
        self.assertIs(require_idle(value), value)
        value['counters_verified'] = False
        with self.assertRaises(IngestUnavailable): require_idle(value)

    def test_explicit_empty_state_must_stabilize_before_ready(self):
        driver = Mock()
        driver.find_elements.return_value = [Mock()]
        value = snapshot()
        value.update(empty_confirmed=True, counters_verified=True)
        inspector = IngestInspector(driver)
        def poll(callback):
            self.assertFalse(callback(driver))
            return callback(driver)
        with patch.object(inspector, 'snapshot', return_value=value), \
             patch('barco.ingest.browser.WebDriverWait') as wait, \
             patch('barco.ingest.browser.time.monotonic', side_effect=[10, 13]):
            wait.return_value.until.side_effect = poll
            self.assertEqual(inspector.wait_ready(), value)

    def test_zero_counters_without_empty_message_never_become_ready(self):
        driver = Mock()
        driver.find_elements.return_value = [Mock()]
        inspector = IngestInspector(driver)
        value = snapshot()
        value.update(empty_confirmed=False, counters_verified=True)
        def poll(callback):
            for _ in range(3): self.assertFalse(callback(driver))
            raise TimeoutError()
        with patch.object(inspector, 'snapshot', return_value=value), \
             patch('barco.ingest.browser.WebDriverWait') as wait, patch('barco.ingest.browser.capture_error'):
            wait.return_value.until.side_effect = poll
            with self.assertRaisesRegex(IngestUnavailable, 'явное сообщение Barco'):
                inspector.wait_ready()
        driver.refresh.assert_not_called()

    def test_empty_confirmation_never_overrides_busy_or_loading(self):
        value = snapshot('running')
        value['empty_confirmed'] = True
        with self.assertRaises(IngestBusy): require_idle(value)
        value = snapshot()
        value.update(empty_confirmed=True, loading=True)
        with self.assertRaises(IngestUnavailable): require_idle(value)

    def test_completed_history_allowed(self):
        require_idle(snapshot('completed'))

    def test_all_unfinished_states_block_downloads(self):
        for state in ('pending', 'running', 'blocked'):
            with self.subTest(state=state), self.assertRaises(IngestBusy):
                require_idle(snapshot(state))

    def test_incomplete_or_filtered_queue_fails_closed(self):
        malformed = [None, {}, dict(snapshot(), loading=True)]
        missing_rows = snapshot('running'); missing_rows['jobs'] = []
        unknown_job = snapshot('running'); unknown_job['jobs'][0]['state'] = 'mystery'
        malformed += [missing_rows, unknown_job]
        for value in malformed:
            with self.subTest(value=value), self.assertRaises(IngestUnavailable):
                require_idle(value)

    def test_inspector_never_sends_control_commands(self):
        driver = Mock()
        driver.execute_script.return_value = snapshot('running')
        inspector = IngestInspector(driver)
        with self.assertRaises(IngestBusy): inspector.require_idle()
        driver.execute_async_script.assert_not_called()
        driver.find_element.assert_not_called()
        driver.get.assert_not_called()

    def test_idle_cached_screen_is_refreshed_before_permission(self):
        driver = Mock()
        driver.execute_script.return_value = snapshot('completed')
        inspector = IngestInspector(driver)
        with patch.object(inspector, 'wait_ready', return_value=snapshot('running')):
            with self.assertRaises(IngestBusy): inspector.require_idle()
        driver.refresh.assert_called_once()
        driver.execute_async_script.assert_not_called()

    def test_browser_closed_after_failed_setup(self):
        driver = Mock()
        with patch('barco.ingest.browser.build_driver', return_value=driver) as build, \
             patch('barco.ingest.browser.login'), \
             patch('barco.ingest.browser.capture_error') as capture, \
             patch.object(IngestInspector, 'wait_ready', side_effect=IngestUnavailable('unavailable')):
            with self.assertRaises(IngestUnavailable):
                with open_ingest({'browser_headless': False}): pass
        build.assert_called_once_with(headless=False)
        driver.set_page_load_timeout.assert_called_once_with(60)
        capture.assert_called_once_with(driver)
        driver.quit.assert_called_once()

    def test_queue_timeout_waits_sixty_seconds_and_captures_error(self):
        inspector = IngestInspector(Mock())
        with patch('barco.ingest.browser.WebDriverWait') as wait, \
             patch('barco.ingest.browser.capture_error') as capture:
            wait.return_value.until.side_effect = TimeoutError()
            with self.assertRaises(IngestUnavailable):
                inspector.wait_ready()
        wait.assert_called_once_with(inspector.driver, 60, poll_frequency=0.5)
        capture.assert_called_once_with(inspector.driver)

    def test_body_error_is_not_mislabeled_as_connection_error(self):
        driver = Mock()
        with patch('barco.ingest.browser.build_driver', return_value=driver), \
             patch('barco.ingest.browser.login'), patch.object(IngestInspector, 'wait_ready'):
            with self.assertRaisesRegex(ValueError, 'disk error'):
                with open_ingest({}): raise ValueError('disk error')
        driver.quit.assert_called_once()


class PackageTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        self.package = self.root / 'Actual_DCP_Folder'
        self.package.mkdir()
        (self.package / 'ASSETMAP').write_text('''<AssetMap><Id>urn:uuid:assetmap</Id>
<AssetList><Asset><ChunkList><Chunk><Path>PKL.xml</Path></Chunk>
<Chunk><Path>film.mxf</Path></Chunk></ChunkList></Asset></AssetList></AssetMap>''')
        (self.package / 'PKL.xml').write_text('<PackingList><Id>urn:uuid:pkl</Id></PackingList>')
        (self.package / 'CPL.xml').write_text('<CompositionPlaylist><Id>urn:uuid:cpl</Id></CompositionPlaylist>')
        (self.package / 'film.mxf').write_bytes(b'demo')
        self.files = [dict(name=str(path.relative_to(self.root)), size=path.stat().st_size,
                           progress=1, priority=1) for path in self.package.iterdir()]
        self.torrent = dict(hash='hash', name='Torrent display name is not the package name',
                            save_path=str(self.root), progress=1, amount_left=0,
                            completion_on=1, state='stalledUP')
        self.qbit = Mock()
        self.qbit.files.return_value = self.files
        self.qbit.all.return_value = [self.torrent]

    def build(self, queue=None):
        return report.build_report(self.qbit, self.root, queue or snapshot('completed'), 'Test')

    def test_actual_folder_and_metadata_not_torrent_name(self):
        result = self.build()
        self.assertEqual(result['packages'][0]['folder'], 'Actual_DCP_Folder')
        self.assertEqual(result['packages'][0]['status'], 'ready_for_scan')
        self.assertFalse(result['storage_scanned'])
        self.assertFalse(result['content_verified'])
        self.qbit.add.assert_not_called()
        self.qbit.delete.assert_not_called()

    def test_busy_ingest_keeps_local_candidate_waiting(self):
        result = self.build(snapshot('running'))
        self.assertFalse(result['download_allowed'])
        self.assertFalse(result['ready_for_scan'])
        self.assertEqual(result['packages'][0]['status'], 'waiting')

    def test_unknown_queue_blocks(self):
        result = report.build_report(self.qbit, self.root, None, 'Test')
        self.assertFalse(result['download_allowed'])
        self.assertEqual(result['packages'][0]['status'], 'waiting')

    def test_missing_key_is_warning_not_transfer_blocker(self):
        result = report.build_report(self.qbit, self.root, snapshot('completed'), 'Test',
                                     storage_observations={'urn:uuid:cpl': 'Missing key'})
        package = result['packages'][0]
        self.assertEqual(package['status'], 'visible_in_storage_needs_content_and_space_check')
        self.assertTrue(result['download_allowed'])
        self.assertFalse(package['key_required_for_import'])
        self.assertEqual(package['compositions'][0]['key']['status'], 'missing')
        self.assertIs(package['playback_ready'], False)
        self.assertIn('это не блокирует импорт', report.report_text(result))
        self.qbit.add.assert_not_called()
        self.qbit.delete.assert_not_called()

    def test_missing_key_never_overrides_busy_queue(self):
        result = report.build_report(self.qbit, self.root, snapshot('running'), 'Test',
                                     storage_observations={'urn:uuid:cpl': 'Missing key'})
        self.assertEqual(result['packages'][0]['status'], 'waiting')
        self.assertFalse(result['download_allowed'])
        self.assertFalse(result['ready_for_scan'])

    def test_missing_key_never_overrides_missing_file(self):
        (self.package / 'film.mxf').unlink()
        result = report.build_report(self.qbit, self.root, snapshot('completed'), 'Test',
                                     storage_observations={'urn:uuid:cpl': 'Missing key'})
        self.assertEqual(result['packages'], [])
        self.assertTrue(result['rejected'])

    def test_missing_key_never_overrides_active_downloads(self):
        self.qbit.all.return_value = [self.torrent, dict(self.torrent, hash='other',
            state='downloading', progress=.5, amount_left=100)]
        result = report.build_report(self.qbit, self.root, snapshot('completed'), 'Test',
                                     storage_observations={'urn:uuid:cpl': 'Missing key'})
        self.assertEqual(result['packages'][0]['status'], 'waiting')
        self.assertFalse(result['ready_for_scan'])

    def test_unobserved_key_is_unknown_not_missing(self):
        result = self.build()
        package = result['packages'][0]
        self.assertEqual(package['compositions'][0]['key']['status'], 'not_checked')
        self.assertIsNone(package['playback_ready'])
        self.assertIn('KDM не проверен', report.report_text(result))

    def test_key_annotation_requires_exact_cpl_id(self):
        result = report.build_report(self.qbit, self.root, snapshot('completed'), 'Test',
                                     storage_observations={'another-composition': 'Missing key'})
        self.assertEqual(result['packages'][0]['compositions'][0]['key']['status'], 'not_checked')

    def test_missing_asset_is_not_classified_as_a_key_problem(self):
        result = report.build_report(self.qbit, self.root, snapshot('completed'), 'Test',
                                     storage_observations={'urn:uuid:cpl': 'Missing asset'})
        key = result['packages'][0]['compositions'][0]['key']
        self.assertEqual(key['status'], 'not_checked')
        self.assertIn('OV/VF', key['warnings'][0])
        self.assertFalse(result['content_verified'])

    def test_not_encrypted_does_not_claim_full_playback_readiness(self):
        result = report.build_report(self.qbit, self.root, snapshot('completed'), 'Test',
                                     storage_observations={'urn:uuid:cpl': 'Not encrypted'})
        package = result['packages'][0]
        self.assertEqual(package['compositions'][0]['key']['status'], 'not_required')
        self.assertIsNone(package['playback_ready'])

    def test_unfinished_paused_or_checking_torrent_blocks_candidates(self):
        for state in ('pausedDL', 'checkingUP', 'moving', 'checkingResumeData', 'unexpected'):
            extra = dict(self.torrent, hash='other', state=state)
            self.qbit.all.return_value = [self.torrent, extra]
            self.assertFalse(self.build()['ready_for_scan'])

    def test_missing_and_deselected_files_not_ready(self):
        self.files[0]['priority'] = 0
        self.assertFalse(self.build()['packages'])
        self.files[0]['priority'] = 1
        (self.package / 'film.mxf').unlink()
        self.assertFalse(self.build()['packages'])

    def test_path_escape_rejected(self):
        self.qbit.files.return_value = [dict(name='../secret', progress=1, priority=1, size=1)]
        self.assertFalse(self.build()['packages'])

    def test_assetmap_external_or_missing_reference_rejected(self):
        path = self.package / 'ASSETMAP'
        original = path.read_text(encoding='utf-8')
        path.write_text(original.replace('film.mxf', '../other.mxf'))
        for item in self.files:
            if item['name'].endswith('ASSETMAP'): item['size'] = path.stat().st_size
        self.assertFalse(self.build()['packages'])

    def test_queue_matches_are_ids_not_fuzzy_titles(self):
        queue = snapshot('running')
        queue['jobs'][0]['item_id'] = 'cpl'
        result = self.build(queue)
        self.assertEqual(result['packages'][0]['status'], 'already_in_ingest')
        self.assertEqual(result['packages'][0]['queue_matches'][0]['job_id'], 'job')

    def test_completed_history_does_not_claim_content_verified(self):
        queue = snapshot('completed')
        queue['jobs'][0]['item_id'] = 'cpl'
        result = self.build(queue)
        self.assertFalse(result['content_verified'])
        self.assertEqual(result['packages'][0]['status'], 'ready_for_scan')

    def test_notification_changes_and_recovery_not_repeated_every_cycle(self):
        first = self.build()
        second = self.build(snapshot('running'))
        fake = Mock()
        with patch.object(report, 'ARTIFACTS', self.root), patch.object(report, 'Store', return_value=fake):
            report.notify_report(first)
            report.notify_report(first)
            report.notify_report(second)
            report.notify_report(first)
        self.assertEqual(fake.event.call_count, 3)
        self.assertEqual(len({call.args[0] for call in fake.event.call_args_list}), 3)

    def test_cached_api_requires_auth_and_does_not_run_browser(self):
        destination = self.root / 'automation_artifacts' / 'ingest_report'
        destination.mkdir(parents=True)
        (destination / 'report.json').write_text(json.dumps(self.build()))
        with patch.object(api, 'BASE_DIR', self.root), patch.object(api, 'API_TOKEN', 'test'), \
             patch.object(report, 'open_ingest') as browser:
            client = TestClient(api.app)
            self.assertEqual(client.get('/ingest/report').status_code, 401)
            result = client.get('/ingest/report', headers={'X-API-Key': 'test'})
            self.assertEqual(result.status_code, 200)
            self.assertIn('ready_for_scan', result.json()['text'])
            self.assertIn('created_at', result.json())
            browser.assert_not_called()

    def test_cached_api_no_report_returns_404(self):
        with patch.object(api, 'BASE_DIR', self.root), patch.object(api, 'API_TOKEN', 'test'):
            self.assertEqual(TestClient(api.app).get('/ingest/report',
                headers={'X-API-Key': 'test'}).status_code, 404)


class DownloadGuardTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        self.store = Store(self.root / 'mail.sqlite3')
        self.addCleanup(self.store.close)
        self.config = dict(cinema='Test', films_dir=str(self.root), reserve_gib=100)
        self.qbit = Mock()
        self.qbit.all.return_value = []
        self.part = next(part for part in BytesParser(policy=policy.default).parsebytes(
            email(('film.torrent', torrent()))).walk() if part.get_filename())

    def test_busy_or_unavailable_ingest_prevents_add_and_cleanup(self):
        for error in (IngestBusy('busy'), IngestUnavailable('unknown')):
            guard = Mock()
            guard.require_idle.side_effect = error
            @contextmanager
            def opened(config): yield guard
            with patch('barco.mail.agent.open_ingest', opened), \
                 patch('barco.mail.agent.ARTIFACTS', self.root / 'artifacts'), \
                 patch('barco.mail.agent.ensure_space') as space:
                with self.assertRaises(IngestUnavailable):
                    Agent(self.config, self.store, apply=True, qbit=self.qbit).process_attachment(
                        self.part, 'film.torrent', '.torrent')
                space.assert_not_called()
                self.qbit.add.assert_not_called()
                self.qbit.delete.assert_not_called()
                self.assertEqual(self.store.db.execute('SELECT count(*) FROM processed').fetchone()[0], 0)

    def test_import_started_during_space_check_prevents_add(self):
        guard = Mock()
        guard.require_idle.side_effect = [snapshot(), IngestBusy('started')]
        @contextmanager
        def opened(config): yield guard
        with patch('barco.mail.agent.open_ingest', opened), \
             patch('barco.mail.agent.ARTIFACTS', self.root / 'artifacts'), \
             patch('barco.mail.agent.ensure_space', return_value=True):
            with self.assertRaises(IngestBusy):
                Agent(self.config, self.store, apply=True, qbit=self.qbit).process_attachment(
                    self.part, 'film.torrent', '.torrent')
        self.qbit.add.assert_not_called()

    def test_idle_guard_allows_existing_mail_agent_addition(self):
        guard = Mock()
        guard.require_idle.return_value = snapshot('completed')
        @contextmanager
        def opened(config): yield guard
        infohash = torrent_metadata(torrent())['infohash']
        self.qbit.all.side_effect = [[], [{'hash': infohash}]]
        with patch('barco.mail.agent.open_ingest', opened), \
             patch('barco.mail.agent.ARTIFACTS', self.root / 'artifacts'), \
             patch('barco.mail.agent.ensure_space', return_value=True):
            Agent(self.config, self.store, apply=True, qbit=self.qbit).process_attachment(
                self.part, 'film.torrent', '.torrent')
        self.assertEqual(guard.require_idle.call_count, 2)
        self.qbit.add.assert_called_once()
        self.qbit.delete.assert_not_called()

    def test_guard_rechecked_immediately_before_deletion(self):
        candidate = dict(hash='old', name='old', added_on=1)
        self.qbit.all.return_value = [candidate]
        guard = Mock(side_effect=IngestBusy('busy'))
        with patch('barco.mail.agent.cleanup_candidates', return_value=[candidate]), \
             patch('barco.mail.agent.required_space', return_value=100), \
             patch('barco.mail.agent.shutil.disk_usage', return_value=Mock(free=0, total=1000)):
            with self.assertRaises(IngestBusy):
                ensure_space(self.qbit, self.root, 1, 1, True, self.store, 'test', mutation_guard=guard)
        self.qbit.delete.assert_not_called()


if __name__ == '__main__': unittest.main()
