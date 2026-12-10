from contextlib import contextmanager
from copy import deepcopy
from pathlib import Path
import tempfile
import unittest
from unittest.mock import Mock, patch

import barco.ingest.single as importer
from barco.ingest.browser import IngestInspector, IngestUnavailable
from test_ingest_report import snapshot

CPL = '65a4e484-085c-4c36-b54a-f50269743b8b'


def candidate():
    return dict(mode='report-only', ready_for_scan=True, ingest=snapshot('completed'),
        storage_scanned=True, content_verified=True,
        projector_space=dict(free_bytes_lower_bound=1000, reserve_bytes=100),
        packages=[dict(torrent_hash='hash', assetmap_id='asset', cpl_ids=['urn:uuid:' + CPL],
            pkl_ids=['pkl'], local_bytes=500, compositions=[dict(cpl_id='urn:uuid:' + CPL,
                present_in_content=False, visible_in_storage=True,
                key=dict(status='missing', warnings=['Missing asset']))])])


class CandidateTests(unittest.TestCase):
    def test_cli_without_apply_never_calls_live_import(self):
        with tempfile.TemporaryDirectory() as directory, \
             patch.object(importer, 'ARTIFACTS', Path(directory)), \
             patch('sys.argv', ['barco.ingest.single.py', '--cpl-id', CPL]), \
             patch.object(importer, 'load_config', return_value={'import_enabled': True}), \
             patch.object(importer, 'run_once', return_value=candidate()), \
             patch.object(importer, 'import_one') as live:
            self.assertEqual(importer.main(), 0)
            live.assert_not_called()

    def test_missing_asset_and_key_do_not_block(self):
        self.assertEqual(importer.choose_candidate(candidate(), CPL)['torrent_hash'], 'hash')

    def test_existing_content_is_skipped(self):
        value = candidate()
        value['packages'][0]['compositions'][0]['present_in_content'] = True
        self.assertIsNone(importer.choose_candidate(value, CPL))

    def test_unknown_busy_filtered_or_insufficient_fails_closed(self):
        variants = []
        for field in ('ready_for_scan', 'content_verified', 'storage_scanned'):
            value = candidate(); value[field] = False; variants.append(value)
        value = candidate(); value['ingest'] = snapshot('running'); variants.append(value)
        value = candidate(); value['projector_space']['free_bytes_lower_bound'] = 599; variants.append(value)
        value = candidate(); value['projector_space']['free_bytes_lower_bound'] = None; variants.append(value)
        value = candidate(); value['packages'] *= 2; variants.append(value)
        value = candidate(); value['packages'][0]['compositions'][0]['visible_in_storage'] = False; variants.append(value)
        for value in variants:
            with self.subTest(value=value), self.assertRaises(IngestUnavailable):
                importer.choose_candidate(value, CPL)


class SubmissionTests(unittest.TestCase):
    def test_wait_for_job_retries_counter_race_and_missing_row(self):
        driver = Mock()
        inspector = IngestInspector(driver)
        job = dict(job_id='new', item_id=CPL, state='running')
        frames = [IngestUnavailable('Счётчики и задачи Ingest не совпадают'),
                  dict(jobs=[]), dict(jobs=[job])]
        def poll(callback):
            self.assertFalse(callback(driver))
            self.assertFalse(callback(driver))
            return callback(driver)
        with patch.object(inspector, 'snapshot', side_effect=frames), \
             patch('barco.ingest.browser.WebDriverWait') as wait:
            wait.return_value.until.side_effect = poll
            self.assertEqual(inspector.wait_for_job(CPL, excluded_ids={'old'}), job)
        driver.find_element.assert_not_called()
        driver.execute_script.assert_not_called()

    def test_wait_for_job_does_not_accept_old_or_other_cpl(self):
        driver = Mock()
        inspector = IngestInspector(driver)
        def poll(callback):
            self.assertFalse(callback(driver))
            raise TimeoutError()
        with patch.object(inspector, 'snapshot', return_value=dict(jobs=[
                 dict(job_id='old', item_id=CPL, state='completed'),
                 dict(job_id='new', item_id='other', state='running')])), \
             patch('barco.ingest.browser.capture_error'), patch('barco.ingest.browser.WebDriverWait') as wait:
            wait.return_value.until.side_effect = poll
            with self.assertRaises(IngestUnavailable):
                inspector.wait_for_job(CPL, excluded_ids={'old'})
        driver.find_element.assert_not_called()

    def test_persistent_mismatch_times_out_without_mutation(self):
        driver = Mock()
        inspector = IngestInspector(driver)
        def poll(callback):
            for _ in range(3): self.assertFalse(callback(driver))
            raise TimeoutError()
        with patch.object(inspector, 'snapshot', side_effect=IngestUnavailable('counter mismatch')), \
             patch('barco.ingest.browser.capture_error'), patch('barco.ingest.browser.WebDriverWait') as wait:
            wait.return_value.until.side_effect = poll
            with self.assertRaisesRegex(IngestUnavailable, 'повторный импорт запрещён'):
                inspector.wait_for_job(CPL, job_id='new')
        driver.find_element.assert_not_called()

    def test_ambiguous_jobs_fail_closed(self):
        driver = Mock()
        inspector = IngestInspector(driver)
        with patch.object(inspector, 'snapshot', return_value=dict(jobs=[
                 dict(job_id='a', item_id=CPL), dict(job_id='b', item_id=CPL)])), \
             patch('barco.ingest.browser.WebDriverWait') as wait:
            wait.return_value.until.side_effect = lambda callback: callback(driver)
            with self.assertRaises(IngestUnavailable): inspector.wait_for_job(CPL)

    def setup_driver(self):
        driver, row, button = Mock(), Mock(), Mock()
        driver.find_elements.return_value = [row]
        row.get_attribute.side_effect = lambda name: {'id': 'cplRow0', 'data-itemid': CPL}[name]
        row.find_elements.return_value = [button]
        button.get_attribute.return_value = 'btn btn-success btnIngest'
        return driver, button

    def submit(self, driver, guard):
        inspector = IngestInspector(driver)
        job = dict(job_id='new', item_id=CPL, state='pending')
        scan = dict(source='FTP PC', scanning=False, error=False,
                    items=[dict(kind='cpl', item_id=CPL)])
        def wait(callback): return callback(driver)
        with patch.object(inspector, 'scan_storage', return_value=scan), \
             patch.object(inspector, 'wait_ready'), \
             patch.object(inspector, 'panel_locked', return_value=True), \
             patch.object(inspector, 'set_panel_locked') as locking, \
             patch.object(inspector, 'storage_snapshot', return_value=scan), \
             patch.object(inspector, 'snapshot', side_effect=[snapshot('completed'), dict(jobs=[job])]), \
             patch('barco.ingest.browser.capture_error'), patch('barco.ingest.browser.WebDriverWait') as waiter:
            waiter.return_value.until.side_effect = wait
            try:
                return inspector.submit_cpl('FTP PC', CPL, guard)
            finally:
                self.assertEqual(locking.call_args_list[-1].args, (True,))

    def test_exact_row_one_native_click_after_guard(self):
        driver, button = self.setup_driver()
        guard = Mock()
        button.click.side_effect = lambda: guard.assert_called_once()
        self.assertEqual(self.submit(driver, guard)['job_id'], 'new')
        button.click.assert_called_once()
        driver.execute_script.assert_not_called()

    def test_guard_failure_prevents_import(self):
        driver, button = self.setup_driver()
        with self.assertRaises(IngestUnavailable):
            self.submit(driver, Mock(side_effect=IngestUnavailable('blocked')))
        button.click.assert_not_called()

    def test_uncertain_click_never_retried(self):
        driver, button = self.setup_driver()
        button.click.side_effect = TimeoutError()
        with self.assertRaises(TimeoutError): self.submit(driver, Mock())
        button.click.assert_called_once()

    def test_disabled_button_never_clicked(self):
        driver, button = self.setup_driver()
        button.get_attribute.return_value = 'btnIngest disabled'
        guard = Mock()
        with self.assertRaises(IngestUnavailable): self.submit(driver, guard)
        guard.assert_not_called()
        button.click.assert_not_called()


class ImportTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.root = Path(self.tmp.name)
        self.config = dict(import_enabled=True, films_dir=str(self.root), cinema='Test',
                           storage_source_label='FTP PC', projector_url='https://example.test')
        self.qbit = Mock()
        self.qbit.all.return_value = [dict(hash='hash', progress=1, amount_left=0,
            completion_on=1, state='stalledUP')]
        self.inspector = Mock()
        self.inspector.require_idle.return_value = snapshot('completed')
        self.inspector.scan_storage.return_value = {'items': []}
        self.inspector.content_and_space.return_value = {'content': {'items': [CPL]}}
        self.job = dict(job_id='new', item_id=CPL, state='completed')
        self.inspector.snapshot.return_value = dict(jobs=[self.job])
        self.inspector.wait_ready.return_value = dict(jobs=[self.job])
        self.inspector.wait_for_job.side_effect = lambda *a, **k: self.job
        self.inspector.submit_cpl.side_effect = lambda source, target, guard: (guard(), self.job)[1]

    def run_import(self, status=False):
        @contextmanager
        def opened(config): yield self.inspector
        with patch.object(importer, 'ARTIFACTS', self.root / 'report'), \
             patch.object(importer, 'Qbit', return_value=self.qbit), \
             patch.object(importer, 'open_ingest', opened), \
             patch.object(importer, 'build_report', side_effect=lambda *a: candidate()), \
             patch.object(importer, 'annotate_content_space'), \
             patch.object(importer, 'local_packages', return_value=[deepcopy(candidate()['packages'][0])]):
            action = importer.check_status if status else importer.import_one
            return action(self.config, CPL, self.root / 'journal.json')

    def test_disabled_gate_never_opens_browser(self):
        self.config['import_enabled'] = False
        with self.assertRaises(IngestUnavailable): self.run_import()
        self.inspector.submit_cpl.assert_not_called()

    def test_one_submission_records_acceptance_and_exits_without_waiting(self):
        result = self.run_import()
        self.assertEqual(result['state'], 'accepted')
        self.inspector.submit_cpl.assert_called_once()
        self.qbit.add.assert_not_called()
        self.qbit.delete.assert_not_called()
        self.inspector.wait_for_job.assert_not_called()

    def test_repeat_checks_completed_job_without_submitting_again(self):
        self.run_import()
        self.assertEqual(self.run_import()['state'], 'completed')
        self.inspector.submit_cpl.assert_called_once()

    def test_ambiguous_click_result_cannot_be_retried(self):
        def uncertain(source, target, guard):
            guard()
            raise TimeoutError()
        self.inspector.submit_cpl.side_effect = uncertain
        with self.assertRaises(TimeoutError): self.run_import()
        journal = importer.Journal(self.root / 'journal.json')
        self.assertEqual(next(iter(journal.entries.values()))['state'], 'submitting')
        self.inspector.wait_ready.return_value = dict(jobs=[])
        self.inspector.content_and_space.return_value = {'content': {'items': [], 'complete': True}}
        self.assertEqual(self.run_import()['state'], 'not_found')
        self.inspector.submit_cpl.assert_called_once()

    def test_active_torrents_prevent_submission(self):
        self.qbit.all.return_value[0]['state'] = 'downloading'
        with self.assertRaises(IngestUnavailable): self.run_import()
        self.inspector.submit_cpl.assert_not_called()

    def test_completed_job_requires_content_confirmation(self):
        self.inspector.content_and_space.return_value = {'content': {'items': []}}
        self.run_import()
        self.assertEqual(self.run_import()['state'], 'completed_unverified')
        entry = next(iter(importer.Journal(self.root / 'journal.json').entries.values()))
        self.assertEqual(entry['state'], 'completed_unverified')

    def test_failed_or_blocked_job_stops_without_retry(self):
        for state in ('failed', 'blocked', 'canceled'):
            with self.subTest(state=state):
                (self.root / 'journal.json').unlink(missing_ok=True)
                self.job['state'] = state
                self.run_import()
                self.assertEqual(self.run_import()['state'], state)
                entry = next(iter(importer.Journal(self.root / 'journal.json').entries.values()))
                self.assertEqual(entry['state'], state)

    def test_repeat_observes_running_job_even_when_new_import_disabled(self):
        self.run_import()
        self.config['import_enabled'] = False
        self.job['state'] = 'running'
        self.assertEqual(self.run_import()['state'], 'running')
        self.inspector.submit_cpl.assert_called_once()
        # Only the first invocation performs scans and local preflight.
        self.inspector.scan_storage.assert_called_once()

    def test_explicit_status_never_uses_qbit_scan_or_submission(self):
        self.run_import()
        self.config['import_enabled'] = False
        self.job['state'] = 'running'
        self.qbit.reset_mock()
        self.inspector.scan_storage.reset_mock()
        self.inspector.submit_cpl.reset_mock()
        result = self.run_import(status=True)
        self.assertEqual(result['state'], 'running')
        self.qbit.all.assert_not_called()
        self.inspector.scan_storage.assert_not_called()
        self.inspector.submit_cpl.assert_not_called()

    def test_unknown_queue_preserves_existing_journal(self):
        self.run_import()
        self.inspector.wait_ready.side_effect = IngestUnavailable('UI unavailable')
        with self.assertRaises(IngestUnavailable): self.run_import(status=True)
        entry = next(iter(importer.Journal(self.root / 'journal.json').entries.values()))
        self.assertEqual(entry['state'], 'accepted')
        self.inspector.submit_cpl.assert_called_once()

    def test_deleted_job_is_not_resubmitted(self):
        self.run_import()
        self.inspector.wait_ready.return_value = dict(jobs=[])
        self.inspector.content_and_space.return_value = {'content': {'items': [], 'complete': True}}
        self.assertEqual(self.run_import()['state'], 'not_found')
        self.assertEqual(self.run_import()['state'], 'not_found')
        self.inspector.submit_cpl.assert_called_once()

    def test_status_without_journal_entry_never_connects(self):
        with patch.object(importer, 'ARTIFACTS', self.root / 'report'), \
             patch.object(importer, 'open_ingest') as browser, patch.object(importer, 'Qbit') as qbit:
            result = importer.check_status(self.config, CPL, self.root / 'journal.json')
        self.assertEqual(result['state'], 'not_submitted')
        browser.assert_not_called()
        qbit.assert_not_called()


if __name__ == '__main__':
    unittest.main()
