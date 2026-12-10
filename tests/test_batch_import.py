from contextlib import contextmanager
from copy import deepcopy
from pathlib import Path
import tempfile
import unittest
from unittest.mock import Mock, patch
from uuid import UUID

import barco.ingest.batch as batch
from barco.ingest.single import Journal, journal_key
from barco.ingest.browser import IngestInspector, IngestUnavailable, require_batch_queue
from test_ingest_report import snapshot


def cpl(index): return str(UUID(int=index))


def package(index, folder):
    return dict(folder=folder, torrent_hash='torrent', assetmap_id='asset' + str(index),
        cpl_ids=[cpl(index)], pkl_ids=['pkl' + str(index)], local_bytes=10,
        compositions=[dict(cpl_id=cpl(index), present_in_content=False, visible_in_storage=True)])


def empty_queue():
    return dict(snapshot(), counters_verified=True, empty_confirmed=True)


class BatchTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.root = Path(self.tmp.name)
        self.journal_path = self.root / 'journal.json'
        self.config = dict(cinema='Test', films_dir=str(self.root), import_enabled=True,
                           projector_url='https://projector.test', storage_source_label='FTP PC')
        self.packages = [package(1, 'Beta_Wtlr_FTR_S_VF-2'), package(2, 'Alpha_FTR_S_VF'),
                         package(3, 'Beta_FTR_S_OV'), package(4, 'Alpha_FTR_S_OV')]
        self.report = dict(mode='report-only', cinema='Test', ready_for_scan=True,
            content_verified=True, ingest=empty_queue(), packages=self.packages,
            projector_space=dict(free_bytes_lower_bound=1000, reserve_bytes=100))
        self.storage = dict(items=[dict(kind='cpl', item_id=cpl(index), statuses=['Missing asset', 'Missing key'])
                                   for index in range(1, 5)])
        self.qbit = Mock()
        self.qbit.all.return_value = [dict(hash='torrent', progress=1, amount_left=0,
                                          completion_on=1, state='stalledUP')]
        self.inspector = Mock()
        self.inspector.wait_ready.return_value = empty_queue()
        self.inspector.scan_storage.return_value = self.storage
        self.inspector.content_and_space.return_value = dict(content=dict(items=[], complete=True), free_text='500 GB')
        def submit(source, target, guard, **kwargs):
            guard()
            return dict(job_id='job-' + target, item_id=target, state='pending')
        self.inspector.submit_cached_cpl.side_effect = submit

    def run_batch(self, apply=False, status_only=False):
        @contextmanager
        def opened(config): yield self.inspector
        with patch.object(batch, 'ARTIFACTS', self.root / 'report'), \
             patch.object(batch, 'Qbit', return_value=self.qbit), \
             patch.object(batch, 'open_ingest', opened), \
             patch.object(batch, 'build_report', side_effect=lambda *a: deepcopy(self.report)), \
             patch.object(batch, 'annotate_content_space'), \
             patch.object(batch, 'local_packages', return_value=self.packages):
            return batch.run_batch(self.config, apply=apply, status_only=status_only,
                                   journal_path=self.journal_path)

    def test_one_scan_for_all_items_grouped_by_film_ov_before_vf(self):
        result = self.run_batch(apply=True)
        self.assertEqual(result['state'], 'submitted')
        order = [call.args[1] for call in self.inspector.submit_cached_cpl.call_args_list]
        self.assertEqual(order, [cpl(4), cpl(2), cpl(3), cpl(1)])
        self.inspector.scan_storage.assert_called_once_with(source='FTP PC', leave_open=True)
        self.inspector.submit_cpl.assert_not_called()
        self.assertEqual(len(result['jobs']), 4)
        self.assertTrue(all(entry['state'] == 'accepted' for entry in result['jobs']))
        allowed = [call.kwargs['own_ids'] for call in self.inspector.submit_cached_cpl.call_args_list]
        self.assertEqual([len(ids) for ids in allowed], [0, 1, 2, 3])
        self.qbit.add.assert_not_called()
        self.qbit.delete.assert_not_called()

    def test_plan_never_submits_or_creates_journal(self):
        self.config['import_enabled'] = False
        self.assertEqual(self.run_batch()['state'], 'planned')
        self.inspector.submit_cached_cpl.assert_not_called()
        self.assertFalse(self.journal_path.exists())

    def test_nine_packages_three_films_keep_each_film_together(self):
        self.packages[:] = [package(index, f'{film}{variant}_FTR_S_{kind}')
            for index, (film, variant, kind) in enumerate([
                ('Third', '_Wtlr', 'VF-2'), ('First', '', 'VF'), ('Second', '', 'OV'),
                ('First', '', 'OV'), ('Third', '', 'OV'), ('Second', '_Wtlr', 'VF-2'),
                ('Third', '', 'VF'), ('First', '_Wtlr', 'VF-2'), ('Second', '', 'VF')], 1)]
        self.storage['items'] = [dict(kind='cpl', item_id=cpl(index), statuses=[]) for index in range(1, 10)]
        result = self.run_batch(apply=True)
        self.assertEqual([item['film'] for item in result['packages']], ['First'] * 3 + ['Second'] * 3 + ['Third'] * 3)
        self.assertEqual(self.inspector.submit_cached_cpl.call_count, 9)
        self.inspector.scan_storage.assert_called_once()

    def test_unverified_local_package_blocks_whole_batch(self):
        self.report['rejected'] = [dict(name='Film', reason='file missing')]
        with self.assertRaises(IngestUnavailable): self.run_batch(apply=True)
        self.inspector.submit_cached_cpl.assert_not_called()

    def test_live_batch_disabled_still_allows_plan(self):
        self.config['import_enabled'] = False
        with self.assertRaises(IngestUnavailable): self.run_batch(apply=True)
        self.inspector.scan_storage.assert_not_called()
        self.inspector.submit_cached_cpl.assert_not_called()

    def test_all_intents_exist_before_first_click(self):
        original = self.inspector.submit_cached_cpl.side_effect
        def verify(*args, **kwargs):
            entries = Journal(self.journal_path).entries
            self.assertEqual(len(entries), 4)
            return original(*args, **kwargs)
        self.inspector.submit_cached_cpl.side_effect = verify
        self.assertEqual(self.run_batch(apply=True)['state'], 'submitted')

    def test_whole_batch_capacity_checked_before_any_click(self):
        self.report['projector_space']['free_bytes_lower_bound'] = 139
        with self.assertRaises(IngestUnavailable): self.run_batch(apply=True)
        self.inspector.submit_cached_cpl.assert_not_called()
        self.assertFalse(self.journal_path.exists())

    def test_preexisting_running_queue_skips_scan_and_submission(self):
        self.inspector.wait_ready.return_value = snapshot('running')
        self.assertEqual(self.run_batch(apply=True)['state'], 'blocked')
        self.inspector.scan_storage.assert_not_called()
        self.inspector.submit_cached_cpl.assert_not_called()

    def test_incomplete_torrent_prevents_scan(self):
        self.qbit.all.return_value[0]['state'] = 'downloading'
        with self.assertRaises(IngestUnavailable): self.run_batch(apply=True)
        self.inspector.scan_storage.assert_not_called()

    def test_repeat_only_checks_existing_active_jobs(self):
        first = self.run_batch(apply=True)
        value = empty_queue()
        value['counts']['running'] = 4
        value['jobs'] = [dict(job_id=entry['job_id'], item_id=entry['cpl_id'], state='running')
                         for entry in first['jobs']]
        self.inspector.wait_ready.return_value = value
        self.inspector.scan_storage.reset_mock()
        self.inspector.submit_cached_cpl.reset_mock()
        self.assertEqual(self.run_batch(apply=True)['state'], 'statuses_only')
        self.inspector.scan_storage.assert_not_called()
        self.inspector.submit_cached_cpl.assert_not_called()

    def test_uncertain_second_click_stops_remaining_items_and_never_retries(self):
        def submit(source, target, guard, **kwargs):
            guard()
            if target == cpl(2): raise TimeoutError()
            return dict(job_id='job-' + target, state='pending')
        self.inspector.submit_cached_cpl.side_effect = submit
        result = self.run_batch(apply=True)
        self.assertEqual(result['state'], 'interrupted')
        states = [entry['state'] for entry in result['jobs']]
        self.assertEqual(states, ['accepted', 'submitting', 'planned', 'planned'])
        self.inspector.submit_cached_cpl.reset_mock()
        self.assertEqual(self.run_batch(apply=True)['state'], 'statuses_only')
        self.inspector.submit_cached_cpl.assert_not_called()

    def test_missing_storage_item_blocks_entire_batch(self):
        self.storage['items'].pop()
        with self.assertRaises(IngestUnavailable): self.run_batch(apply=True)
        self.inspector.submit_cached_cpl.assert_not_called()

    def test_existing_content_and_journal_are_excluded(self):
        self.packages[0]['compositions'][0]['present_in_content'] = True
        journal = Journal(self.journal_path)
        journal.record(journal_key(self.config, cpl(2)), 'completed', cpl_id=cpl(2))
        selected, size = batch.make_plan(self.report, journal, self.config, self.storage)
        self.assertEqual([item['cpl_id'] for item in selected], [cpl(4), cpl(3)])
        self.assertEqual(size, 20)

    def test_explicit_groups_override_title_heuristics_only_for_order(self):
        self.config['import_film_groups'] = {cpl(1): 'First', cpl(2): 'First'}
        self.packages[0]['folder'] = 'Unknown_FTR_S_OV'
        result = self.run_batch()
        groups = [item['film'] for item in result['packages']]
        self.assertEqual(groups, sorted(groups, key=str.casefold))
        self.assertEqual(groups.count('First'), 2)

    def test_status_mode_never_scans_or_submits(self):
        self.run_batch(apply=True)
        self.qbit.all.reset_mock()
        self.inspector.scan_storage.reset_mock()
        self.inspector.submit_cached_cpl.reset_mock()
        self.assertEqual(self.run_batch(status_only=True)['state'], 'status_checked')
        self.inspector.scan_storage.assert_not_called()
        self.inspector.submit_cached_cpl.assert_not_called()
        self.qbit.all.assert_not_called()

    def test_completed_batch_allows_planning_only_new_targets(self):
        first = self.run_batch(apply=True)
        value = empty_queue()
        value['counts']['completed'] = 4
        value['jobs'] = [dict(job_id=entry['job_id'], item_id=entry['cpl_id'], state='completed')
                         for entry in first['jobs']]
        self.inspector.wait_ready.return_value = value
        self.inspector.content_and_space.return_value['content'] = dict(
            items=[entry['cpl_id'] for entry in first['jobs']], complete=True)
        self.report['ingest'] = value
        self.packages.append(package(5, 'NewFilm_FTR_OV'))
        self.storage['items'].append(dict(kind='cpl', item_id=cpl(5), statuses=[]))
        self.inspector.submit_cached_cpl.reset_mock()
        result = self.run_batch()
        self.assertEqual([item['cpl_id'] for item in result['packages']], [cpl(5)])
        self.inspector.submit_cached_cpl.assert_not_called()


class BatchQueueTests(unittest.TestCase):
    def test_own_running_and_pending_jobs_are_allowed(self):
        value = snapshot('running')
        value['jobs'][0]['job_id'] = 'own'
        require_batch_queue(value, set(), {'own'})

    def test_foreign_job_or_disappeared_own_job_blocks(self):
        value = snapshot('running')
        with self.assertRaises(IngestUnavailable): require_batch_queue(value, set(), set())
        with self.assertRaises(IngestUnavailable): require_batch_queue(empty_queue(), set(), {'lost'})

    def test_own_failed_job_stops_batch(self):
        value = snapshot('failed')
        with self.assertRaises(IngestUnavailable): require_batch_queue(value, set(), {'job'})

    def test_old_history_cannot_become_a_foreign_active_job(self):
        value = snapshot('running')
        with self.assertRaises(IngestUnavailable): require_batch_queue(value, {'job'}, set())

    def test_unconfirmed_empty_queue_never_allows_first_click(self):
        with self.assertRaises(IngestUnavailable): require_batch_queue(snapshot(), set(), set())

    def test_cached_submit_never_scans_or_refreshes(self):
        driver, row, button = Mock(), Mock(), Mock()
        inspector = IngestInspector(driver)
        driver.find_elements.return_value = [row]
        row.get_attribute.side_effect = lambda name: {'id': 'cplRow0', 'data-itemid': cpl(1)}[name]
        row.find_elements.return_value = [button]
        button.get_attribute.return_value = 'btnIngest'
        with patch.object(inspector, 'wait_ready', return_value=empty_queue()), \
             patch.object(inspector, 'storage_snapshot', return_value=dict(source='FTP PC', scanning=False, error=False)), \
             patch.object(inspector, 'panel_locked', return_value=False), \
             patch.object(inspector, 'scan_storage') as scan, \
             patch.object(inspector, 'wait_for_job', return_value=dict(job_id='new')), \
             patch('barco.ingest.browser.WebDriverWait') as wait:
            wait.return_value.until.side_effect = lambda callback: callback(driver)
            inspector.submit_cached_cpl('FTP PC', cpl(1), Mock(), set(), set())
        button.click.assert_called_once()
        scan.assert_not_called()
        driver.refresh.assert_not_called()

    def test_queue_change_during_file_validation_prevents_click(self):
        for state, own_ids in [('running', set()), ('failed', {'job'})]:
            with self.subTest(state=state):
                driver, row, button = Mock(), Mock(), Mock()
                inspector = IngestInspector(driver)
                driver.find_elements.return_value = [row]
                row.get_attribute.side_effect = lambda name: {'id': 'cplRow0', 'data-itemid': cpl(1)}[name]
                row.find_elements.return_value = [button]
                button.get_attribute.return_value = 'btnIngest'
                initial = snapshot('running') if own_ids else empty_queue()
                final = snapshot(state)
                guard = Mock()
                with patch.object(inspector, 'wait_ready', side_effect=[initial, final]), \
                     patch.object(inspector, 'storage_snapshot', return_value=dict(source='FTP PC', scanning=False, error=False)), \
                     patch.object(inspector, 'panel_locked', return_value=False), \
                     patch('barco.ingest.browser.capture_error'), patch('barco.ingest.browser.WebDriverWait') as wait:
                    wait.return_value.until.side_effect = lambda callback: callback(driver)
                    with self.assertRaises(IngestUnavailable):
                        inspector.submit_cached_cpl('FTP PC', cpl(1), guard, set(), own_ids)
                guard.assert_called_once()
                button.click.assert_not_called()


class WorkerTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.root = Path(self.tmp.name)
        self.config = dict(cinema='Test', import_enabled=True, batch_import_interval_seconds=7200)

    def test_live_worker_first_run_then_two_hour_period_without_overlap(self):
        with patch.object(batch, 'load_config', return_value=self.config), \
             patch.object(batch, 'run_batch', return_value=dict(state='submitted', cinema='Test')) as run, \
             patch.object(batch, 'save_result'), patch('barco.ingest.batch.time.monotonic', side_effect=[100, 102]), \
             patch('barco.ingest.batch.time.sleep', side_effect=KeyboardInterrupt) as sleep:
            with self.assertRaises(KeyboardInterrupt):
                batch.run_worker('config.json', apply=True, watch=True)
        run.assert_called_once_with(self.config, apply=True, status_only=False)
        sleep.assert_called_once_with(7198)

    def test_config_is_reloaded_between_cycles_and_live_flag_not_inferred(self):
        disabled = dict(self.config, import_enabled=False)
        with patch.object(batch, 'load_config', side_effect=[self.config, disabled]) as load, \
             patch.object(batch, 'run_batch', return_value=dict(state='statuses_only', cinema='Test')) as run, \
             patch.object(batch, 'save_result'), patch('barco.ingest.batch.time.monotonic', side_effect=[0, 1, 7200, 7201]), \
             patch('barco.ingest.batch.time.sleep', side_effect=[None, KeyboardInterrupt]):
            with self.assertRaises(KeyboardInterrupt): batch.run_worker('config.json', watch=True)
        self.assertEqual(load.call_count, 2)
        self.assertEqual(run.call_args.kwargs, dict(apply=False, status_only=False))
        self.assertFalse(run.call_args.args[0]['import_enabled'])

    def test_transient_error_waits_until_next_period(self):
        with patch.object(batch, 'load_config', return_value=self.config), \
             patch.object(batch, 'run_batch', side_effect=IngestUnavailable('Offline')) as run, \
             patch.object(batch, 'save_result') as save, \
             patch('barco.ingest.batch.time.monotonic', side_effect=[0, 2]), \
             patch('barco.ingest.batch.time.sleep', side_effect=KeyboardInterrupt) as sleep:
            with self.assertRaises(KeyboardInterrupt): batch.run_worker('config.json', apply=True, watch=True)
        run.assert_called_once()
        self.assertEqual(save.call_args.args[0]['state'], 'error')
        sleep.assert_called_once_with(7198)

    def test_notifications_ignore_timestamps_but_include_status_changes(self):
        result = dict(state='statuses_only', cinema='Test', mode='apply', jobs=[
            dict(cpl_id=cpl(1), job_id='job', state='pending', updated_at='first')])
        with patch.object(batch, 'ARTIFACTS', self.root), patch.object(batch, 'Store') as store:
            batch.notify_result(result)
            result['jobs'][0]['updated_at'] = 'later'
            batch.notify_result(result)
            self.assertEqual(store.return_value.event.call_count, 1)
            result['jobs'][0]['state'] = 'running'
            batch.notify_result(result)
            self.assertEqual(store.return_value.event.call_count, 2)

    def test_notify_failure_does_not_repeat_submitted_import(self):
        with patch.object(batch, 'load_config', return_value=self.config), \
             patch.object(batch, 'run_batch', return_value=dict(state='submitted', cinema='Test')) as run, \
             patch.object(batch, 'save_result'), patch.object(batch, 'notify_result', side_effect=RuntimeError()):
            self.assertEqual(batch.run_worker('config.json', apply=True, notify=True), 0)
        run.assert_called_once()


if __name__ == '__main__':
    unittest.main()
