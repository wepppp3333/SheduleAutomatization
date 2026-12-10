from contextlib import contextmanager
from datetime import datetime, timezone
from pathlib import Path
import tempfile
from types import SimpleNamespace
import unittest
from unittest.mock import Mock, patch

from barco.ingest.browser import IngestInspector, IngestBusy, IngestUnavailable, require_idle, validate_snapshot
import barco.ingest.report as report
from test_ingest_report import snapshot


class FastWait:
    def __init__(self, driver, *args, **kwargs): self.driver = driver
    def until(self, condition):
        for _ in range(8):
            value = condition(self.driver)
            if value: return value
        raise TimeoutError('No confirmed scan')


def storage(scanning=False, error=False, source='FTP NEW PC'):
    return dict(source=source, scanning=scanning, error=error, quick_scan=True,
                observed_at=datetime.now(timezone.utc).isoformat(),
                items=[dict(item_id='cpl', kind='cpl', title='Film', statuses=['Missing key'])])


class ScannerTests(unittest.TestCase):
    def run_scanner(self, frames, selected='FTP NEW PC', source='FTP NEW PC'):
        driver = Mock()
        inspector = IngestInspector(driver)
        chooser = SimpleNamespace(options=[SimpleNamespace(text=name) for name in ('FTP NEW PC', 'FTP PC')],
            first_selected_option=SimpleNamespace(text=selected), select_by_visible_text=Mock())
        with patch.object(inspector, 'require_idle', return_value=snapshot('completed')) as guard, \
             patch.object(inspector, 'wait_ready', return_value=snapshot('completed')), \
             patch.object(inspector, 'panel_locked', return_value=True), \
             patch.object(inspector, 'set_panel_locked') as locking, \
             patch.object(inspector, 'storage_snapshot', side_effect=frames), \
             patch('barco.ingest.browser.Select', return_value=chooser), \
             patch('barco.ingest.browser.WebDriverWait', FastWait), \
             patch('barco.ingest.browser.time.monotonic', side_effect=[0, 3]):
            result = inspector.scan_storage(source=source)
            self.assertEqual([call.args for call in locking.call_args_list], [(False,), (True,)])
        return result, driver, chooser, guard

    def test_confirmed_scan_only_uses_source_refresh_and_navigation(self):
        result, driver, chooser, guard = self.run_scanner([storage(True), storage(), storage()])
        self.assertEqual(result['source'], 'FTP NEW PC')
        self.assertEqual(guard.call_count, 2)
        chooser.select_by_visible_text.assert_not_called()
        targets = [call.args[1] for call in driver.find_element.call_args_list]
        self.assertEqual(targets, ["a[href='#tabs-storageview']", 'selectSourceIngest',
                                  'selectSourceIngest', 'refreshStorage', "a[href='#tabs-ingestview']"])
        driver.execute_async_script.assert_not_called()

    def test_select_by_label_does_not_double_start_scan(self):
        _, driver, chooser, _ = self.run_scanner([storage(True), storage(), storage()], selected='Select a source')
        chooser.select_by_visible_text.assert_called_once_with('FTP NEW PC')
        self.assertNotIn('refreshStorage', [call.args[1] for call in driver.find_element.call_args_list])

    def test_select_source_without_auto_scan_uses_refresh_once(self):
        _, driver, chooser, _ = self.run_scanner(
            [storage(), storage(True), storage(), storage()], selected='Select a source')
        chooser.select_by_visible_text.assert_called_once_with('FTP NEW PC')
        self.assertEqual([call.args[1] for call in driver.find_element.call_args_list].count('refreshStorage'), 1)

    def test_ftp_pc_is_selected_explicitly_even_when_new_pc_also_exists(self):
        result, _, chooser, _ = self.run_scanner(
            [storage(True, source='FTP PC'), storage(source='FTP PC'), storage(source='FTP PC')],
            selected='FTP NEW PC', source='FTP PC')
        chooser.select_by_visible_text.assert_called_once_with('FTP PC')
        self.assertEqual(result['source'], 'FTP PC')

    def test_all_locations_is_rejected_before_ui_action(self):
        driver = Mock()
        with self.assertRaises(IngestUnavailable):
            IngestInspector(driver).scan_storage('--- All locations ---')
        driver.find_element.assert_not_called()

    def test_busy_queue_prevents_scan_and_source_selection(self):
        driver = Mock()
        inspector = IngestInspector(driver)
        with patch.object(inspector, 'require_idle', side_effect=IngestBusy('busy')):
            with self.assertRaises(IngestBusy): inspector.scan_storage()
        driver.find_element.assert_not_called()

    def test_old_cached_list_without_scan_start_is_never_accepted(self):
        with self.assertRaises(IngestUnavailable): self.run_scanner([storage()] * 8)

    def test_scan_error_is_not_a_completed_scan(self):
        with self.assertRaises(IngestUnavailable): self.run_scanner([storage(True), storage(error=True)])

    def test_scan_failure_restores_original_panel_lock(self):
        inspector = IngestInspector(Mock())
        with patch.object(inspector, 'require_idle'), \
             patch.object(inspector, 'panel_locked', return_value=True), \
             patch.object(inspector, 'set_panel_locked') as locking, \
             patch('barco.ingest.browser.WebDriverWait', side_effect=RuntimeError('test error')):
            with self.assertRaises(IngestUnavailable): inspector.scan_storage()
        self.assertEqual([call.args for call in locking.call_args_list], [(False,), (True,)])

    def test_busy_queue_never_unlocks_panel(self):
        inspector = IngestInspector(Mock())
        with patch.object(inspector, 'require_idle', side_effect=IngestBusy('busy')), \
             patch.object(inspector, 'set_panel_locked') as locking:
            with self.assertRaises(IngestBusy): inspector.scan_storage()
        locking.assert_not_called()

    def test_already_locked_panel_is_not_toggled_again(self):
        inspector = IngestInspector(Mock())
        with patch.object(inspector, 'panel_locked', return_value=True):
            inspector.set_panel_locked(True)
        inspector.driver.find_element.assert_not_called()

    def test_wrong_source_is_rejected(self):
        with self.assertRaises(IngestUnavailable): self.run_scanner([storage(source='FTP PC')])

    def test_incomplete_counters_do_not_grant_idle_permission(self):
        value = snapshot('completed')
        value['counters_verified'] = False
        validate_snapshot(value)
        with self.assertRaises(IngestUnavailable): require_idle(value)
        value = snapshot('running')
        value['counters_verified'] = False
        with self.assertRaises(IngestBusy): require_idle(value)


class ReportScanTests(unittest.TestCase):
    def setUp(self):
        self.folder = tempfile.TemporaryDirectory()
        self.addCleanup(self.folder.cleanup)
        self.root = Path(self.folder.name)
        self.qbit = Mock()
        self.qbit.all.return_value = [dict(hash='torrent', name='Film', progress=1,
            amount_left=0, completion_on=1, state='stalledUP')]
        self.inspector = Mock()
        self.inspector.snapshot.return_value = snapshot('completed')
        self.inspector.scan_storage.return_value = storage()
        self.inspector.content_and_space.return_value = {
            'content': {'items': ['another-cpl'], 'complete': False}, 'free_text': '500 GB'}
        self.package = dict(folder='DCP', assetmap_id='asset', cpl_ids=['urn:uuid:cpl'], pkl_ids=['pkl'])
        self.config = dict(cinema='Test', films_dir=str(self.root), scan_storage=True,
                           storage_source_label='FTP NEW PC')

    def run_report(self, cache=None):
        @contextmanager
        def opened(config): yield self.inspector
        with patch.object(report, 'Qbit', return_value=self.qbit), \
             patch.object(report, 'open_ingest', opened), \
             patch.object(report, 'ARTIFACTS', self.root / 'artifacts'), \
             patch.object(report, 'local_packages', side_effect=lambda *args: [dict(self.package)]):
            return report.run_once(self.config, cache)

    def test_source_scan_matches_exact_cpl_and_allows_missing_key(self):
        result = self.run_report()
        self.inspector.scan_storage.assert_called_once_with(source='FTP NEW PC')
        self.assertTrue(result['storage_scanned'])
        self.assertTrue(result['storage_scan_performed'])
        self.assertEqual(result['packages'][0]['compositions'][0]['key']['status'], 'missing')
        self.assertEqual(result['packages'][0]['status'], 'visible_in_storage_needs_content_and_space_check')
        self.qbit.add.assert_not_called()
        self.qbit.delete.assert_not_called()

    def test_report_uses_projector_reserve_not_mail_disk_reserve(self):
        self.config.update(projector_reserve_gib=25, reserve_gib=100)
        result = self.run_report()
        self.assertEqual(result['projector_space']['reserve_bytes'], 25 * 2**30)
        self.qbit.add.assert_not_called()
        self.qbit.delete.assert_not_called()

    def test_running_ingest_or_active_torrent_skips_scan(self):
        self.inspector.snapshot.return_value = snapshot('running')
        self.assertFalse(self.run_report()['storage_scanned'])
        self.inspector.scan_storage.assert_not_called()
        self.inspector.snapshot.return_value = snapshot('completed')
        self.qbit.all.return_value[0]['state'] = 'downloading'
        self.assertFalse(self.run_report()['storage_scanned'])
        self.inspector.scan_storage.assert_not_called()

    def test_new_download_before_scan_is_detected_under_lock(self):
        done = self.qbit.all.return_value
        active = done + [dict(hash='new', progress=.1, amount_left=100, completion_on=0, state='downloading')]
        self.qbit.all.side_effect = [done, active, active]
        self.assertFalse(self.run_report()['storage_scanned'])
        self.inspector.scan_storage.assert_not_called()

    def test_cache_prevents_repeated_scanning(self):
        cache = {}
        self.assertTrue(self.run_report(cache)['storage_scan_performed'])
        self.assertFalse(self.run_report(cache)['storage_scan_performed'])
        self.inspector.scan_storage.assert_called_once()

    def test_new_package_invalidates_cache(self):
        cache = {}
        self.run_report(cache)
        self.package['assetmap_id'] = 'new-asset'
        self.run_report(cache)
        self.assertEqual(self.inspector.scan_storage.call_count, 2)

    def test_kdm_is_not_matched_as_a_film_composition(self):
        value = storage()
        value['items'][0]['kind'] = 'kdm'
        self.inspector.scan_storage.return_value = value
        result = self.run_report()
        self.assertEqual(result['packages'][0]['status'], 'not_fully_visible_in_storage')
        self.assertEqual(result['packages'][0]['compositions'][0]['key']['status'], 'not_checked')

    def test_missing_asset_and_missing_key_remain_separate(self):
        value = storage()
        value['items'][0]['statuses'].append('Missing asset')
        self.inspector.scan_storage.return_value = value
        result = self.run_report()
        self.assertEqual(result['packages'][0]['status'], 'visible_in_storage_needs_content_and_space_check')
        self.assertTrue(result['packages'][0]['compositions'][0]['key']['warnings'])
        self.assertEqual(result['packages'][0]['compositions'][0]['key']['status'], 'missing')

    def test_scan_failure_discards_old_positive_result(self):
        self.inspector.scan_storage.side_effect = IngestUnavailable('scan timeout')
        result = self.run_report()
        self.assertFalse(result['storage_scanned'])
        self.assertEqual(result['storage_reason'], 'scan timeout')

    def test_new_scan_timestamp_alone_does_not_spam_notifications(self):
        first = self.run_report()
        second = dict(first, storage=dict(first['storage'], observed_at='new timestamp'), storage_scan_performed=False)
        fake = Mock()
        with patch.object(report, 'ARTIFACTS', self.root), patch.object(report, 'Store', return_value=fake):
            report.notify_report(first)
            report.notify_report(second)
        fake.event.assert_called_once()


if __name__ == '__main__': unittest.main()
