import json
from pathlib import Path
import tempfile
import unittest
from unittest.mock import Mock, patch

from barco.guardian import update
from barco.installer.package import digest


class PilotUpdateTests(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.root = Path(folder.name)
        self.pointer = self.root / 'current.json'
        self.pointer.write_text('{"schema":1,"release_id":"old"}')
        release = self.root / 'releases/new'
        (release / 'runtime').mkdir(parents=True)
        executable = release / 'runtime/python.exe'
        executable.write_bytes(b'fixture only')
        manifest = release / 'manifest.json'
        manifest.write_text(json.dumps({'schema': 1, 'release_id': 'new',
                                        'files': {'runtime/python.exe': digest(executable)}}))
        self.expected = {'current': 'old', 'release': 'new', 'manifest_sha256': digest(manifest)}
        self.manager = Mock(root=self.root)
        self.manager.process.poll.return_value = 0
        self.manager.owned_alive.return_value = True
        self.manager.local.return_value.status_code = 200
        self.manager.local.return_value.json.side_effect = [
            {'status': 'draining'}, {'maintenance': True}, {'status': 'released'},
        ]

    def test_api_rejects_active_job_or_timer_before_process_stop(self):
        self.manager.local.return_value.status_code = 409
        with self.assertRaisesRegex(ValueError, 'fence_refused'):
            update.execute(self.manager, self.expected)
        self.manager.process.terminate.assert_not_called()
        self.manager.start_api.assert_not_called()

    def test_switch_only_after_ready(self):
        def ready(manager):
            self.assertEqual(json.loads(self.pointer.read_text())['release_id'], 'old')
            return True
        with patch.object(update, 'wait_ready', side_effect=ready):
            self.assertEqual(update.execute(self.manager, self.expected)['status'], 'updated')
        self.assertEqual(json.loads(self.pointer.read_text())['release_id'], 'new')
        self.manager.start_api.assert_called_once_with(manual=True, release='new', update_fenced=True)

    def test_rollback_without_changing_pointer(self):
        with patch.object(update, 'wait_ready', side_effect=[False, True]):
            self.assertEqual(update.execute(self.manager, self.expected)['status'], 'rolled_back')
        self.assertEqual(json.loads(self.pointer.read_text())['release_id'], 'old')
        self.manager.start_api.assert_called_with(manual=True, release='old', rollback=True)

    def test_tampered_manifest_is_rejected(self):
        self.expected['manifest_sha256'] = '0' * 64
        with self.assertRaisesRegex(ValueError, 'integrity'):
            update.execute(self.manager, self.expected)
        self.manager.local.assert_not_called()
