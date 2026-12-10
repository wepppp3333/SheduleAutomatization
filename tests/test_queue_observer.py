from pathlib import Path
import shutil
import subprocess
import unittest


class QueueObserverTests(unittest.TestCase):
    @unittest.skipUnless(shutil.which('node'), 'Node.js required only for offline JS observer tests')
    def test_passive_observer_response_validation(self):
        result = subprocess.run(
            [shutil.which('node'), str(Path(__file__).with_name('queue_observer.test.js'))],
            capture_output=True, text=True, timeout=15)
        self.assertEqual(result.returncode, 0, result.stderr)


if __name__ == '__main__':
    unittest.main()
