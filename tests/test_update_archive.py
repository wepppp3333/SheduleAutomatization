import importlib.util
import json
from pathlib import Path
import tempfile
import unittest
import zipfile

from barco.installer.package import digest, verify

spec = importlib.util.spec_from_file_location('windows_builder', Path(__file__).resolve().parents[1] / 'packaging/windows/build.py')
builder = importlib.util.module_from_spec(spec)
spec.loader.exec_module(builder)


class UpdateArchiveTests(unittest.TestCase):
    def test_archive_has_manifest_and_no_workstation_files(self):
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            payload = root / 'payload'
            payload.mkdir()
            (root / '.env').write_text('private fixture')
            code = payload / 'fixture.txt'
            code.write_text('fixture')
            manifest = {'schema': 1, 'release_id': 'fixture-v1', 'files': {code.name: digest(code)}}
            (payload / 'manifest.json').write_text(json.dumps(manifest))
            result = builder.write_update_archive(payload, root, 'fixture-v1')
            archive = Path(result['archive'])
            self.assertEqual(result['sha256'], digest(archive))
            self.assertEqual(archive.with_suffix('.zip.sha256').read_text().split()[0], digest(archive))
            with zipfile.ZipFile(archive) as bundle:
                self.assertEqual(set(bundle.namelist()), {'manifest.json', code.name})
                bundle.extractall(root / 'verified')
            self.assertEqual(verify(root / 'verified'), manifest)
