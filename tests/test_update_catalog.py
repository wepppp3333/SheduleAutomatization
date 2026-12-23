import hashlib
import json
from pathlib import Path
import tempfile
import unittest
from unittest.mock import patch
import zipfile

import httpx
from barco.guardian import catalog


class CatalogTests(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.root = Path(folder.name)
        (self.root / 'config').mkdir()
        (self.root / 'current.json').write_text('{"release_id":"old"}')
        self.spec = {'release': 'next', 'commit': 'a' * 40, 'archive_sha256': 'b' * 64,
                     'manifest_sha256': 'c' * 64}
        self.cfg = {'bind_host': '100.82.240.85', 'kozulka_update_pilot': True}

    def write_catalog(self, rows):
        (self.root / 'config/update_catalog.json').write_text(json.dumps({'schema': 1, 'releases': rows}))

    def test_only_approved_schema_and_host(self):
        self.write_catalog([self.spec])
        with patch.dict('os.environ', {'BARCO_PACKAGED': '1'}):
            self.assertEqual(catalog.entries(self.root, self.cfg), [{**self.spec, 'current': 'old'}])
            self.assertFalse(catalog.entries(self.root, dict(self.cfg, bind_host='100.1.1.1')))
            self.write_catalog([{**self.spec, 'url': 'https://unauthorized.invalid/'}])
            self.assertFalse(catalog.entries(self.root, self.cfg))

    def package(self, filename='fixture.txt'):
        archive = self.root / 'fixture.zip'
        data = b'fixture'
        manifest = json.dumps({'schema': 1, 'release_id': 'next',
                               'files': {filename: hashlib.sha256(data).hexdigest()}}).encode()
        with zipfile.ZipFile(archive, 'w') as bundle:
            bundle.writestr('manifest.json', manifest)
            bundle.writestr(filename, data)
        body = archive.read_bytes()
        expected = {**self.spec, 'archive_sha256': hashlib.sha256(body).hexdigest(),
                    'manifest_sha256': hashlib.sha256(manifest).hexdigest()}
        return body, expected

    def fake_download(self, body):
        original = httpx.Client
        def handler(request):
            self.assertEqual(str(request.url), catalog.BASE + self.spec['commit'] +
                             '/installers/windows/BarcoAutomationUpdate-Kozulka-Pilot.zip')
            return httpx.Response(200, content=body)
        return patch.object(catalog.httpx, 'Client', side_effect=lambda **kw:
                            original(transport=httpx.MockTransport(handler), **kw))

    def test_download_stages_without_activation(self):
        (self.root / 'bundle_install.json').write_text('{"schema":1}')
        body, expected = self.package()
        with self.fake_download(body):
            catalog.download_and_stage(self.root, expected)
        self.assertEqual((self.root / 'releases/next/fixture.txt').read_text(), 'fixture')
        self.assertEqual(json.loads((self.root / 'current.json').read_text())['release_id'], 'old')

    def test_bad_hash_or_archive_path_never_stages(self):
        for name, bad_hash in [('fixture.txt', True), ('../escape', False)]:
            body, expected = self.package(name)
            if bad_hash:
                expected['archive_sha256'] = '0' * 64
            with self.fake_download(body), self.assertRaises(ValueError):
                catalog.download_and_stage(self.root, expected)
        self.assertFalse((self.root / 'releases').exists())
