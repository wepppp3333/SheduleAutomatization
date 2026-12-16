import importlib.util
import json
import os
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
import zipfile

from barco.installer import package
from barco.paths import CODE_ROOT


class InstallerTests(unittest.TestCase):
    def setUp(self):
        self.temp=tempfile.TemporaryDirectory();self.addCleanup(self.temp.cleanup)
        self.base=Path(self.temp.name)
        self.payload=self.base/'payload';self.payload.mkdir()
        (self.payload/'app.py').write_text('pass\n')
        self.manifest={'schema':1,'release_id':'pilot-test-1','files':{'app.py':package.digest(self.payload/'app.py')}}
        self.write_manifest()

    def write_manifest(self):
        (self.payload/'manifest.json').write_text(json.dumps(self.manifest))

    def test_verified_stage_and_atomic_activation(self):
        root=self.base/'installation'
        self.assertEqual(package.stage(self.payload,root),self.manifest)
        self.assertFalse((root/'current.json').exists())
        package.activate(root,'pilot-test-1')
        self.assertEqual(json.loads((root/'current.json').read_text())['release_id'],'pilot-test-1')
        self.assertEqual(package.stage(self.payload,root),self.manifest)

    def test_update_preserves_all_workstation_state(self):
        root=self.base/'installation';package.stage(self.payload,root);package.activate(root,'pilot-test-1')
        state={'config/workstation.json':b'{"private":"keep"}',
               'automation_artifacts/import_journal.json':b'{"active":"keep"}',
               'automation_artifacts/transfer.lock':b'keep-lock', '.env':b'PRIVATE=keep'}
        for name,contents in state.items():
            target=root/name;target.parent.mkdir(exist_ok=True,parents=True);target.write_bytes(contents)
        self.manifest['release_id']='pilot-test-2';self.write_manifest()
        package.stage(self.payload,root);package.activate(root,'pilot-test-2')
        for name,contents in state.items():self.assertEqual((root/name).read_bytes(),contents)
        self.assertTrue((root/'releases/pilot-test-1/app.py').exists())
        self.assertEqual(len(list((root/'automation_artifacts/setup').glob('current.backup-*.json'))),1)

    def test_tampering_missing_files_and_extra_files_rejected(self):
        (self.payload/'app.py').write_text('tampered')
        with self.assertRaises(ValueError):package.verify(self.payload)
        (self.payload/'app.py').unlink()
        with self.assertRaises(ValueError):package.verify(self.payload)
        (self.payload/'app.py').write_text('pass\n');(self.payload/'secret.env').touch()
        with self.assertRaises(ValueError):package.verify(self.payload)

    def test_no_implicit_migration_or_path_traversal(self):
        root=self.base/'legacy';root.mkdir();(root/'existing-config').write_text('keep')
        with self.assertRaises(ValueError):package.stage(self.payload,root)
        self.assertEqual((root/'existing-config').read_text(),'keep')
        self.manifest['release_id']='../outside';self.write_manifest()
        with self.assertRaises(ValueError):package.verify(self.payload)
        with self.assertRaises(ValueError):package.activate(root,'../outside')
        for value in ('.','..','/absolute','C:\\outside'):
            with self.subTest(value=value), self.assertRaises(ValueError):package.activate(root,value)

    def test_reusing_release_id_for_changed_code_refused(self):
        root=self.base/'installation';package.stage(self.payload,root)
        (self.payload/'app.py').write_text('changed')
        self.manifest['files']['app.py']=package.digest(self.payload/'app.py');self.write_manifest()
        with self.assertRaises(ValueError):package.stage(self.payload,root)

    def test_packaged_data_root_does_not_change_code_root(self):
        env=dict(os.environ,BARCO_DATA_ROOT=str(self.base/'state'))
        result=subprocess.run([sys.executable,'-B','-c',
            'from barco.paths import CODE_ROOT,PROJECT_ROOT; print(CODE_ROOT);print(PROJECT_ROOT)'],
            cwd=CODE_ROOT,env=env,capture_output=True,text=True,check=True)
        self.assertEqual(result.stdout.splitlines(),[str(CODE_ROOT),str(self.base/'state')])

    def test_installer_has_no_automatic_hardware_or_scheduled_live_import(self):
        script=(CODE_ROOT/'packaging/windows/install.ps1').read_text()
        self.assertIn("/maintenance/drain-for-update",script)
        self.assertIn("-LogonType Interactive -RunLevel Limited",script)
        self.assertIn("$process.CreationDate",script)
        self.assertIn("api_recovery.json",script)
        self.assertIn("scheduler_timer.json",script)
        self.assertNotIn('/player/',script)
        self.assertNotIn('Stop Barco',script)
        self.assertNotIn('start_mail_agent',script)
        self.assertNotIn('start_barco_import',script)
        self.assertIn('configure_projector_proxy.ps1',script)
        self.assertIn('-B -m barco.installer.package',script)

    def test_scheduler_uses_workstation_url_not_fixed_cinema(self):
        text=(CODE_ROOT/'barco/scheduler/automation.py').read_text()
        self.assertIn("driver.get(base_url)",text)
        self.assertIn('driver.get(base_url + "/#sms/scheduler")',text)
        self.assertIn("os.getenv('BARCO_URL'",text)

    def test_build_rejects_archive_path_traversal(self):
        spec=importlib.util.spec_from_file_location('build_installer',CODE_ROOT/'packaging/windows/build.py')
        builder=importlib.util.module_from_spec(spec);spec.loader.exec_module(builder)
        archive=self.base/'bad.zip'
        with zipfile.ZipFile(archive,'w') as stream:stream.writestr('../outside','bad')
        with self.assertRaises(ValueError):builder.extract(archive,self.base/'out')
        self.assertFalse((self.base/'outside').exists())
