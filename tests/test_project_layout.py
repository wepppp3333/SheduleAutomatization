"""Offline checks for path stability and entry point migration."""
import importlib
from pathlib import Path
import tempfile
import unittest
from unittest.mock import patch

from barco.paths import PROJECT_ROOT, config_path


class ProjectLayoutTests(unittest.TestCase):
    def test_project_root_and_shared_state_are_not_inside_package(self):
        from barco.ingest import report
        from barco.mail import agent
        from barco.api import server
        self.assertEqual(PROJECT_ROOT, Path(__file__).resolve().parents[1])
        self.assertEqual(report.ARTIFACTS.parent, agent.ARTIFACTS.parent)
        self.assertEqual(report.ARTIFACTS.parent, PROJECT_ROOT / 'automation_artifacts')
        self.assertEqual(server.TIMER_PATH.parent, report.ARTIFACTS.parent)
        self.assertTrue(server.AUTOMATION_SCRIPT.is_file())
        self.assertTrue(server.PLAYER_CONTROL_SCRIPT.is_file())

    def test_legacy_config_wins_without_copying_or_overwriting(self):
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            new = root / 'config' / 'ingest_report_config.json'
            self.assertEqual(config_path(new.name, root), new)
            new.parent.mkdir()
            new.write_text('{}')
            legacy = root / new.name
            legacy.write_text('{"import_enabled": false}')
            self.assertEqual(config_path(new.name, root), legacy)
            self.assertEqual(legacy.read_text(encoding='utf-8'), '{"import_enabled": false}')

    def test_scheduler_import_does_not_start_browser_or_write_files(self):
        from barco.scheduler import automation
        with patch('selenium.webdriver.Chrome') as chrome, \
             patch.object(Path, 'mkdir') as mkdir, \
             patch.object(Path, 'open') as file_open:
            importlib.reload(automation)
        chrome.assert_not_called()
        mkdir.assert_not_called()
        file_open.assert_not_called()

    def test_excel_supports_new_folder_and_legacy_workstation_file(self):
        from barco.scheduler import automation
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            sample = root / 'data' / 'schedules' / 'Рассписание.xlsx'
            sample.parent.mkdir(parents=True)
            sample.touch()
            with patch.object(automation, 'BASE_DIR', root):
                self.assertEqual(automation.find_excel_file(), sample)
                legacy = root / 'Расписание рабочее.xlsx'
                legacy.touch()
                self.assertEqual(automation.find_excel_file(), legacy)

    def test_existing_startup_targets_forward_to_real_launchers(self):
        for name in ('Start Barco API.cmd', 'Start Batch Import.cmd'):
            wrapper = (PROJECT_ROOT / name).read_text(encoding='utf-8')
            self.assertIn('scripts\\windows\\' + name, wrapper)
            self.assertTrue((PROJECT_ROOT / 'scripts' / 'windows' / name).is_file())

    def test_old_api_lazy_import_uses_same_report_module(self):
        from barco.ingest import report
        self.assertIs(importlib.import_module('ingest_report'), report)

    def test_runtime_log_names_keep_existing_history(self):
        from barco.player import control
        self.assertEqual(control.LOG_PATH.name, 'barco_player_control.log')
        for module, name in (
            ('mail/agent.py', 'mail_agent.log'),
            ('ingest/report.py', 'ingest_report.log'),
            ('ingest/single.py', 'barco_import.log'),
            ('ingest/batch.py', 'barco_batch_import.log'),
            ('monitoring/availability.py', 'availability_monitor.log'),
        ):
            self.assertIn(name, (PROJECT_ROOT / 'barco' / module).read_text(encoding='utf-8'))

    def test_powershell_scripts_share_checkout_root_resolution(self):
        directory = PROJECT_ROOT / 'scripts' / 'windows'
        for script in directory.glob('*.ps1'):
            if script.name == 'common.ps1':
                continue
            with self.subTest(script=script.name):
                self.assertIn('. (Join-Path $PSScriptRoot "common.ps1")', script.read_text(encoding='utf-8'))

    def test_guardian_launcher_logs_early_failures_and_refreshes_path(self):
        script = (PROJECT_ROOT / 'scripts/windows/start_guardian.ps1').read_text(encoding='utf-8')
        self.assertIn('Start-Transcript', script)
        self.assertIn('launcher.log', script)
        self.assertIn('GetEnvironmentVariable("Path", "User")', script)
        self.assertIn('GetEnvironmentVariable("Path", "Machine")', script)
        self.assertIn('print(sys.executable)', script)
        self.assertIn('& $python -u -m barco.guardian.agent', script)
        self.assertIn('Guardian launcher FAILED:', script)
        self.assertIn('exit $exitCode', script)

    def test_projector_proxy_installation_is_scoped_and_explicit(self):
        script=(PROJECT_ROOT/'scripts/windows/configure_projector_proxy.ps1').read_text(encoding='utf-8')
        self.assertIn('Assert-TailscaleAddress $ControllerIp',script)
        self.assertIn('Assert-TailscaleAddress $bindIp',script)
        self.assertIn('"listenaddress=$bindIp"',script)
        self.assertIn('-LocalAddress $bindIp -RemoteAddress $ControllerIp',script)
        self.assertIn('A different proxy target already exists',script)
        self.assertIn('portproxy.backup-',script)
        self.assertNotIn('portproxy reset',script)
        self.assertNotIn('Invoke-RestMethod',script)
        installer=(PROJECT_ROOT/'scripts/windows/install_guardian.ps1').read_text(encoding='utf-8')
        self.assertIn('configure_projector_proxy.ps1',installer)
        self.assertIn('$SkipProjectorProxy',installer)
        self.assertIn('icacls.exe',installer)
