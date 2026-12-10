from pathlib import Path
import unittest

ROOT = Path(__file__).resolve().parents[1]


class BatchAutostartTests(unittest.TestCase):
    """Static deployment checks; actual WScript shortcuts require Windows validation."""
    def test_installer_is_user_scoped_project_relative_and_does_not_run_import(self):
        script = (ROOT / "scripts/windows" / 'install_batch_import_autostart.ps1').read_text(encoding='utf-8')
        self.assertIn('Join-Path $ProjectRoot "Start Batch Import.cmd"', script)
        self.assertIn('[Environment+SpecialFolder]::Startup', script)
        self.assertIn('$shortcut.WorkingDirectory = $ProjectRoot', script)
        self.assertIn('$shortcut.Save()', script)
        self.assertNotIn('Start-Process', script)
        self.assertNotIn('$shell.Run(', script)
        self.assertNotIn('C:\\Users', script)

    def test_existing_shortcut_is_not_overwritten_for_another_project(self):
        script = (ROOT / "scripts/windows" / 'install_batch_import_autostart.ps1').read_text(encoding='utf-8')
        self.assertIn('$shortcut.TargetPath -ne $launcher', script)
        self.assertIn('"Barco Batch Import.lnk"', script)
        self.assertNotIn('Barco Automation API.lnk', script)

    def test_live_and_two_hour_config_guards_precede_saving(self):
        script = (ROOT / "scripts/windows" / 'install_batch_import_autostart.ps1').read_text(encoding='utf-8')
        save = script.index('$shortcut.Save()')
        self.assertLess(script.index('$config.import_enabled -isnot [bool]'), save)
        self.assertLess(script.index('$interval -ne 7200'), save)

    def test_cmd_installer_and_live_launcher_use_relative_paths(self):
        installer = (ROOT / "scripts/windows" / 'Install Batch Import Autostart.cmd').read_text(encoding='utf-8')
        self.assertIn('cd /d "%~dp0"', installer)
        self.assertIn('"%~dp0install_batch_import_autostart.ps1"', installer)
        self.assertNotIn('-Apply', installer)
        launcher = (ROOT / "scripts/windows" / 'Start Batch Import.cmd').read_text(encoding='utf-8')
        self.assertIn('-Batch -Apply -Watch -Notify', launcher)


if __name__ == '__main__':
    unittest.main()
