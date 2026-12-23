# Windows pilot installer / Kozulka

`BarcoAutomationSetup-Kozulka-Pilot.exe` is the offline x64 Windows 10/11 pilot.
Python and dependencies are included. Tailscale must be installed and signed in;
Chrome must be installed. No projector commands are sent by the installer.

This EXE is **unsigned; the new pairing protocol is not yet tested on Windows**. The initial 0.1.0 installation/API pilot succeeded on Kozulka. Transfer/install only
on the approved Kozulka pilot PC. Check the SHA-256 against the adjacent file.
Do not disable security protection globally. If Windows blocks it, report the
exact message before proceeding.

Build: `0.1.4-pilot.1-3c06fe695b19`.

From an existing Windows checkout, execute in this order:

```powershell
git pull --ff-only
Get-FileHash .\installers\windows\BarcoAutomationSetup-Kozulka-Pilot.exe -Algorithm SHA256
Start-Process .\installers\windows\BarcoAutomationSetup-Kozulka-Pilot.exe
```

Run under the normal cinema Windows account; allow the installer's UAC request.
Confirm the prefilled IPs rather than assuming they are discovered:
Mac `100.120.123.116`, projector `192.168.88.4`.

The default installation is `%LOCALAPPDATA%\BarcoAutomation`, separate from this
checkout. Do not select an existing legacy project directory. Another running
API/task blocks installation instead of silently adopting/resetting old state.

After installation wait one minute, then Start Menu → Barco Automation →
«Подключение и статус» → «Проверить API (только статус)».
Do not test Player/Control, scheduling, Mail, MAX confirmations or Ingest.

See [the full guide](../../docs/WINDOWS_INSTALLER.md). This binary is stored in
Git only to simplify the first pilot. Future releases should use release assets.

Version 0.1.1 adds one-time pairing: update the existing installation, then Mac admin → Kozulka → «Подключить по коду». Paste that code in Windows «Подключение и статус → Сопряжение с Mac». See [pairing safeguards](../../docs/PAIRING.md). No projector commands are sent.

Version 0.1.2 updates the Windows API action journal and exposes the Guardian
write check. For an update, use the same Windows account and the exact existing
installation folder. Wait for active operations and timers to finish first.
Do not uninstall the previous release or delete runtime data. Pair with the Mac
only if the cinema is not already registered there.

Version 0.1.4-pilot.1 bootstraps the Guardian update pilot. Its optional
candidate is 0.1.4-pilot.2 (same code; a distinct release identifier to test
the update path). On the existing Kozulka installation, stage the candidate
before running the new EXE so that the restarted Guardian loads the pilot flag.
Use the archive SHA-256 from this release as the explicit `-Sha256` argument:

```powershell
$sha = ((Get-Content .\installers\windows\BarcoAutomationUpdate-Kozulka-Pilot.zip.sha256 -Raw).Trim() -split '\s+')[0]
powershell -NoProfile -ExecutionPolicy Bypass -File .\installers\windows\Prepare-KozulkaUpdate.ps1 -Archive .\installers\windows\BarcoAutomationUpdate-Kozulka-Pilot.zip -Sha256 $sha
```

If the existing installation is not in the default folder, pass its exact
path with `-InstallRoot`. Preparation does not activate the candidate, restart
a service, or send a projector command. If only checking readiness, do not
confirm the update in the Mac panel.

For automatic download, do not stage the ZIP manually. Copy
`update_catalog.example.json` into the existing installation's
`config/update_catalog.json` (merge or back up an existing catalog first).
Enable `kozulka_update_pilot` in the existing Guardian config before installing
the new EXE over the same directory. The new Guardian reads the catalog at
status/confirmation time. The example pins the exact artifact commit and both
hashes. The ZIP is downloaded only after the operator confirms the update.
