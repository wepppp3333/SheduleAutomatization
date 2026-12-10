# What this is

Windows cinema automation: Excel → Barco scheduler; state-aware Player controls;
IMAP/qBittorrent/KDM delivery; guarded DCP batch import. A Mac Telegram bot controls
cinema APIs over Tailscale. Never run real hardware/import operations as tests.

# Directory Map

- `barco/paths.py` -> stable checkout root and legacy-compatible config discovery.
- `barco/scheduler/automation.py` -> Excel parsing and Selenium scheduler entry point.
- `barco/player/control.py` -> state-aware lamp, dowser, playback and Scheduler actions.
- `barco/api/server.py` -> authenticated FastAPI, subprocess jobs and resume timer.
- `barco/bot/telegram.py` -> allowlisted Telegram commands, events and monitoring.
- `barco/monitoring/availability.py` -> computer/API/projector monitoring and outbox.
- `barco/mail/agent.py`, `content.py` -> IMAP, qBittorrent, cleanup, KDM and SQLite outbox.
- `barco/ingest/browser.py` -> read/scan/import UI adapter; strict queue validation.
- `barco/ingest/report.py` -> torrent/local DCP/Storage/Content/space report.
- `barco/ingest/single.py`, `batch.py` -> journaled single/batch import, status and worker.
- `scripts/windows/` -> CMD launchers, PowerShell configuration and autostart installers.
- `scripts/windows/common.ps1` -> checkout-relative paths, shared config lookup.
- `scripts/macos/` -> Telegram bot launcher; loads root `.env` and `.venv`.
- `config/examples/` -> non-secret mail/Ingest configuration templates.
- `config/` -> preferred location for new ignored workstation configs.
- `cinemas.json`, `availability_config.json` -> retained root bot/monitor configuration.
- `data/schedules/` -> Excel input; legacy root workbooks take precedence.
- `automation_artifacts/` -> live logs, screenshots, SQLite, journal, locks and timers.
- `drivers/chromedriver-win64/` -> bundled Windows ChromeDriver 153.
- `tests/` -> offline unit tests and synthetic fixtures.
- Root `barco_open_chrome.py`, `barco_player_control.py` -> compatibility entry points.
- Root `ingest_report.py` -> compatibility for the lazy import in an old running API.
- Root `Start Barco API.cmd`, `Start Batch Import.cmd`, `Запустить Barco Bot.command`
  -> compatibility launchers for existing shortcuts. Keep their paths stable.
- `docs/archive/` -> historical notes, not current operating instructions.

# Commands

Run from the checkout root; Python modules use `-m`, not their package file paths.

```powershell
py -m pip install -r requirements.txt
py -m unittest discover -s tests -v
py -m compileall -q barco tests
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\windows\start_automation_server.ps1
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\windows\start_ingest_report.ps1 -ScanStorage
```

Scheduler (changes real schedule): `py -m barco.scheduler.automation`.
Mac bot: `.venv/bin/python -m barco.bot.telegram` after loading `.env`, or use the
root `.command` launcher. Import worker launchers are LIVE; consult `docs/IMPORT.md`.

# Rules & Gotchas

- Never reset/move runtime journals, databases, locks or timers during a refactor.
- All modules use the same root `automation_artifacts/transfer.lock`; no package-local state.
- Existing root workstation configs win over `config/` configs. Do not copy examples over
  a live config or silently change `import_enabled`, credentials, paths or reserves.
- Keep `.env`, actual configs, emails, KDMs and tracker URLs out of Git.
- Scheduler import is side-effect-free; live work is behind `main()`. Re-query Selenium
  elements after redraw. Prefer visible/clickable explicit waits, not blind delays.
- Red-font Excel rows are skipped; source titles may differ from actual Barco titles.
- Lamp, dowser and Scheduler are toggles: read confirmed model state before each action.
  Never test by clicking real controls. Stop is issued once only when necessary.
- Batch import: one Storage scan; group film packages; exact CPL IDs, no fuzzy identity.
  Persist before clicking, never auto-retry ambiguous submissions. Later runs check statuses.
- Missing key/asset warnings do not bypass local file, queue or space checks.
- Mail and import use separate D: and projector reserves; no automatic projector deletion.
- Windows Startup shortcuts run after user sign-in, not before sign-in. Keep Windows awake.
- Mac VPSUS may conflict with Tailscale routes; use the connectivity skill for diagnosis.
- Bundled ChromeDriver major must match Chrome; `CHROMEDRIVER_PATH` overrides it.
- Root compatibility wrappers contain no business logic. Edit only implementations.

# Docs Links

- [Project layout and safe migration](docs/PROJECT_LAYOUT.md)
- [Operating guide](docs/OPERATIONS.md)
- [Architecture](docs/ARCHITECTURE.md)
- [Mail agent](docs/MAIL_AGENT.md)
- [Ingest report](docs/INGEST_REPORT.md)
- [Import and two-hour worker](docs/IMPORT.md)

Update this map whenever project structure or commands change.
