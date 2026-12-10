# What this is

Automation script that reads a cinema schedule from Excel and enters shows into a Barco scheduler through Selenium and Chrome. The current runtime target is a Windows workstation that can reach the private Barco URL.

# Directory Map

- `barco_open_chrome.py` -> main automation entry point; Excel parsing, logging, Chrome startup, login, and scheduler automation.
- `barco_player_control.py` -> state-aware Player/Control automation for safe shutdown with either Scheduler restored or left disabled.
- Player actions also include equipment-only shutdown and guarded Scheduler resume; every transition re-reads validated model state.
- `automation_server.py` -> authenticated FastAPI handler for remote runs over Tailscale; prevents concurrent automation jobs.
- `start_automation_server.ps1` -> discovers the computer's Tailscale IPv4 address and starts the handler on all local interfaces, port 8080; optional `BARCO_TAILSCALE_KEEPALIVE_IP` runs periodic outbound Tailscale ping while the API runs.
- `Start Barco API.cmd` -> Windows double-click launcher for the local API; `start_automation_server.ps1` loads user-scoped tokens and checks port 8080.
- `Install Barco API Autostart.cmd` and `install_automation_autostart.ps1` -> create a per-user Windows Startup shortcut to the project-relative API launcher.
- `telegram_bot.py` -> allowlisted Telegram control panel for starting and checking cinema automation jobs.
- `availability_monitor.py`, `availability_config.json` -> central read-only availability checks in the bot, debounce, durable per-recipient notification outbox. Remote authenticated `GET /monitor` probes the projector TCP port from the cinema PC; no playback commands.
- `mail_agent.py`, `mail_content.py` -> independent IMAP/qBittorrent/KDM agent; report mode by default, `--apply` enables D: downloads, extraction and oldest-completed cleanup with a 100 GiB reserve.
- `barco_ingest.py`, `ingest_report.py` -> queue/torrent/DCP report with opt-in Storage scanning by per-workstation `storage_source_label` (FTP NEW PC or FTP PC). Report never invokes import or player commands. Shared inspector has an explicit `submit_cpl` primitive used only by the separate importer. Scan only when queue and torrents are idle; live mail downloads/cleanup require fresh idle checks. Unknown/busy queues fail closed.
- `barco_import.py`, `start_barco_import.ps1` -> separate single-CPL pilot, plan-only by default. New submission requires both `import_enabled: true` and `--apply`/`-Apply`; exits after accepted job ID, no hours-long wait. Repeated apply only reconciles the saved entry; `--status`/`-Status` explicitly reads status without permission to submit, even when imports disabled. Missing/failed/canceled jobs are never automatically resubmitted. Not wired into API/bot/autostart. See `docs/IMPORT.md` for current live validation limits.
- `barco_batch_import.py`, `start_barco_import.ps1 -Batch` -> ordered all-new-CPL batch: one Storage scan, whole-batch space reserve, all intents durable before first click, then cached-list submissions grouped by DCP film prefix (OV before VF). `import_film_groups` maps exact CPL IDs to explicit grouping labels. Only jobs from this run may be active between clicks; foreign jobs interrupt. Repeated runs reconcile unresolved journal entries, never blindly resume a partial batch. Plan by default, `-Batch -Apply` explicitly enables submissions; `-Batch -Status` never scans or submits. Runtime outputs: batch_report.json, barco_batch_import.log. Three-CPL submission and readback confirmed by the user on Lukoyanov; full completion not yet confirmed.
- `Start Batch Import.cmd` -> explicit LIVE periodic launcher: `-Batch -Apply -Watch -Notify`. Requires import_enabled=true for new submissions. First pass now, next starts every batch_import_interval_seconds (default 7200 / 2 hours); reloads config per pass, one watcher via batch_watch.lock. Does not install autostart. Changed summaries use the existing mail outbox and central Telegram bot; no direct bot token needed on the cinema PC.
- `Install Batch Import Autostart.cmd`, `install_batch_import_autostart.ps1` -> explicit per-user Startup shortcut `Barco Batch Import.lnk` to the project-relative live launcher. Requires import_enabled=true and interval 7200 (or omitted default), does not modify config or launch an import during installation. Starts after sign-in, not before login; no administrator privileges or change to API autostart.
- Empty Ingest uses the observed visible `#ingestContent #noIngestJobsMessage[data-tr="NO_INGEST_JOB_PENDING"]`, all six verified numeric zero counters, zero rows, empty search and no spinner, stable for two seconds. Fresh `require_idle` refresh remains required before mutations. No guessed network endpoints or observer injection.
- Ingest row `data-state` can remain Running after completion (reproduced by one authorized 0.86 GB import in Novospasskoye). Prefer explicit visible completion icon/container or visible nonzero active progress; retain `reported_state`, cross-check scoped `#ingestStateLegend` counters, reject conflicting signals. See `docs/IMPORT.md` and `tests/fixtures/ingest_visual_states.json`.
- `ingest_report_config.example.json`, `start_ingest_report.ps1`, `Start Ingest Report.cmd` -> separate qBittorrent/Barco report pilot (no IMAP credentials needed); copy to ignored `ingest_report_config.json` on workstation.
- Ingest report Chrome is visible by default (`browser_headless: false`); page/queue waits are 60 seconds. Local failure screenshots: `automation_artifacts/ingest_report/ingest_error_*.png`. Mail checks remain headless by default.
- After Storage, the report reads Content/Clips CPL IDs and Dashboard free space. Missing asset is warning-only. Presence uses exact IDs, absence requires an unfiltered complete list; space is a conservative estimate with independent `projector_reserve_gib` (non-negative integer, default 100) in report config, never permission to import. Mail-agent `reserve_gib` for disk D is unchanged.
- `mail_agent_config.example.json` -> non-secret Lukoyanov pilot template; copy to ignored `mail_agent_config.json` on the workstation.
- `Configure Mail Agent.cmd`, `configure_mail_agent.ps1` -> interactive Windows setup for mail and qBittorrent credentials in user environment variables.
- `Start Mail Agent Report.cmd`, `Start Mail Agent Live.cmd`, `start_mail_agent.ps1` -> Windows launchers for hourly report/live processing.
- `cinemas.json` -> non-secret cinema labels, Tailscale API URLs, and names of token environment variables.
- `start_telegram_bot.ps1` -> validates required environment variables and starts the Telegram bot.
- `Запустить Barco Bot.command` -> macOS double-click launcher for the local Telegram bot; avoids duplicate processes and loads `.env`.
- `requirements.txt` -> Python runtime dependencies for automation and the API handler.
- `README.md` -> minimal repository title; not yet a setup guide.
- `test.html` -> unrelated HTML scratch file; not used by the Python automation.
- `automation_artifacts/` -> runtime output created automatically; contains log, generated JSON, and screenshots.
- `automation_artifacts/barco_automation.log` -> append-only console and exception log.
- `automation_artifacts/barco_player_control.log` -> append-only log for Player/Control operations and confirmed hardware states.
- `automation_artifacts/scheduler_timer.json` and `scheduler_timer.log` -> remote API delayed-resume state and history; pending timers are interrupted, never replayed after restart. New jobs cancel pending resume.
- `automation_artifacts/player_status.json` -> last confirmed hardware snapshot with observation time, not live status.
- `automation_artifacts/availability_state.json` and `availability_monitor.log` -> persisted monitoring state/outbox and transition history; bot `/availability` shows cached results. Mac must stay awake; a stopped bot cannot report its own outage.
- `automation_artifacts/ingest_report/` -> report JSON/text, rotating log and notification fingerprint. Authenticated `GET /ingest/report` only reads this cache; bot shows observation time, never treats it as live permission.
- `automation_artifacts/transfer.lock` -> workstation lock around automatic torrent addition/cleanup; future import executor must share it. Does not lock manual Barco/qBittorrent actions or pause existing torrents.
- `automation_artifacts/schedule.json` -> normalized schedule generated from the Excel input on every run.
- `automation_artifacts/screenshots/` -> screenshots captured by selected failure handlers.
- `drivers/chromedriver-win64/chromedriver.exe` -> bundled Windows ChromeDriver 153 used before Selenium Manager.
- `Рассписание*.xlsx` or `Расписание*.xlsx` -> expected Excel input in the repository root; not committed by default.
- `__pycache__/` -> generated Python bytecode; not application source.
- `docs/ARCHITECTURE.md` -> detailed data flow, Selenium sequence, selectors, and known risks.

# Commands

Install runtime dependencies:

```powershell
py -m pip install -r requirements.txt
```

Run on the Windows workstation with access to Barco:

```powershell
py barco_open_chrome.py
```

Override the bundled ChromeDriver when testing another Chrome version:

```powershell
$env:CHROMEDRIVER_PATH="C:\path\to\chromedriver.exe"
py barco_open_chrome.py
```

Check syntax without running browser automation:

```powershell
py -m py_compile barco_open_chrome.py barco_player_control.py automation_server.py telegram_bot.py
```

Mail agent checks (offline, no real downloads/deletions): `py -m unittest discover -s tests -v`.
There is currently no automated deployment command.

Start the Tailscale-only API handler after setting `BARCO_API_TOKEN`:

```powershell
.\start_automation_server.ps1
```

Start the Telegram bot after loading its local environment variables:

```bash
set -a; source .env; set +a
.venv/bin/python telegram_bot.py
```

# Rules & Gotchas

- Run the real automation only on a machine that can reach `https://192.168.100.2:43744`.
- The script has import-time side effects: it creates artifact directories, rewrites `schedule.json`, starts Chrome, and operates the scheduler.
- Keep the Excel input in the project root and name it with the `Рассписание` or `Расписание` prefix.
- Excel rows are parsed as date markers followed by rows whose first column contains `HH:MM`; titles come from the second column.
- The active scheduler uses helper functions and a fail-fast grouped loop; the previous procedural implementation remains unreachable below `sys.exit` until the new flow is verified.
- Selenium elements become stale after Barco redraws the schedule. Re-query `dayHeader`, `dayView`, `rowItem`, and modal controls after state-changing clicks.
- Prefer `WebDriverWait` for visible/clickable state. Existing `time.sleep` calls are temporary stabilization and should not be multiplied without evidence.
- Minute choices use a three-minute grid. The active code rounds source minutes to the nearest available value.
- Do not assume `.click()` returns an element; Selenium `.click()` returns `None`.
- `div` and `span` values are read through `.text` or `get_attribute(...)`, not `.value`.
- Logs must remain enabled; failures are diagnosed from `automation_artifacts/barco_automation.log` on the remote workstation.
- Mail logs and SQLite outbox are under `automation_artifacts/mail_agent/`; authenticated `/mail/events` and `/mail/events/{id}/ack` deliver notifications through the central bot. The bot must be running for delivery; the agent retains events while it is offline.
- Email samples in `docs/fileemail/` and `mail_agent_config.json` are ignored. Do not commit email attachments, KDM keys, credentials or private tracker URLs.
- Mail cleanup includes manually added completed torrents only when all their files are inside `D:\films`; shared files and `keep` tags exclude torrents from cleanup. RAR/7z reading requires local 7-Zip.
- Ingest report pilot uses qBittorrent 4.6.x and observed Barco DOM queue counters; zero counters alone/partial queues are not idle permits. Empty Ingest requires the explicit visible Barco empty-state message too. `ready_for_scan` is only local readiness, not proof of Storage visibility, server space or Content presence. Real Windows pilot validation remains necessary.
- Player/Control buttons are toggles. Never click lamp, dowser, or Scheduler blindly; read `g_MainStatusModel`, issue only the necessary transition, and wait for the confirmed target state.
- The safe shutdown flow must end with `playerMode == 1`, `isProjectorLampOn == false`, and `isProjectorDowserClosed == true`.
- The disable-projector flow does not send Stop and must end with Scheduler disabled, lamp off, and dowser closed.
- The stop-and-disable flow sends Stop once when needed and must end with playback stopped, Scheduler disabled, lamp off, and dowser closed.
- Credentials and the private URL are currently hard-coded. Do not publish real replacements or add new secrets to Git.
- On the current Mac host, `VPSUS` is needed for Telegram but conflicts with Tailscale's `100.64.0.0/10` route. All three cinema IPs need explicit host routes through the active Tailscale `utun` interface.
- `selenium` and `openpyxl` are required, but no dependency lock file exists yet.
- The bundled driver supports Chrome 153. If Chrome updates to another major version, replace the binary or set `CHROMEDRIVER_PATH`; Selenium Manager is the fallback.
- The tracked `__pycache__/barco_open_chrome.cpython-314.pyc` is generated output and should not be treated as source.

# Docs Links

- Operator startup, updates, networking, and troubleshooting: [docs/OPERATIONS.md](docs/OPERATIONS.md)
- Mail delivery agent setup and rollout: [docs/MAIL_AGENT.md](docs/MAIL_AGENT.md)
- Read-only torrent/Ingest pilot and download interlock: [docs/INGEST_REPORT.md](docs/INGEST_REPORT.md)

- Architecture and runtime flow: [docs/ARCHITECTURE.md](docs/ARCHITECTURE.md)

Update this map whenever project structure or commands change.
