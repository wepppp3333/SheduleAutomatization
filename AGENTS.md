# What this is

Windows cinema automation: Excel → Barco scheduler; state-aware Player controls;
IMAP/qBittorrent/KDM delivery; guarded DCP batch import. A Mac Telegram bot controls
cinema APIs over Tailscale. Never run real hardware/import operations as tests.

# Directory Map

- `barco/pairing/` -> one-use, AES-GCM encrypted enrollment on existing guardian
  port 8082; admin stays loopback-only. Exact cinema/IP binding, no API/guardian
  tokens in browser responses, no controls or implicit MAX activation. See docs/PAIRING.md.
- `packaging/windows/` -> offline NSIS EXE builder, hash-pinned Windows CPython
  and wheels, explicit setup/update UI, packaged guardian bootstrap. Never run
  installer Windows effects in tests. See `docs/WINDOWS_INSTALLER.md`.
- `installers/windows/` -> explicitly published pilot EXE and SHA-256 for `git pull`;
  never run the installer as an automated test. Build caches remain ignored.
- `barco/installer/package.py` -> offline manifest verification, versioned staging
  and atomic code-pointer activation; never migrate or reset runtime state.
- `barco/guardian/` -> independent Windows API supervisor and fixed, one-shot,
  human-confirmed Mac recovery requests; no hardware commands. Pilot setup:
  `scripts/windows/install_guardian.ps1`; see `docs/GUARDIAN.md`.
- `barco/guardian/catalog.py` -> locally approved Kozulka versions and bounded
  fixed-repository ZIP download, integrity verification and staging before drain.
- `barco/guardian/update.py` -> opt-in Kozulka pilot for pre-staged approved
  packages; API drain, fenced startup and rollback. Never exercise live in tests.
- `barco/api/recovery.py` -> managed API crash barrier; never delete active markers
  or automatically replay interrupted jobs. Operator review required.
- `scripts/windows/configure_projector_proxy.ps1` -> explicit admin-confirmed,
  Tailscale-only TCP 43744 forwarding to the supplied private projector IP;
  called by guardian installation or separately without restarting API.
- `barco/paths.py` -> `CODE_ROOT` for executable code/drivers; `PROJECT_ROOT` for
  stable data (optional absolute `BARCO_DATA_ROOT`), legacy-compatible configs.
- `barco/scheduler/automation.py` -> Excel parsing and Selenium scheduler entry point.
- `barco/player/control.py` -> state-aware lamp, dowser, playback and Scheduler actions.
- `barco/api/server.py` -> authenticated FastAPI, subprocess jobs and resume timer.
- `barco/admin/server.py`, `data.py`, `static/` -> Mac loopback admin dashboard,
  read-only connectivity/history and preview-confirmed edits to existing MAX bindings.
- `barco/admin/frontend/` -> React/TypeScript UI with Radix primitives, Lucide and
  local Manrope fonts; `npm ci && npm test && npm run build` compiles to `../static/`.
  Static assets are generated; edit frontend sources, not built JS/CSS.
- `barco/bot/telegram.py` -> allowlisted Telegram commands, events and monitoring.
- `barco/bot/max_actions.py` -> human-confirmed MAX proposals, one-shot POST and Job ID
  results. No automatic execution; updated API capabilities required before sending.
- `barco/monitoring/availability.py` -> computer/API/projector monitoring and outbox.
- `barco/observer/` -> MAX personal-session, chat-only allowlist, strict text rules;
  per-chat `lukoyanov`/`novospasskoye`/`shikhazany` profiles in `chat_profiles`, observation and
  local Telegram outbox/proposal journal, no direct cinema control calls.
- `barco/mail/agent.py`, `content.py` -> IMAP, qBittorrent, cleanup, KDM and SQLite outbox.
- `barco/ingest/browser.py` -> read/scan/import UI adapter; strict queue validation.
- `barco/ingest/report.py` -> torrent/local DCP/Storage/Content/space report.
- `barco/ingest/single.py`, `batch.py` -> journaled single/batch import, status and worker.
- `scripts/windows/` -> CMD launchers, PowerShell configuration and autostart installers.
- `scripts/windows/common.ps1` -> checkout-relative paths, shared config lookup.
- `scripts/macos/` -> Telegram bot launcher; loads root `.env` and `.venv`.
- `config/examples/` -> non-secret mail/Ingest configuration templates.
- `config/examples/max_observer_config.example.json` -> optional Mac observer template;
  copy to ignored `config/max_observer_config.json`; SDK in `requirements-max-observer.txt`,
  installed in isolated ignored `.venv-max/`, not the bot environment.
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
- Root `Открыть админку.command` -> opens local admin using a private fragment key;
  implementation in `scripts/macos/`, launchd service `local.barco.admin` on 127.0.0.1:8877.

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
- MAX observation: no real account access during tests; reuse Hub session only under
  its `poc.lock`, never copy/delete it. First snapshot is baseline; no employee filter.
  SDK is unofficial, optional, restore-only by default. Explicit `--authorize` creates
  a separate QR session; config switches only after success, with backup. Adapter v3
  filters login chat metadata before validation. Never add automatic hardware actions.
- MAX execution is manual only: explicit `confirmations_enabled`, `chat_cinemas`,
  matching profile, fresh source and allowlisted private recipient. Claim before POST;
  uncertain submission never retries. Add tables, never reset existing SQLite state.
- `confirmation_dry_run` defaults to true: test confirmations never contact cinema API.
  Test/live mode is bound to the proposal; changing config cannot activate an old test button.
- `confirmation_live_cinemas` can override dry-run for explicitly approved cinemas only;
  keep the global dry-run true during phased rollout. Never enable other cinemas implicitly.
- API `enable-schedule` is queue-only, unlike guarded timer `resume-scheduler`.
  Mock all hardware and HTTP control calls in tests; do not press live confirmation buttons.

# Docs Links

- [One-time cinema pairing](docs/PAIRING.md)
- [Windows EXE pilot and update safeguards](docs/WINDOWS_INSTALLER.md)
- [Projector web forwarding and admin links](docs/PROJECTOR_WEB.md)
- [API guardian pilot and safeguards](docs/GUARDIAN.md)
- [Project layout and safe migration](docs/PROJECT_LAYOUT.md)
- [Operating guide](docs/OPERATIONS.md)
- [Architecture](docs/ARCHITECTURE.md)
- [Mail agent](docs/MAIL_AGENT.md)
- [Ingest report](docs/INGEST_REPORT.md)
- [Import and two-hour worker](docs/IMPORT.md)
- [MAX observer setup and limitations](docs/MAX_OBSERVER.md)
- [Mac admin panel](docs/ADMIN.md)

Update this map whenever project structure or commands change.

# Mac Services

- `barco/services/macos.py` installs current-user launchd bot/observer agents;
  `scripts/macos/run_bot_service.sh` loads `.env`, `run_max_service.sh` restores MAX.
- Install explicitly with `.venv/bin/python -m barco.services.macos --install`.
  Stop existing terminal processes first; preserve all runtime journals and sessions.
- Observer `--service --allow-account-access` requires local
  `background_account_access: true`; no TTY needed only with that consent.
  Service mode never QR-authorizes. Transport loss and recoverable SDK ApiError
  retry with bounded backoff; known auth/access-denied errors fail closed.
- Private service logs: `automation_artifacts/services/`. launchd restarts on exit,
  after sign-in only. Do not test by triggering hardware or pressing confirmations.
- Admin: `.venv/bin/python -m barco.admin.server --install-service`, then root
  `Открыть админку.command`. Bind loopback only; do not expose the port publicly.
  Its key, audit and probes stay in ignored `automation_artifacts/admin/`.
  Admin has no projector-control endpoints; do not add generic HTTP/command proxies.
- MAX settings require a signed preview, current revision, explicit confirmation
  and backup before atomic save; never expose tokens or session_dir to the browser.
  Observer reloads settings each cycle, but session or chat-allowlist changes require
  explicit restart. Preserve existing journals and manual confirmation safeguards.
