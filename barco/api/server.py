from barco.paths import CODE_ROOT, PROJECT_ROOT, config_path
import hmac
import json
import logging
import os
import socket
import sqlite3
import subprocess
import sys
import threading
import time
from datetime import datetime, timedelta
from pathlib import Path
from uuid import uuid4
from urllib.parse import urlsplit

from fastapi import FastAPI, Header, HTTPException, Query
from barco.api.journal import ActionJournal, redact
from pydantic import BaseModel, ConfigDict
from typing import Literal
from barco.api.recovery import RecoveryJournal

from barco.mail.agent import acknowledge_event, pending_events


BASE_DIR = PROJECT_ROOT
AUTOMATION_SCRIPT = CODE_ROOT / "barco_open_chrome.py"
PLAYER_CONTROL_SCRIPT = CODE_ROOT / "barco_player_control.py"
API_TOKEN = os.getenv("BARCO_API_TOKEN", "")

app = FastAPI(title="Barco Schedule Automation", docs_url=None, redoc_url=None)

state_lock = threading.Lock()
state = {
    "job_id": None,
    "action": None,
    "status": "idle",
    "started_at": None,
    "finished_at": None,
    "exit_code": None,
    "error": None,
}
process = None
timer_cancel = threading.Event()
TIMER_PATH = BASE_DIR / "automation_artifacts" / "scheduler_timer.json"
STATUS_PATH = BASE_DIR / "automation_artifacts" / "player_status.json"
timer_state = {"status": "idle", "resume_at": None}
logger = logging.getLogger("barco-api")
recovery = RecoveryJournal(BASE_DIR / 'automation_artifacts' / 'api_recovery.json')
maintenance_until = float('inf') if os.getenv('BARCO_UPDATE_FENCED') == '1' else 0.0


def action_journal():
    return ActionJournal(BASE_DIR / 'automation_artifacts' / 'action_journal.sqlite3')


def run_logged_process(job_id, command, environment):
    global process
    process = subprocess.Popen(command, cwd=BASE_DIR, env=environment,
                               stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                               text=True, encoding='utf-8', errors='replace', bufsize=1)
    for line in process.stdout:
        line = redact(line)
        for offset in range(0, len(line), 8000):
            action_journal().append(job_id, 'output', {'text': line[offset:offset + 8000]})
    process.stdout.close()
    return process.wait()


def save_timer():
    TIMER_PATH.parent.mkdir(parents=True, exist_ok=True)
    temporary = TIMER_PATH.with_suffix(".tmp")
    temporary.write_text(json.dumps(timer_state), encoding="utf-8")
    temporary.replace(TIMER_PATH)
    logger.info("Scheduler timer: %s", timer_state)
    if state.get('job_id'):
        action_journal().append(state['job_id'], 'timer', dict(timer_state))
    with TIMER_PATH.with_suffix(".log").open("a", encoding="utf-8") as log:
        log.write(f"{datetime.now().astimezone().isoformat()} {json.dumps(timer_state)}\n")


@app.on_event("startup")
def recover_timer():
    # Never replay a hardware command left pending by an API restart.
    if TIMER_PATH.exists():
        try:
            previous = json.loads(TIMER_PATH.read_text(encoding="utf-8"))
            if not isinstance(previous, dict):
                raise ValueError("Invalid timer state")
        except (OSError, ValueError):
            previous = {"status": "interrupted", "resume_at": None}
        if previous.get("status") in ("preparing", "waiting", "resuming"):
            previous["status"] = "interrupted"
        timer_state.update(previous)
        save_timer()


@app.on_event("shutdown")
def stop_pending_timer():
    with state_lock:
        cancel_timer_locked()


@app.on_event('startup')
def recover_interrupted_operation():
    # A previous subprocess may still exist: starting HTTP must not authorize
    # another command until an operator reviews the durable active-job marker.
    if recovery.read().get('status') == 'active':
        state.update(status='interrupted', job_id=None, action=None,
                     error='Previous managed API job requires operator review; no command replayed.')
        previous = recovery.read()
        action_journal().append(previous['job_id'], 'state', {
            **previous, 'status': 'interrupted', 'error': state['error'],
        })


def cancel_timer_locked():
    if timer_state["status"] in ("preparing", "waiting"):
        timer_cancel.set()
        timer_state.update(status="cancelled", resume_at=None)
        save_timer()
        return True
    return False


def require_api_token(x_api_key: str):
    if not API_TOKEN:
        raise HTTPException(
            status_code=503,
            detail="BARCO_API_TOKEN is not configured on this computer",
        )
    if not hmac.compare_digest(x_api_key, API_TOKEN):
        raise HTTPException(status_code=401, detail="Invalid API token")


def run_automation(job_id: str, command: list[str], cancellation=None):
    global process
    with state_lock:
        original_state = dict(state)

    try:
        if os.getenv('BARCO_PACKAGED') == '1':
            command = [command[0], '-B', *command[1:]]
        environment = os.environ.copy()
        environment["BARCO_STATUS_PATH"] = str(STATUS_PATH)
        environment['PYTHONIOENCODING'] = 'utf-8'
        environment['PYTHONUNBUFFERED'] = '1'
        STATUS_PATH.parent.mkdir(parents=True, exist_ok=True)
        exit_code = run_logged_process(job_id, command, environment)
        with state_lock:
            delayed = state["action"] == "stop-and-resume-later"
        if delayed:
            if exit_code != 0:
                with state_lock:
                    timer_state.update(status="failed", resume_at=None)
                    save_timer()
            else:
                with state_lock:
                    if not cancellation.is_set():
                        timer_state.update(
                            status="waiting",
                            resume_at=(datetime.now().astimezone() + timedelta(minutes=15)).isoformat(),
                        )
                        state["status"] = "waiting"
                        save_timer()
                cancelled = cancellation.wait(15 * 60)
                with state_lock:
                    if cancelled or cancellation.is_set() or state["job_id"] != job_id:
                        if state["job_id"] == job_id:
                            state["status"] = "cancelled"
                        return
                    deadline = datetime.fromisoformat(timer_state["resume_at"])
                    if (datetime.now().astimezone() - deadline).total_seconds() > 60:
                        timer_state["status"] = "expired"
                        state["status"] = "cancelled"
                        save_timer()
                        return
                    timer_state["status"] = "resuming"
                    state["status"] = "running"
                    save_timer()
                exit_code = run_logged_process(job_id,
                    [sys.executable, *(['-B'] if os.getenv('BARCO_PACKAGED') == '1' else []), str(PLAYER_CONTROL_SCRIPT), "resume-scheduler"],
                    environment,
                )
                with state_lock:
                    timer_state["status"] = "completed" if exit_code == 0 else "failed"
                    save_timer()
        with state_lock:
            state["status"] = "success" if exit_code == 0 else "failed"
            state["exit_code"] = exit_code
    except Exception as error:
        with state_lock:
            if state["job_id"] == job_id:
                state["status"] = "failed"
                state["error"] = str(error)
                if state["action"] == "stop-and-resume-later":
                    timer_state["status"] = "failed"
                    save_timer()
    finally:
        with state_lock:
            if state["job_id"] == job_id:
                state["finished_at"] = datetime.now().isoformat(timespec="seconds")
                try:
                    if recovery.enabled() and process is not None and process.poll() is None:
                        raise ValueError('Worker exit is not confirmed')
                    recovery.finish(job_id, state['status'])
                except (OSError, ValueError):
                    state.update(status='interrupted', error='Recovery journal could not be finalized; operator review required.')
                else:
                    process = None
                action_journal().append(job_id, 'state', dict(state))
            else:
                action_journal().append(job_id, 'state', {
                    **original_state, 'job_id': job_id, 'status': 'cancelled',
                    'finished_at': datetime.now().astimezone().isoformat(),
                    'error': 'Superseded by a newer operation',
                })


def start_job(action: str, command: list[str]):
    global timer_cancel
    with state_lock:
        if time.monotonic() < maintenance_until:
            raise HTTPException(409, 'API is draining for a confirmed restart')
        if state['status'] == 'interrupted' or (recovery.read().get('status') == 'active'
                                                and state['status'] not in ('running', 'waiting')):
            raise HTTPException(409, 'Interrupted job requires operator review; automatic replay forbidden')
        # A new command revokes an outstanding delayed enable, even if busy.
        cancel_timer_locked()
        if state["status"] == "running":
            raise HTTPException(
                status_code=409,
                detail={
                    "message": "Automation is already running",
                    "job_id": state["job_id"],
                    "action": state["action"],
                },
            )

        job_id = str(uuid4())
        try:
            # Verify the journal before creating an active recovery marker.
            action_journal().append(job_id, 'state', {
                'action': action, 'status': 'running',
                'started_at': datetime.now().astimezone().isoformat(),
            })
            recovery.begin(job_id, action)
        except (OSError, sqlite3.Error):
            message = 'Cannot write API runtime data; operation not started'
            logger.warning('%s (job %s)', message, job_id)
            try:
                action_journal().append(job_id, 'state', {
                    'action': action, 'status': 'failed', 'error': message,
                    'started_at': datetime.now().astimezone().isoformat(),
                })
            except (OSError, sqlite3.Error):
                pass
            raise HTTPException(503, message) from None
        state.update(
            {
                "job_id": job_id,
                "action": action,
                "status": "running",
                "started_at": datetime.now().isoformat(timespec="seconds"),
                "finished_at": None,
                "exit_code": None,
                "error": None,
            }
        )
        if action == "stop-and-resume-later":
            timer_cancel = threading.Event()
            timer_state.update(status="preparing", resume_at=None)
            save_timer()
        cancellation = timer_cancel

    worker = threading.Thread(
        target=run_automation,
        args=(job_id, command, cancellation),
        daemon=True,
    )
    try:
        worker.start()
    except Exception:
        with state_lock:
            if state['job_id'] == job_id:
                state.update(status='interrupted', error='Worker startup failed; operator review required.')
                action_journal().append(job_id, 'state', dict(state))
        raise
    return {"status": "started", "job_id": job_id, "action": action}


@app.get("/health")
def health():
    return {
        "status": "ok",
        "computer": os.environ.get("COMPUTERNAME", "unknown"),
    }


@app.get('/action-journal')
def read_action_journal(after: int = Query(0, ge=0), limit: int = Query(100, ge=1, le=200),
                        x_api_key: str = Header(default='')):
    require_api_token(x_api_key)
    return action_journal().page(after, limit)


@app.get("/monitor")
def monitor_projector(x_api_key: str = Header(default="")):
    """Probe the local projector TCP service; never log in or send commands."""
    require_api_token(x_api_key)
    target = os.getenv("BARCO_MONITOR_PROJECTOR_URL") or os.getenv(
        "BARCO_URL", "https://192.168.100.2:43744")
    try:
        parsed = urlsplit(target)
        if parsed.scheme not in ("http", "https") or not parsed.hostname:
            raise ValueError("Invalid projector URL")
        port = parsed.port or (443 if parsed.scheme == "https" else 80)
    except ValueError:
        raise HTTPException(status_code=503, detail="Invalid projector monitoring URL")
    reachable = True
    try:
        with socket.create_connection((parsed.hostname, port), timeout=3):
            pass
    except OSError:
        reachable = False
    return {
        "checked_at": datetime.now().astimezone().isoformat(),
        "projector_reachable": reachable,
        "probe": "tcp",
    }


@app.get("/status")
def get_status(x_api_key: str = Header(default="")):
    require_api_token(x_api_key)
    with state_lock:
        result = dict(state)
        result["timer"] = dict(timer_state)
        result['maintenance'] = time.monotonic() < maintenance_until
        try:
            result["projector"] = json.loads(STATUS_PATH.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            result["projector"] = None
        return result


def require_guardian(key):
    expected = os.getenv('BARCO_GUARDIAN_TOKEN', '')
    if len(expected) < 32 or not hmac.compare_digest(key.encode(), expected.encode()):
        raise HTTPException(401, 'Guardian authorization required')


@app.post('/maintenance/drain')
def prepare_restart(x_guardian_key: str = Header(default='')):
    global maintenance_until
    require_guardian(x_guardian_key)
    with state_lock:
        if (state['status'] not in ('idle', 'success', 'failed', 'cancelled')
                or timer_state['status'] in ('preparing', 'waiting', 'resuming')):
            raise HTTPException(409, 'Active, delayed or interrupted job: restart refused')
        if recovery.read().get('status') == 'active':
            raise HTTPException(409, 'Unresolved recovery journal: restart refused')
        maintenance_until = time.monotonic() + 30
        return {'status': 'draining', 'expires_in': 30}


@app.post('/maintenance/cancel')
def cancel_restart(x_guardian_key: str = Header(default='')):
    global maintenance_until
    require_guardian(x_guardian_key)
    with state_lock:
        maintenance_until = 0.0
    return {'status': 'released'}


@app.post('/maintenance/drain-for-update')
def prepare_update(x_guardian_key: str = Header(default='')):
    global maintenance_until
    prepare_restart(x_guardian_key)
    with state_lock:
        # Installer work can take longer than a simple guardian restart.
        maintenance_until = time.monotonic() + 600
    return {'status': 'draining', 'expires_in': 600}


class ReviewedJob(BaseModel):
    model_config = ConfigDict(extra='forbid', strict=True)
    job_id: str
    confirmation: Literal['REVIEWED_INTERRUPTED_JOB']


@app.post('/maintenance/acknowledge-interrupted')
def acknowledge_interrupted(body: ReviewedJob, x_guardian_key: str = Header(default='')):
    require_guardian(x_guardian_key)
    with state_lock:
        marker = recovery.read()
        if process is not None and process.poll() is None:
            raise HTTPException(409, 'Worker is still alive; review cannot release new jobs')
        if state['status'] != 'interrupted' or marker.get('job_id') != body.job_id or marker.get('status') != 'active':
            raise HTTPException(409, 'Recovery state differs; inspect it again')
        recovery.finish(body.job_id, 'operator_reviewed', reviewed=True)
        state.update(status='idle', job_id=None, action=None, error=None)
    return {'status': 'idle', 'commands_replayed': False}


@app.get('/capabilities')
def capabilities(x_api_key: str = Header(default='')):
    require_api_token(x_api_key)
    return {'manual_confirmation_protocol': 1,
            'guardian_restart_protocol': 1,
            'actions': ['enable-schedule', 'shutdown-and-schedule',
                        'stop-and-disable-schedule', 'stop-and-resume-later']}


@app.post('/player/enable-schedule', status_code=202)
def enable_schedule(x_api_key: str = Header(default='')):
    require_api_token(x_api_key)
    return start_job('enable-schedule', [
        sys.executable, str(PLAYER_CONTROL_SCRIPT), 'enable-schedule'])


@app.post("/player/cancel-resume")
def cancel_resume(x_api_key: str = Header(default="")):
    require_api_token(x_api_key)
    with state_lock:
        if timer_state["status"] == "resuming":
            raise HTTPException(status_code=409, detail="Resume already started")
        cancelled = cancel_timer_locked()
        return {"status": "cancelled" if cancelled else "no_pending_timer"}


@app.post("/player/lamp-and-dowser-off", status_code=202)
def lamp_and_dowser_off(x_api_key: str = Header(default="")):
    require_api_token(x_api_key)
    return start_job("lamp-and-dowser-off", [
        sys.executable, str(PLAYER_CONTROL_SCRIPT), "lamp-and-dowser-off"])


@app.post("/player/stop-and-resume-later", status_code=202)
def stop_and_resume_later(x_api_key: str = Header(default="")):
    require_api_token(x_api_key)
    return start_job("stop-and-resume-later", [
        sys.executable, str(PLAYER_CONTROL_SCRIPT), "stop-and-disable-schedule"])


@app.get("/mail/events")
def get_mail_events(x_api_key: str = Header(default="")):
    require_api_token(x_api_key)
    return {"events": pending_events()}


@app.get("/ingest/report")
def get_ingest_report(x_api_key: str = Header(default="")):
    require_api_token(x_api_key)
    # Cached report only. This endpoint must never open Chrome or start a job.
    from barco.ingest.report import report_text
    path = BASE_DIR / "automation_artifacts" / "ingest_report" / "report.json"
    if not path.exists():
        raise HTTPException(status_code=404, detail="Run Start Ingest Report.cmd on this workstation first")
    try:
        report = json.loads(path.read_text(encoding="utf-8"))
        if report.get("mode") != "report-only":
            raise ValueError("Invalid report mode")
        return {"created_at": report["created_at"], "text": report_text(report)}
    except (OSError, ValueError, KeyError, TypeError, AttributeError):
        raise HTTPException(status_code=503, detail="Cached Ingest report is invalid")


@app.post("/mail/events/{event_id}/ack")
def ack_mail_event(event_id: int, x_api_key: str = Header(default="")):
    require_api_token(x_api_key)
    acknowledge_event(event_id)
    return {"status": "ok"}


@app.post("/run-schedule", status_code=202)
def run_schedule(x_api_key: str = Header(default="")):
    require_api_token(x_api_key)

    if not AUTOMATION_SCRIPT.exists():
        raise HTTPException(status_code=500, detail="Automation script not found")

    return start_job(
        action="run-schedule",
        command=[sys.executable, str(AUTOMATION_SCRIPT)],
    )


@app.post("/player/shutdown-and-schedule", status_code=202)
def shutdown_player_and_enable_schedule(x_api_key: str = Header(default="")):
    require_api_token(x_api_key)

    if not PLAYER_CONTROL_SCRIPT.exists():
        raise HTTPException(status_code=500, detail="Player control script not found")

    return start_job(
        action="shutdown-and-schedule",
        command=[
            sys.executable,
            str(PLAYER_CONTROL_SCRIPT),
            "shutdown-and-schedule",
        ],
    )


@app.post("/player/disable-schedule-and-projector", status_code=202)
def disable_schedule_and_projector(x_api_key: str = Header(default="")):
    require_api_token(x_api_key)

    if not PLAYER_CONTROL_SCRIPT.exists():
        raise HTTPException(status_code=500, detail="Player control script not found")

    return start_job(
        action="disable-schedule-and-projector",
        command=[
            sys.executable,
            str(PLAYER_CONTROL_SCRIPT),
            "disable-schedule-and-projector",
        ],
    )


@app.post("/player/stop-and-disable-schedule", status_code=202)
def stop_player_and_disable_schedule(x_api_key: str = Header(default="")):
    require_api_token(x_api_key)

    if not PLAYER_CONTROL_SCRIPT.exists():
        raise HTTPException(status_code=500, detail="Player control script not found")

    return start_job(
        action="stop-and-disable-schedule",
        command=[
            sys.executable,
            str(PLAYER_CONTROL_SCRIPT),
            "stop-and-disable-schedule",
        ],
    )
