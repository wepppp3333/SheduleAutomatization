import hmac
import os
import subprocess
import sys
import threading
from datetime import datetime
from pathlib import Path
from uuid import uuid4

from fastapi import FastAPI, Header, HTTPException

from mail_agent import acknowledge_event, pending_events


BASE_DIR = Path(__file__).resolve().parent
AUTOMATION_SCRIPT = BASE_DIR / "barco_open_chrome.py"
PLAYER_CONTROL_SCRIPT = BASE_DIR / "barco_player_control.py"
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


def require_api_token(x_api_key: str):
    if not API_TOKEN:
        raise HTTPException(
            status_code=503,
            detail="BARCO_API_TOKEN is not configured on this computer",
        )
    if not hmac.compare_digest(x_api_key, API_TOKEN):
        raise HTTPException(status_code=401, detail="Invalid API token")


def run_automation(job_id: str, command: list[str]):
    global process

    try:
        process = subprocess.Popen(
            command,
            cwd=BASE_DIR,
        )
        exit_code = process.wait()
        with state_lock:
            state["status"] = "success" if exit_code == 0 else "failed"
            state["exit_code"] = exit_code
    except Exception as error:
        with state_lock:
            state["status"] = "failed"
            state["error"] = str(error)
    finally:
        with state_lock:
            state["finished_at"] = datetime.now().isoformat(timespec="seconds")
        process = None


def start_job(action: str, command: list[str]):
    with state_lock:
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

    worker = threading.Thread(
        target=run_automation,
        args=(job_id, command),
        daemon=True,
    )
    worker.start()
    return {"status": "started", "job_id": job_id, "action": action}


@app.get("/health")
def health():
    return {
        "status": "ok",
        "computer": os.environ.get("COMPUTERNAME", "unknown"),
    }


@app.get("/status")
def get_status(x_api_key: str = Header(default="")):
    require_api_token(x_api_key)
    with state_lock:
        return dict(state)


@app.get("/mail/events")
def get_mail_events(x_api_key: str = Header(default="")):
    require_api_token(x_api_key)
    return {"events": pending_events()}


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
