from barco.paths import CODE_ROOT, PROJECT_ROOT, config_path
import argparse
import atexit
import json
import os
import sys
import time
import traceback
from datetime import datetime
from pathlib import Path

from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait


BASE_DIR = PROJECT_ROOT
ARTIFACTS_DIR = BASE_DIR / "automation_artifacts"
LOG_PATH = ARTIFACTS_DIR / "barco_player_control.log"
DEFAULT_BARCO_URL = "https://192.168.100.2:43744"

PLAYER_MODE_NORMAL = 0
PLAYER_MODE_SCHEDULER = 1
PLAYER_STATE_CLEARED = 0
PLAYER_STATE_STOPPED = 4
# Observed on Shikhazany after changeMode. Its firmware-specific name is
# unverified; never treat it as stopped or safe for timer resume.
PLAYER_STATE_OBSERVED_5 = 5
KNOWN_PLAYER_STATES = frozenset(range(5)) | {PLAYER_STATE_OBSERVED_5}


class Tee:
    def __init__(self, *streams):
        self.streams = streams

    def write(self, data):
        for stream in self.streams:
            if not stream.closed:
                stream.write(data)
                stream.flush()

    def flush(self):
        for stream in self.streams:
            if not stream.closed:
                stream.flush()


def configure_logging():
    ARTIFACTS_DIR.mkdir(parents=True, exist_ok=True)
    original_stdout = sys.stdout
    original_stderr = sys.stderr
    log_file = LOG_PATH.open("a", encoding="utf-8")
    sys.stdout = Tee(original_stdout, log_file)
    sys.stderr = Tee(original_stderr, log_file)
    print(f"\n===== Player control run: {datetime.now():%Y-%m-%d %H:%M:%S} =====")

    def close_log():
        sys.stdout = original_stdout
        sys.stderr = original_stderr
        if not log_file.closed:
            log_file.close()

    atexit.register(close_log)
    return close_log


def build_driver(headless=False):
    options = Options()
    if headless:
        options.add_argument("--headless=new")
        options.add_argument("--window-size=1600,1000")
    options.add_argument("--start-maximized")
    options.add_argument("--disable-blink-features=AutomationControlled")
    options.add_argument("--ignore-certificate-errors")

    candidates = []
    if os.getenv("CHROMEDRIVER_PATH"):
        candidates.append(Path(os.environ["CHROMEDRIVER_PATH"]))
    candidates.append(CODE_ROOT / "drivers" / "chromedriver-win64" / "chromedriver.exe")

    for candidate in candidates:
        if not candidate.exists():
            continue
        try:
            print(f"Запуск ChromeDriver: {candidate}")
            return webdriver.Chrome(service=Service(str(candidate)), options=options)
        except Exception as error:
            print(f"ChromeDriver {candidate} не запустился: {error}")

    print("Запуск Chrome через Selenium Manager")
    return webdriver.Chrome(options=options)


def wait_for_model(driver, timeout=20):
    WebDriverWait(driver, timeout).until(
        lambda current: current.execute_script(
            "return typeof window.g_MainStatusModel !== 'undefined' && "
            "window.g_MainStatusModel !== null;"
        )
    )


def main_status(driver):
    wait_for_model(driver)
    status = driver.execute_script(
        """
const model = window.g_MainStatusModel;
return {
    playerMode: model.get('playerMode'),
    playerState: model.get('playerState'),
    lampOn: model.get('isProjectorLampOn'),
    dowserClosed: model.get('isProjectorDowserClosed')
};
"""
    )
    if (
        not isinstance(status, dict)
        or type(status.get("playerMode")) is not int
        or status["playerMode"] not in (PLAYER_MODE_NORMAL, PLAYER_MODE_SCHEDULER)
        or type(status.get("playerState")) is not int
        or status["playerState"] not in KNOWN_PLAYER_STATES
        or type(status.get("lampOn")) is not bool
        or type(status.get("dowserClosed")) is not bool
    ):
        raise RuntimeError(f"Неизвестное состояние проектора: {status}")
    return status


def wait_for_status(driver, predicate, description, timeout=30):
    def condition(current):
        status = main_status(current)
        return status if predicate(status) else False

    status = WebDriverWait(driver, timeout, poll_frequency=0.5).until(condition)
    print(f"Подтверждено: {description}. Состояние: {status}")
    return status


def send_sms_command(driver, method, *parameters, timeout=20):
    driver.set_script_timeout(timeout)
    raw_result = driver.execute_async_script(
        """
const method = arguments[0];
const parameters = arguments[1];
const done = arguments[arguments.length - 1];

if (!window.SmsComm || typeof window.SmsComm[method] !== 'function') {
    done(JSON.stringify({success: false, clientError: 'SmsComm method unavailable'}));
    return;
}

const callback = {
    callback: function(raw) {
        done(typeof raw === 'string' ? raw : JSON.stringify(raw));
    }
};

try {
    window.SmsComm[method].apply(window.SmsComm, parameters.concat([callback]));
} catch (error) {
    done(JSON.stringify({success: false, clientError: String(error)}));
}
""",
        method,
        list(parameters),
    )

    try:
        result = json.loads(raw_result) if isinstance(raw_result, str) else raw_result
    except json.JSONDecodeError as error:
        raise RuntimeError(f"Некорректный ответ команды {method}: {raw_result}") from error

    if not isinstance(result, dict) or not result.get("success"):
        raise RuntimeError(f"Команда {method} завершилась ошибкой: {result}")
    print(f"Команда {method} выполнена: {result}")
    return result


def login(driver, base_url):
    username = os.getenv("BARCO_USERNAME", "admin")
    password = os.getenv("BARCO_PASSWORD", "Admin1234")

    driver.get(base_url)
    wait = WebDriverWait(driver, 20)
    username_input = wait.until(lambda current: current.find_element(By.ID, "loginUsername"))
    password_input = wait.until(lambda current: current.find_element(By.ID, "loginPass"))
    username_input.send_keys(username)
    password_input.send_keys(password)
    driver.find_element(By.ID, "loginSubmit").click()
    wait_for_model(driver)
    print("Авторизация Barco выполнена")


def unlock_controls_if_needed(driver):
    try:
        lock = driver.find_element(By.ID, "lockApp")
        if "lockAppRed" in lock.get_attribute("class").split():
            lock.click()
            WebDriverWait(driver, 10).until(
                lambda current: "lockAppRed"
                not in current.find_element(By.ID, "lockApp").get_attribute("class").split()
            )
            print("Панель управления разблокирована")
    except Exception as error:
        print(f"Проверка блокировки пропущена: {error}")


def disable_scheduler(driver, status):
    status = main_status(driver)
    if status["playerMode"] == PLAYER_MODE_SCHEDULER:
        send_sms_command(driver, "changeMode", PLAYER_MODE_NORMAL)
        return wait_for_status(
            driver,
            lambda value: value["playerMode"] == PLAYER_MODE_NORMAL,
            "Scheduler выключен",
        )
    print("Scheduler уже выключен")
    return status


def stop_player(driver, status):
    status = main_status(driver)
    if status["playerState"] in (PLAYER_STATE_CLEARED, PLAYER_STATE_STOPPED):
        print("Player уже остановлен или очищен")
        return status

    send_sms_command(driver, "stop")
    return wait_for_status(
        driver,
        lambda value: value["playerState"] in (
            PLAYER_STATE_CLEARED,
            PLAYER_STATE_STOPPED,
        ),
        "воспроизведение остановлено",
    )


def close_dowser(driver, status):
    status = main_status(driver)
    if not status["dowserClosed"]:
        send_sms_command(driver, "setDowser", True)
        return wait_for_status(
            driver,
            lambda value: value["dowserClosed"],
            "заслонка закрыта",
        )
    print("Заслонка уже закрыта")
    return status


def turn_lamp_off(driver, status):
    status = main_status(driver)
    if status["lampOn"]:
        send_sms_command(driver, "setLamp", False)
        return wait_for_status(
            driver,
            lambda value: not value["lampOn"],
            "лампа выключена",
            timeout=60,
        )
    print("Лампа уже выключена")
    return status


def enable_scheduler(driver, status):
    status = main_status(driver)
    if status["playerMode"] != PLAYER_MODE_SCHEDULER:
        send_sms_command(driver, "changeMode", PLAYER_MODE_SCHEDULER)
        return wait_for_status(
            driver,
            lambda value: value["playerMode"] == PLAYER_MODE_SCHEDULER,
            "Scheduler включен",
        )
    print("Scheduler уже включен")
    return status


def prepare_control(driver):
    unlock_controls_if_needed(driver)
    status = main_status(driver)
    print(f"Начальное состояние: {status}")
    return status


def lamp_and_dowser_off(driver):
    status = prepare_control(driver)
    status = close_dowser(driver, status)
    status = turn_lamp_off(driver, status)
    status = main_status(driver)
    if status["lampOn"] or not status["dowserClosed"]:
        raise RuntimeError(f"Небезопасное итоговое состояние: {status}")
    print(f"Операция завершена успешно. Итоговое состояние: {status}")


def fresh_main_status(driver, timeout=60):
    """Require a successful model read, not the model's constructor defaults."""
    wait_for_model(driver)
    driver.set_script_timeout(timeout + 5)
    result = driver.execute_async_script("""
const seconds = arguments[0];
const done = arguments[arguments.length - 1];
const model = window.g_MainStatusModel;
let finished = false;
let timer;
let retry;
let failure = 'no_background_sync';
let attempts = 0;
function finish(ok) {
    if (finished) return;
    finished = true;
    clearTimeout(timer);
    clearTimeout(retry);
    if (model && model.off) model.off('sync', synced);
    done(ok ? true : failure);
}
function synced() {
    if (window.g_MainStatusModel === model) finish(true);
    else failure = 'model_replaced';
}
timer = setTimeout(() => finish(false), seconds * 1000);
if (!model || typeof model.on !== 'function') {
    failure = 'model_sync_unavailable'; finish(false); return;
}
model.on('sync', synced);
// Backbone fetch is read-only. Never invoke SMS control methods to refresh state.
function failed(_model, response) {
    if (finished) return;
    const status = response && response.status;
    failure = Number.isInteger(status) && status >= 0 && status <= 599
        ? 'get_http_' + status : 'get_failed';
    if (attempts < 3) retry = setTimeout(fetchStatus, 2000);
}
function fetchStatus() {
    if (finished || window.g_MainStatusModel !== model) return;
    try {
        const raw = typeof model.url === 'function' ? model.url() : model.url;
        if (raw && typeof model.fetch === 'function') {
            const url = new URL(raw, window.location.href);
            if (url.origin === window.location.origin) {
                attempts++;
                model.fetch({type: 'GET', success: synced, error: failed});
            }
        }
    } catch (_) {
        // A failed explicit read is not proof that the page's own poll failed.
        failure = 'get_exception';
    }
}
fetchStatus();
""", timeout)
    if result is not True:
        reason = result if isinstance(result, str) and result in {
            'no_background_sync', 'model_replaced', 'model_sync_unavailable', 'get_exception', 'get_failed',
        } else 'unconfirmed'
        if isinstance(result, str) and result.startswith('get_http_') and result[9:].isascii() and result[9:].isdigit() and len(result) <= 12:
            reason = result
        raise RuntimeError(f'Свежий ответ Barco не подтверждён ({reason}); команда переключения не отправлена на этом шаге.')
    return main_status(driver)


def resume_scheduler(driver):
    status = fresh_main_status(driver)
    if status['playerMode'] == PLAYER_MODE_SCHEDULER:
        print('Очередь уже включена, повторное действие не требуется.')
        return status
    status = prepare_control(driver)
    if status['playerMode'] == PLAYER_MODE_SCHEDULER:
        print('Очередь уже включена, повторное действие не требуется.')
        return status
    # Do not resume after an operator has restarted playback or equipment.
    if (status["lampOn"] or not status["dowserClosed"]
            or status["playerState"] not in (PLAYER_STATE_CLEARED, PLAYER_STATE_STOPPED)):
        raise RuntimeError(f"Состояние изменилось; включение очереди отменено: {status}")
    enable_scheduler(driver, status)


def shutdown_and_schedule(driver):
    status = prepare_control(driver)
    status = disable_scheduler(driver, status)
    status = stop_player(driver, status)
    status = close_dowser(driver, status)
    status = turn_lamp_off(driver, status)
    status = enable_scheduler(driver, status)

    if (
        status["playerMode"] != PLAYER_MODE_SCHEDULER
        or status["lampOn"]
        or not status["dowserClosed"]
    ):
        raise RuntimeError(f"Небезопасное итоговое состояние: {status}")
    print(f"Операция завершена успешно. Итоговое состояние: {status}")


def disable_schedule_and_projector(driver):
    status = prepare_control(driver)
    status = disable_scheduler(driver, status)
    status = close_dowser(driver, status)
    status = turn_lamp_off(driver, status)

    if (
        status["playerMode"] == PLAYER_MODE_SCHEDULER
        or status["lampOn"]
        or not status["dowserClosed"]
    ):
        raise RuntimeError(f"Небезопасное итоговое состояние: {status}")
    print(f"Операция завершена успешно. Итоговое состояние: {status}")


def stop_and_disable_schedule(driver):
    status = prepare_control(driver)
    status = disable_scheduler(driver, status)
    status = stop_player(driver, status)
    status = close_dowser(driver, status)
    status = turn_lamp_off(driver, status)

    if (
        status["playerMode"] == PLAYER_MODE_SCHEDULER
        or status["playerState"] not in (PLAYER_STATE_CLEARED, PLAYER_STATE_STOPPED)
        or status["lampOn"]
        or not status["dowserClosed"]
    ):
        raise RuntimeError(f"Небезопасное итоговое состояние: {status}")
    print(f"Операция завершена успешно. Итоговое состояние: {status}")


def enable_schedule_only(driver):
    status = fresh_main_status(driver)
    if status['playerMode'] != PLAYER_MODE_SCHEDULER:
        send_sms_command(driver, 'changeMode', PLAYER_MODE_SCHEDULER)
        wait_for_status(
            driver,
            lambda value: value['playerMode'] == PLAYER_MODE_SCHEDULER,
            'Scheduler включен',
        )
        status = fresh_main_status(driver)
    if status['playerMode'] != PLAYER_MODE_SCHEDULER:
        raise RuntimeError('Scheduler enable was not confirmed')
    print('Scheduler включён; команды Stop, лампы и заслонки не отправлялись.')


def parse_args():
    parser = argparse.ArgumentParser(description="Barco player and projector control")
    parser.add_argument(
        "action",
        choices=[
            "lamp-and-dowser-off",
            "resume-scheduler",
            "enable-schedule",
            "shutdown-and-schedule",
            "disable-schedule-and-projector",
            "stop-and-disable-schedule",
        ],
        help="Safe projector control action",
    )
    return parser.parse_args()


def main():
    args = parse_args()
    close_log = configure_logging()
    driver = None
    try:
        base_url = os.getenv("BARCO_URL", DEFAULT_BARCO_URL).rstrip("/")
        driver = build_driver()
        login(driver, base_url)
        if args.action == "lamp-and-dowser-off":
            lamp_and_dowser_off(driver)
        elif args.action == "resume-scheduler":
            resume_scheduler(driver)
        elif args.action == "enable-schedule":
            enable_schedule_only(driver)
        elif args.action == "shutdown-and-schedule":
            shutdown_and_schedule(driver)
        elif args.action == "disable-schedule-and-projector":
            disable_schedule_and_projector(driver)
        elif args.action == "stop-and-disable-schedule":
            stop_and_disable_schedule(driver)
        status = main_status(driver)
        status_path = os.getenv("BARCO_STATUS_PATH")
        if status_path:
            destination = Path(status_path)
            temporary = destination.with_suffix(".tmp")
            temporary.write_text(json.dumps({
                "observed_at": datetime.now().astimezone().isoformat(),
                "state": status,
            }), encoding="utf-8")
            temporary.replace(destination)
    except Exception:
        print("Необработанная ошибка управления Barco:")
        traceback.print_exc()
        if driver is not None:
            screenshot_path = ARTIFACTS_DIR / "barco_player_control_error.png"
            try:
                driver.save_screenshot(str(screenshot_path))
                print(f"Скриншот ошибки: {screenshot_path}")
            except Exception as screenshot_error:
                print(f"Не удалось сохранить скриншот: {screenshot_error}")
        raise
    finally:
        if driver is not None:
            driver.quit()
        close_log()


if __name__ == "__main__":
    main()
