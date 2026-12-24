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
    return validate_main_status(status)


def validate_main_status(status):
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
    """Read the same status RPC as the Barco UI, not Backbone defaults."""
    wait_for_model(driver)
    driver.set_script_timeout(timeout + 5)
    result = driver.execute_async_script("""
const done = arguments[arguments.length - 1];
const model = window.g_MainStatusModel;
let finished = false;
let retry;
let reason = 'status_timeout';
function finish(value) {
    if (finished) return;
    finished = true;
    clearTimeout(deadline);
    clearTimeout(retry);
    done(value);
}
const deadline = setTimeout(() => finish(reason), arguments[0] * 1000);
function again(code) {
    reason = code;
    retry = setTimeout(read, 2000);
}
function read() {
    if (finished) return;
    if (window.g_MainStatusModel !== model) { finish('model_replaced'); return; }
    if (!window.SmsComm || typeof window.SmsComm.getMainStatus !== 'function') {
        again('read_method_unavailable'); return;
    }
    try {
        window.SmsComm.getMainStatus({callback(raw) {
            if (finished) return;
            if (window.g_MainStatusModel !== model) { finish('model_replaced'); return; }
            let response;
            try { response = typeof raw === 'string' ? JSON.parse(raw) : raw; }
            catch (_) { again('invalid_status_json'); return; }
            if (!response || response.success !== true ||
                (response.errorcode !== undefined && response.errorcode !== 0)) {
                if (response && response.errorcode === 1) { finish('session_not_authenticated'); return; }
                again('status_request_rejected'); return;
            }
            const command = response.command;
            const status = command && command.parameters && command.parameters.mainstatus;
            if (!command || command.name !== 'getMainStatus' || !status ||
                !Number.isInteger(status.playerMode) || !Number.isInteger(status.playerState) ||
                typeof status.isProjectorLampOn !== 'boolean' ||
                typeof status.isProjectorDowserClosed !== 'boolean') {
                again('incomplete_mainstatus'); return;
            }
            finish({playerMode: status.playerMode, playerState: status.playerState,
                    lampOn: status.isProjectorLampOn, dowserClosed: status.isProjectorDowserClosed});
        }});
    } catch (_) { again('status_call_exception'); }
}
read();
""", timeout)
    if not isinstance(result, dict):
        reason = result if isinstance(result, str) and result in {
            'status_timeout', 'model_replaced', 'read_method_unavailable', 'invalid_status_json',
            'session_not_authenticated', 'status_request_rejected', 'incomplete_mainstatus',
            'status_call_exception',
        } else 'unconfirmed'
        raise RuntimeError(f'Свежий ответ Barco не подтверждён ({reason}); команда переключения не отправлена на этом шаге.')
    return validate_main_status(result)


def resume_scheduler(driver):
    status = fresh_main_status(driver)
    if status['playerMode'] == PLAYER_MODE_SCHEDULER:
        print('Очередь уже включена, повторное действие не требуется.')
        return status
    unlock_controls_if_needed(driver)
    status = fresh_main_status(driver)
    if status['playerMode'] == PLAYER_MODE_SCHEDULER:
        print('Очередь уже включена, повторное действие не требуется.')
        return status
    # Do not resume after an operator has restarted playback or equipment.
    if (status["lampOn"] or not status["dowserClosed"]
            or status["playerState"] not in (PLAYER_STATE_CLEARED, PLAYER_STATE_STOPPED)):
        raise RuntimeError(f"Состояние изменилось; включение очереди отменено: {status}")
    send_sms_command(driver, 'changeMode', PLAYER_MODE_SCHEDULER)
    wait_for_status(driver, lambda value: value['playerMode'] == PLAYER_MODE_SCHEDULER,
                    'Scheduler включен')
    status = fresh_main_status(driver)
    if status['playerMode'] != PLAYER_MODE_SCHEDULER:
        raise RuntimeError('Scheduler enable was not confirmed')
    return status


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
