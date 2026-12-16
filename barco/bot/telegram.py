from barco.paths import PROJECT_ROOT, config_path
import asyncio
from contextlib import suppress
from datetime import datetime, timezone
import json
import logging
import os
import sys
from pathlib import Path

import httpx
from barco.monitoring.availability import COMPONENTS, STATES, load_config, poll_availability, state_badge
from barco.observer.notifications import poll_observer
from barco.bot.max_actions import handle_confirmation, poll_results
from barco.guardian.control import telegram_callback as guardian_callback, status_label
from telegram import InlineKeyboardButton, InlineKeyboardMarkup, Update
from telegram.ext import (
    Application,
    CallbackQueryHandler,
    CommandHandler,
    ContextTypes,
)


BASE_DIR = PROJECT_ROOT
BOT_TOKEN = os.getenv("TELEGRAM_BOT_TOKEN", "")
ALLOWED_USER_IDS = {
    int(value.strip())
    for value in os.getenv("TELEGRAM_ALLOWED_USER_IDS", "").split(",")
    if value.strip().isdigit()
}

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s %(levelname)s %(name)s: %(message)s",
)
logging.getLogger("httpx").setLevel(logging.WARNING)
logger = logging.getLogger("barco-telegram-bot")


def load_cinemas():
    with config_path("cinemas.json", BASE_DIR).open(encoding="utf-8") as file:
        return json.load(file)


CINEMAS = load_cinemas()


def is_allowed(update: Update):
    user = update.effective_user
    return bool(user and user.id in ALLOWED_USER_IDS)


async def deny(update: Update):
    user_id = update.effective_user.id if update.effective_user else "unknown"
    logger.warning("Denied Telegram user: %s", user_id)
    if update.callback_query:
        await update.callback_query.answer("Нет доступа", show_alert=True)
    elif update.effective_message:
        await update.effective_message.reply_text("Нет доступа.")


ACTIONS = {
    "run": ("Сформировать расписание", "/run-schedule",
            "Сформировать расписание из Excel."),
    "lamp_off": ("Выключить лампу и закрыть заслонку", "/player/lamp-and-dowser-off",
                 "Закрыть заслонку и выключить лампу. Фильм и очередь не изменяются. "
                 "Включённая очередь может снова включить оборудование."),
    "stop_disable": ("Остановить показ и отключить очередь", "/player/stop-and-disable-schedule",
                     "Отключить очередь, остановить фильм, закрыть заслонку и выключить лампу."),
    "shutdown_schedule": ("Остановить показ и включить очередь", "/player/shutdown-and-schedule",
                          "Отключить очередь, остановить фильм, закрыть заслонку, выключить лампу "
                          "и снова включить очередь. Расписание сможет автоматически выполнять сеансы."),
    "resume_later": ("Остановить показ — очередь через 15 минут", "/player/stop-and-resume-later",
                     "Отключить очередь, остановить фильм, закрыть заслонку и выключить лампу. "
                     "Через 15 минут после успешной остановки включить очередь. "
                     "Это разрешает автоматическое выполнение расписания. Таймер можно отменить."),
    # Old Telegram messages retain their original meaning.
    "disable_projector": ("Отключить очередь и проектор (старая команда)",
                          "/player/disable-schedule-and-projector",
                          "Отключить очередь, закрыть заслонку и выключить лампу без Stop."),
}
MENU_ACTIONS = ("run", "lamp_off", "stop_disable", "shutdown_schedule", "resume_later")


def main_keyboard():
    rows = [[InlineKeyboardButton(ACTIONS[key][0], callback_data=f"{key}_menu")]
            for key in MENU_ACTIONS]
    rows.extend([
        [InlineKeyboardButton("Отменить включение очереди", callback_data="cancel_resume_menu")],
        [InlineKeyboardButton("Статус", callback_data="status_menu")],
        [InlineKeyboardButton("Доступность кинотеатров", callback_data="availability")],
        [InlineKeyboardButton("Отчёт торрентов и Ingest", callback_data="ingest_report_menu")],
        [InlineKeyboardButton("Восстановление API", callback_data="guardian_menu")],
    ])
    return InlineKeyboardMarkup(rows)


def cinema_keyboard(action):
    rows = [
        [InlineKeyboardButton(config["label"], callback_data=f"{action}:{key}")]
        for key, config in CINEMAS.items()
    ]
    rows.append([InlineKeyboardButton("Назад", callback_data="main")])
    return InlineKeyboardMarkup(rows)


def get_cinema_credentials(cinema_key):
    cinema = CINEMAS.get(cinema_key)
    if not cinema:
        raise ValueError("Кинотеатр не найден")

    api_token = os.getenv(cinema["api_token_env"], "")
    if not api_token:
        raise RuntimeError(
            f"Не задана переменная {cinema['api_token_env']} для {cinema['label']}"
        )
    return cinema, api_token


async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_allowed(update):
        await deny(update)
        return
    await update.effective_message.reply_text(
        "Управление расписанием Barco", reply_markup=main_keyboard()
    )


async def whoami(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user = update.effective_user
    if user:
        await update.effective_message.reply_text(f"Ваш Telegram user ID: {user.id}")


def format_cinema_status(label, payload):
    lines = [f"Статус {label}: {status_label(payload.get('status'))}",
             f"Операция: {payload.get('action') or 'не указана'}",
             f"Job ID: {payload.get('job_id') or 'нет'}",
             f"Код завершения: {payload.get('exit_code')}"]
    timer = payload.get("timer", {})
    timer_label = {'idle': 'Не активен', 'preparing': 'Подготовка', 'waiting': 'Ожидание',
                   'resuming': 'Включение очереди', 'completed': 'Завершён', 'failed': 'Ошибка',
                   'cancelled': 'Отменён', 'interrupted': 'Прерван', 'expired': 'Истёк'}
    lines.append(f"Таймер: {timer_label.get(timer.get('status'), 'Не подтверждён / не поддерживается')}")
    if timer.get("status") in ("waiting", "resuming") and timer.get("resume_at"):
        lines.append(f"Включение очереди: {timer['resume_at']}")
    observation = payload.get("projector")
    if observation:
        status = observation["state"]
        lines.extend([
            f"Последняя проверка (не онлайн): {observation['observed_at']}",
            f"Лампа: {'включена' if status['lampOn'] else 'выключена'}",
            f"Заслонка: {'закрыта' if status['dowserClosed'] else 'открыта'}",
            f"Очередь: {'включена' if status['playerMode'] == 1 else 'выключена'}",
            f"Воспроизведение: {'остановлено' if status['playerState'] in (0, 4) else 'не остановлено'}",
        ])
    if payload.get("error"):
        lines.append(f"Ошибка: {payload['error']}")
    return "\n".join(lines)


async def button(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_allowed(update):
        await deny(update)
        return
    query = update.callback_query
    if query.data.startswith('mx:'):
        await handle_confirmation(update, get_cinema_credentials, ALLOWED_USER_IDS)
        return
    if query.data.startswith('gc:'):
        await guardian_callback(update, CINEMAS)
        return
    await query.answer()
    action = query.data
    if action == 'guardian_menu':
        await query.edit_message_text('Агент восстановления API. Не управляет проектором.',
            reply_markup=InlineKeyboardMarkup([
                [InlineKeyboardButton('Статус агента', callback_data='guardian_status_menu')],
                [InlineKeyboardButton('Запустить API', callback_data='guardian_start_menu')],
                [InlineKeyboardButton('Перезапустить свободный API', callback_data='guardian_restart_menu')],
                [InlineKeyboardButton('Назад', callback_data='main')]]))
        return
    if action in ('guardian_status_menu','guardian_start_menu','guardian_restart_menu'):
        selected = action.split('_')[1]
        await query.edit_message_text('Выберите кинотеатр с установленным агентом восстановления:',
                                     reply_markup=cinema_keyboard('gc:' + selected))
        return
    if action == "availability":
        await query.edit_message_text(availability_text(), reply_markup=main_keyboard())
        return
    if action == "main":
        await query.edit_message_text("Управление Barco", reply_markup=main_keyboard())
        return
    if action.endswith("_menu"):
        key = action[:-5]
        if key in ACTIONS or key in ("status", "cancel_resume", "ingest_report"):
            await query.edit_message_text("Выберите кинотеатр:",
                reply_markup=cinema_keyboard(key if key in ("status", "ingest_report") else key + "_confirm"))
        return
    if ":" not in action:
        await query.edit_message_text("Неизвестная команда. Откройте /start.")
        return
    command, cinema_key = action.split(":", 1)
    cinema = CINEMAS.get(cinema_key)
    if not cinema:
        await query.edit_message_text("Кинотеатр не найден.")
        return
    if command == "confirm":  # Older schedule menu.
        command = "run_confirm"
    if command.endswith("_confirm"):
        key = command[:-8]
        if key not in ACTIONS and key != "cancel_resume":
            await query.edit_message_text("Неизвестная команда.")
            return
        description = ("Отменить отложенное включение очереди. Лампа, заслонка и фильм "
                       "не изменятся." if key == "cancel_resume" else ACTIONS[key][2])
        await query.edit_message_text(
            f"Выполнить в кинотеатре {cinema['label']}?\n\n{description}",
            reply_markup=InlineKeyboardMarkup([
                [InlineKeyboardButton("Подтвердить", callback_data=f"{key}:{cinema_key}")],
                [InlineKeyboardButton("Отмена", callback_data="main")],
            ]))
        return
    try:
        cinema, api_token = get_cinema_credentials(cinema_key)
        headers = {"X-API-Key": api_token}
        async with httpx.AsyncClient(timeout=15) as client:
            base = cinema["api_url"].rstrip("/")
            if command == "status":
                response = await client.get(base + "/status", headers=headers)
            elif command == "ingest_report":
                response = await client.get(base + "/ingest/report", headers=headers)
            elif command == "cancel_resume":
                response = await client.post(base + "/player/cancel-resume", headers=headers)
            elif command in ACTIONS:
                response = await client.post(base + ACTIONS[command][1], headers=headers)
            else:
                raise ValueError("Неизвестная команда")
        payload = response.json()
        if response.status_code >= 400:
            text = f"Ошибка {cinema['label']}: HTTP {response.status_code}\n{payload}"
        elif command == "status":
            text = format_cinema_status(cinema["label"], payload)
        elif command == "ingest_report":
            full = (f"Сохранённый отчёт: {payload['created_at']}\n"
                    "Это не проверка в реальном времени.\n\n" + payload["text"])
            parts = split_mail_digest(full, limit=3400)
            text = parts[0]
            if len(parts) > 1:
                text += "\nПродолжение: automation_artifacts/ingest_report/report.txt на ПК кинотеатра."
        elif command == "cancel_resume":
            text = (f"{cinema['label']}: " + ("включение очереди отменено."
                    if payload.get("status") == "cancelled" else "нет ожидающего таймера."))
        else:
            text = (f"Команда принята: {cinema['label']}\n{ACTIONS[command][0]}\n"
                    f"Job ID: {payload.get('job_id')}\n"
                    "Выполнение ещё не подтверждено. Результат — кнопка «Статус».")
        await query.edit_message_text(text, reply_markup=main_keyboard())
    except (httpx.HTTPError, RuntimeError, ValueError) as error:
        logger.exception("Telegram command failed")
        await query.edit_message_text(f"Не удалось выполнить команду: {error}")


def mail_digest(label, events):
    sections = {
        "Дополнительные материалы — проверьте вручную": [],
        "Торренты и импорт — режим отчёта": [],
        "Ошибки и отложенная обработка": [],
        "Ключи KDM": [],
        "Фильмы": [],
        "Очистка диска": [],
        "Другие события": [],
    }
    seen = set()
    for event in events:
        text = event["text"]
        prefix = label + ": "
        if text.startswith(prefix):
            text = text[len(prefix):]
        if text in seen:
            continue
        seen.add(text)
        lowered = text.lower()
        if "есть ссылки на дополнительные материалы" in lowered:
            category = "Дополнительные материалы — проверьте вручную"
        elif lowered.startswith("отчёт импорта"):
            category = "Торренты и импорт — режим отчёта"
        elif any(word in lowered for word in ("ошибка", "не обработано", "отложена", "недоступен")):
            category = "Ошибки и отложенная обработка"
        elif "kdm:" in lowered:
            category = "Ключи KDM"
        elif lowered.startswith("очистка:"):
            category = "Очистка диска"
        elif any(word in lowered for word in ("торрент", "загрузка", "загрузки", "qbittorrent")):
            category = "Фильмы"
        else:
            category = "Другие события"
        sections[category].append(text)
    lines = [f"Почта — {label}", f"Сводка: {len(seen)} событий"]
    for title, items in sections.items():
        if items:
            lines.extend(["", f"{title} ({len(items)}):"])
            lines.extend("• " + item for item in items)
    return "\n".join(lines), len(sections["Дополнительные материалы — проверьте вручную"])


def mail_events_settling(events, now=None):
    """Wait briefly for adjacent events from the same mail scan before sending its digest."""
    timestamps = []
    for event in events:
        try:
            stamp = datetime.fromisoformat(event["created_at"].replace("Z", "+00:00"))
            if stamp.tzinfo is not None:
                timestamps.append(stamp)
        except (KeyError, TypeError, ValueError):
            pass
    if not timestamps:
        return False
    age = ((now or datetime.now(timezone.utc)) - max(timestamps)).total_seconds()
    return 0 <= age < 30


def split_mail_digest(text, limit=3900):
    """Keep complete lines when possible and respect Telegram's UTF-16 text limit."""
    parts = []
    while text:
        used = 0
        end = 0
        for character in text:
            units = 2 if ord(character) > 0xFFFF else 1
            if used + units > limit:
                break
            used += units
            end += 1
        if end < len(text):
            line_break = text.rfind("\n", 0, end)
            if line_break > 0:
                end = line_break + 1
        parts.append(text[:end])
        text = text[end:]
    return parts


async def deliver_mail_digest(application, label, events):
    text, _ = mail_digest(label, events)
    parts = split_mail_digest(text)
    for user_id in sorted(ALLOWED_USER_IDS):
        for index, part in enumerate(parts, 1):
            prefix = f"Часть {index}/{len(parts)}\n" if len(parts) > 1 else ""
            await application.bot.send_message(user_id, prefix + part)


async def poll_mail_events(application):
    async with httpx.AsyncClient(timeout=10, trust_env=False) as client:
        while True:
            for cinema_key, configured in CINEMAS.items():
                if not configured.get("mail_events_enabled", False) or not ALLOWED_USER_IDS:
                    continue
                try:
                    cinema, token = get_cinema_credentials(cinema_key)
                    base = cinema["api_url"].rstrip("/")
                    headers = {"X-API-Key": token}
                    response = await client.get(base + "/mail/events", headers=headers)
                    response.raise_for_status()
                    events = response.json()["events"]
                    if not events or mail_events_settling(events):
                        continue
                    await deliver_mail_digest(application, cinema["label"], events)
                    for event in events:
                        ack = await client.post(base + f"/mail/events/{int(event['id'])}/ack", headers=headers)
                        ack.raise_for_status()
                except Exception as error:
                    # Raw HTTP/Telegram exceptions may include tokens in URLs.
                    logger.warning("Mail events unavailable for %s (%s)", cinema_key, type(error).__name__)
            await asyncio.sleep(60)


def availability_text():
    path = BASE_DIR / "automation_artifacts" / "availability_state.json"
    if not path.exists():
        return "Мониторинг ещё не выполнил первую проверку."
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
        labels = {key: value["label"] for key, value in CINEMAS.items()}
        labels.update({key: value["label"] for key, value in load_config().get("extra_computers", {}).items()})
        labels["local"] = "Mac мониторинга"
        config = load_config()
        lines = [f"Последняя проверка: {data['last_check']}",
                 f"Интервал проверок: {config['interval_seconds'] // 60} мин.",
                 "Сохранённые результаты, не проверка в реальном времени:"]
        groups = {}
        for key, item in data["states"].items():
            site, component = key.split(":", 1)
            value = item["stable"] or item["candidate"]
            groups.setdefault(site, []).append((component, value))
        for site, components in groups.items():
            lines.extend(['', labels.get(site, site)])
            for component, value in components:
                lines.append(f"{state_badge(value)} {COMPONENTS[component]}: {STATES.get(value, 'ожидание проверки')}")
        local = data["states"].get("local:network", {})
        if local.get("candidate") != "up":
            lines.append("Проблема на Mac: результаты кинотеатров могут быть устаревшими.")
        lines.append("Доступность TCP не подтверждает готовность к показу.")
        return "\n".join(lines)
    except (OSError, ValueError, KeyError, TypeError):
        return "Не удалось прочитать результаты мониторинга. Проверьте availability_monitor.log."


async def availability(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_allowed(update):
        await deny(update)
        return
    await update.effective_message.reply_text(availability_text())


async def start_mail_polling(application):
    application.bot_data['max_result_task'] = asyncio.create_task(poll_results(get_cinema_credentials))
    application.bot_data["max_observer_task"] = asyncio.create_task(
        poll_observer(application, ALLOWED_USER_IDS))
    application.bot_data["mail_event_task"] = asyncio.create_task(poll_mail_events(application))
    application.bot_data["availability_task"] = asyncio.create_task(
        poll_availability(application, CINEMAS, ALLOWED_USER_IDS))


async def stop_mail_polling(application):
    tasks = [application.bot_data.get(key) for key in (
        "mail_event_task", "availability_task", "max_observer_task", "max_result_task")]
    for task in tasks:
        if task:
            task.cancel()
    for task in tasks:
        if task:
            with suppress(asyncio.CancelledError):
                await task


def run_bot():
    if not BOT_TOKEN:
        raise RuntimeError("TELEGRAM_BOT_TOKEN is not configured")
    if not ALLOWED_USER_IDS:
        logger.warning(
            "TELEGRAM_ALLOWED_USER_IDS is empty; only /whoami can be used"
        )

    application = (Application.builder().token(BOT_TOKEN)
                   .post_init(start_mail_polling).post_stop(stop_mail_polling).build())
    application.add_handler(CommandHandler("start", start))
    application.add_handler(CommandHandler("whoami", whoami))
    application.add_handler(CommandHandler("availability", availability))
    application.add_handler(CallbackQueryHandler(button))
    application.run_polling(allowed_updates=Update.ALL_TYPES)


def main():
    if sys.platform != 'darwin':
        return run_bot()
    import fcntl
    directory = PROJECT_ROOT / 'automation_artifacts' / 'services'
    directory.mkdir(parents=True, exist_ok=True)
    with (directory / 'telegram.lock').open('a+b') as handle:
        try:
            fcntl.flock(handle, fcntl.LOCK_EX | fcntl.LOCK_NB)
        except BlockingIOError:
            logger.warning('Telegram bot is already running; duplicate refused')
            return
        return run_bot()


if __name__ == "__main__":
    main()
