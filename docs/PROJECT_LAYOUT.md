# Структура Проекта

## Код И Запуск

Код живёт в пакете `barco/`, а не рядом со стартовыми файлами:

| Раньше в корне | Теперь |
|---|---|
| `automation_server.py` | `barco/api/server.py` |
| `telegram_bot.py` | `barco/bot/telegram.py` |
| `availability_monitor.py` | `barco/monitoring/availability.py` |
| `barco_open_chrome.py` | `barco/scheduler/automation.py` |
| `barco_player_control.py` | `barco/player/control.py` |
| `mail_agent.py`, `mail_content.py` | `barco/mail/agent.py`, `content.py` |
| `barco_ingest.py` | `barco/ingest/browser.py` |
| `ingest_report.py` | `barco/ingest/report.py` |
| `barco_import.py` | `barco/ingest/single.py` |
| `barco_batch_import.py` | `barco/ingest/batch.py` |
| Windows `.cmd` и `.ps1` | `scripts/windows/` |
| Mac-лаунчер | `scripts/macos/` |
| Шаблоны конфигов | `config/examples/` |
| `Рассписание.xlsx` | `data/schedules/Рассписание.xlsx` |
| `NOTES.md` | `docs/archive/NOTES-2026-10.md` |

Корневые Python-файлы расписания/Player и стартовые файлы API/Batch/Mac — только
переходники для прежних ярлыков и API-подпроцессов. Новую логику в них не добавлять.
Корневой `ingest_report.py` сохраняет отложенный импорт отчёта в уже работающем
старом API до его планового перезапуска.
Остальные старые прямые команды заменены командами ниже.

## Пути И Настройки

`barco/paths.py` определяет корень независимо от текущей папки и расположения модуля.
PowerShell использует `scripts/windows/common.ps1` и сам переходит в корень проекта.
У всех кинотеатров могут быть разные пути установки.

Новые конфиги создавайте в `config/mail_agent_config.json` и
`config/ingest_report_config.json`. Шаблоны: `config/examples/`.
Существующие одноимённые конфиги в корне **имеют приоритет** и остаются на месте.
Если конфиги есть в двух местах, используется корневой — не редактируйте другой.
Конфиги API/бота `cinemas.json`, `availability_config.json` пока остаются в корне;
`.env` и `.venv` тоже не перемещаются.

Расписания ищутся сначала в корне (для существующих компьютеров), затем в
`data/schedules/`. Не оставляйте несколько рабочих Excel с одинаковыми префиксами:
выбирается первый подходящий файл. Новый образец не должен подменять расписание
кинотеатра; перед обновлением сохраните свою копию вне проекта.

`automation_artifacts/` не переносится. Здесь общие блокировки, SQLite почты и
уведомлений, журнал импорта, мониторинг и таймеры. Удалять эту папку при обновлении
нельзя: можно потерять защиту от повторного импорта/скачивания.
Папки D:, FTP и ключи задаются конфигом и от перемещения исходников не меняются.

## Обновление Уже Установленного Проекта

1. Сохраните рабочий Excel, `.env` и локальные конфиги в резервную папку вне проекта.
   Не заменяйте конфиги примерами: это сбросит адреса, резервы и разрешения импорта.
2. Остановите окна API, почтового агента, импортера и бот перед обновлением кода.
   Не отменяйте задания Ingest на проекторе — остановка скрипта не отменяет импорт.
3. Выполните `git status --short`, затем `git pull`. Если Git сообщает о локальных
   изменениях, не используйте `reset --hard`: сохраните их и разберите конфликт.
4. Выполните `py -m pip install -r requirements.txt` и локальные тесты.
5. Старые корневые ярлыки API и Batch сохраняют работоспособность. Остальные ярлыки
   перенаправьте на файлы из `scripts/windows/`, не копируйте CMD отдельно от проекта.
6. Перезапустите нужные процессы из новой папки. `Start Batch Import.cmd` — LIVE:
   при старте сразу выполняет проверку и может поставить новые пакеты на импорт.
   Если пока нужен только осмотр, сначала используйте отчёт или `-Batch -Status`.

Установщики автозагрузки по-прежнему указывают на стабильные корневые переходники
API/Batch. Обычно переустановка автозагрузки не нужна. Работают после входа
пользователя в Windows, не до входа; окно/процесс должен оставаться запущенным.

## Команды Из Корня

```powershell
# Отчёт со сканированием, без импорта
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\windows\start_ingest_report.ps1 -ScanStorage

# План набора, без импорта
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\windows\start_barco_import.ps1 -Batch

# Только статусы ранее отправленных заданий
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\windows\start_barco_import.ps1 -Batch -Status

# API
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\windows\start_automation_server.ps1
```

Прямые Python-команды: `py -m barco.ingest.report`, `py -m barco.ingest.batch`,
`py -m barco.mail.agent`, `py -m barco.bot.telegram`.
Токены и пароли не передавайте через команды/аргументы, используйте локальную среду.

## Что Убрано

Удалены пустой HTML-черновик и недостижимая старая процедурная реализация расписания.
Генерируемый `.pyc` исключён из Git; локальный файл оставлен. Исторические заметки
сохранены в архиве. Логи, ключи, письма, базы, журналы и живые задания не удалялись.
