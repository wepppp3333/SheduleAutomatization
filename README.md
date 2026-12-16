# Barco Cinema Automation

Расписание из Excel, управление Player/Control, почтовая доставка торрентов и KDM,
проверка и импорт DCP. На компьютере кинотеатра работает Windows API, на Mac —
Telegram-бот. Связь между ними через Tailscale.

На Mac также доступна [локальная админка](docs/ADMIN.md): кинотеатры, безопасная
проверка связи, история и настройки MAX. Открытие: `Открыть админку.command`.
Управления проекторами из панели в первой версии нет.

## Где Что Лежит

```text
barco/                  Код приложения по модулям
  api/                  Удалённый API
  admin/                Локальная веб-панель Mac
  bot/                  Telegram
  scheduler/            Расписание из Excel
  player/               Лампа, заслонка, фильм и очередь
  mail/                 Почта, торренты и ключи
  ingest/               Отчёт, сканирование и импорт пакетов
  monitoring/           Доступность кинотеатров
scripts/windows/        Запуск, настройка и установка автозагрузки
scripts/macos/          Запуск бота
config/examples/        Шаблоны без паролей
config/                 Новые локальные конфиги, не попадают в Git
data/schedules/         Excel-расписания
automation_artifacts/   Журналы, снимки экрана, базы и история импорта
drivers/                ChromeDriver
tests/                  Автоматические проверки
docs/                   Инструкции
docs/archive/           Исторические заметки
```

`cinemas.json` и `availability_config.json` пока сохранены в корне для совместимости
работающего бота. Старые локальные конфиги в корне также продолжают читаться;
их не нужно переносить при обновлении.

## Запуск

На Windows из корня проекта:

```powershell
py -m pip install -r requirements.txt
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\windows\start_automation_server.ps1
```

Для запуска двойным щелчком откройте `scripts/windows/` и выберите нужный файл:

| Файл | Действие |
|---|---|
| `Start Barco API.cmd` | API кинотеатра |
| `Start Ingest Report.cmd` | Отчёт, без импорта |
| `Start Batch Import.cmd` | **Реальный импорт**, проверка каждые 2 часа |
| `Start Mail Agent Report.cmd` | Почтовый отчёт |
| `Start Mail Agent Live.cmd` | **Скачивание, распаковка и очистка старых торрентов** |
| `Configure Mail Agent.cmd` | Настройка почтовых учётных данных |
| `Install Barco API Autostart.cmd` | Автозагрузка API после входа в Windows |
| `Install Batch Import Autostart.cmd` | Автозагрузка рабочего импортера после входа |

На Mac: `scripts/macos/Запустить Barco Bot.command`.
Для старых ярлыков оставлены корневые переходники API, Batch Import и Mac-бота.
Не копируйте сами лаунчеры из проекта на рабочий стол: создавайте ярлыки.

## Проверки

```powershell
py -m unittest discover -s tests -v
py -m compileall -q barco tests
```

Это локальные проверки без запуска фильмов и импорта.
Модули запускаются из корня как `py -m barco.ingest.report`, а не по пути к `.py`.

## Инструкции

- [Структура и обновление существующих компьютеров](docs/PROJECT_LAYOUT.md)
- [Запуск и диагностика](docs/OPERATIONS.md)
- [Настройка почты](docs/MAIL_AGENT.md)
- [Отчёт торрентов и Ingest](docs/INGEST_REPORT.md)
- [Импорт пакетов](docs/IMPORT.md)
- [Карта кода для разработки](AGENTS.md)
- [MAX: наблюдение за сообщениями, без управления проектором](docs/MAX_OBSERVER.md)

Рабочие конфиги, `.env`, ключи и письма нельзя коммитить.
История в `automation_artifacts/` — не мусор: она защищает от повторных действий.
