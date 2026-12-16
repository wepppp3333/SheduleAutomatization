import { useMemo, useState } from "react";
import {
  Activity,
  ArrowDownLeft,
  Braces,
  ChevronDown,
  ChevronUp,
  CircleAlert,
  FileClock,
  History as HistoryIcon,
  MessageSquare,
  ShieldCheck,
} from "lucide-react";
import type { Difference, HistoryData, Overview } from "../types";
import { actionLabels, date, jobLabels, modeLabels } from "../lib";
import { Badge, Empty } from "./ui";

type Category = "jobs" | "messages" | "errors" | "events";
export function History({
  data,
  overview,
  query,
}: {
  data: HistoryData | null;
  overview: Overview;
  query: string;
}) {
  const [category, setCategory] = useState<Category>("jobs");
  const [cinema, setCinema] = useState("all");
  const [expanded, setExpanded] = useState<string | null>(null);
  const cinemaName = (id: string | null) =>
    overview.cinemas.find((c) => c.id === id)?.label || id || "Без привязки";
  const tabs = [
    { id: "jobs", label: "Действия MAX", Icon: Activity },
    { id: "messages", label: "Распознавание", Icon: MessageSquare },
    { id: "errors", label: "Диагностика", Icon: CircleAlert },
    { id: "events", label: "Изменения панели", Icon: FileClock },
  ] as const;
  const rows = useMemo(() => {
    if (!data) return [];
    if (category === "jobs")
      return data.jobs
        .filter((r) => cinema === "all" || r.cinema === cinema)
        .map((r, i) => ({
          id: `job-${i}`,
          title: cinemaName(r.cinema),
          description: actionLabels[r.action] || r.action,
          detail: r.job_id
            ? "Job ID: " + r.job_id
            : "Запись о предложении; Job ID не сохранён.",
          stamp: date(r.created, true) + " МСК",
          status: r.status,
          statusLabel: jobLabels[r.status] || r.status,
          Icon: ArrowDownLeft,
        }));
    if (category === "messages")
      return data.messages.map((r) => ({
        id: `message-${r.id}`,
        title: r.text.split("\n")[0],
        description: r.text.split("\n").slice(1).join("\n"),
        detail: r.text,
        stamp: "Запись № " + r.id,
        status: "info",
        statusLabel: "Наблюдение",
        Icon: MessageSquare,
      }));
    if (category === "errors")
      return data.errors.map((r, i) => ({
        id: `error-${i}`,
        title: r.source,
        description: r.text,
        detail: r.text,
        stamp: "Время в записи",
        status:
          r.text.includes("ERROR") || r.text.includes("Проблема")
            ? "failed"
            : "unknown",
        statusLabel: "Диагностика",
        Icon: CircleAlert,
      }));
    return data.events.map((r, i) => ({
      id: `event-${i}`,
      title:
        r.kind === "max_settings"
          ? "Изменены настройки MAX"
          : r.kind === "guardian_command"
            ? "Запрос восстановления API"
            : "Проверка соединений",
      description:
        r.kind === "max_settings"
          ? "Изменения проверены и сохранены через панель"
          : r.kind === "guardian_command"
            ? "Подтверждённый сервисный запрос. Результат и причину смотрите в подробностях; это не подтверждение готовности проектора."
            : "Проверены сеть Mac и подключения кинотеатров. Команды управления не отправлялись.",
      detail:
        r.kind === "max_settings" && Array.isArray(r.detail)
          ? (r.detail as Difference[])
              .map((d) =>
                "chat" in d
                  ? `${d.label}: ${cinemaName(d.before.cinema)} / ${modeLabels[d.before.mode]} → ${cinemaName(d.after.cinema)} / ${modeLabels[d.after.mode]}`
                  : `Подтверждения: ${d.enabled_before ? "включены" : "выключены"} → ${d.enabled_after ? "включены" : "выключены"}`,
              )
              .join("\n")
          : JSON.stringify(r.detail, null, 2),
      stamp: date(r.created, true) + " МСК",
      status: r.kind === "guardian_command" ? "unknown" : "success",
      statusLabel:
        r.kind === "guardian_command" ? "Сервисный запрос" : "Сохранено",
      Icon: r.kind === "max_settings" ? Braces : ShieldCheck,
    }));
  }, [category, data, cinema, overview]);
  const visible = rows.filter((r) =>
    `${r.title} ${r.description} ${r.detail}`
      .toLowerCase()
      .includes(query.toLowerCase()),
  );
  return (
    <section className="panel history-panel">
      <div className="panel-heading">
        <div>
          <h2>История событий</h2>
          <p>Действия, распознавание сообщений и диагностика</p>
        </div>
        <span className="small-chip">
          <HistoryIcon size={12} />
          Локальная история
        </span>
      </div>
      <div className="history-toolbar">
        <div className="history-tabs" role="group" aria-label="Разделы истории">
          {tabs.map(({ id, label, Icon }) => (
            <button
              key={id}
              className={id === category ? "active" : ""}
              aria-pressed={id === category}
              onClick={() => {
                setCategory(id);
                setExpanded(null);
              }}
            >
              <Icon size={15} />
              {label}
              <span>{data?.[id].length || 0}</span>
            </button>
          ))}
        </div>
      </div>
      <div className="history-filter-row">
        <span>
          {visible.length} записей{query ? " по запросу" : ""}
        </span>
        {category === "jobs" && (
          <label className="compact-select">
            Кинотеатр
            <select
              aria-label="Кинотеатр в истории"
              value={cinema}
              onChange={(e) => setCinema(e.target.value)}
            >
              <option value="all">Все кинотеатры</option>
              {overview.cinemas.map((c) => (
                <option key={c.id} value={c.id}>
                  {c.label}
                </option>
              ))}
            </select>
          </label>
        )}
      </div>
      {!data ? (
        <Empty
          icon={<HistoryIcon size={23} />}
          title="Журнал ещё не загружен"
          description="Нажмите «Обновить», чтобы получить события."
        />
      ) : !visible.length ? (
        <Empty
          icon={<HistoryIcon size={23} />}
          title={query ? "Ничего не найдено" : "Здесь пока нет событий"}
          description={
            query
              ? "Измените поисковый запрос или выберите другой раздел."
              : "Новые записи появятся после работы агентов или изменений в панели."
          }
        />
      ) : (
        <div className="history-list">
          {visible.map((r) => {
            const open = expanded === r.id;
            return (
              <article
                className={`history-row ${open ? "expanded" : ""}`}
                key={r.id}
              >
                <button
                  className="history-row-button"
                  aria-expanded={open}
                  onClick={() => setExpanded(open ? null : r.id)}
                >
                  <div
                    className={`event-symbol ${r.status === "failed" ? "event-symbol-red" : ""}`}
                  >
                    <r.Icon size={17} />
                  </div>
                  <div className="history-row-main">
                    <div className="history-row-title">
                      <strong>{r.title}</strong>
                      <Badge status={r.status} dot={r.status !== "info"}>
                        {r.statusLabel}
                      </Badge>
                    </div>
                    <p>{r.description}</p>
                  </div>
                  <div className="history-row-end">
                    <time>{r.stamp}</time>
                    {open ? <ChevronUp size={15} /> : <ChevronDown size={15} />}
                  </div>
                </button>
                {open && (
                  <div className="history-detail">
                    <pre>{r.detail}</pre>
                  </div>
                )}
              </article>
            );
          })}
        </div>
      )}
      <div className="panel-footnote">
        <ShieldCheck size={13} />
        <span>
          Показаны только сохранённые локальные записи. Полные журналы удалённых
          компьютеров сюда не загружаются.
        </span>
      </div>
    </section>
  );
}
