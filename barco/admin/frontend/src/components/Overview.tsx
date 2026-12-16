import { useMemo, useState } from "react";
import {
  Activity,
  ArrowDownLeft,
  ArrowUpRight,
  Braces,
  Check,
  ChevronRight,
  CircleHelp,
  Clock3,
  Film,
  Globe2,
  LayoutGrid,
  List,
  Monitor,
  Network,
  Radio,
  Server,
  ShieldCheck,
  SlidersHorizontal,
  TriangleAlert,
} from "lucide-react";
import {
  ago,
  date,
  overall,
  endpointHost,
  actionLabels,
  jobLabels,
  statusLabels,
} from "../lib";
import type {
  Cinema,
  Client,
  HistoryData,
  Notify,
  Overview as OverviewData,
} from "../types";
import { Badge, Button, Empty, Modal } from "./ui";
import { GuardianPanel } from "./GuardianPanel";
import { PairingPanel, NewCinemaPairing } from "./PairingPanel";

const componentInfo = [
  { id: "computer", label: "Компьютер", Icon: Monitor },
  { id: "api", label: "API", Icon: Braces },
  { id: "projector", label: "Проектор", Icon: Film },
] as const;
function CinemaIcon({
  index,
  small = false,
}: {
  index: number;
  small?: boolean;
}) {
  return (
    <div
      className={`cinema-icon cinema-color-${index % 5} ${small ? "cinema-icon-small" : ""}`}
    >
      <Film size={small ? 17 : 22} />
    </div>
  );
}
function Card({
  cinema,
  index,
  details,
}: {
  cinema: Cinema;
  index: number;
  details: () => void;
}) {
  const status = overall(cinema);
  return (
    <article className="cinema-card">
      <div className="cinema-card-head">
        <CinemaIcon index={index} />
        <Badge status={status}>
          {status === "up"
            ? "На связи"
            : status === "down"
              ? "Нет связи"
              : "Проверить"}
        </Badge>
      </div>
      <button className="cinema-title" onClick={details}>
        <h3>{cinema.label}</h3>
        <ChevronRight size={16} />
      </button>
      <div className="cinema-address">
        <Network size={12} />
        <span>
          {cinema.api_url ? endpointHost(cinema.api_url) : "Только Tailscale"}
        </span>
        <span className="address-divider">/</span>
        <span>{cinema.api_url ? "Barco API" : "Без API"}</span>
      </div>
      <div className="component-grid">
        {componentInfo.map(({ id, label, Icon }) => (
          <div
            key={id}
            className={`component component-${cinema.components[id]}`}
          >
            <div>
              <Icon size={14} />
              <span>{label}</span>
            </div>
            <span className="component-state">
              <i />
              {statusLabels[cinema.components[id]]}
            </span>
          </div>
        ))}
      </div>
      <div className="cinema-card-footer">
        <span>
          <Clock3 size={12} />
          {ago(cinema.checked_at)}
        </span>
        <button aria-label={`Подробности: ${cinema.label}`} onClick={details}>
          Подробнее <ArrowUpRight size={13} />
        </button>
      </div>
    </article>
  );
}
export function Overview({
  data,
  history,
  query,
  onPage,
  api,
  notify,
  onPaired,
}: {
  data: OverviewData;
  history: HistoryData | null;
  query: string;
  onPage: (page: "history" | "max") => void;
  api: Client;
  notify: Notify;
  onPaired: () => void;
}) {
  const [filter, setFilter] = useState("all");
  const [layout, setLayout] = useState<"grid" | "list">("grid");
  const [selected, setSelected] = useState<string | null>(null);
  const cinemas = data.cinemas;
  const online = cinemas.filter((c) => c.components.computer === "up").length;
  const apiCount = cinemas.filter((c) => c.components.api === "up").length;
  const apiTotal = cinemas.filter((c) => c.api_url).length;
  const attention = cinemas.filter((c) => overall(c) !== "up").length;
  const checkpoints = Object.values(data.checkpoints);
  const fresh = checkpoints.filter((t) => t > Date.now() / 1000 - 120).length;
  const shown = useMemo(
    () =>
      cinemas.filter(
        (c) =>
          `${c.label} ${c.api_url || ""}`
            .toLowerCase()
            .includes(query.toLowerCase()) &&
          (filter === "all" ||
            (filter === "attention"
              ? overall(c) !== "up"
              : overall(c) === "up")),
      ),
    [cinemas, query, filter],
  );
  const detail = cinemas.find((c) => c.id === selected);
  return (
    <>
      <div className="metrics-grid">
        <div className="metric">
          <div className="metric-top">
            <span>Кинотеатры в сети</span>
            <div className="metric-icon">
              <Monitor size={16} />
            </div>
          </div>
          <div className="metric-value">
            {online}
            <span>/ {cinemas.length}</span>
          </div>
          <div className="metric-meta">
            <span className="tiny-dot green" />
            {online === cinemas.length
              ? "Все компьютеры доступны"
              : "По последней проверке"}
          </div>
        </div>
        <div className="metric">
          <div className="metric-top">
            <span>Подключения API</span>
            <div className="metric-icon">
              <Server size={16} />
            </div>
          </div>
          <div className="metric-value">
            {apiCount}
            <span>/ {apiTotal}</span>
          </div>
          <div className="metric-meta">
            <span
              className={`tiny-dot ${apiCount === apiTotal ? "green" : "amber"}`}
            />
            {apiCount === apiTotal
              ? "Серверы отвечают"
              : "Есть недоступные серверы"}
          </div>
        </div>
        <div className="metric">
          <div className="metric-top">
            <span>Требуют внимания</span>
            <div className="metric-icon">
              <TriangleAlert size={16} />
            </div>
          </div>
          <div className={`metric-value ${attention ? "amber-text" : ""}`}>
            {String(attention).padStart(2, "0")}
          </div>
          <div className="metric-meta">
            {attention
              ? "Сбой связи или неполные данные"
              : "Проблем не обнаружено"}
          </div>
        </div>
        <div className="metric">
          <div className="metric-top">
            <span>Наблюдение MAX</span>
            <div className="metric-icon">
              <Radio size={16} />
            </div>
          </div>
          <div className="metric-value metric-word">
            {fresh === checkpoints.length && fresh > 0
              ? "Активно"
              : fresh
                ? "Частично"
                : "Нет данных"}
            <span className={`live-pulse ${fresh ? "" : "inactive"}`} />
          </div>
          <div className="metric-meta">
            Свежие проверки: {fresh} из {checkpoints.length} чатов
          </div>
        </div>
      </div>
      {data.local_network && data.local_network !== "up" && (
        <div className="inline-alert">
          <TriangleAlert size={17} />
          <div>
            <strong>Сеть Mac не подтверждена</strong>
            <p>
              Проверьте Tailscale и маршруты. Данные кинотеатров могут быть
              устаревшими.
            </p>
          </div>
        </div>
      )}
      <div className="overview-columns">
        <div className="network-main">
          <section className="panel network-panel">
            <div className="panel-heading">
              <div>
                <h2>
                  Кинотеатры{" "}
                  <span className="count-label">{cinemas.length}</span>
                </h2>
                <p>Подключения и доступность оборудования</p>
              </div>
              <div className="view-toggle" aria-label="Вид списка">
                <button
                  aria-label="Карточки"
                  aria-pressed={layout === "grid"}
                  onClick={() => setLayout("grid")}
                >
                  <LayoutGrid size={15} />
                </button>
                <button
                  aria-label="Таблица"
                  aria-pressed={layout === "list"}
                  onClick={() => setLayout("list")}
                >
                  <List size={17} />
                </button>
              </div>
              <NewCinemaPairing api={api} notify={notify} onPaired={onPaired} />
            </div>
            <div className="network-toolbar">
              <div
                className="filter-tabs"
                role="group"
                aria-label="Фильтр кинотеатров"
              >
                {[
                  ["all", "Все", cinemas.length],
                  ["attention", "Требуют внимания", attention],
                  ["online", "На связи", cinemas.length - attention],
                ].map(([key, title, count]) => (
                  <button
                    key={key}
                    aria-pressed={filter === key}
                    className={filter === key ? "active" : ""}
                    onClick={() => setFilter(String(key))}
                  >
                    {title}
                    <span>{count}</span>
                  </button>
                ))}
              </div>
              <span className="toolbar-caption">
                <SlidersHorizontal size={13} /> Фильтры
              </span>
            </div>
            {!shown.length ? (
              <Empty
                icon={<Film size={23} />}
                title="Кинотеатры не найдены"
                description="Попробуйте другое название или измените фильтр."
              />
            ) : layout === "grid" ? (
              <div className="cinemas-grid">
                {shown.map((c) => (
                  <Card
                    key={c.id}
                    cinema={c}
                    index={cinemas.indexOf(c)}
                    details={() => setSelected(c.id)}
                  />
                ))}
              </div>
            ) : (
              <div className="table-scroll">
                <table className="cinemas-table">
                  <thead>
                    <tr>
                      <th>Кинотеатр</th>
                      <th>Компьютер</th>
                      <th>API</th>
                      <th>Проектор</th>
                      <th>Проверено</th>
                      <th>
                        <span className="sr-only">Подробности</span>
                      </th>
                    </tr>
                  </thead>
                  <tbody>
                    {shown.map((c) => (
                      <tr key={c.id}>
                        <td>
                          <button
                            className="table-cinema"
                            onClick={() => setSelected(c.id)}
                          >
                            <CinemaIcon index={cinemas.indexOf(c)} small />
                            <span>
                              <strong>{c.label}</strong>
                              <small>
                                {c.api_url
                                  ? endpointHost(c.api_url)
                                  : "Tailscale"}
                              </small>
                            </span>
                          </button>
                        </td>
                        {componentInfo.map(({ id }) => (
                          <td key={id}>
                            <Badge status={c.components[id]} />
                          </td>
                        ))}
                        <td className="muted nowrap">
                          {date(c.checked_at)} МСК
                        </td>
                        <td>
                          <Button
                            size="icon"
                            variant="ghost"
                            onClick={() => setSelected(c.id)}
                            aria-label={`Подробности: ${c.label}`}
                          >
                            <ChevronRight size={16} />
                          </Button>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            )}
            <div className="panel-footnote">
              <CircleHelp size={13} />
              <span>
                TCP-доступность не подтверждает готовность фильма к показу.
              </span>
            </div>
          </section>
          <section className="panel service-panel">
            <div className="panel-heading">
              <div>
                <h2>Системные службы</h2>
                <p>Работают на вашем Mac через launchd</p>
              </div>
              <span className="small-chip">
                <Monitor size={12} />
                Этот Mac
              </span>
            </div>
            <div className="service-grid">
              {[
                {
                  key: "bot",
                  label: "Telegram-бот",
                  hint: "Уведомления и подтверждения",
                  Icon: ArrowUpRight,
                },
                {
                  key: "observer",
                  label: "MAX-агент",
                  hint: "Чтение разрешённых чатов",
                  Icon: Radio,
                },
                {
                  key: "admin",
                  label: "Веб-панель",
                  hint: "Локальный доступ · 8877",
                  Icon: Globe2,
                },
              ].map(({ key, label, hint, Icon }) => (
                <div className="service-item" key={key}>
                  <div className="service-item-top">
                    <div className="service-symbol">
                      <Icon size={18} />
                    </div>
                    <span
                      className={`tiny-dot ${data.services[key] === "running" ? "green" : "amber"}`}
                    />
                  </div>
                  <strong>{label}</strong>
                  <p>{hint}</p>
                  <Badge
                    status={data.services[key] === "running" ? "up" : "unknown"}
                  >
                    {data.services[key] === "running"
                      ? "Работает"
                      : "Не подтверждено"}
                  </Badge>
                </div>
              ))}
            </div>
          </section>
        </div>
        <aside className="activity-rail">
          <section className="panel activity-panel">
            <div className="rail-heading">
              <h2>Последние действия</h2>
              <Activity size={16} />
            </div>
            <p className="rail-subtitle">Предложения и результаты из MAX</p>
            {history?.jobs.length ? (
              <div className="timeline">
                {history.jobs.slice(0, 4).map((job, i) => (
                  <div className="timeline-item" key={`${job.created}-${i}`}>
                    <div
                      className={`timeline-marker ${job.status === "success" ? "green-marker" : ""}`}
                    >
                      {job.status === "success" ? (
                        <Check size={11} />
                      ) : (
                        <ArrowDownLeft size={11} />
                      )}
                    </div>
                    <div>
                      <div className="timeline-line">
                        <strong>
                          {cinemas.find((c) => c.id === job.cinema)?.label ||
                            job.cinema}
                        </strong>
                        <time>{date(job.created)}</time>
                      </div>
                      <p>{actionLabels[job.action] || job.action}</p>
                      <Badge status={job.status}>
                        {jobLabels[job.status] || job.status}
                      </Badge>
                    </div>
                  </div>
                ))}
              </div>
            ) : (
              <div className="rail-empty">
                <Activity size={22} />
                <p>Операций пока нет</p>
                <span>Результаты появятся после подтверждений в Telegram.</span>
              </div>
            )}
            <button className="rail-link" onClick={() => onPage("history")}>
              Открыть журнал <ArrowUpRight size={14} />
            </button>
          </section>
          <section className="max-rail-card">
            <div className="max-logo">
              m<span>ax</span>
            </div>
            <h3>Сообщения под контролем</h3>
            <p>
              Агент распознаёт сообщения. Реальные действия — только после
              вашего подтверждения в Telegram.
            </p>
            <Button onClick={() => onPage("max")}>
              <SlidersHorizontal size={14} />
              Настроить MAX
              <ChevronRight size={14} />
            </Button>
          </section>
          <div className="rail-note">
            <ShieldCheck size={17} />
            <p>
              Без управления оборудованием
              <br />
              <span>Эта панель проверяет связь и показывает данные.</span>
            </p>
          </div>
        </aside>
      </div>
      <Modal
        open={!!detail}
        onOpenChange={(v) => !v && setSelected(null)}
        title={detail?.label || "Подключение"}
        description="Диагностика подключения · только чтение"
        sheet
      >
        {detail && (
          <>
            <div className="detail-summary">
              <CinemaIcon index={cinemas.indexOf(detail)} />
              <div>
                <h3>{detail.label}</h3>
                <Badge status={overall(detail)} />
              </div>
            </div>
            <div className="detail-info">
              <span>Адрес API</span>
              <code>{detail.api_url || "API не настроен"}</code>
              <span>Токен API</span>
              <strong>
                {detail.api_url
                  ? detail.token_configured
                    ? "Настроен на Mac"
                    : "Не настроен на Mac"
                  : "Не требуется"}
              </strong>
              <span>Последняя проверка</span>
              <strong>{date(detail.checked_at, true)} МСК</strong>
            </div>
            <div className="detail-components">
              {componentInfo.map(({ id, label, Icon }) => (
                <div key={id}>
                  <span>
                    <Icon size={17} />
                    {label}
                  </span>
                  <Badge status={detail.components[id]} />
                </div>
              ))}
            </div>
            <GuardianPanel
              key={detail.id}
              cinema={detail}
              api={api}
              notify={notify}
            />
            <PairingPanel
              key={"pair-" + detail.id}
              cinema={detail}
              api={api}
              notify={notify}
              onPaired={onPaired}
            />
            <section className="guardian-panel">
              <strong>Веб-интерфейс проектора</strong>
              {detail.projector_web_url ? (
                <>
                  <p>
                    Откроется в отдельной вкладке через Tailscale. Наличие
                    ссылки не подтверждает доступность проброса. Вход и
                    управление выполняются вручную.
                  </p>
                  <a
                    className="button button-default"
                    href={detail.projector_web_url}
                    target="_blank"
                    rel="noopener noreferrer"
                  >
                    <Globe2 size={15} /> Открыть веб-интерфейс проектора{" "}
                    <ArrowUpRight size={14} />
                  </a>
                </>
              ) : (
                <p>
                  Адрес не настроен. Сначала настройте проброс на компьютере
                  кинотеатра и добавьте его адрес в конфигурацию Mac.
                </p>
              )}
            </section>
            <div className="security-note">
              <ShieldCheck size={16} />
              <p>
                Проверка не авторизуется в веб-интерфейсе проектора и не меняет
                его состояние. Секреты в панели не отображаются.
              </p>
            </div>
          </>
        )}
      </Modal>
    </>
  );
}
