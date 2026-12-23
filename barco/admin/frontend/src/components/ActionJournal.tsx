import { useEffect, useState } from "react";
import type { Client, Overview } from "../types";
import { date, jobLabels } from "../lib";

type Job = {
  cinema: string;
  job_id: string;
  action: string;
  status: string;
  started_at: string;
};
type Page = { entries: { seq: number; text: string }[]; cursor: number };
export function ActionJournal({
  client,
  overview,
}: {
  client: Client;
  overview: Overview;
}) {
  const [jobs, setJobs] = useState<Job[]>([]);
  const [sources, setSources] = useState<Record<string, string>>({});
  const [selected, setSelected] = useState<Job | null>(null);
  const [text, setText] = useState("");
  const [error, setError] = useState("");
  useEffect(() => {
    let alive = true;
    async function refresh() {
      try {
        const value = await client<{
          jobs: Job[];
          sources: Record<string, string>;
        }>("action-journal");
        if (alive) {
          setJobs(value.jobs);
          setSources(value.sources);
          setError("");
        }
      } catch {
        if (alive) setError("Не удалось прочитать локальный журнал.");
      }
    }
    void refresh();
    const timer = setInterval(() => void refresh(), 10000);
    return () => {
      alive = false;
      clearInterval(timer);
    };
  }, [client]);
  useEffect(() => {
    let alive = true;
    let cursor = 0;
    setText("");
    if (!selected) return;
    let busy = false;
    async function refresh() {
      if (busy) return;
      busy = true;
      try {
        for (let i = 0; i < 10 && alive; i++) {
          const page = await client<Page>(
            `action-journal/${encodeURIComponent(selected!.cinema)}/${encodeURIComponent(selected!.job_id)}?after=${cursor}`,
          );
          if (!alive) return;
          cursor = page.cursor;
          setText((old) => old + page.entries.map((e) => e.text).join(""));
          if (page.entries.length < 200) break;
        }
      } catch {
        if (alive) setError("Не удалось прочитать журнал операции.");
      } finally {
        busy = false;
      }
    }
    void refresh();
    const timer = setInterval(() => void refresh(), 5000);
    return () => {
      alive = false;
      clearInterval(timer);
    };
  }, [client, selected]);
  return (
    <section className="panel history-panel">
      <div className="panel-heading">
        <div>
          <h2>Полные журналы операций</h2>
          <p>
            Копия на Маке · получение новых записей каждые 30 секунд · секреты
            скрыты
          </p>
        </div>
      </div>
      {error && <p role="alert">{error}</p>}
      <div className="panel-footnote">
        {overview.cinemas.map((c) => (
          <span key={c.id}>
            {c.label}:{" "}
            {sources[c.id] === "up"
              ? "синхронизируется"
              : sources[c.id] === "unsupported"
                ? "обновите API"
                : "нет свежего подтверждения"}
            .{" "}
          </span>
        ))}
      </div>
      <div className="history-list">
        {jobs.map((job) => (
          <button
            key={`${job.cinema}/${job.job_id}`}
            className="history-row-button"
            aria-pressed={
              selected?.job_id === job.job_id && selected?.cinema === job.cinema
            }
            onClick={() => setSelected(job)}
          >
            <span>
              {overview.cinemas.find((c) => c.id === job.cinema)?.label ||
                job.cinema}{" "}
              · {job.action}
            </span>
            <span>
              {jobLabels[job.status] || job.status} ·{" "}
              {date(job.started_at, true)}
            </span>
          </button>
        ))}
      </div>
      {!jobs.length && (
        <p className="panel-footnote">
          Новые операции появятся после обновления API кинотеатров. Старые общие
          логи автоматически не привязываются.
        </p>
      )}
      {selected && (
        <div className="history-detail">
          <p>Job ID: {selected.job_id}</p>
          <pre
            aria-label="Полный журнал операции"
            style={{
              whiteSpace: "pre-wrap",
              overflowWrap: "anywhere",
              maxHeight: "65vh",
              overflow: "auto",
            }}
          >
            {text || "Записи ещё не получены."}
          </pre>
        </div>
      )}
    </section>
  );
}
