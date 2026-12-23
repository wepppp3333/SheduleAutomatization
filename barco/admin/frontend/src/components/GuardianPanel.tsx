import { useState } from "react";
import { RefreshCw, ShieldCheck, Play, RotateCw, Server } from "lucide-react";
import type { Cinema, Client, Notify } from "../types";
import { Badge, Button, Modal } from "./ui";
import { jobLabels } from "../lib";

type AgentStatus = {
  api_reachable: boolean;
  api_status: string;
  managed: boolean;
  update_catalog?: { current: string; release: string }[];
  update_candidate?: { current: string; release: string } | null;
  artifacts_writable?: boolean | null;
  needs_review: boolean;
  blocked_reason: string | null;
};
type Proposal = {
  id: string;
  action: "start" | "restart" | "update";
  description: string;
};
export function GuardianPanel({
  cinema,
  api,
  notify,
}: {
  cinema: Cinema;
  api: Client;
  notify: Notify;
}) {
  const [status, setStatus] = useState<AgentStatus | null>(null);
  const [release, setRelease] = useState("");
  const [proposal, setProposal] = useState<Proposal | null>(null);
  const [busy, setBusy] = useState(false);
  const [text, setText] = useState("");
  const [error, setError] = useState("");
  async function refresh() {
    setBusy(true);
    setError("");
    try {
      setStatus(await api<AgentStatus>("guardian/" + cinema.id));
      setRelease("");
    } catch (e) {
      setError((e as Error).message);
    } finally {
      setBusy(false);
    }
  }
  async function prepare(action: "start" | "restart" | "update") {
    setBusy(true);
    setError("");
    try {
      setProposal(
        await api<Proposal>(`guardian/${cinema.id}/preview`, {
          action,
          ...(action === "update" && release ? { release } : {}),
        }),
      );
      setText("");
    } catch (e) {
      setError((e as Error).message);
    } finally {
      setBusy(false);
    }
  }
  const confirmation =
    proposal?.action === "update" ? "ОБНОВИТЬ API" : "ВОССТАНОВИТЬ API";
  async function confirm() {
    if (!proposal || text !== confirmation) return;
    setBusy(true);
    setError("");
    try {
      const result = await api<{ status: string; reason?: string }>(
        "guardian/confirm",
        { id: proposal.id, confirmation },
      );
      setProposal(null);
      notify(
        result.status === "updated"
          ? "Версия обновлена, API отвечает."
          : result.status === "rolled_back"
            ? "Новый API не запустился. Предыдущая версия восстановлена."
            : result.status === "starting"
              ? "Запрос принят: API запускается. Проверьте статус агента через несколько секунд."
              : result.status === "already_running"
                ? "API уже работает. Повторный запуск не выполнен."
                : `Восстановление не подтверждено (${result.status}). Автоповтора нет; проверьте статус агента.`,
        ["starting", "already_running", "updated"].includes(result.status)
          ? "success"
          : "error",
      );
      setStatus(null);
    } catch (e) {
      setError((e as Error).message);
    } finally {
      setBusy(false);
    }
  }
  const idle =
    status?.api_reachable &&
    ["idle", "success", "failed", "cancelled"].includes(status.api_status) &&
    !status.needs_review;
  return (
    <section className="guardian-panel">
      <div className="guardian-heading">
        <Server size={17} />
        <strong>Восстановление API</strong>
        <Badge status={cinema.guardian_configured ? "up" : "not_configured"}>
          {cinema.guardian_configured
            ? "Подключение настроено"
            : "Не подключён"}
        </Badge>
      </div>
      {!cinema.guardian_configured ? (
        <p>
          Для удалённого запуска API нужен отдельный агент на компьютере
          кинотеатра. Первый пилот — Шихазаны.
        </p>
      ) : (
        <>
          <p>
            Работает независимо от основного API. Только запуск и подтверждённый
            перезапуск свободного API, без повторения команд проектору.
          </p>
          <Button onClick={refresh} loading={busy && !proposal}>
            <RefreshCw size={14} />
            Статус агента
          </Button>
          {status && (
            <div className="guardian-status">
              <span>
                API:{" "}
                <strong>
                  {jobLabels[status.api_status] || "Неизвестное состояние"}
                </strong>
              </span>
              <span>
                {status.managed
                  ? "Запущен этим агентом"
                  : "Процесс не управляется агентом"}
              </span>
              {status.needs_review && (
                <strong>
                  Предыдущая операция требует ручной проверки. Новые команды
                  заблокированы.
                </strong>
              )}
              <p>
                Запись под учёткой Guardian:{" "}
                {status.artifacts_writable === true
                  ? "доступна"
                  : status.artifacts_writable === false
                    ? "ошибка записи в automation_artifacts"
                    : "не проверена (обновите Guardian)"}
              </p>
              {status.blocked_reason && <code>{status.blocked_reason}</code>}
            </div>
          )}
          <div className="guardian-buttons">
            <Button
              disabled={
                !status || busy || status.api_reachable || status.managed
              }
              onClick={() => prepare("start")}
            >
              <Play size={14} />
              Запустить API
            </Button>
            <Button
              disabled={!status || busy || !status.managed || !idle}
              onClick={() => prepare("restart")}
            >
              <RotateCw size={14} />
              Перезапустить API
            </Button>
            {cinema.id === "kozulka" && (
              <>
                {!!status?.update_catalog?.length && (
                  <select
                    aria-label="Версия обновления"
                    value={release}
                    onChange={(event) => setRelease(event.target.value)}
                    disabled={busy}
                  >
                    <option value="">Выберите версию</option>
                    {status.update_catalog.map((entry) => (
                      <option key={entry.release} value={entry.release}>
                        {entry.release}
                      </option>
                    ))}
                  </select>
                )}
                <Button
                  disabled={
                    !idle ||
                    busy ||
                    !status?.managed ||
                    (!release && !status.update_candidate)
                  }
                  onClick={() => prepare("update")}
                >
                  Обновить
                </Button>
              </>
            )}
          </div>
        </>
      )}
      {error && (
        <div className="form-error" role="alert">
          {error}
        </div>
      )}
      <Modal
        open={!!proposal}
        onOpenChange={(v) => !v && !busy && setProposal(null)}
        title={
          proposal?.action === "update"
            ? "Подтвердите обновление API"
            : "Подтвердите восстановление API"
        }
        description={`${cinema.label} · сервисные действия, не управление проектором`}
      >
        <div className="security-note">
          <ShieldCheck size={18} />
          <p>
            {proposal?.description} Активные задания, таймеры и неопределённое
            состояние запрещают перезапуск. Автоповторов запроса нет.
          </p>
        </div>
        <label className="confirmation-label">
          Введите <strong>{confirmation}</strong>
          <input
            autoComplete="off"
            value={text}
            onChange={(e) => setText(e.target.value)}
          />
        </label>
        {error && (
          <div className="form-error" role="alert">
            {error}
          </div>
        )}
        <div className="dialog-footer">
          <Button disabled={busy} onClick={() => setProposal(null)}>
            Отмена
          </Button>
          <Button
            variant="primary"
            disabled={text !== confirmation}
            loading={busy}
            onClick={confirm}
          >
            {proposal?.action === "update"
              ? "Подтвердить обновление"
              : "Подтвердить восстановление"}
          </Button>
        </div>
      </Modal>
    </section>
  );
}
