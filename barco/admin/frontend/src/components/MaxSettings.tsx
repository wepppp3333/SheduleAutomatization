import { useEffect, useMemo, useState } from "react";
import {
  ArrowRight,
  Check,
  ChevronDown,
  Clock3,
  Eye,
  Info,
  LockKeyhole,
  MessageSquare,
  Radio,
  Save,
  ShieldCheck,
  SlidersHorizontal,
  TriangleAlert,
} from "lucide-react";
import type {
  Change,
  ChatRow,
  Client,
  MaxSettings as MaxData,
  Mode,
  Notify,
  Overview,
  Preview,
} from "../types";
import { ago, modeLabels } from "../lib";
import { Badge, Button, Empty, Modal, Skeleton, Toggle } from "./ui";

export function MaxSettings({
  api,
  overview,
  query,
  notify,
  onDirtyChange,
}: {
  api: Client;
  overview: Overview;
  query: string;
  notify: Notify;
  onDirtyChange: (dirty: boolean) => void;
}) {
  const [settings, setSettings] = useState<MaxData | null>(null);
  const [draft, setDraft] = useState<MaxData | null>(null);
  const [loadError, setLoadError] = useState("");
  const [busy, setBusy] = useState(false);
  const [preview, setPreview] = useState<Preview | null>(null);
  const [change, setChange] = useState<Change | null>(null);
  const [confirmation, setConfirmation] = useState("");
  const [ack, setAck] = useState(false);
  const [error, setError] = useState("");
  const [saved, setSaved] = useState(false);
  const name = (id: string | null) =>
    overview.cinemas.find((c) => c.id === id)?.label || id || "Без привязки";
  const dirty =
    !!settings && !!draft && JSON.stringify(settings) !== JSON.stringify(draft);
  useEffect(() => {
    onDirtyChange(dirty);
    return () => onDirtyChange(false);
  }, [dirty, onDirtyChange]);
  useEffect(() => {
    let active = true;
    api<MaxData>("max")
      .then((data) => {
        if (active) {
          setSettings(data);
          setDraft(data);
        }
      })
      .catch((e) => {
        if (active) setLoadError(e.message);
      });
    return () => {
      active = false;
    };
  }, [api]);
  useEffect(() => {
    if (!dirty) return;
    const handler = (event: BeforeUnloadEvent) => {
      event.preventDefault();
      event.returnValue = "";
    };
    window.addEventListener("beforeunload", handler);
    return () => window.removeEventListener("beforeunload", handler);
  }, [dirty]);
  const shown = useMemo(
    () =>
      draft?.rows.filter((r) =>
        `${r.label} ${r.chat} ${name(r.cinema)}`
          .toLowerCase()
          .includes(query.toLowerCase()),
      ) || [],
    [draft, query, overview],
  );
  function update(chat: string, values: Partial<ChatRow>) {
    setSaved(false);
    setDraft((prev) =>
      prev
        ? {
            ...prev,
            rows: prev.rows.map((r) =>
              r.chat === chat ? { ...r, ...values } : r,
            ),
          }
        : prev,
    );
  }
  async function prepare() {
    if (!draft) return;
    const payload: Change = {
      revision: draft.revision,
      enabled: draft.enabled,
      rows: draft.rows.map(({ chat, cinema, mode }) => ({
        chat,
        cinema,
        mode,
      })),
    };
    setBusy(true);
    try {
      const result = await api<Preview>("max/preview", payload);
      if (!result.differences.length) {
        notify("Нет изменений для сохранения.");
        return;
      }
      setChange(payload);
      setConfirmation("");
      setAck(false);
      setError("");
      setPreview(result);
    } catch (e) {
      notify((e as Error).message, "error");
    } finally {
      setBusy(false);
    }
  }
  async function apply() {
    if (!preview || !change) return;
    if (confirmation !== "ПРИМЕНИТЬ") {
      setError("Введите ПРИМЕНИТЬ точно, без пробелов.");
      return;
    }
    if (preview.requires_live_ack && !ack) {
      setError("Подтвердите, что понимаете реальный режим.");
      return;
    }
    setBusy(true);
    setError("");
    try {
      const result = await api<MaxData>("max/apply", {
        change,
        preview: preview.preview,
        expires: preview.expires,
        confirmation: "ПРИМЕНИТЬ",
        acknowledge_live: ack,
      });
      setSettings(result);
      setDraft(result);
      setPreview(null);
      setSaved(true);
      notify(
        "Настройки сохранены. MAX-агент применит их при следующем цикле чтения.",
        "success",
      );
    } catch (e) {
      setError((e as Error).message);
    } finally {
      setBusy(false);
    }
  }
  if (loadError)
    return (
      <div className="panel">
        <Empty
          icon={<TriangleAlert size={25} />}
          title="Настройки недоступны"
          description={loadError}
        />
      </div>
    );
  if (!draft) return <Skeleton />;
  return (
    <div className="settings-layout">
      <div className="settings-main">
        <section className="panel">
          <div className="panel-heading">
            <div>
              <h2>Подтверждения в Telegram</h2>
              <p>Общий доступ к предложениям действий из MAX</p>
            </div>
            <Badge status={draft.enabled ? "up" : "unknown"}>
              {draft.enabled ? "Включены" : "Выключены"}
            </Badge>
          </div>
          <div className="settings-switch-row">
            <div className="setting-symbol">
              <MessageSquare size={20} />
            </div>
            <div>
              <label htmlFor="max-enabled">
                Предлагать действия по сообщениям
              </label>
              <p>Агент распознаёт фразы и отправляет предложение в Telegram.</p>
            </div>
            <Toggle
              id="max-enabled"
              label="Предлагать подтверждения в Telegram"
              checked={draft.enabled}
              onCheckedChange={(v) => {
                setDraft({ ...draft, enabled: v });
                setSaved(false);
              }}
            />
          </div>
          {!draft.enabled && (
            <div className="settings-disabled-note">
              <Info size={15} />
              Наблюдение продолжается, но предложения действий отключены для
              всех чатов.
            </div>
          )}
        </section>
        <section className="panel bindings-panel">
          <div className="panel-heading">
            <div>
              <h2>
                Привязки чатов{" "}
                <span className="count-label">{draft.rows.length}</span>
              </h2>
              <p>Разрешённые чаты, профили правил и режимы выполнения</p>
            </div>
            <span className="small-chip">
              <Clock3 size={12} />
              {draft.interval_seconds} сек.
            </span>
          </div>
          <div className="binding-table-heading">
            <span>Чат MAX</span>
            <span>Кинотеатр</span>
            <span>Режим</span>
          </div>
          {!shown.length ? (
            <Empty
              icon={<MessageSquare size={23} />}
              title="Чат не найден"
              description="Попробуйте другое название или ID чата."
            />
          ) : (
            shown.map((row) => (
              <div className="binding-row" key={row.chat}>
                <div className="binding-name">
                  <div className="chat-avatar">
                    <MessageSquare size={17} />
                  </div>
                  <div>
                    <strong>{row.label}</strong>
                    <span>ID {row.chat}</span>
                    <small>
                      <span
                        className={`tiny-dot ${overview.checkpoints[row.chat] > Date.now() / 1000 - 120 ? "green" : "amber"}`}
                      />
                      {ago(overview.checkpoints[row.chat])}
                    </small>
                  </div>
                </div>
                <div className="select-field">
                  <select
                    aria-label={`Кинотеатр: ${row.label}`}
                    value={row.cinema || ""}
                    onChange={(e) =>
                      update(row.chat, {
                        cinema: e.target.value || null,
                        mode: e.target.value ? "test" : "observe",
                      })
                    }
                  >
                    <option value="">Без привязки</option>
                    {["lukoyanov", "novospasskoye", "shikhazany"].map((id) => (
                      <option key={id} value={id}>
                        {name(id)}
                      </option>
                    ))}
                  </select>
                  <ChevronDown size={14} />
                </div>
                <div className="mode-field">
                  <div className={`select-field mode-select mode-${row.mode}`}>
                    <span className="mode-dot" />
                    <select
                      aria-label={`Режим: ${row.label}`}
                      value={row.mode}
                      onChange={(e) => {
                        const mode = e.target.value as Mode;
                        update(row.chat, {
                          mode,
                          ...(mode === "observe" ? { cinema: null } : {}),
                        });
                      }}
                    >
                      {(Object.entries(modeLabels) as [Mode, string][]).map(
                        ([id, label]) => (
                          <option
                            key={id}
                            value={id}
                            disabled={!row.cinema && id !== "observe"}
                          >
                            {label}
                          </option>
                        ),
                      )}
                    </select>
                    <ChevronDown size={14} />
                  </div>
                  <small>
                    {row.mode === "live"
                      ? "Реальная команда после кнопки"
                      : row.mode === "test"
                        ? "Без команды проектору"
                        : "Без предложений действий"}
                  </small>
                </div>
              </div>
            ))
          )}
          <div className="panel-footnote">
            <LockKeyhole size={13} />
            <span>
              Профиль правил определяется кинотеатром. Секреты и сессия MAX не
              изменяются.
            </span>
          </div>
        </section>
        <div className={`settings-save-bar ${dirty ? "has-changes" : ""}`}>
          <div>
            {dirty ? (
              <>
                <span className="unsaved-dot" />
                <strong>Есть несохранённые изменения</strong>
              </>
            ) : saved ? (
              <>
                <Check size={16} className="green-text" />
                <strong>Изменения сохранены</strong>
              </>
            ) : (
              <>
                <ShieldCheck size={16} />
                <span>Настройки актуальны</span>
              </>
            )}
          </div>
          <div>
            <Button
              onClick={() => {
                setDraft(settings);
                setSaved(false);
              }}
              disabled={!dirty || busy}
            >
              Сбросить
            </Button>
            <Button
              variant="primary"
              loading={busy && !preview}
              disabled={!dirty}
              onClick={prepare}
            >
              <Save size={15} />
              Проверить изменения
            </Button>
          </div>
        </div>
      </div>
      <aside className="settings-guide">
        <div className="panel guide-panel">
          <div className="rail-heading">
            <h2>Как это работает</h2>
            <SlidersHorizontal size={16} />
          </div>
          <div className="guide-mode">
            <span className="guide-icon">
              <Eye size={16} />
            </span>
            <div>
              <strong>Наблюдение</strong>
              <p>Только распознавание сообщений. Кинотеатр не привязан.</p>
            </div>
          </div>
          <div className="guide-mode">
            <span className="guide-icon blue-guide">
              <Radio size={16} />
            </span>
            <div>
              <strong>Тестовый режим</strong>
              <p>
                Кнопка в Telegram имитирует подтверждение. Команды не
                отправляются.
              </p>
            </div>
          </div>
          <div className="guide-mode">
            <span className="guide-icon green-guide">
              <ShieldCheck size={16} />
            </span>
            <div>
              <strong>С подтверждением</strong>
              <p>После кнопки в Telegram выполняется реальная команда.</p>
            </div>
          </div>
        </div>
        <div className="settings-safety">
          <ShieldCheck size={21} />
          <h3>
            Сначала проверка,
            <br />
            потом сохранение
          </h3>
          <p>
            Изменения требуют предпросмотра и явного подтверждения. Резервная
            копия создаётся автоматически.
          </p>
        </div>
      </aside>
      <Modal
        open={!!preview}
        onOpenChange={(v) => {
          if (!v && !busy) setPreview(null);
        }}
        title="Подтвердите изменения"
        description="Проверьте привязки и режимы перед сохранением."
      >
        <div className="change-list">
          {preview?.differences.map((d, i) => (
            <div className="change-item" key={i}>
              {"chat" in d ? (
                <>
                  <strong>{d.label}</strong>
                  <div>
                    <span>
                      {name(d.before.cinema)} · {modeLabels[d.before.mode]}
                    </span>
                    <ArrowRight size={14} />
                    <span>
                      {name(d.after.cinema)} · {modeLabels[d.after.mode]}
                    </span>
                  </div>
                </>
              ) : (
                <>
                  <strong>Подтверждения в Telegram</strong>
                  <div>
                    {d.enabled_before ? "Включены" : "Выключены"}
                    <ArrowRight size={14} />
                    {d.enabled_after ? "Включены" : "Выключены"}
                  </div>
                </>
              )}
            </div>
          ))}
        </div>
        {preview?.requires_live_ack && (
          <label className="confirm-ack">
            <input
              type="checkbox"
              checked={ack}
              onChange={(e) => setAck(e.target.checked)}
            />
            <span>
              Понимаю: в режиме «С подтверждением» кнопка в Telegram запускает
              реальные действия на оборудовании.
            </span>
          </label>
        )}
        <label className="confirmation-label">
          Для сохранения введите <strong>ПРИМЕНИТЬ</strong>
          <input
            autoComplete="off"
            value={confirmation}
            onChange={(e) => setConfirmation(e.target.value)}
            placeholder="ПРИМЕНИТЬ"
          />
        </label>
        <p className="dialog-note">
          <Clock3 size={13} />
          Предпросмотр действует 2 минуты. Агент применит изменения при
          следующем цикле.
        </p>
        {error && (
          <div className="form-error" role="alert">
            {error}
          </div>
        )}
        <div className="dialog-footer">
          <Button onClick={() => setPreview(null)} disabled={busy}>
            Отмена
          </Button>
          <Button variant="primary" loading={busy} onClick={apply}>
            <Check size={15} />
            Сохранить настройки
          </Button>
        </div>
      </Modal>
    </div>
  );
}
