import { useEffect, useRef, useState } from "react";
import { Copy, Link2 } from "lucide-react";
import type { Cinema, Client, Notify } from "../types";
import { Button, Modal } from "./ui";

type Session = {
  id: string;
  code: string;
  expires_at: number;
  host: string;
  label: string;
};
type Result = { state: string; message: string; bot_reload_ok?: boolean };
export function PairingPanel({
  cinema,
  api,
  notify,
  onPaired,
  newTarget,
}: {
  cinema: Cinema;
  api: Client;
  notify: Notify;
  onPaired: () => void;
  newTarget?: { label: string; tailscale_ip: string };
}) {
  const [open, setOpen] = useState(false);
  const [busy, setBusy] = useState(false);
  const [session, setSession] = useState<Session | null>(null);
  const [result, setResult] = useState<Result | null>(null);
  const [error, setError] = useState("");
  const callback = useRef(onPaired);
  callback.current = onPaired;
  useEffect(() => {
    if (!session) return;
    let active = true;
    let timer: ReturnType<typeof setTimeout>;
    async function poll() {
      try {
        const value = await api<Result>(`pairing/${session!.id}/check`, {});
        if (!active) return;
        setResult(value);
        if (value.state === "completed") {
          notify(
            value.bot_reload_ok === false
              ? "Кинотеатр подключён. Telegram-бот нужно перезапустить на Mac."
              : "Кинотеатр подключён без передачи команд проектору.",
            "success",
          );
          callback.current();
          return;
        }
        if (["pending", "fetching", "applying"].includes(value.state))
          timer = setTimeout(poll, 3000);
      } catch (e) {
        if (active) setError((e as Error).message);
      }
    }
    timer = setTimeout(poll, 1000);
    return () => {
      active = false;
      clearTimeout(timer);
    };
  }, [session, api, notify]);
  async function create() {
    setBusy(true);
    setError("");
    setResult(null);
    try {
      setSession(
        await api<Session>("pairing", {
          cinema: cinema.id,
          confirmation: "СОПРЯЧЬ",
          ...newTarget,
        }),
      );
    } catch (e) {
      setError((e as Error).message);
    } finally {
      setBusy(false);
    }
  }
  async function close() {
    if (busy) return;
    if (
      session &&
      (!result || ["pending", "fetching", "applying"].includes(result.state))
    ) {
      try {
        await api(`pairing/${session.id}/cancel`, {});
      } catch {
        notify(
          "Не удалось подтвердить отмену кода. Проверьте статус сопряжения.",
          "error",
        );
      }
    }
    setSession(null);
    setResult(null);
    setOpen(false);
  }
  if (cinema.token_configured) return null;
  return (
    <section className="guardian-panel">
      <strong>Сопряжение с Mac</strong>
      <p>
        Подключите API и агент одним кодом. Существующие токены не заменяются;
        MAX и команды проектору не включаются.
      </p>
      <Button onClick={() => setOpen(true)}>
        <Link2 size={15} />
        Подключить по коду
      </Button>
      <Modal
        open={open}
        onOpenChange={(v) => !v && void close()}
        title="Сопряжение кинотеатра"
        description={`${cinema.label} · только регистрация подключения`}
      >
        {!session ? (
          <>
            <p>
              Создайте одноразовый код и вставьте его на Windows в «Подключение
              и статус → Сопряжение с Mac». Код действует 10 минут. Админка
              остаётся доступной только локально.
            </p>
            <Button variant="primary" loading={busy} onClick={create}>
              Создать код сопряжения
            </Button>
          </>
        ) : (
          <>
            <p>
              Проверьте компьютер: <strong>{session.host}</strong>. Код
              предназначен только для {session.label}.
            </p>
            <label className="confirmation-label">
              Одноразовый код
              <input
                readOnly
                value={session.code}
                aria-label="Код сопряжения"
                onFocus={(e) => e.target.select()}
              />
            </label>
            <Button
              onClick={async () => {
                try {
                  await navigator.clipboard.writeText(session.code);
                  notify("Код скопирован. Вставьте его на Windows.");
                } catch {
                  notify("Выделите и скопируйте код вручную.", "info");
                }
              }}
            >
              <Copy size={14} />
              Скопировать код
            </Button>
            <p>
              Действует до{" "}
              {new Date(session.expires_at * 1000).toLocaleTimeString("ru-RU")}.
              Не публикуйте код в чате.
            </p>
            <p role="status">
              {result?.message || "Ожидаем ввод кода на Windows."}
            </p>
          </>
        )}
        {error && (
          <div className="form-error" role="alert">
            {error}
          </div>
        )}
        <div className="dialog-footer">
          <Button disabled={busy} onClick={() => void close()}>
            Закрыть / отменить неиспользованный код
          </Button>
        </div>
      </Modal>
    </section>
  );
}

export function NewCinemaPairing({
  api,
  notify,
  onPaired,
}: {
  api: Client;
  notify: Notify;
  onPaired: () => void;
}) {
  const [open, setOpen] = useState(false);
  const [id, setId] = useState("");
  const [label, setLabel] = useState("");
  const [host, setHost] = useState("");
  const valid =
    /^[a-z][a-z0-9_]{0,40}$/.test(id) &&
    label.trim().length > 0 &&
    /^100\.\d{1,3}\.\d{1,3}\.\d{1,3}$/.test(host);
  const cinema: Cinema = {
    id,
    label,
    api_url: null,
    token_configured: false,
    checked_at: null,
    components: { computer: "unknown", api: "unknown", projector: "unknown" },
  };
  return (
    <>
      <Button onClick={() => setOpen(true)}>
        <Link2 size={15} />
        Подключить кинотеатр
      </Button>
      <Modal
        open={open}
        onOpenChange={setOpen}
        title="Новый кинотеатр"
        description="Сначала код, затем подтверждение на Windows"
      >
        <label className="confirmation-label">
          ID латиницей (например, kozulka)
          <input value={id} onChange={(e) => setId(e.target.value)} />
        </label>
        <label className="confirmation-label">
          Название
          <input
            value={label}
            maxLength={100}
            onChange={(e) => setLabel(e.target.value)}
          />
        </label>
        <label className="confirmation-label">
          Tailscale IPv4 компьютера кинотеатра
          <input value={host} onChange={(e) => setHost(e.target.value)} />
        </label>
        {valid ? (
          <PairingPanel
            key={id + host + label}
            cinema={cinema}
            api={api}
            notify={notify}
            newTarget={{ label, tailscale_ip: host }}
            onPaired={() => {
              setOpen(false);
              onPaired();
            }}
          />
        ) : (
          <p>
            Заполните все поля. Адрес дополнительно проверяется сервером. Если
            компьютер уже есть в списке, откройте его карточку.
          </p>
        )}
      </Modal>
    </>
  );
}
