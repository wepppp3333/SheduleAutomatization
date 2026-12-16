import type { Cinema, Mode, Status } from "./types";

export const statusLabels: Record<Status, string> = {
  up: "Доступен",
  down: "Не отвечает",
  unknown: "Не подтверждено",
  unsupported: "Обновите API",
  auth_error: "Ошибка токена",
  not_configured: "Не настроено",
};
export const modeLabels: Record<Mode, string> = {
  observe: "Наблюдение",
  test: "Тестовый режим",
  live: "С подтверждением",
};
export const actionLabels: Record<string, string> = {
  current: "Остановка сеанса и возврат очереди",
  pause15: "Остановка и возврат очереди через 15 минут",
  queue_on: "Включение очереди",
  stop_off: "Остановка сеанса и отключение очереди",
};
export const jobLabels: Record<string, string> = {
  idle: "Готов к командам",
  waiting: "Ожидание",
  pending: "Ожидает подтверждения / очереди",
  submitting: "Отправляется",
  accepted: "Принято API",
  running: "Выполняется",
  success: "Завершено",
  failed: "Ошибка",
  simulated: "Тест завершён",
  expired: "Истекло",
  superseded: "Заменено",
  cancelled: "Отменено",
  unknown: "Нужна проверка",
  interrupted: "Прервано",
};
export function endpointHost(url: string) {
  try {
    return new URL(url).hostname;
  } catch {
    return "Некорректный адрес";
  }
}
export function tone(value: string) {
  return ["up", "success", "running", "simulated"].includes(value)
    ? "green"
    : ["down", "auth_error", "failed"].includes(value)
      ? "red"
      : value === "not_configured"
        ? "neutral"
        : "amber";
}
export function overall(cinema: Cinema): Status {
  const values = Object.values(cinema.components).filter(
    (v) => v !== "not_configured",
  );
  return values.length && values.every((v) => v === "up")
    ? "up"
    : values.some((v) => ["down", "auth_error"].includes(v))
      ? "down"
      : "unknown";
}
export function date(value: number | string | null | undefined, full = false) {
  if (!value) return "Нет данных";
  const d = new Date(typeof value === "number" ? value * 1000 : value);
  if (Number.isNaN(d.getTime())) return "Время неизвестно";
  return new Intl.DateTimeFormat("ru-RU", {
    ...(full ? ({ day: "2-digit", month: "short" } as const) : {}),
    hour: "2-digit",
    minute: "2-digit",
    timeZone: "Europe/Moscow",
  }).format(d);
}
export function ago(stamp: string | number | null | undefined) {
  if (!stamp) return "Проверка ещё не выполнялась";
  const seconds = Math.max(
    0,
    Math.round(
      (Date.now() -
        new Date(typeof stamp === "number" ? stamp * 1000 : stamp).getTime()) /
        1000,
    ),
  );
  if (!Number.isFinite(seconds)) return "Время неизвестно";
  return seconds < 60
    ? "Только что"
    : seconds < 3600
      ? `${Math.floor(seconds / 60)} мин. назад`
      : seconds < 86400
        ? `${Math.floor(seconds / 3600)} ч. назад`
        : date(stamp, true) + " МСК";
}
export function initialKey() {
  const fragment = new URLSearchParams(location.hash.slice(1));
  const key =
    fragment.get("key") || sessionStorage.getItem("barco-admin-key") || "";
  if (location.hash) window.history.replaceState(null, "", location.pathname);
  return key;
}
export function makeClient(key: string, logout: () => void) {
  return async function request<T>(path: string, body?: unknown): Promise<T> {
    const headers: Record<string, string> = { Authorization: `Bearer ${key}` };
    const options: RequestInit = { headers, cache: "no-store" };
    if (body !== undefined) {
      options.method = "POST";
      headers["X-Admin-Request"] = "1";
      headers["Content-Type"] = "application/json";
      options.body = JSON.stringify(body);
    }
    let response: Response;
    try {
      response = await fetch("/api/" + path, options);
    } catch {
      throw new Error("Панель недоступна. Проверьте её локальную службу.");
    }
    let data: { detail?: unknown };
    try {
      data = await response.json();
    } catch {
      throw new Error("Некорректный ответ панели. Повторите запрос.");
    }
    if (!response.ok) {
      if (response.status === 401) logout();
      throw new Error(
        typeof data.detail === "string"
          ? data.detail
          : "Не удалось выполнить запрос. Обновите данные.",
      );
    }
    return data as T;
  };
}
