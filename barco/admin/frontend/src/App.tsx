import { useCallback, useEffect, useMemo, useRef, useState } from "react";
import {
  Activity,
  ArrowRight,
  Bell,
  CheckCheck,
  ChevronRight,
  CircleAlert,
  Command,
  Film,
  LayoutDashboard,
  LockKeyhole,
  LogOut,
  Monitor,
  RefreshCw,
  Search,
  Settings2,
  ShieldCheck,
  X,
} from "lucide-react";
import type {
  HistoryData,
  Notify,
  Overview as OverviewData,
  Page,
} from "./types";
import { initialKey, makeClient } from "./lib";
import { Button, Modal, Skeleton } from "./components/ui";
import { Overview } from "./components/Overview";
import { History } from "./components/History";
import { ActionJournal } from "./components/ActionJournal";
import { MaxSettings } from "./components/MaxSettings";

const pages = {
  overview: {
    title: "Обзор сети",
    subtitle: "Все кинотеатры, подключения и службы в одном месте.",
    Icon: LayoutDashboard,
  },
  history: {
    title: "Журнал событий",
    subtitle: "История действий и диагностика — без лишнего шума.",
    Icon: Activity,
  },
  max: {
    title: "Настройки MAX",
    subtitle: "Привязки чатов и безопасные сценарии обработки сообщений.",
    Icon: Settings2,
  },
};
function Login({
  onLogin,
  busy,
  error,
}: {
  onLogin: (key: string) => void;
  busy: boolean;
  error: string;
}) {
  const [value, setValue] = useState("");
  return (
    <div className="login-page">
      <div className="login-brand">
        <span className="brand-icon">
          <Film size={23} />
        </span>
        Кинопульт
      </div>
      <div className="login-box">
        <span className="login-lock">
          <LockKeyhole size={23} />
        </span>
        <h1>
          Ваша операторская.
          <br />
          Всё под контролем.
        </h1>
        <p>
          Связь с кинотеатрами, события и настройки агентов — в одной локальной
          панели.
        </p>
        <form
          onSubmit={(e) => {
            e.preventDefault();
            onLogin(value.trim());
          }}
        >
          <label>
            Ключ доступа
            <input
              type="password"
              autoComplete="off"
              placeholder="Введите ключ панели"
              value={value}
              onChange={(e) => setValue(e.target.value)}
            />
          </label>
          {error && (
            <div className="form-error" role="alert">
              {error}
            </div>
          )}
          <Button
            type="submit"
            variant="primary"
            loading={busy}
            disabled={!value.trim()}
          >
            Войти в панель <ArrowRight size={16} />
          </Button>
        </form>
        <div className="login-tip">
          <InfoSymbol />
          <p>
            Откройте файл <strong>«Открыть админку.command»</strong> — вход
            выполнится автоматически. API-токен кинотеатра здесь не нужен.
          </p>
        </div>
      </div>
      <div className="login-bottom">
        <ShieldCheck size={14} />
        Только на этом Mac · без публичного доступа
      </div>
    </div>
  );
}
function InfoSymbol() {
  return <span className="info-symbol">i</span>;
}
export default function App() {
  const [key, setKey] = useState(initialKey);
  const [authenticated, setAuthenticated] = useState(false);
  const [authBusy, setAuthBusy] = useState(false);
  const [loginError, setLoginError] = useState("");
  const [page, setPage] = useState<Page>("overview");
  const [query, setQuery] = useState("");
  const [data, setData] = useState<OverviewData | null>(null);
  const [history, setHistory] = useState<HistoryData | null>(null);
  const [refreshing, setRefreshing] = useState(false);
  const [checking, setChecking] = useState(false);
  const [toast, setToast] = useState<{
    message: string;
    type: "success" | "error" | "info";
  } | null>(null);
  const [dirty, setDirty] = useState(false);
  const [leave, setLeave] = useState<Page | "logout" | null>(null);
  const search = useRef<HTMLInputElement>(null);
  const booted = useRef(false);
  const notify: Notify = useCallback(
    (message, type = "info") => setToast({ message, type }),
    [],
  );
  const clearAuth = useCallback(() => {
    sessionStorage.removeItem("barco-admin-key");
    setKey("");
    setAuthenticated(false);
    setData(null);
    setHistory(null);
    setDirty(false);
    setLoginError("Введите ключ или откройте панель через .command.");
  }, []);
  const api = useMemo(() => makeClient(key, clearAuth), [key, clearAuth]);
  async function authenticate(value: string) {
    setAuthBusy(true);
    setLoginError("");
    try {
      const client = makeClient(value, clearAuth);
      const overview = await client<OverviewData>("overview");
      sessionStorage.setItem("barco-admin-key", value);
      setKey(value);
      setData(overview);
      setAuthenticated(true);
      setPage("overview");
      setToast(null);
      client<HistoryData>("history")
        .then(setHistory)
        .catch(() =>
          notify("Журнал временно недоступен. Обновите данные.", "error"),
        );
    } catch (error) {
      setLoginError((error as Error).message);
    } finally {
      setAuthBusy(false);
    }
  }
  useEffect(() => {
    if (!booted.current) {
      booted.current = true;
      if (key) void authenticate(key);
    }
  }, []);
  useEffect(() => {
    if (!authenticated) return;
    const timer = setInterval(() => {
      api<OverviewData>("overview")
        .then(setData)
        .catch((error) => notify(error.message, "error"));
      api<HistoryData>("history")
        .then(setHistory)
        .catch(() => {});
    }, 30000);
    return () => clearInterval(timer);
  }, [authenticated, api, notify]);
  useEffect(() => {
    const handler = (event: KeyboardEvent) => {
      if ((event.metaKey || event.ctrlKey) && event.key === "k") {
        event.preventDefault();
        search.current?.focus();
      }
    };
    window.addEventListener("keydown", handler);
    return () => window.removeEventListener("keydown", handler);
  }, []);
  useEffect(() => {
    if (toast?.type === "success") {
      const timer = setTimeout(() => setToast(null), 7000);
      return () => clearTimeout(timer);
    }
  }, [toast]);
  async function refresh() {
    setRefreshing(true);
    try {
      const results = await Promise.all([
        api<OverviewData>("overview"),
        api<HistoryData>("history"),
      ]);
      setData(results[0]);
      setHistory(results[1]);
      notify("Сохранённые данные обновлены.", "success");
    } catch (error) {
      notify((error as Error).message, "error");
    } finally {
      setRefreshing(false);
    }
  }
  async function check() {
    setChecking(true);
    try {
      const result = await api<{ local_network: string }>("check", {});
      setData(await api<OverviewData>("overview"));
      setHistory(await api<HistoryData>("history"));
      notify(
        result.local_network === "up"
          ? "Проверка завершена. Выполнены только запросы доступности."
          : "Сеть Mac не подтверждена. Проверьте Tailscale и маршруты.",
        result.local_network === "up" ? "success" : "error",
      );
    } catch (error) {
      notify((error as Error).message, "error");
    } finally {
      setChecking(false);
    }
  }
  function navigate(next: Page | "logout") {
    if (next === page) return;
    if (dirty) {
      setLeave(next);
      return;
    }
    finishNavigate(next);
  }
  function finishNavigate(next: Page | "logout") {
    if (next === "logout") {
      clearAuth();
    } else {
      setPage(next);
      setQuery("");
      setToast(null);
      if (next === "history")
        api<HistoryData>("history")
          .then(setHistory)
          .catch((error) => notify(error.message, "error"));
    }
    setLeave(null);
    window.scrollTo({ top: 0, behavior: "instant" });
  }
  const issueCount =
    data?.cinemas.filter((c) =>
      Object.values(c.components).some(
        (v) => !["up", "not_configured"].includes(v),
      ),
    ).length || 0;
  if (!authenticated)
    return <Login onLogin={authenticate} busy={authBusy} error={loginError} />;
  return (
    <div className="app-shell">
      <aside className="sidebar">
        <button
          className="brand"
          onClick={() => navigate("overview")}
          aria-label="Кинопульт — на главную"
        >
          <span className="brand-icon">
            <Film size={22} />
          </span>
          <span>
            Кинопульт<small>CINEMA WORKSPACE</small>
          </span>
        </button>
        <div className="workspace-switch">
          <span className="workspace-avatar">
            <Monitor size={17} />
          </span>
          <div>
            <strong>Операторская</strong>
            <small>Этот Mac · локальный доступ</small>
          </div>
          <span className="workspace-chevron">
            <ChevronRight size={14} />
          </span>
        </div>
        <div className="nav-caption">РАБОЧЕЕ ПРОСТРАНСТВО</div>
        <nav aria-label="Основная навигация">
          {(Object.entries(pages) as [Page, typeof pages.overview][]).map(
            ([id, { title, Icon }]) => (
              <button
                key={id}
                className={`nav-item ${page === id ? "active" : ""}`}
                aria-current={page === id ? "page" : undefined}
                onClick={() => navigate(id)}
              >
                <Icon size={18} />
                <span>{title}</span>
                {id === "overview" && issueCount > 0 && <b>{issueCount}</b>}
              </button>
            ),
          )}
        </nav>
        <div className="sidebar-bottom">
          <div className="sidebar-safety">
            <span>
              <ShieldCheck size={17} />
            </span>
            <strong>Безопасный режим</strong>
            <p>
              В панели нет управления
              <br />
              оборудованием.
            </p>
          </div>
          <div className="sidebar-user">
            <span className="avatar">A</span>
            <div>
              <strong>Администратор</strong>
              <small>Локальная сессия</small>
            </div>
            <Button
              variant="ghost"
              size="icon"
              aria-label="Выйти из панели"
              title="Выйти из панели"
              onClick={() => navigate("logout")}
            >
              <LogOut size={15} />
            </Button>
          </div>
        </div>
      </aside>
      <div className="main-shell">
        <header className="topbar">
          <div className="breadcrumbs">
            <span>Операторская</span>
            <ChevronRight size={13} />
            <strong>{pages[page].title}</strong>
          </div>
          <div className="topbar-right">
            <span className="local-chip">
              <span className="tiny-dot green" />
              Локальное подключение
            </span>
            <span className="topbar-divider" />
            <span className="avatar avatar-small">A</span>
          </div>
        </header>
        <main className="main-content">
          <div className="page-heading">
            <div>
              <div className="page-eyebrow">
                <span className="tiny-dot blue" />
                РАБОЧЕЕ ПРОСТРАНСТВО
              </div>
              <h1>{pages[page].title}</h1>
              <p>{pages[page].subtitle}</p>
            </div>
            <div className="page-actions">
              {page !== "max" && (
                <Button
                  onClick={refresh}
                  loading={refreshing}
                  title="Перечитать сохранённые результаты"
                >
                  <RefreshCw size={15} />
                  Обновить
                </Button>
              )}
              {page === "overview" && (
                <Button variant="primary" onClick={check} loading={checking}>
                  <Activity size={15} />
                  Проверить связь
                </Button>
              )}
            </div>
          </div>
          {toast && (
            <div
              className={`toast toast-${toast.type}`}
              role={toast.type === "error" ? "alert" : "status"}
            >
              {toast.type === "error" ? (
                <CircleAlert size={18} />
              ) : toast.type === "success" ? (
                <CheckCheck size={18} />
              ) : (
                <Bell size={18} />
              )}
              <span>{toast.message}</span>
              <button
                aria-label="Закрыть уведомление"
                onClick={() => setToast(null)}
              >
                <X size={15} />
              </button>
            </div>
          )}
          <div className="content-toolbar">
            <div className="search-box">
              <Search size={16} />
              <input
                ref={search}
                aria-label="Поиск"
                placeholder={
                  page === "overview"
                    ? "Найти кинотеатр или IP-адрес…"
                    : page === "history"
                      ? "Поиск по событиям…"
                      : "Найти чат или кинотеатр…"
                }
                value={query}
                onChange={(e) => setQuery(e.target.value)}
              />
              {query ? (
                <button
                  aria-label="Очистить поиск"
                  onClick={() => setQuery("")}
                >
                  <X size={14} />
                </button>
              ) : (
                <kbd>
                  <Command size={10} /> K
                </kbd>
              )}
            </div>
            <div className="refresh-label">
              <ClockSymbol />
              {page === "overview"
                ? `Мониторинг раз в ${Math.round((data?.monitor_interval_seconds || 1800) / 60)} мин.`
                : page === "history"
                  ? "Последние сохранённые события"
                  : "Изменения только после подтверждения"}
            </div>
          </div>
          {!data ? (
            <Skeleton />
          ) : page === "overview" ? (
            <Overview
              data={data}
              history={history}
              query={query}
              onPage={navigate}
              api={api}
              notify={notify}
              onPaired={() => {
                void api<OverviewData>("overview")
                  .then(setData)
                  .catch((e) => notify((e as Error).message, "error"));
              }}
            />
          ) : page === "history" ? (
            <>
              <ActionJournal client={api} overview={data} />
              <History data={history} overview={data} query={query} />
            </>
          ) : (
            <MaxSettings
              api={api}
              overview={data}
              query={query}
              notify={notify}
              onDirtyChange={setDirty}
            />
          )}
          <footer className="page-footer">
            <span>
              <ShieldCheck size={13} />
              Проверки не изменяют состояние проекторов
            </span>
            <span>
              Кинопульт <i /> Локальная панель · v0.2
            </span>
          </footer>
        </main>
      </div>
      <Modal
        open={!!leave}
        onOpenChange={(v) => !v && setLeave(null)}
        title="Есть несохранённые изменения"
        description="Вы изменили настройки MAX, но ещё не сохранили их."
      >
        <p className="discard-description">
          При переходе на другую страницу правки будут потеряны. Текущий рабочий
          конфиг останется без изменений.
        </p>
        <div className="dialog-footer">
          <Button onClick={() => setLeave(null)}>
            Продолжить редактирование
          </Button>
          <Button
            variant="primary"
            onClick={() => leave && finishNavigate(leave)}
          >
            Не сохранять и перейти
          </Button>
        </div>
      </Modal>
    </div>
  );
}
function ClockSymbol() {
  return <RefreshCw size={12} />;
}
