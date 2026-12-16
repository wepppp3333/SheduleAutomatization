import { render, screen, waitFor, within } from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import { describe, it, expect, vi } from "vitest";
import App from "./App";
import { makeClient, overall } from "./lib";
import type { MaxSettings, Overview } from "./types";

const overview: Overview = {
  cinemas: [
    {
      id: "lukoyanov",
      label: "Лукоянов",
      api_url: "http://100.64.0.1:8080",
      projector_web_url: "https://100.64.0.1:43744/",
      components: { computer: "up", api: "up", projector: "up" },
      checked_at: new Date().toISOString(),
      token_configured: true,
    },
    {
      id: "kinel",
      label: "Кинель",
      api_url: "http://100.64.0.2:8080",
      components: { computer: "up", api: "down", projector: "unknown" },
      checked_at: new Date().toISOString(),
      token_configured: true,
    },
  ],
  services: { bot: "running", observer: "running", admin: "running" },
  checkpoints: { "-1": Date.now() / 1000 },
  monitor_interval_seconds: 1800,
  local_network: "up",
  control_enabled: false,
  server_time: new Date().toISOString(),
};
const history = {
  jobs: [],
  messages: [],
  errors: [],
  events: [],
  observer_available: true,
};
const settings: MaxSettings = {
  revision: "revision-1",
  enabled: true,
  interval_seconds: 30,
  rows: [
    {
      chat: "-1",
      label: "Лукоянов",
      cinema: "lukoyanov",
      profile: "lukoyanov",
      mode: "live",
    },
  ],
};
function fixture() {
  sessionStorage.setItem("barco-admin-key", "fixture-only");
  const requests: { path: string; method: string; body: any }[] = [];
  const fetch = vi.fn(async (input: RequestInfo | URL, init?: RequestInit) => {
    const path = String(input);
    const body = init?.body ? JSON.parse(String(init.body)) : undefined;
    requests.push({ path, method: init?.method || "GET", body });
    let response: unknown;
    if (path === "/api/overview") response = overview;
    else if (path === "/api/history") response = history;
    else if (path === "/api/max") response = settings;
    else if (path === "/api/check") response = { local_network: "up" };
    else if (path === "/api/max/preview")
      response = {
        preview: "signed-fixture",
        expires: Math.floor(Date.now() / 1000) + 120,
        differences: [
          {
            chat: "-1",
            label: "Лукоянов",
            before: { cinema: "lukoyanov", mode: "live" },
            after: { cinema: "lukoyanov", mode: "test" },
          },
        ],
        requires_live_ack: true,
      };
    else if (path === "/api/max/apply")
      response = {
        ...settings,
        revision: "revision-2",
        rows: settings.rows.map((r) => ({ ...r, mode: "test" })),
      };
    else throw new Error("Unexpected request: " + path);
    return new Response(JSON.stringify(response), {
      status: 200,
      headers: { "Content-Type": "application/json" },
    });
  });
  vi.stubGlobal("fetch", fetch);
  return requests;
}
async function ready() {
  await screen.findByRole("heading", { name: "Обзор сети", level: 1 });
}

describe("Operator UI", () => {
  it("shows real state semantics, searches and filters cinemas", async () => {
    fixture();
    render(<App />);
    await ready();
    const search = screen.getByRole("textbox", { name: "Поиск" });
    await userEvent.type(search, "Лукоянов");
    expect(
      screen.getByRole("heading", { name: "Лукоянов" }),
    ).toBeInTheDocument();
    expect(
      screen.queryByRole("heading", { name: "Кинель" }),
    ).not.toBeInTheDocument();
    await userEvent.clear(search);
    await userEvent.click(
      screen.getByRole("button", { name: /Требуют внимания/ }),
    );
    expect(screen.getByRole("heading", { name: "Кинель" })).toBeInTheDocument();
    expect(
      screen.queryByRole("heading", { name: "Лукоянов" }),
    ).not.toBeInTheDocument();
  });
  it("switches to table and opens read-only details", async () => {
    const requests = fixture();
    render(<App />);
    await ready();
    await userEvent.click(screen.getByRole("button", { name: "Таблица" }));
    expect(screen.getByRole("table")).toBeInTheDocument();
    await userEvent.click(
      screen.getByRole("button", { name: "Подробности: Лукоянов" }),
    );
    const dialog = await screen.findByRole("dialog");
    expect(
      within(dialog).getByText("Диагностика подключения · только чтение"),
    ).toBeInTheDocument();
    expect(
      within(dialog).getByText("http://100.64.0.1:8080"),
    ).toBeInTheDocument();
    expect(requests.every((r) => r.method === "GET")).toBe(true);
    const projectorLink = within(dialog).getByRole("link", {
      name: "Открыть веб-интерфейс проектора",
    });
    expect(projectorLink).toHaveAttribute("href", "https://100.64.0.1:43744/");
    expect(projectorLink).toHaveAttribute("target", "_blank");
    expect(projectorLink).toHaveAttribute("rel", "noopener noreferrer");
    await userEvent.keyboard("{Escape}");
    await waitFor(() =>
      expect(screen.queryByRole("dialog")).not.toBeInTheDocument(),
    );
  });
  it("manual check only calls the existing safe endpoint", async () => {
    const requests = fixture();
    render(<App />);
    await ready();
    await userEvent.click(
      screen.getByRole("button", { name: "Проверить связь" }),
    );
    await screen.findByRole("status");
    expect(
      requests.filter((r) => r.method === "POST").map((r) => r.path),
    ).toEqual(["/api/check"]);
  });
  it("keeps unsaved MAX edits and requires explicit preview and confirmation", async () => {
    const requests = fixture();
    render(<App />);
    await ready();
    await userEvent.click(
      screen.getByRole("button", { name: "Настройки MAX" }),
    );
    const mode = await screen.findByRole("combobox", {
      name: "Режим: Лукоянов",
    });
    await userEvent.selectOptions(mode, "test");
    expect(
      screen.getByText("Есть несохранённые изменения"),
    ).toBeInTheDocument();
    await userEvent.click(
      screen.getByRole("button", { name: "Журнал событий" }),
    );
    expect(
      await screen.findByRole("dialog", {
        name: "Есть несохранённые изменения",
      }),
    ).toBeInTheDocument();
    await userEvent.click(
      screen.getByRole("button", { name: "Продолжить редактирование" }),
    );
    expect(mode).toHaveValue("test");
    await userEvent.click(
      screen.getByRole("button", { name: "Проверить изменения" }),
    );
    const dialog = await screen.findByRole("dialog", {
      name: "Подтвердите изменения",
    });
    await userEvent.click(
      within(dialog).getByRole("button", { name: "Сохранить настройки" }),
    );
    expect(requests.some((r) => r.path === "/api/max/apply")).toBe(false);
    await userEvent.type(within(dialog).getByRole("textbox"), "ПРИМЕНИТЬ");
    await userEvent.click(within(dialog).getByRole("checkbox"));
    await userEvent.click(
      within(dialog).getByRole("button", { name: "Сохранить настройки" }),
    );
    await screen.findByText("Изменения сохранены");
    const apply = requests.find((r) => r.path === "/api/max/apply");
    expect(apply?.body.confirmation).toBe("ПРИМЕНИТЬ");
    expect(apply?.body.change.rows[0].mode).toBe("test");
    expect(requests.some((r) => r.path.includes("/player/"))).toBe(false);
    const historyReads = requests.filter(
      (r) => r.path === "/api/history",
    ).length;
    await userEvent.click(
      screen.getByRole("button", { name: "Журнал событий" }),
    );
    await waitFor(() =>
      expect(
        requests.filter((r) => r.path === "/api/history").length,
      ).toBeGreaterThan(historyReads),
    );
  });
  it("discards unsaved edits only after confirmation and makes no config POST", async () => {
    const requests = fixture();
    render(<App />);
    await ready();
    await userEvent.click(
      screen.getByRole("button", { name: "Настройки MAX" }),
    );
    await userEvent.selectOptions(
      await screen.findByRole("combobox", { name: "Режим: Лукоянов" }),
      "test",
    );
    await userEvent.click(
      screen.getByRole("button", { name: "Журнал событий" }),
    );
    await userEvent.click(
      await screen.findByRole("button", { name: "Не сохранять и перейти" }),
    );
    expect(
      await screen.findByRole("heading", { name: "Журнал событий", level: 1 }),
    ).toBeInTheDocument();
    expect(requests.some((r) => r.method === "POST")).toBe(false);
  });
  it("renders untrusted messages as plain text, not markup", async () => {
    const calls = fixture();
    const original = globalThis.fetch;
    vi.stubGlobal(
      "fetch",
      vi.fn(async (input, init) =>
        String(input) === "/api/history"
          ? new Response(
              JSON.stringify({
                ...history,
                messages: [{ id: 1, text: "<img src=x onerror=alert(1)>" }],
              }),
              { status: 200 },
            )
          : original(input, init),
      ),
    );
    render(<App />);
    await ready();
    await userEvent.click(
      screen.getByRole("button", { name: "Журнал событий" }),
    );
    await userEvent.click(
      screen.getByRole("button", { name: /Распознавание/ }),
    );
    expect(
      await screen.findByText("<img src=x onerror=alert(1)>"),
    ).toBeInTheDocument();
    expect(document.querySelector("img")).toBeNull();
    expect(calls.some((r) => r.method === "POST")).toBe(false);
  });
  it("does not reclassify unknown availability as healthy", () => {
    expect(
      overall({
        ...overview.cinemas[0],
        components: { computer: "up", api: "unknown", projector: "unknown" },
      }),
    ).toBe("unknown");
    expect(overall(overview.cinemas[1])).toBe("down");
  });
  it("API client preserves auth and CSRF guards and logs out on 401", async () => {
    const fetch = vi
      .fn()
      .mockResolvedValue(
        new Response(JSON.stringify({ detail: "Нужен ключ" }), { status: 401 }),
      );
    vi.stubGlobal("fetch", fetch);
    const logout = vi.fn();
    await expect(
      makeClient("fixture-key", logout)("check", {}),
    ).rejects.toThrow("Нужен ключ");
    expect(logout).toHaveBeenCalledOnce();
    expect(fetch.mock.calls[0][1].headers).toMatchObject({
      Authorization: "Bearer fixture-key",
      "X-Admin-Request": "1",
    });
  });
});
