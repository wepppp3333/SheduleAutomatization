import { render, screen } from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import { describe, it, expect, vi } from "vitest";
import { GuardianPanel } from "./components/GuardianPanel";
import type { Cinema, Client } from "./types";

const cinema: Cinema = {
  id: "shikhazany",
  label: "Шихазаны",
  api_url: "http://100.68.45.107:8080",
  components: { computer: "up", api: "up", projector: "up" },
  checked_at: null,
  token_configured: true,
};
describe("GuardianPanel", () => {
  it("displays idle in Russian without changing the protocol", async () => {
    const user = userEvent.setup();
    const api = vi.fn(async () => ({
      api_reachable: true,
      api_status: "idle",
      managed: true,
      needs_review: false,
    }));
    render(
      <GuardianPanel
        cinema={{ ...cinema, guardian_configured: true }}
        api={api as Client}
        notify={vi.fn()}
      />,
    );
    await user.click(screen.getByRole("button", { name: "Статус агента" }));
    expect(screen.getByText("Готов к командам")).toBeInTheDocument();
    expect(screen.queryByText("idle")).not.toBeInTheDocument();
    expect(
      screen.getByRole("button", { name: "Перезапустить API" }),
    ).toBeEnabled();
    expect(api).toHaveBeenCalledTimes(1);
  });
  it("does not contact an unconfigured guardian", () => {
    const api = vi.fn();
    render(<GuardianPanel cinema={cinema} api={api} notify={vi.fn()} />);
    expect(screen.getByText("Не подключён")).toBeInTheDocument();
    expect(
      screen.queryByRole("button", { name: "Запустить API" }),
    ).not.toBeInTheDocument();
    expect(api).not.toHaveBeenCalled();
  });
  it("requires status, preview and typed confirmation before sending", async () => {
    const user = userEvent.setup();
    const api = vi.fn(async (path: string) =>
      path.endsWith("/preview")
        ? { id: "fixture", action: "start", description: "Запустить API" }
        : path === "guardian/confirm"
          ? { status: "starting" }
          : {
              api_reachable: false,
              api_status: "unknown",
              managed: false,
              needs_review: false,
            },
    );
    render(
      <GuardianPanel
        cinema={{ ...cinema, guardian_configured: true }}
        api={api as Client}
        notify={vi.fn()}
      />,
    );
    expect(
      screen.getByRole("button", { name: "Запустить API" }),
    ).toBeDisabled();
    await user.click(screen.getByRole("button", { name: "Статус агента" }));
    await user.click(screen.getByRole("button", { name: "Запустить API" }));
    const confirm = screen.getByRole("button", {
      name: "Подтвердить восстановление",
    });
    expect(confirm).toBeDisabled();
    expect(api).toHaveBeenCalledTimes(2);
    await user.type(screen.getByRole("textbox"), "ВОССТАНОВИТЬ API");
    await user.click(confirm);
    expect(api).toHaveBeenLastCalledWith("guardian/confirm", {
      id: "fixture",
      confirmation: "ВОССТАНОВИТЬ API",
    });
  });
  it("does not allow restarting a busy API", async () => {
    const user = userEvent.setup();
    const api = vi.fn(async () => ({
      api_reachable: true,
      api_status: "running",
      managed: true,
      needs_review: false,
    }));
    render(
      <GuardianPanel
        cinema={{ ...cinema, guardian_configured: true }}
        api={api as Client}
        notify={vi.fn()}
      />,
    );
    await user.click(screen.getByRole("button", { name: "Статус агента" }));
    expect(
      screen.getByRole("button", { name: "Перезапустить API" }),
    ).toBeDisabled();
    expect(api).toHaveBeenCalledTimes(1);
  });
});
