import { render, screen, waitFor } from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import { describe, it, expect, vi } from "vitest";
import { PairingPanel } from "./components/PairingPanel";
import type { Cinema, Client } from "./types";
const cinema: Cinema = {
  id: "kozulka",
  label: "Козулька",
  api_url: null,
  token_configured: false,
  checked_at: null,
  components: { computer: "up", api: "unknown", projector: "unknown" },
};
describe("Pairing", () => {
  it("does not contact the agent or create a code on render", () => {
    const api = vi.fn();
    render(
      <PairingPanel
        cinema={cinema}
        api={api}
        notify={vi.fn()}
        onPaired={vi.fn()}
      />,
    );
    expect(
      screen.getByRole("button", { name: "Подключить по коду" }),
    ).toBeInTheDocument();
    expect(api).not.toHaveBeenCalled();
  });
  it("creates a scoped code only after explicit confirmation and cancels unused code", async () => {
    const user = userEvent.setup();
    const api = vi.fn(async () => ({
      id: "fixture",
      code: "BC1-TEST-CODE",
      expires_at: Date.now() / 1000 + 600,
      host: "100.82.240.85",
      label: "Козулька",
    }));
    render(
      <PairingPanel
        cinema={cinema}
        api={api as Client}
        notify={vi.fn()}
        onPaired={vi.fn()}
      />,
    );
    await user.click(
      screen.getByRole("button", { name: "Подключить по коду" }),
    );
    expect(api).not.toHaveBeenCalled();
    await user.click(
      screen.getByRole("button", { name: "Создать код сопряжения" }),
    );
    expect(api).toHaveBeenCalledWith("pairing", {
      cinema: "kozulka",
      confirmation: "СОПРЯЧЬ",
    });
    expect(screen.getByRole("textbox", { name: "Код сопряжения" })).toHaveValue(
      "BC1-TEST-CODE",
    );
    await user.click(
      screen.getByRole("button", {
        name: "Закрыть / отменить неиспользованный код",
      }),
    );
    expect(api).toHaveBeenCalledWith("pairing/fixture/cancel", {});
  });
  it("polls local enrollment, never posts projector commands or shows tokens", async () => {
    const user = userEvent.setup();
    const paired = vi.fn();
    const api = vi.fn(async (path: string) =>
      path === "pairing"
        ? {
            id: "fixture",
            code: "BC1-TEST",
            expires_at: Date.now() / 1000 + 600,
            host: "100.82.240.85",
            label: "Козулька",
          }
        : { state: "completed", message: "Кинотеатр подключён." },
    );
    render(
      <PairingPanel
        cinema={cinema}
        api={api as Client}
        notify={vi.fn()}
        onPaired={paired}
      />,
    );
    await user.click(
      screen.getByRole("button", { name: "Подключить по коду" }),
    );
    await user.click(
      screen.getByRole("button", { name: "Создать код сопряжения" }),
    );
    await waitFor(() => expect(paired).toHaveBeenCalledOnce(), {
      timeout: 2500,
    });
    expect(api).toHaveBeenCalledWith("pairing/fixture/check", {});
    expect(api.mock.calls.every(([path]) => path.startsWith("pairing"))).toBe(
      true,
    );
    expect(
      screen.queryByText(/api_token|guardian_token/),
    ).not.toBeInTheDocument();
  });
  it("does not offer automatic replacement of existing credentials", () => {
    const api = vi.fn();
    render(
      <PairingPanel
        cinema={{ ...cinema, token_configured: true }}
        api={api}
        notify={vi.fn()}
        onPaired={vi.fn()}
      />,
    );
    expect(
      screen.queryByRole("button", { name: "Подключить по коду" }),
    ).not.toBeInTheDocument();
    expect(api).not.toHaveBeenCalled();
  });
});
