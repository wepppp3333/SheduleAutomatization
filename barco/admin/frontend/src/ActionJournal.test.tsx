import { render, screen, waitFor } from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import { describe, it, expect, vi } from "vitest";
import { ActionJournal } from "./components/ActionJournal";
import type { Client, Overview } from "./types";

describe("Action journal", () => {
  it("loads archived output on selection without control requests", async () => {
    const api = vi.fn(async (path: string) =>
      path === "action-journal"
        ? {
            jobs: [
              {
                cinema: "fixture",
                job_id: "job",
                action: "enable-schedule",
                status: "success",
                started_at: "2026-01-01",
              },
            ],
            sources: { fixture: "up" },
          }
        : {
            entries: [{ seq: 1, text: "Confirmed fixture output\n" }],
            cursor: 1,
          },
    );
    render(
      <ActionJournal
        client={api as Client}
        overview={{ cinemas: [{ id: "fixture", label: "Тест" }] } as Overview}
      />,
    );
    await userEvent.click(
      await screen.findByRole("button", { name: /enable-schedule/ }),
    );
    await waitFor(() =>
      expect(screen.getByLabelText("Полный журнал операции")).toHaveTextContent(
        "Confirmed fixture output",
      ),
    );
    expect(
      api.mock.calls.every(([path]) => path.startsWith("action-journal")),
    ).toBe(true);
  });
});
