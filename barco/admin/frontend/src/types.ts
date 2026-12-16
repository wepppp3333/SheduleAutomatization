export type Page = "overview" | "history" | "max";
export type Status =
  "up" | "down" | "unknown" | "unsupported" | "auth_error" | "not_configured";
export type Mode = "observe" | "test" | "live";
export type Components = Record<"computer" | "api" | "projector", Status>;
export type Cinema = {
  id: string;
  label: string;
  api_url: string | null;
  components: Components;
  checked_at: string | null;
  token_configured: boolean;
  guardian_configured?: boolean;
  projector_web_url?: string | null;
};
export type Overview = {
  cinemas: Cinema[];
  services: Record<string, string>;
  checkpoints: Record<string, number>;
  monitor_interval_seconds: number;
  local_network: Status | null;
  control_enabled: false;
  server_time: string;
};
export type ChatRow = {
  chat: string;
  label: string;
  cinema: string | null;
  profile: string;
  mode: Mode;
};
export type MaxSettings = {
  revision: string;
  enabled: boolean;
  interval_seconds: number;
  rows: ChatRow[];
};
export type Change = {
  revision: string;
  enabled: boolean;
  rows: Pick<ChatRow, "chat" | "cinema" | "mode">[];
};
export type Difference =
  | {
      chat: string;
      label: string;
      before: { cinema: string | null; mode: Mode };
      after: { cinema: string | null; mode: Mode };
    }
  | { enabled_before: boolean; enabled_after: boolean };
export type Preview = {
  preview: string;
  expires: number;
  differences: Difference[];
  requires_live_ack: boolean;
};
export type Job = {
  created: number;
  cinema: string;
  action: string;
  status: string;
  job_id: string | null;
};
export type HistoryData = {
  jobs: Job[];
  messages: { id: number; text: string }[];
  errors: { source: string; text: string }[];
  events: { created: string; kind: string; detail: unknown }[];
  observer_available: boolean;
};
export type Notify = (
  message: string,
  type?: "success" | "error" | "info",
) => void;
export type Client = <T>(path: string, body?: unknown) => Promise<T>;
