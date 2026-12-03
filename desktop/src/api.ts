import { invoke } from "@tauri-apps/api/core";
import { open as openDialog } from "@tauri-apps/plugin-dialog";

export interface AppConfig {
  kisor_api_url: string;
  output_dir: string;
  chrome_path?: string | null;
  chrome_profile_dir: string;
  active_proxy_id?: number | null;
}

export interface ProxyItem {
  id: number;
  name?: string | null;
  raw_masked: string;
  scheme: string;
  host: string;
  port: number;
  username?: string | null;
  status: "unknown" | "ok" | "dead" | "checking" | string;
  ip?: string | null;
  latency_ms: number | null;
  checked_at?: number | null;
}

export interface AccountItem {
  id: string;
  provider: string;
  name: string;
  profile_path?: string | null;
  proxy_id?: number | null;
  readiness: string;
  cooldown_until?: number | null;
  max_concurrency: number;
  last_checked_at?: number | null;
  created_at: number;
}

export interface ModelCapability {
  id: string;
  model_id?: string;
  name: string;
  supported_operations: string[];
  supported_ratios: string[];
  supported_durations_sec: number[];
  max_input_images: number;
  native_audio: boolean;
  supports_resume: boolean;
  supports_cancel: boolean;
  verified: boolean;
}

export interface ProviderDescriptor {
  id: string;
  name: string;
  connection_modes: string[];
  models: ModelCapability[];
  default_model: string;
}

export interface CookieSessionResult {
  ok: boolean;
  message: string;
  checked_at: number;
}

// KisorDoc types
export interface KisorOption {
  key: string;
  label: string;
}

export interface KisorPackage {
  id: string;
  label: string;
}

export interface KisorGenerateRequest {
  option: string;
  package_label: string;
  templates: string[];
  config_row_range?: string | null;
  dry_run: boolean;
}

export interface KisorJobCreated {
  job_id: string;
  status: string;
  poll_url: string;
}

export interface KisorLogEvent {
  level?: string;
  message?: string;
  template?: string;
  ts?: string;
  [key: string]: unknown;
}

export interface KisorFileResult {
  template_name: string;
  success: boolean;
  output_path?: string | null;
  error?: string | null;
}

export interface KisorJobResult {
  success: boolean;
  total: number;
  succeeded: number;
  failed: number;
  skipped: number;
  duration_seconds: number;
  output_paths: string[];
  files: KisorFileResult[];
}

export interface KisorJobStatus {
  job_id: string;
  status: "pending" | "running" | "done" | "failed" | string;
  created_at: string;
  finished_at?: string | null;
  log_count: number;
  log: KisorLogEvent[];
  result?: KisorJobResult | null;
  error?: string | null;
}

export interface KisorJobSummary {
  job_id: string;
  status: string;
  created_at: string;
  finished_at?: string | null;
  option: string;
  package_id: string;
  templates: string[];
}

export const api = {
  // KisorDoc API
  kisorHealth: () =>
    invoke<{ status: string; version: string; time: string }>("kisor_health"),
  kisorGetOptions: () => invoke<KisorOption[]>("kisor_get_options"),
  kisorGetPackages: (option: string) =>
    invoke<KisorPackage[]>("kisor_get_packages", { option }),
  kisorGetTemplates: (option: string) =>
    invoke<string[]>("kisor_get_templates", { option }),
  kisorGenerate: (request: KisorGenerateRequest) =>
    invoke<KisorJobCreated>("kisor_generate", { request }),
  kisorGetJob: (jobId: string, logOffset = 0) =>
    invoke<KisorJobStatus>("kisor_get_job", { jobId, logOffset }),
  kisorListJobs: (limit = 20) =>
    invoke<KisorJobSummary[]>("kisor_list_jobs", { limit }),
  kisorDeleteJob: (jobId: string) =>
    invoke<{ deleted: string }>("kisor_delete_job", { jobId }),
  kisorDownloadJobZip: (jobId: string, destPath?: string | null) =>
    invoke<string>("kisor_download_job_zip", { jobId, destPath: destPath ?? null }),
  openFolder: (path: string) => invoke<void>("open_folder", { path }),

  // Settings
  getSettings: () => invoke<AppConfig>("get_settings"),
  saveSettings: (config: AppConfig) => invoke<void>("save_settings", { config }),

  // Muse Session & Account Management (giữ nguyên từ xitrum-AI-studio)
  checkMuseSession: () =>
    invoke<{ ok: boolean; message: string }>("check_muse_session"),
  checkMuseSessionByCookie: (params: {
    hatchSess: string;
    hatchNativeAuthDevice: string;
    hatchGw?: string;
    hatchVml?: string;
  }) => invoke<CookieSessionResult>("check_muse_session_by_cookie", params),

  listProviderDescriptors: () =>
    invoke<ProviderDescriptor[]>("list_provider_descriptors"),
  listAccounts: (provider?: string) =>
    invoke<AccountItem[]>("list_accounts", { provider: provider ?? null }),
  saveAccount: (account: AccountItem) =>
    invoke<void>("save_account", { account }),
  deleteAccount: (id: string) => invoke<void>("delete_account", { id }),
  checkAccountSession: (id: string) =>
    invoke<{
      ok: boolean;
      message: string;
      account_id: string;
      readiness: string;
      checked_at: number;
    }>("check_account_session", { id }),

  // Proxies
  addProxies: (text: string) =>
    invoke<{ added: number; invalid: number }>("add_proxies", { text }),
  listProxies: () => invoke<ProxyItem[]>("list_proxies"),
  testProxy: (proxyId: number) =>
    invoke<{ ok: boolean; ip?: string; latency_ms?: number; error?: string }>(
      "test_proxy",
      { proxyId }
    ),
  deleteProxy: (proxyId: number) => invoke<void>("delete_proxy", { proxyId }),
  deleteDeadProxies: () => invoke<number>("delete_dead_proxies"),
  pickDirectory: async () => {
    const selected = await openDialog({ directory: true, multiple: false });
    return typeof selected === "string" ? selected : null;
  },
};
