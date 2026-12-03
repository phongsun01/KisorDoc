import { invoke } from "@tauri-apps/api/core";

export interface AppConfig {
  kisor_api_url: string;
  output_dir: string;
}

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

  getSettings: () => invoke<AppConfig>("get_settings"),
  saveSettings: (config: AppConfig) => invoke<void>("save_settings", { config }),
};
