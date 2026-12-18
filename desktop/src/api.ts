import { invoke } from "@tauri-apps/api/core";

export interface AppConfig {
  kisor_api_url: string;
  output_dir: string;
  theme?: string;
  ai_provider?: string;
  ai_base_url?: string;
  ai_model?: string;
  ai_confirm_before_write?: boolean;
  ai_max_file_mb?: number;
  ai_max_pdf_pages?: number;
}

export interface AiConfigView {
  ai_provider: string;
  ai_base_url: string;
  ai_model: string;
  ai_confirm_before_write: boolean;
  ai_max_file_mb: number;
  ai_max_pdf_pages: number;
  has_api_key: boolean;
  saved_providers: string[];
}

export interface AiSaveConfigPayload {
  ai_provider: string;
  ai_base_url: string;
  ai_model: string;
  ai_confirm_before_write: boolean;
  ai_max_file_mb: number;
  ai_max_pdf_pages: number;
  api_key?: string | null;
}

export interface AiTestConnectionResult {
  ok: boolean;
  provider: string;
  model: string;
  reply: string;
  prompt_tokens: number;
  completion_tokens: number;
  total_tokens: number;
  estimated_cost_usd: number;
  cost_known: boolean;
  is_cloud: boolean;
  latency_ms: number;
}

export interface AiUsageInfo {
  provider: string;
  model: string;
  prompt_tokens: number;
  completion_tokens: number;
  total_tokens: number;
  estimated_cost_usd: number;
  cost_known: boolean;
  is_cloud: boolean;
  latency_ms: number;
}

export interface WinRtOcrStatus {
  available: boolean;
  has_vietnamese: boolean;
  languages: string[];
  selected_language: string | null;
  install_hint: string;
}

export interface AiExtractPreviewResponse {
  ok: boolean;
  source_file: string;
  target_file: string;
  target_sheet: string;
  sheet_columns: string[];
  method_used: string;
  doc_type: string;
  summary: string;
  fields: Record<string, string | number>;
  confidence: Record<string, "high" | "medium" | "low" | string>;
  notes: string[];
  warnings: string[];
  ocr_preview: string;
  usage: AiUsageInfo;
}

export interface AiAuditIssue {
  severity: "error" | "warning" | "info" | string;
  field: string;
  message: string;
  suggestion: string;
  source: "rule" | "ai" | string;
}

export interface AiAuditPackageResponse {
  ok: boolean;
  option: string;
  package_label: string;
  package_id: string;
  sheet: string;
  audited_members?: string[];
  audited_rows_count?: number;
  filled_columns_count: number;
  empty_columns_count: number;
  warnings?: string[];
  summary: string;
  issues: AiAuditIssue[];
  usage: AiUsageInfo | null;
}

export interface AiTemplatePatchProposal {
  patch_id: string;
  old_text: string;
  new_text: string;
  reason: string;
  occurrences: number;
}

export interface AiTemplateDiagnoseResponse {
  ok: boolean;
  template_name: string;
  template_file: string;
  template_path: string;
  file_sha256: string;
  schema_only: boolean;
  current_syntax_ok: boolean;
  current_syntax_error: string;
  tagged_paragraphs_count: number;
  diagnosis: string;
  patches: AiTemplatePatchProposal[];
  unmatched_suggestions: { old_text: string; new_text: string; reason: string }[];
  usage: AiUsageInfo;
}

export interface AiTemplateApplyPatchResponse {
  ok: boolean;
  template_name: string;
  template_file: string;
  template_path: string;
  applied_patches: number;
  total_replacements: number;
  checkpoint_id: string;
  new_sha256: string;
  dry_run_syntax_ok: boolean;
  dry_run_error: string;
  undeclared_vars: string[];
}

export interface AiTemplateConvertItem {
  item_id: string;
  old_text: string;
  new_text: string;
  variable: string;
  in_config: boolean;
  occurrences: number;
  reason: string;
}

export interface AiTemplateConvertPreviewResponse {
  ok: boolean;
  source_file: string;
  source_path: string;
  source_sha256?: string;
  suggested_output_path: string;
  option: string;
  truncated?: boolean;
  warnings?: string[];
  summary: string;
  items: AiTemplateConvertItem[];
  usage: AiUsageInfo;
}

export interface AiTemplateConvertSaveResponse {
  ok: boolean;
  source_path: string;
  output_path: string;
  output_name: string;
  selected_items: number;
  total_replacements: number;
  checkpoint_id: string | null;
  dry_run_syntax_ok: boolean;
  dry_run_error: string;
  undeclared_vars: string[];
}

export interface DocxNd30Issue {
  category: string;
  location: string;
  message: string;
}

export interface DocxNd30PreviewResponse {
  ok: boolean;
  file_name: string;
  file_path: string;
  file_sha256: string;
  blockers: DocxNd30Issue[];
  advisories: DocxNd30Issue[];
  summary_counts: {
    sections_need_margin_fix: number;
    non_tnr_runs: number;
    legacy_encoding_paras: number;
    whitespace_fixable_paras: number;
    trailing_empty_paras: number;
    consecutive_blanks: number;
  };
}

export interface DocxNd30ApplyResponse {
  ok: boolean;
  file_name: string;
  file_path: string;
  checkpoint_id: string;
  new_sha256: string;
  fixed_sections: number;
  fixed_fonts: number;
  fixed_paragraphs: number;
  removed_empty_paragraphs: number;
}

export interface DocxSpellIssue {
  kind: "typo" | "invalid_syllable" | "duplicate_word" | "ai_style" | string;
  token: string;
  suggestion: string;
  reason: string;
  location: string;
  context: string;
  source: string;
}

export interface DocxSpellcheckResponse {
  ok: boolean;
  file_name: string;
  file_path: string;
  checked_paragraphs: number;
  issues_count: number;
  summary: string;
  issues: DocxSpellIssue[];
  usage: AiUsageInfo | null;
}

export interface HsmtDocumentSummary {
  ma: string;
  ten_file: string;
  duong_dan: string;
  sha256: string;
  dinh_dang: string;
  vai_tro: string;
  trang_thai: string;
  ghi_chu: string;
  so_trang: number | null;
  trang_khong_chu: number[];
  so_khoi: number;
}

export interface HsmtPackageSummary {
  parser_version: string;
  goi: string;
  meta: Record<string, string>;
  ban_do_trang: Record<string, { tu: number; den: number }>;
  phan_lo: { code: string; name: string; bid_security_vnd?: string }[];
  loc_phan_lo: string[];
  tai_lieu: HsmtDocumentSummary[];
  chunk: Record<string, number>;
  so_dong_tskt: number;
  canh_bao: string[];
}

export interface HsmtParseResponse {
  pkg_dir: string;
  parsed_dir: string;
  summary: HsmtPackageSummary;
  report: string;
  ocr_fallback: boolean;
  ocr_status: WinRtOcrStatus | null;
  ocr_applied: {
    file: string;
    pages_attempted: number[];
    pages_rescued: number[];
    language_used: string;
    has_vietnamese: boolean;
  }[];
  written_files: string[];
}

export interface HsmtBatchItem {
  id: string;
  chunk: string;
  chunk_title: string;
  file: string;
  so_ky_tu: number;
  so_khoi: number;
  da_co_ket_qua: boolean;
  uoc_tinh_prompt_tokens: number;
  uoc_tinh_completion_tokens: number;
}

export interface HsmtPrepareResponse {
  ma_tbmt: string;
  phien_ban_prompt: string;
  huong_dan: string;
  thu_muc: string;
  phuong_phap_danh_gia: string;
  pham_vi_mvp: string;
  so_mat_hang_chuong_v_pdf: number;
  ngan_sach: number;
  lo: HsmtBatchItem[];
  uoc_tinh_token: {
    tong_so_lo: number;
    so_lo_da_co_ket_qua: number;
    so_lo_chua_chay: number;
    ky_tu_chua_chay: number;
    system_tokens_moi_lo: number;
    prompt_tokens_uoc_tinh: number;
    completion_tokens_uoc_tinh: number;
    total_tokens_uoc_tinh: number;
  };
}

export interface HsmtExtractBatchResponse {
  ok: boolean;
  ma_tbmt: string;
  lo: string;
  chunk: string;
  chunk_title: string;
  skipped_cached: boolean;
  attempts: number;
  save_result: {
    ok: boolean;
    file: string;
    so_yeu_cau: number;
    so_quote_khong_khop: number;
    so_khoi_chua_xac_nhan_doc: number;
  };
  warnings: string[];
  attempts_log: {
    attempt: number;
    status: string;
    prompt_tokens: number;
    completion_tokens: number;
    estimated_cost_usd: number;
    latency_ms: number;
    issues: string[];
  }[];
  usage: AiUsageInfo;
}

export interface HsmtFlagItem {
  loai_co: string;
  loai_co_ten: string;
  muc: "chan" | "can_xem" | "tham_khao" | string;
  block_id: string;
  cac_khoi?: string[];
  quote: string;
  giai_thich: string;
  de_xuat_lam_ro: string;
  nguon: string;
  chunk: string | null;
  can_cu_da_kiem: boolean;
}

export interface HsmtRequirementItem {
  id: string;
  block_id: string;
  quote: string;
  noi_dung: string;
  nhom: string;
  loai: string;
  nguon?: string;
  needs_review: boolean;
  ly_do_xem_lai: string[];
}

export interface HsmtChecklistItem {
  tang: "A_truoc_dong_thau" | "B_doi_chieu_ky_hd" | "C_loai_thang" | string;
  noi_dung: string;
  block_id: string;
  quote: string;
  nguon?: string;
  hinh_thuc_nop?: string;
  tai_lieu_yeu_cau?: string;
}

export interface HsmtResultResponse {
  ok: boolean;
  exists: boolean;
  pkg_dir: string;
  has_parsed?: boolean;
  has_prepared?: boolean;
  parsed_summary?: HsmtPackageSummary | null;
  ma_tbmt?: string;
  meta?: Record<string, string>;
  phan_lo?: { code: string; name: string; bid_security_vnd?: string }[];
  phuong_phap_danh_gia?: {
    mo_ta: string;
    pham_vi_mvp: string;
    needs_review: boolean;
    ly_do_xem_lai?: string[];
  };
  thong_ke?: {
    so_lo: number;
    lo_chua_co_ket_qua: string[];
    so_yeu_cau: number;
    so_thong_so: number;
    so_quote: number;
    so_quote_khop: number;
    ty_le_quote_khop: number | null;
    so_needs_review: number;
    so_can_xem: number;
    pham_vi_mvp?: string;
    so_co?: { chan: number; can_xem: number; tham_khao: number };
    checklist?: Record<string, number>;
    co_chua_kiem_can_cu?: number;
  };
  co?: HsmtFlagItem[];
  needs_review_items?: HsmtRequirementItem[];
  hang_doi_duyet?: {
    block_id: string;
    uu_tien: string;
    nguon: string;
    van_ban: string;
    ly_do: string;
  }[];
  checklist?: HsmtChecklistItem[];
  files?: {
    extract_dir: string;
    ket_qua_json: string;
    tskt_xlsx: string;
    tom_tat_html: string;
    extra_files: string[];
  };
}

export interface HsmtExcelPreviewResponse {
  ok: boolean;
  pkg_dir: string;
  ma_tbmt: string;
  target_file: string;
  target_sheet: string;
  sheet_columns: string[];
  fields: Record<string, string | number>;
  confidence: Record<string, "high" | "medium" | "low" | string>;
  suggested_match_column: string;
  suggested_match_value: string;
  notes: string[];
}

export interface KisorProjectConfig {
  project_path: string;
  data_folder: string;
  template_folder: string;
  file_folder: string;
}

export interface KisorOption {
  key: string;
  label: string;
  type?: string;
}

export interface KisorPackage {
  id: string;
  label: string;
}

export interface KisorTemplate {
  file: string;
  name: string;
}

export interface KisorGenerateRequest {
  option: string;
  package_label: string;
  templates: string[];
  config_row_range?: string | null;
  group_name?: string | null;
  dry_run: boolean;
  preserve_output?: boolean;
}

export interface KisorRepeatMembersResponse {
  groups: string[];
  active_group: string;
  members: string[];
}

export interface KisorPlaceholderIssue {
  template: string;
  vars: string[];
}

export interface KisorPlaceholderReport {
  checked_templates: number;
  not_found_templates: string[];
  missing_by_template: KisorPlaceholderIssue[];
  empty_by_template: KisorPlaceholderIssue[];
  unused_columns: string[];
  has_issues: boolean;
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
  cancelled?: boolean;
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
  status: "pending" | "running" | "done" | "failed" | "cancelled" | string;
  created_at: string;
  finished_at?: string | null;
  total_count: number;
  completed_count: number;
  log_count: number;
  log: KisorLogEvent[];
  request?: {
    option?: string;
    package_id?: string;
    templates?: string[];
    config_row_range?: string | null;
    group_name?: string | null;
    dry_run?: boolean;
  };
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
  has_files?: boolean;
}

export interface MscLookupItem {
  label: string;
  fields: Record<string, string | number>;
}

export interface MscLookupResponse {
  kind: "PL" | "IB" | string;
  code: string;
  title: string;
  investor: string;
  decision_no: string;
  decision_date: string;
  public_date: string;
  items: MscLookupItem[];
}

export interface MscExcelTarget {
  file: string;
  sheets: { name: string; columns: string[] }[];
}

export interface MscPushExcelRequest {
  filename: string;
  sheet_name: string;
  fields: Record<string, string | number>;
  match_column: string;
  match_value: string;
}

export interface MscPushExcelResult {
  ok: boolean;
  action: "appended" | "updated" | string;
  file: string;
  sheet: string;
  row_index: number;
  written_columns: string[];
  warnings?: string[];
  checkpoint_id?: string | null;
}

export interface CheckpointItem {
  checkpoint_id: string;
  timestamp: string;
  label: string;
  size_bytes: number;
  files: string[];
}

export interface CheckpointListResponse {
  backup_dir: string;
  total_size_bytes: number;
  count: number;
  items: CheckpointItem[];
}

export interface CheckpointUndoResult {
  ok: boolean;
  needs_confirm: boolean;
  checkpoint_id: string;
  modified_files?: string[];
  restored_files?: string[];
  label?: string;
  message?: string;
}

export interface ExcelCellChange {
  change_id: string;
  row: number;
  col: number;
  cell: string;
  column_name: string;
  column_type: string;
  old_value: string;
  old_type: string;
  new_value: string | number;
  new_display: string;
  new_type: string;
  reason: string;
}

export interface ExcelAmbiguousCell {
  row: number;
  col: number;
  cell: string;
  column_name: string;
  value: string;
  reason: string;
}

export interface ExcelDuplicateGroup {
  key_column: string;
  key_value: string;
  rows: number[];
}

export interface ExcelCleanPreviewResponse {
  file: string;
  sheet: string;
  file_sha256?: string;
  total_data_rows: number;
  key_column_used: string;
  changes: ExcelCellChange[];
  ambiguous_cells: ExcelAmbiguousCell[];
  duplicate_groups: ExcelDuplicateGroup[];
  empty_rows: number[];
  trailing_empty_rows: number;
  empty_columns: string[];
  merged_ranges_count?: number;
  formula_cells_count?: number;
}

export interface ExcelCleanApplyRequest {
  filename: string;
  sheet_name: string;
  key_column: string;
  selected_change_ids?: string[] | null;
  remove_empty_rows?: boolean;
  expected_sha256?: string;
}

export interface ExcelCleanApplyResult {
  ok: boolean;
  applied_count: number;
  deleted_empty_rows: number;
  checkpoint_id: string | null;
  file: string;
  sheet: string;
}

export const api = {
  kisorHealth: () =>
    invoke<{ status: string; version: string; time: string }>("kisor_health"),
  kisorHealthWithUrl: (url: string) =>
    invoke<{ status: string; version: string; time: string }>(
      "kisor_health_with_url",
      { url }
    ),
  kisorGetOptions: () => invoke<KisorOption[]>("kisor_get_options"),
  kisorGetPackages: (option: string) =>
    invoke<KisorPackage[]>("kisor_get_packages", { option }),
  kisorGetTemplates: (option: string) =>
    invoke<KisorTemplate[]>("kisor_get_templates", { option }),
  kisorGetRepeatMembers: (
    option: string,
    packageLabel: string,
    group?: string
  ) =>
    invoke<KisorRepeatMembersResponse>("kisor_get_repeat_members", {
      option,
      packageLabel,
      group: group ?? null,
    }),
  kisorGenerate: (request: KisorGenerateRequest) =>
    invoke<KisorJobCreated>("kisor_generate", { request }),
  kisorValidatePlaceholders: (request: KisorGenerateRequest) =>
    invoke<KisorPlaceholderReport>("kisor_validate_placeholders", { request }),
  kisorGetJob: (jobId: string, logOffset = 0) =>
    invoke<KisorJobStatus>("kisor_get_job", { jobId, logOffset }),
  kisorListJobs: (limit = 20) =>
    invoke<KisorJobSummary[]>("kisor_list_jobs", { limit }),
  kisorDeleteJob: (jobId: string) =>
    invoke<{ deleted: string }>("kisor_delete_job", { jobId }),
  kisorCancelJob: (jobId: string) =>
    invoke<{ job_id: string; status: string; cancelling: boolean }>(
      "kisor_cancel_job",
      { jobId }
    ),
  kisorGetProjectConfig: () =>
    invoke<KisorProjectConfig>("kisor_get_project_config"),
  kisorSaveProjectConfig: (config: KisorProjectConfig) =>
    invoke<KisorProjectConfig>("kisor_save_project_config", { config }),
  kisorMscLookup: (code: string) =>
    invoke<MscLookupResponse>("kisor_msc_lookup", { code }),
  kisorMscExcelTargets: () =>
    invoke<MscExcelTarget[]>("kisor_msc_excel_targets"),
  kisorMscPushToExcel: (request: MscPushExcelRequest) =>
    invoke<MscPushExcelResult>("kisor_msc_push_to_excel", { request }),
  kisorListCheckpoints: () =>
    invoke<CheckpointListResponse>("kisor_list_checkpoints"),
  kisorUndoCheckpoint: (checkpointId: string, force = false) =>
    invoke<CheckpointUndoResult>("kisor_undo_checkpoint", {
      checkpointId,
      force,
    }),
  kisorDeleteCheckpoint: (checkpointId: string) =>
    invoke<{ ok: boolean; deleted: string }>("kisor_delete_checkpoint", {
      checkpointId,
    }),
  kisorClearCheckpoints: () =>
    invoke<{ ok: boolean; deleted_count: number }>("kisor_clear_checkpoints"),
  kisorExcelCleanPreview: (request: {
    filename: string;
    sheet_name: string;
    key_column?: string;
  }) =>
    invoke<ExcelCleanPreviewResponse>("kisor_excel_clean_preview", {
      request: {
        filename: request.filename,
        sheet_name: request.sheet_name,
        key_column: request.key_column ?? "",
      },
    }),
  kisorExcelCleanApply: (request: ExcelCleanApplyRequest) =>
    invoke<ExcelCleanApplyResult>("kisor_excel_clean_apply", { request }),
  kisorDownloadJobZip: (jobId: string, destPath?: string | null) =>
    invoke<string>("kisor_download_job_zip", { jobId, destPath: destPath ?? null }),
  openFolder: (path: string) => invoke<void>("open_folder", { path }),
  openFile: (path: string) => invoke<void>("open_file", { path }),

  getSettings: () => invoke<AppConfig>("get_settings"),
  saveSettings: (config: AppConfig) => invoke<void>("save_settings", { config }),

  aiGetConfig: () => invoke<AiConfigView>("ai_get_config"),
  aiSaveConfig: (payload: AiSaveConfigPayload) =>
    invoke<AiConfigView>("ai_save_config", { payload }),
  aiClearApiKey: (provider?: string | null) =>
    invoke<AiConfigView>("ai_clear_api_key", { provider: provider ?? null }),
  aiTestConnection: (payload: {
    ai_provider: string;
    ai_base_url: string;
    ai_model: string;
    api_key?: string | null;
  }) => invoke<AiTestConnectionResult>("ai_test_connection", { payload }),
  aiListModels: (payload: {
    ai_provider: string;
    ai_base_url: string;
    api_key?: string | null;
  }) =>
    invoke<{ provider: string; models: string[] }>("ai_list_models", {
      payload: { ...payload, ai_model: "" },
    }),
  aiOcrStatus: () => invoke<WinRtOcrStatus>("ai_ocr_status"),
  aiExtractToExcelPreview: (payload: {
    filePath: string;
    targetFilename: string;
    targetSheet: string;
    extractMode?: string;
  }) =>
    invoke<AiExtractPreviewResponse>("ai_extract_to_excel_preview", {
      filePath: payload.filePath,
      targetFilename: payload.targetFilename,
      targetSheet: payload.targetSheet,
      extractMode: payload.extractMode ?? "auto",
    }),
  aiAuditPackage: (payload: {
    option: string;
    packageLabel: string;
    includeAi?: boolean;
    repeatMember?: string;
    repeatMembers?: string[];
  }) =>
    invoke<AiAuditPackageResponse>("ai_audit_package", {
      option: payload.option,
      packageLabel: payload.packageLabel,
      includeAi: payload.includeAi ?? true,
      repeatMember: payload.repeatMember ?? null,
      repeatMembers: payload.repeatMembers ?? null,
    }),
  aiTemplateDiagnose: (payload: {
    option?: string;
    templateName?: string;
    templatePath?: string;
    errorMessage?: string;
    missingVars?: string[];
  }) =>
    invoke<AiTemplateDiagnoseResponse>("ai_template_diagnose", {
      option: payload.option ?? "",
      templateName: payload.templateName ?? "",
      templatePath: payload.templatePath ?? "",
      errorMessage: payload.errorMessage ?? "",
      missingVars: payload.missingVars ?? [],
    }),
  aiTemplateApplyPatch: (payload: {
    option?: string;
    templateName?: string;
    templatePath?: string;
    patches: { old_text: string; new_text: string }[];
    expectedSha256?: string;
    requireValidSyntax?: boolean;
  }) =>
    invoke<AiTemplateApplyPatchResponse>("ai_template_apply_patch", {
      option: payload.option ?? "",
      templateName: payload.templateName ?? "",
      templatePath: payload.templatePath ?? "",
      patches: payload.patches,
      expectedSha256: payload.expectedSha256 ?? "",
      requireValidSyntax: payload.requireValidSyntax ?? true,
    }),
  aiTemplateConvertPreview: (payload: {
    sourceDocxPath: string;
    option?: string;
  }) =>
    invoke<AiTemplateConvertPreviewResponse>("ai_template_convert_preview", {
      sourceDocxPath: payload.sourceDocxPath,
      option: payload.option ?? "",
    }),
  aiTemplateConvertSave: (payload: {
    sourceDocxPath: string;
    outputDocxPath: string;
    replacements: { old_text: string; new_text: string }[];
    overwrite?: boolean;
    expectedSourceSha256?: string;
    requireValidSyntax?: boolean;
  }) =>
    invoke<AiTemplateConvertSaveResponse>("ai_template_convert_save", {
      sourceDocxPath: payload.sourceDocxPath,
      outputDocxPath: payload.outputDocxPath,
      replacements: payload.replacements,
      overwrite: payload.overwrite ?? false,
      expectedSourceSha256: payload.expectedSourceSha256 ?? "",
      requireValidSyntax: payload.requireValidSyntax ?? true,
    }),
  docxNd30Preview: (docxPath: string) =>
    invoke<DocxNd30PreviewResponse>("docx_nd30_preview", { docxPath }),
  docxNd30Apply: (payload: {
    docxPath: string;
    fixMarginsA4: boolean;
    fixFontTnr: boolean;
    cleanWhitespace: boolean;
    expectedSha256?: string;
  }) =>
    invoke<DocxNd30ApplyResponse>("docx_nd30_apply", {
      docxPath: payload.docxPath,
      fixMarginsA4: payload.fixMarginsA4,
      fixFontTnr: payload.fixFontTnr,
      cleanWhitespace: payload.cleanWhitespace,
      expectedSha256: payload.expectedSha256 ?? "",
    }),
  docxSpellcheck: (docxPath: string, includeAi = false) =>
    invoke<DocxSpellcheckResponse>("docx_spellcheck", { docxPath, includeAi }),
  docxSpellcheckException: (term: string) =>
    invoke<{ ok: boolean; term: string; total_learned_exceptions: number }>(
      "docx_spellcheck_exception",
      { term }
    ),

  hsmtParse: (payload: {
    pkgDir: string;
    lots?: string[] | null;
    ocrFallback?: boolean;
  }) =>
    invoke<HsmtParseResponse>("hsmt_parse", {
      pkgDir: payload.pkgDir,
      lots: payload.lots ?? null,
      ocrFallback: payload.ocrFallback ?? true,
    }),
  hsmtPrepare: (payload: { pkgDir: string; nganSach?: number }) =>
    invoke<HsmtPrepareResponse>("hsmt_prepare", {
      pkgDir: payload.pkgDir,
      nganSach: payload.nganSach ?? 30000,
    }),
  hsmtExtractBatch: (payload: {
    pkgDir: string;
    lo: string;
    maxRetries?: number;
    force?: boolean;
  }) =>
    invoke<HsmtExtractBatchResponse>("hsmt_extract_batch", {
      pkgDir: payload.pkgDir,
      lo: payload.lo,
      maxRetries: payload.maxRetries ?? 2,
      force: payload.force ?? false,
    }),
  hsmtCheck: (pkgDir: string) =>
    invoke<HsmtResultResponse>("hsmt_check", { pkgDir }),
  hsmtGetResult: (pkgDir: string) =>
    invoke<HsmtResultResponse>("hsmt_get_result", { pkgDir }),
  hsmtExcelPreview: (payload: {
    pkgDir: string;
    targetFilename: string;
    targetSheet: string;
  }) =>
    invoke<HsmtExcelPreviewResponse>("hsmt_excel_preview", {
      pkgDir: payload.pkgDir,
      targetFilename: payload.targetFilename,
      targetSheet: payload.targetSheet,
    }),
};
