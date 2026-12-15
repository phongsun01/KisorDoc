import { useState, useEffect, useRef } from "react";
import { open as openDialog, ask } from "@tauri-apps/plugin-dialog";
import { getCurrentWindow } from "@tauri-apps/api/window";
import {
  FileText,
  ListOrdered,
  Settings,
  PanelLeftClose,
  PanelLeft,
  RotateCw,
  FolderOpen,
  Play,
  Search,
  Download,
  Trash2,
  CheckSquare,
  Square,
  Sparkles,
  Square as StopIcon,
  CheckCircle,
  XCircle,
  Wifi,
  Wrench,
  RotateCcw,
  ShieldAlert,
  Sparkles as CleanIcon,
  KeyRound,
  FileUp,
  Bot,
  Plus,
} from "lucide-react";
import {
  api,
  AppConfig,
  AiConfigView,
  AiTestConnectionResult,
  AiExtractPreviewResponse,
  AiAuditPackageResponse,
  WinRtOcrStatus,
  KisorProjectConfig,
  KisorOption,
  KisorPackage,
  KisorTemplate,
  KisorPlaceholderReport,
  KisorJobStatus,
  KisorJobSummary,
  KisorLogEvent,
  MscLookupResponse,
  MscExcelTarget,
  MscPushExcelResult,
  CheckpointListResponse,
  ExcelCleanPreviewResponse,
  ExcelCleanApplyResult,
} from "./api";
import { ToastContainer, ToastItem } from "./components/Toast";
import "./App.css";

type TabId = "generate" | "jobs" | "tools" | "settings";

const DEFAULT_API_URL = "http://127.0.0.1:8000";

const AI_PROVIDER_PRESETS: Record<
  string,
  {
    label: string;
    baseUrlPlaceholder: string;
    defaultModel: string;
    suggestedModels: { id: string; label: string }[];
    requiresKey: boolean;
  }
> = {
  gemini: {
    label: "Google Gemini (Đa phương thức PDF/Ảnh)",
    baseUrlPlaceholder: "https://generativelanguage.googleapis.com/v1beta",
    defaultModel: "gemini-3.5-flash-lite",
    suggestedModels: [
      { id: "gemini-3.5-flash-lite", label: "Flash-Lite — Nhanh & tiết kiệm (gemini-3.5-flash-lite)" },
      { id: "gemini-4-neon", label: "Neon — Đa phương thức cân bằng (gemini-4-neon)" },
      { id: "gemini-4-hydrogen", label: "Hydrogen — Suy luận chuyên sâu (gemini-4-hydrogen)" },
      { id: "gemini-2.5-flash", label: "Gemini 2.5 Flash (gemini-2.5-flash)" },
      { id: "gemini-2.5-pro", label: "Gemini 2.5 Pro (gemini-2.5-pro)" },
    ],
    requiresKey: true,
  },
  deepseek: {
    label: "DeepSeek (OpenAI-compatible)",
    baseUrlPlaceholder: "https://api.deepseek.com/v1",
    defaultModel: "deepseek-chat",
    suggestedModels: [
      { id: "deepseek-chat", label: "DeepSeek Chat V3 (deepseek-chat)" },
      { id: "deepseek-reasoner", label: "DeepSeek Reasoner R1 (deepseek-reasoner)" },
    ],
    requiresKey: true,
  },
  groq: {
    label: "Groq (Tốc độ cao)",
    baseUrlPlaceholder: "https://api.groq.com/openai/v1",
    defaultModel: "llama-3.3-70b-versatile",
    suggestedModels: [
      { id: "llama-3.3-70b-versatile", label: "Llama 3.3 70B (llama-3.3-70b-versatile)" },
      { id: "llama-3.1-8b-instant", label: "Llama 3.1 8B Instant (llama-3.1-8b-instant)" },
    ],
    requiresKey: true,
  },
  openai_compatible: {
    label: "OpenAI / OpenRouter / Tùy chỉnh",
    baseUrlPlaceholder: "https://api.openai.com/v1",
    defaultModel: "gpt-4o-mini",
    suggestedModels: [
      { id: "gpt-4o-mini", label: "GPT-4o Mini (gpt-4o-mini)" },
      { id: "gpt-4.1-mini", label: "GPT-4.1 Mini (gpt-4.1-mini)" },
      { id: "gpt-4.1", label: "GPT-4.1 (gpt-4.1)" },
      { id: "gpt-4o", label: "GPT-4o (gpt-4o)" },
    ],
    requiresKey: true,
  },
  ollama: {
    label: "Ollama (Chạy cục bộ — dữ liệu không ra khỏi máy)",
    baseUrlPlaceholder: "http://127.0.0.1:11434/v1",
    defaultModel: "qwen2.5:7b",
    suggestedModels: [
      { id: "qwen2.5:7b", label: "Qwen 2.5 7B (qwen2.5:7b)" },
      { id: "qwen2.5:14b", label: "Qwen 2.5 14B (qwen2.5:14b)" },
      { id: "llama3.1:8b", label: "Llama 3.1 8B (llama3.1:8b)" },
      { id: "gemma2:9b", label: "Gemma 2 9B (gemma2:9b)" },
    ],
    requiresKey: false,
  },
};

const DEFAULT_AI_VIEW: AiConfigView = {
  ai_provider: "gemini",
  ai_base_url: "",
  ai_model: "gemini-3.5-flash-lite",
  ai_confirm_before_write: true,
  ai_max_file_mb: 15,
  ai_max_pdf_pages: 20,
  has_api_key: false,
  saved_providers: [],
};

function normalizeApiUrl(raw: string): string {
  const trimmed = raw.trim();
  if (!trimmed) return "";
  if (/^https?:\/\//i.test(trimmed)) return trimmed;
  return `http://${trimmed}`;
}

function validateApiUrl(raw: string): string | null {
  const normalized = normalizeApiUrl(raw);
  if (!normalized) return "Địa chỉ API không được để trống.";
  try {
    const parsed = new URL(normalized);
    if (!parsed.hostname) return "Địa chỉ API thiếu tên máy chủ.";
    if (parsed.protocol !== "http:" && parsed.protocol !== "https:") {
      return "Chỉ hỗ trợ giao thức http:// hoặc https://.";
    }
    return null;
  } catch {
    return "Định dạng URL không hợp lệ (VD: http://127.0.0.1:8000).";
  }
}

function App() {
  const [activeTab, setActiveTab] = useState<TabId>("generate");
  const [sidebarCollapsed, setSidebarCollapsed] = useState(false);
  const [toasts, setToasts] = useState<ToastItem[]>([]);

  // Desktop settings (settings.json)
  const [config, setConfig] = useState<AppConfig>({
    kisor_api_url: DEFAULT_API_URL,
    output_dir: "",
    theme: "notion",
  });
  const [savedConfig, setSavedConfig] = useState<AppConfig>({
    kisor_api_url: DEFAULT_API_URL,
    output_dir: "",
    theme: "notion",
  });

  // Project settings (.env)
  const [projectConfig, setProjectConfig] = useState<KisorProjectConfig>({
    project_path: "",
    data_folder: "1. Data",
    template_folder: "2. Templates",
    file_folder: "3. Files",
  });
  const [savedProjectConfig, setSavedProjectConfig] = useState<KisorProjectConfig>({
    project_path: "",
    data_folder: "1. Data",
    template_folder: "2. Templates",
    file_folder: "3. Files",
  });

  const [savingDesktop, setSavingDesktop] = useState(false);
  const [savingProject, setSavingProject] = useState(false);
  const [testingUrl, setTestingUrl] = useState(false);
  const [urlTestResult, setUrlTestResult] = useState<{
    ok: boolean;
    message: string;
  } | null>(null);

  const [apiStatus, setApiStatus] = useState<{
    ok: boolean;
    version?: string;
    error?: string;
  } | null>(null);
  const [checkingApi, setCheckingApi] = useState(false);

  // Generate states
  const [options, setOptions] = useState<KisorOption[]>([]);
  const [selectedOption, setSelectedOption] = useState<string>("");
  const [packages, setPackages] = useState<KisorPackage[]>([]);
  const [selectedPackage, setSelectedPackage] = useState<string>("");
  const [packageSearch, setPackageSearch] = useState("");
  const [templates, setTemplates] = useState<KisorTemplate[]>([]);
  const [selectedTemplates, setSelectedTemplates] = useState<string[]>([]);
  const [templateSearch, setTemplateSearch] = useState("");
  const [configRowRange, setConfigRowRange] = useState("");
  const [repeatGroups, setRepeatGroups] = useState<string[]>([]);
  const [selectedRepeatGroup, setSelectedRepeatGroup] = useState<string>("");
  const [loadingMeta, setLoadingMeta] = useState(false);
  const [validatingPlaceholders, setValidatingPlaceholders] = useState(false);
  const [placeholderReport, setPlaceholderReport] =
    useState<KisorPlaceholderReport | null>(null);

  // Jobs & Logs states
  const [activeJobId, setActiveJobId] = useState<string | null>(null);
  const [activeJob, setActiveJob] = useState<KisorJobStatus | null>(null);
  const [jobLogs, setJobLogs] = useState<KisorLogEvent[]>([]);
  const [jobsHistory, setJobsHistory] = useState<KisorJobSummary[]>([]);
  const [submittingJob, setSubmittingJob] = useState(false);
  const [cancellingJob, setCancellingJob] = useState(false);
  const logOffsetRef = useRef<number>(0);
  const logBoxRef = useRef<HTMLDivElement | null>(null);
  const stickToBottomRef = useRef<boolean>(true);

  // Công cụ (Mua sắm công) states
  const [mscCode, setMscCode] = useState("");
  const [mscLoading, setMscLoading] = useState(false);
  const [mscResult, setMscResult] = useState<MscLookupResponse | null>(null);
  const [mscItemIdx, setMscItemIdx] = useState(0);
  const [mscEditedFields, setMscEditedFields] = useState<Record<string, string | number>>({});
  const [excelTargets, setExcelTargets] = useState<MscExcelTarget[]>([]);
  const [targetFile, setTargetFile] = useState("");
  const [targetSheet, setTargetSheet] = useState("");
  const [writeMode, setWriteMode] = useState<"append" | "update">("append");
  const [matchColumn, setMatchColumn] = useState("KHLCNT_ID");
  const [matchValue, setMatchValue] = useState("");
  const [pushingExcel, setPushingExcel] = useState(false);
  const [lastPushResult, setLastPushResult] = useState<MscPushExcelResult | null>(null);

  // Wave 1: Tools mode, Offline Excel Cleaner & Checkpoints
  const [toolMode, setToolMode] = useState<"msc" | "cleaner" | "ai_extract">("cleaner");
  const [cleanFile, setCleanFile] = useState("");
  const [cleanSheet, setCleanSheet] = useState("");
  const [cleanKeyCol, setCleanKeyCol] = useState("");
  const [cleanScanning, setCleanScanning] = useState(false);
  const [cleanApplying, setCleanApplying] = useState(false);
  const [cleanPreview, setCleanPreview] = useState<ExcelCleanPreviewResponse | null>(null);
  const [selectedChangeIds, setSelectedChangeIds] = useState<Set<string>>(new Set());
  const [removeEmptyRows, setRemoveEmptyRows] = useState(false);
  const [lastCleanResult, setLastCleanResult] = useState<ExcelCleanApplyResult | null>(null);

  const [checkpoints, setCheckpoints] = useState<CheckpointListResponse | null>(null);
  const [loadingCheckpoints, setLoadingCheckpoints] = useState(false);
  const [undoingId, setUndoingId] = useState<string | null>(null);

  // Wave 2A: BYOK AI Settings & DPAPI Vault
  const [aiConfig, setAiConfig] = useState<AiConfigView>(DEFAULT_AI_VIEW);
  const [savedAiConfig, setSavedAiConfig] = useState<AiConfigView>(DEFAULT_AI_VIEW);
  const [draftAiKey, setDraftAiKey] = useState("");
  const [savingAiConfig, setSavingAiConfig] = useState(false);
  const [testingAi, setTestingAi] = useState(false);
  const [fetchedAiModels, setFetchedAiModels] = useState<string[]>([]);
  const [loadingAiModels, setLoadingAiModels] = useState(false);
  const [aiTestBanner, setAiTestBanner] = useState<{
    ok: boolean;
    message: string;
    detail?: AiTestConnectionResult;
  } | null>(null);

  // Wave 2B: PDF/Image -> Excel AI Extraction & Package Audit
  const [ocrStatus, setOcrStatus] = useState<WinRtOcrStatus | null>(null);
  const [extractDocPath, setExtractDocPath] = useState("");
  const [extractTargetFile, setExtractTargetFile] = useState("");
  const [extractTargetSheet, setExtractTargetSheet] = useState("");
  const [extractMode, setExtractMode] = useState<"auto" | "vision" | "ocr_text">("auto");
  const [extractLoading, setExtractLoading] = useState(false);
  const [extractResult, setExtractResult] = useState<AiExtractPreviewResponse | null>(null);
  const [extractEditedFields, setExtractEditedFields] = useState<Record<string, string | number>>({});
  const [extractAddCol, setExtractAddCol] = useState("");
  const [extractWriteMode, setExtractWriteMode] = useState<"append" | "update">("append");
  const [extractMatchCol, setExtractMatchCol] = useState("KHLCNT_ID");
  const [extractMatchVal, setExtractMatchVal] = useState("");
  const [extractPushing, setExtractPushing] = useState(false);
  const [extractPushResult, setExtractPushResult] = useState<MscPushExcelResult | null>(null);

  const [auditingPackage, setAuditingPackage] = useState(false);
  const [auditReport, setAuditReport] = useState<AiAuditPackageResponse | null>(null);

  const apiUrlError = validateApiUrl(config.kisor_api_url);

  const hasUnsavedDesktopChanges =
    config.kisor_api_url.trim() !== savedConfig.kisor_api_url.trim() ||
    config.output_dir.trim() !== savedConfig.output_dir.trim() ||
    (config.theme || "notion") !== (savedConfig.theme || "notion");

  const hasUnsavedProjectChanges =
    projectConfig.project_path.trim() !== savedProjectConfig.project_path.trim() ||
    projectConfig.data_folder.trim() !== savedProjectConfig.data_folder.trim() ||
    projectConfig.template_folder.trim() !== savedProjectConfig.template_folder.trim() ||
    projectConfig.file_folder.trim() !== savedProjectConfig.file_folder.trim();

  const hasUnsavedAiChanges =
    draftAiKey.trim().length > 0 ||
    aiConfig.ai_provider !== savedAiConfig.ai_provider ||
    aiConfig.ai_base_url.trim() !== savedAiConfig.ai_base_url.trim() ||
    aiConfig.ai_model.trim() !== savedAiConfig.ai_model.trim() ||
    aiConfig.ai_confirm_before_write !== savedAiConfig.ai_confirm_before_write ||
    aiConfig.ai_max_file_mb !== savedAiConfig.ai_max_file_mb ||
    aiConfig.ai_max_pdf_pages !== savedAiConfig.ai_max_pdf_pages;

  const addToast = (type: ToastItem["type"], message: string) => {
    const id = `${Date.now()}_${Math.random().toString(36).slice(2, 7)}`;
    setToasts((prev) => [...prev, { id, type, message }]);
    setTimeout(() => {
      setToasts((prev) => prev.filter((t) => t.id !== id));
    }, 4500);
  };

  const removeToast = (id: string) => {
    setToasts((prev) => prev.filter((t) => t.id !== id));
  };

  const hasUnsavedRef = useRef<boolean>(false);
  hasUnsavedRef.current =
    hasUnsavedDesktopChanges || hasUnsavedProjectChanges || hasUnsavedAiChanges;
  const forceCloseRef = useRef<boolean>(false);

  // Warn when closing app (Tauri native async ask + browser beforeunload)
  useEffect(() => {
    const onBeforeUnload = (e: BeforeUnloadEvent) => {
      if (!forceCloseRef.current && hasUnsavedRef.current) {
        e.preventDefault();
        e.returnValue = "";
      }
    };
    window.addEventListener("beforeunload", onBeforeUnload);

    let unlistenPromise: Promise<() => void> | null = null;
    try {
      unlistenPromise = getCurrentWindow().onCloseRequested(async (event) => {
        if (forceCloseRef.current || !hasUnsavedRef.current) {
          return;
        }
        event.preventDefault();
        const confirmed = await ask(
          "Bạn có thay đổi chưa lưu trong Cài đặt. Vẫn đóng ứng dụng?",
          { title: "Xác nhận đóng", kind: "warning" }
        );
        if (confirmed) {
          forceCloseRef.current = true;
          await getCurrentWindow().close();
        }
      });
    } catch {
      // Ignore if running outside Tauri webview
    }

    return () => {
      window.removeEventListener("beforeunload", onBeforeUnload);
      if (unlistenPromise) {
        unlistenPromise.then((fn) => fn()).catch(() => {});
      }
    };
  }, []);

  useEffect(() => {
    const init = async () => {
      try {
        const [cfg, aiCfg] = await Promise.all([
          api.getSettings(),
          api.aiGetConfig().catch(() => DEFAULT_AI_VIEW),
        ]);
        setConfig(cfg);
        setSavedConfig(cfg);
        setAiConfig(aiCfg);
        setSavedAiConfig(aiCfg);
      } catch (e) {
        console.error("Init settings error:", e);
      }
      await refreshKisorApi();
    };
    init();
  }, []);

  const loadOcrStatus = async () => {
    try {
      const st = await api.aiOcrStatus();
      setOcrStatus(st);
    } catch {
      // Ignore when API offline
    }
  };

  const handlePickExtractDocument = async () => {
    try {
      const picked = await openDialog({
        multiple: false,
        directory: false,
        title: "Chọn tài liệu PDF hoặc Ảnh hồ sơ đấu thầu",
        filters: [
          {
            name: "Tài liệu PDF & Ảnh",
            extensions: ["pdf", "png", "jpg", "jpeg", "webp", "bmp", "tif", "tiff"],
          },
        ],
      });
      if (typeof picked === "string" && picked.trim()) {
        setExtractDocPath(picked);
        setExtractResult(null);
        setExtractPushResult(null);
      }
    } catch (e: any) {
      addToast("error", `Không thể chọn file: ${e}`);
    }
  };

  const handleRunAiExtract = async () => {
    if (!extractDocPath.trim()) {
      addToast("warn", "Vui lòng chọn file PDF hoặc Ảnh cần bóc tách!");
      return;
    }
    if (!extractTargetFile || !extractTargetSheet) {
      addToast("warn", "Vui lòng chọn File Excel và Sheet đích!");
      return;
    }

    const activeProv = savedAiConfig.ai_provider || "gemini";
    const provInfo = AI_PROVIDER_PRESETS[activeProv];
    if (provInfo?.requiresKey && !savedAiConfig.saved_providers.includes(activeProv)) {
      addToast(
        "warn",
        `Chưa lưu API Key cho ${provInfo.label}. Vui lòng nhập và bấm 'Lưu Cấu Hình AI' trong tab Cài đặt trước!`
      );
      return;
    }

    // Cảnh báo dữ liệu nhạy cảm MỖI LẦN gửi file lên Cloud provider
    if (activeProv !== "ollama") {
      const fileNameOnly = extractDocPath.split(/[\\/]/).pop() || extractDocPath;
      const confirmed = await ask(
        `Bạn sắp gửi nội dung tài liệu '${fileNameOnly}' tới ${provInfo?.label || activeProv} (model: ${savedAiConfig.ai_model}) để bóc tách dữ liệu.\n\n⚠️ Cảnh báo bảo mật: Hồ sơ đấu thầu có thể chứa thông tin nhạy cảm (tên nhà thầu, mã số thuế, đơn giá...). Nếu không muốn dữ liệu rời khỏi máy, hãy hủy và chuyển sang Ollama (Chạy cục bộ) trong tab Cài đặt.\n\nTiếp tục gửi và phân tích tài liệu này?`,
        { title: "Xác nhận gửi tài liệu lên Cloud AI", kind: "warning" }
      );
      if (!confirmed) return;
    }

    setExtractLoading(true);
    setExtractResult(null);
    setExtractPushResult(null);
    try {
      const res = await api.aiExtractToExcelPreview({
        filePath: extractDocPath.trim(),
        targetFilename: extractTargetFile,
        targetSheet: extractTargetSheet,
        extractMode,
      });
      setExtractResult(res);
      setExtractEditedFields({ ...res.fields });
      setExtractAddCol("");
      // Gợi ý sẵn cột đối chiếu nếu có mã gói / KHLCNT / TBMT
      if (res.fields["GoiThau_ID"]) {
        setExtractMatchCol("GoiThau_ID");
        setExtractMatchVal(String(res.fields["GoiThau_ID"]));
      } else if (res.fields["Đăng tải TBMT"]) {
        setExtractMatchCol("Đăng tải TBMT");
        setExtractMatchVal(String(res.fields["Đăng tải TBMT"]));
      } else if (res.fields["KHLCNT_ID"]) {
        setExtractMatchCol("KHLCNT_ID");
        setExtractMatchVal(String(res.fields["KHLCNT_ID"]));
      }
      addToast(
        "success",
        `Đã bóc tách ${Object.keys(res.fields).length} cột từ '${res.source_file}'!`
      );
    } catch (e: any) {
      addToast("error", `Lỗi bóc tách tài liệu: ${e}`);
    } finally {
      setExtractLoading(false);
    }
  };

  const handlePushExtractedToExcel = async () => {
    if (!extractTargetFile || !extractTargetSheet) {
      addToast("warn", "Vui lòng chọn File Excel và Sheet đích!");
      return;
    }
    const nonEmptyCount = Object.values(extractEditedFields).filter(
      (v) => v !== null && v !== undefined && String(v).trim() !== ""
    ).length;
    if (nonEmptyCount === 0) {
      addToast("warn", "Không có cột dữ liệu nào để ghi vào Excel!");
      return;
    }

    if (savedAiConfig.ai_confirm_before_write) {
      const modeText =
        extractWriteMode === "update"
          ? `cập nhật dòng có '${extractMatchCol} = ${extractMatchVal}' (hoặc thêm mới nếu chưa có)`
          : "thêm 1 dòng mới";
      const ok = await ask(
        `Xác nhận ${modeText} với ${nonEmptyCount} cột vào '${extractTargetFile}' (sheet '${extractTargetSheet}')?\n\nHệ thống sẽ tự động chụp bản sao lưu (Checkpoint) trước khi ghi để có thể Hoàn tác 1 click.`,
        { title: "Xác nhận ghi dữ liệu AI vào Excel", kind: "info" }
      );
      if (!ok) return;
    }

    setExtractPushing(true);
    setExtractPushResult(null);
    try {
      const res = await api.kisorMscPushToExcel({
        filename: extractTargetFile,
        sheet_name: extractTargetSheet,
        fields: extractEditedFields,
        match_column: extractWriteMode === "update" ? extractMatchCol : "",
        match_value: extractWriteMode === "update" ? extractMatchVal : "",
      });
      setExtractPushResult(res);
      addToast(
        "success",
        `${res.action === "updated" ? "Đã cập nhật" : "Đã thêm mới"} dòng ${res.row_index} trong ${res.file} (${res.sheet})!`
      );
      await Promise.all([refreshKisorApi(false, false), loadCheckpoints()]);
    } catch (e: any) {
      addToast("error", `Lỗi ghi Excel: ${e}`);
    } finally {
      setExtractPushing(false);
    }
  };

  const loadAiConfig = async () => {
    try {
      const aiCfg = await api.aiGetConfig();
      setAiConfig(aiCfg);
      setSavedAiConfig(aiCfg);
    } catch (e) {
      console.error("Load AI config error:", e);
    }
  };

  const handleSaveAiConfig = async () => {
    setSavingAiConfig(true);
    try {
      const updated = await api.aiSaveConfig({
        ai_provider: aiConfig.ai_provider,
        ai_base_url: aiConfig.ai_base_url.trim(),
        ai_model:
          aiConfig.ai_model.trim() ||
          AI_PROVIDER_PRESETS[aiConfig.ai_provider]?.defaultModel ||
          "gemini-3.5-flash-lite",
        ai_confirm_before_write: aiConfig.ai_confirm_before_write,
        ai_max_file_mb: Number(aiConfig.ai_max_file_mb) || 15,
        ai_max_pdf_pages: Number(aiConfig.ai_max_pdf_pages) || 20,
        api_key: draftAiKey.trim() ? draftAiKey.trim() : null,
      });
      setAiConfig(updated);
      setSavedAiConfig(updated);
      setDraftAiKey("");
      addToast(
        "success",
        draftAiKey.trim()
          ? "Đã mã hóa API Key (Windows DPAPI) và lưu cấu hình AI!"
          : "Đã lưu cấu hình Trợ lý AI!"
      );
    } catch (e: any) {
      addToast("error", `Lỗi lưu cấu hình AI: ${e}`);
    } finally {
      setSavingAiConfig(false);
    }
  };

  const handleClearAiKey = async () => {
    const label =
      AI_PROVIDER_PRESETS[aiConfig.ai_provider]?.label || aiConfig.ai_provider;
    const confirmed = await ask(
      `Xóa API Key đã lưu trong DPAPI Vault cho '${label}'?`,
      { title: "Xác nhận xóa API Key", kind: "warning" }
    );
    if (!confirmed) return;
    try {
      const updated = await api.aiClearApiKey(aiConfig.ai_provider);
      setAiConfig((prev) => ({
        ...prev,
        has_api_key: updated.saved_providers.includes(prev.ai_provider),
        saved_providers: updated.saved_providers,
      }));
      setSavedAiConfig((prev) => ({
        ...prev,
        has_api_key: updated.saved_providers.includes(prev.ai_provider),
        saved_providers: updated.saved_providers,
      }));
      setDraftAiKey("");
      setAiTestBanner(null);
      addToast("info", `Đã xóa API Key của ${label}.`);
    } catch (e: any) {
      addToast("error", `Lỗi xóa API Key: ${e}`);
    }
  };

  const handleTestAiConnection = async () => {
    setTestingAi(true);
    setAiTestBanner(null);
    try {
      const res = await api.aiTestConnection({
        ai_provider: aiConfig.ai_provider,
        ai_base_url: aiConfig.ai_base_url.trim(),
        ai_model:
          aiConfig.ai_model.trim() ||
          AI_PROVIDER_PRESETS[aiConfig.ai_provider]?.defaultModel ||
          "",
        api_key: draftAiKey.trim() ? draftAiKey.trim() : null,
      });
      setAiTestBanner({
        ok: true,
        message: `Kết nối thành công tới ${res.model} (${res.latency_ms} ms) — Phản hồi: "${res.reply}"`,
        detail: res,
      });
      addToast("success", `Kết nối AI (${res.model}) thành công!`);
    } catch (e: any) {
      setAiTestBanner({
        ok: false,
        message: `${e}`,
      });
      addToast("error", `Kiểm tra kết nối AI thất bại: ${e}`);
    } finally {
      setTestingAi(false);
    }
  };

  const handleFetchAiModels = async () => {
    setLoadingAiModels(true);
    try {
      const res = await api.aiListModels({
        ai_provider: aiConfig.ai_provider,
        ai_base_url: aiConfig.ai_base_url.trim(),
        api_key: draftAiKey.trim() ? draftAiKey.trim() : null,
      });
      setFetchedAiModels(res.models || []);
      if (res.models && res.models.length > 0) {
        if (!res.models.includes(aiConfig.ai_model)) {
          const preferred =
            res.models.find((m) => m === "gemini-3.5-flash-lite") ||
            res.models.find((m) => m.includes("flash")) ||
            res.models[0];
          setAiConfig((prev) => ({ ...prev, ai_model: preferred }));
        }
        addToast("success", `Đã tải ${res.models.length} model khả dụng từ API!`);
      } else {
        addToast("warn", "API không trả về danh sách model nào.");
      }
    } catch (e: any) {
      addToast("error", `Lỗi tải danh sách model: ${e}`);
    } finally {
      setLoadingAiModels(false);
    }
  };

  const loadProjectConfigFromApi = async () => {
    try {
      const pcfg = await api.kisorGetProjectConfig();
      setProjectConfig(pcfg);
      setSavedProjectConfig(pcfg);
    } catch (e) {
      console.error("Load project config error:", e);
    }
  };

  const loadOptionData = async (
    optKey: string,
    optsList: KisorOption[] = options,
    keepPackage?: string
  ) => {
    if (!optKey) {
      setPackages([]);
      setSelectedPackage("");
      setTemplates([]);
      setSelectedTemplates([]);
      setRepeatGroups([]);
      setSelectedRepeatGroup("");
      return;
    }
    setLoadingMeta(true);
    setPlaceholderReport(null);
    setAuditReport(null);
    try {
      const pkgs = await api.kisorGetPackages(optKey);
      setPackages(pkgs);
      const nextPkg =
        keepPackage && pkgs.some((p) => p.label === keepPackage)
          ? keepPackage
          : pkgs.length > 0
          ? pkgs[0].label
          : "";
      setSelectedPackage(nextPkg);

      const optType =
        (optsList.find((o) => o.key === optKey)?.type || "").toLowerCase();
      if (optType === "repeat") {
        const rep = await api.kisorGetRepeatMembers(optKey, nextPkg, "");
        setRepeatGroups(rep.groups);
        setSelectedRepeatGroup(rep.active_group);
        setTemplates(rep.members.map((m) => ({ file: m, name: m })));
        setSelectedTemplates([]);
      } else {
        setRepeatGroups([]);
        setSelectedRepeatGroup("");
        const tpls = await api.kisorGetTemplates(optKey);
        setTemplates(
          tpls.filter(
            (t) =>
              !t.file.toLowerCase().includes(".bak") &&
              !t.file.startsWith("~$")
          )
        );
        setSelectedTemplates([]);
      }
    } catch (e: any) {
      addToast("error", `Lỗi tải dữ liệu cho ${optKey}: ${e}`);
    } finally {
      setLoadingMeta(false);
    }
  };

  const refreshKisorApi = async (
    forceResetSelection = false,
    notifySuccess = false
  ) => {
    setCheckingApi(true);
    try {
      const health = await api.kisorHealth();
      setApiStatus({ ok: true, version: health.version });
      const opts = await api.kisorGetOptions();
      setOptions(opts);
      const targetOpt = forceResetSelection
        ? opts.length > 0
          ? opts[0].key
          : ""
        : selectedOption && opts.some((o) => o.key === selectedOption)
        ? selectedOption
        : opts.length > 0
        ? opts[0].key
        : "";

      if (targetOpt !== selectedOption) {
        setSelectedOption(targetOpt);
      } else if (targetOpt) {
        await loadOptionData(targetOpt, opts, selectedPackage);
      }

      const jobs = await api.kisorListJobs(20);
      setJobsHistory(jobs);
      await loadProjectConfigFromApi();
      if (notifySuccess) {
        addToast("success", "Đã nạp lại dữ liệu mới từ Excel & API!");
      }
    } catch (e: any) {
      setApiStatus({ ok: false, error: String(e) });
      if (notifySuccess) {
        addToast("error", `Không kết nối được API: ${e}`);
      }
    } finally {
      setCheckingApi(false);
    }
  };

  const isRepeatOption =
    (options.find((o) => o.key === selectedOption)?.type || "").toLowerCase() ===
    "repeat";

  useEffect(() => {
    loadOptionData(selectedOption, options);
  }, [selectedOption]);

  const reloadRepeatMembers = async (pkgLabel: string, groupName: string) => {
    if (!selectedOption || !isRepeatOption) return;
    setLoadingMeta(true);
    try {
      const rep = await api.kisorGetRepeatMembers(
        selectedOption,
        pkgLabel,
        groupName
      );
      setRepeatGroups(rep.groups);
      if (rep.active_group !== groupName) {
        setSelectedRepeatGroup(rep.active_group);
      }
      setTemplates(rep.members.map((m) => ({ file: m, name: m })));
      setSelectedTemplates([]);
    } catch (e: any) {
      addToast("error", `Lỗi tải đối tượng lặp: ${e}`);
    } finally {
      setLoadingMeta(false);
    }
  };

  // Smart auto-scroll when near bottom
  const handleLogScroll = () => {
    const el = logBoxRef.current;
    if (!el) return;
    stickToBottomRef.current =
      el.scrollHeight - el.scrollTop - el.clientHeight < 40;
  };

  useEffect(() => {
    const el = logBoxRef.current;
    if (el && stickToBottomRef.current) {
      el.scrollTop = el.scrollHeight;
    }
  }, [jobLogs.length]);

  useEffect(() => {
    if (!activeJobId) return;
    let cancelled = false;

    const poll = async () => {
      if (cancelled) return;
      try {
        const status = await api.kisorGetJob(activeJobId, logOffsetRef.current);
        if (cancelled) return;
        setActiveJob(status);
        if (status.log && status.log.length > 0) {
          logOffsetRef.current += status.log.length;
          setJobLogs((prev) => [...prev, ...status.log]);
        }
        if (
          status.status === "done" ||
          status.status === "failed" ||
          status.status === "cancelled"
        ) {
          setCancellingJob(false);
          const jobs = await api.kisorListJobs(20);
          setJobsHistory(jobs);
          if (status.status === "done") {
            addToast("success", "Hoàn thành xử lý tài liệu!");
          } else if (status.status === "cancelled") {
            addToast("warn", "Đã hủy job xử lý tài liệu.");
          } else {
            addToast("error", `Job thất bại: ${status.error || "Xem log chi tiết"}`);
          }
          return;
        }
      } catch (e) {
        console.error("Poll job error:", e);
      }
      if (!cancelled) {
        setTimeout(poll, 500);
      }
    };

    poll();
    return () => {
      cancelled = true;
    };
  }, [activeJobId]);

  const handleRunGenerate = async (dryRun: boolean) => {
    if (!selectedOption) {
      addToast("warn", "Vui lòng chọn Quy trình (Option)!");
      return;
    }
    if (!selectedPackage) {
      addToast("warn", "Vui lòng chọn Gói thầu / Dữ liệu!");
      return;
    }
    if (selectedTemplates.length === 0) {
      addToast("warn", "Vui lòng chọn ít nhất 1 file template!");
      return;
    }

    setSubmittingJob(true);
    try {
      const created = await api.kisorGenerate({
        option: selectedOption,
        package_label: selectedPackage,
        templates: selectedTemplates,
        config_row_range: configRowRange.trim() || null,
        group_name: isRepeatOption ? selectedRepeatGroup : null,
        dry_run: dryRun,
        preserve_output: false,
      });
      logOffsetRef.current = 0;
      stickToBottomRef.current = true;
      setJobLogs([]);
      setActiveJob(null);
      setCancellingJob(false);
      setActiveJobId(created.job_id);
      setActiveTab("jobs");
      addToast(
        "info",
        dryRun
          ? `Đang kiểm tra (Dry-run) ${selectedTemplates.length} template...`
          : `Đã tạo job sinh ${selectedTemplates.length} tài liệu!`
      );
    } catch (e: any) {
      addToast("error", `Lỗi tạo job: ${e}`);
    } finally {
      setSubmittingJob(false);
    }
  };

  const handleValidatePlaceholders = async () => {
    if (!selectedOption) {
      addToast("warn", "Vui lòng chọn Quy trình (Option)!");
      return;
    }
    if (!selectedPackage) {
      addToast("warn", "Vui lòng chọn Gói thầu / Dữ liệu!");
      return;
    }
    if (selectedTemplates.length === 0) {
      addToast("warn", "Vui lòng chọn ít nhất 1 file template!");
      return;
    }

    setValidatingPlaceholders(true);
    setPlaceholderReport(null);
    try {
      const report = await api.kisorValidatePlaceholders({
        option: selectedOption,
        package_label: selectedPackage,
        templates: selectedTemplates,
        config_row_range: configRowRange.trim() || null,
        dry_run: true,
      });
      setPlaceholderReport(report);
      if (report.has_issues) {
        addToast(
          "warn",
          "Phát hiện placeholder thiếu hoặc ô Excel trống — xem chi tiết bên dưới!"
        );
      } else {
        addToast(
          "success",
          `Đã quét ${report.checked_templates} template: tất cả placeholder đều có dữ liệu!`
        );
      }
    } catch (e: any) {
      addToast("error", `Lỗi quét placeholder: ${e}`);
    } finally {
      setValidatingPlaceholders(false);
    }
  };

  const handleAuditPackage = async () => {
    if (!selectedOption || !selectedPackage) {
      addToast("warn", "Vui lòng chọn Quy trình và Gói dữ liệu trước khi rà soát!");
      return;
    }

    const activeProv = savedAiConfig.ai_provider || "gemini";
    const provInfo = AI_PROVIDER_PRESETS[activeProv];
    const hasKeyOrLocal =
      !provInfo?.requiresKey || savedAiConfig.saved_providers.includes(activeProv);

    let useAi = hasKeyOrLocal;
    if (useAi && activeProv !== "ollama") {
      const confirmed = await ask(
        `Gửi dữ liệu dòng gói thầu '${selectedPackage}' lên ${provInfo?.label || activeProv} (model: ${savedAiConfig.ai_model}) để rà soát logic?\n\n⚠️ Lưu ý bảo mật: Dữ liệu gói thầu (tên nhà thầu, MST, giá...) sẽ được gửi trực tiếp tới nhà cung cấp Cloud theo API Key của bạn. Nếu không muốn dữ liệu rời khỏi máy, hãy bấm Hủy và chuyển sang Ollama (Chạy cục bộ) trong tab Cài đặt.`,
        { title: "Cảnh báo gửi dữ liệu gói thầu lên Cloud AI", kind: "warning" }
      );
      if (!confirmed) return;
    } else if (!hasKeyOrLocal) {
      addToast(
        "info",
        "Chưa lưu API Key trong Cài đặt — hệ thống sẽ chạy rà soát nhanh bằng bộ Quy tắc Offline."
      );
      useAi = false;
    }

    setAuditingPackage(true);
    setAuditReport(null);
    try {
      const res = await api.aiAuditPackage({
        option: selectedOption,
        packageLabel: selectedPackage,
        includeAi: useAi,
      });
      setAuditReport(res);
      if (res.issues.length === 0) {
        addToast("success", `Đã rà soát gói '${selectedPackage}': không phát hiện bất thường!`);
      } else {
        addToast(
          "warn",
          `Rà soát gói '${selectedPackage}': phát hiện ${res.issues.length} điểm cần lưu ý!`
        );
      }
    } catch (e: any) {
      addToast("error", `Lỗi rà soát gói thầu: ${e}`);
    } finally {
      setAuditingPackage(false);
    }
  };

  const handleRetryFailedJob = async () => {
    if (!activeJob?.result?.files) return;
    const failedList = activeJob.result.files
      .filter((f) => !f.success)
      .map((f) => f.template_name);
    if (failedList.length === 0) return;

    const opt = activeJob.request?.option || selectedOption;
    const pkg = activeJob.request?.package_id || selectedPackage;
    if (!opt || !pkg) {
      addToast("error", "Thiếu thông tin Quy trình hoặc Gói dữ liệu để chạy lại.");
      return;
    }

    setSubmittingJob(true);
    try {
      const created = await api.kisorGenerate({
        option: opt,
        package_label: pkg,
        templates: failedList,
        config_row_range:
          activeJob.request?.config_row_range ?? (configRowRange.trim() || null),
        group_name:
          activeJob.request?.group_name ??
          (isRepeatOption ? selectedRepeatGroup : null),
        dry_run: false,
        preserve_output: true,
      });
      logOffsetRef.current = 0;
      stickToBottomRef.current = true;
      setJobLogs([]);
      setActiveJob(null);
      setCancellingJob(false);
      setActiveJobId(created.job_id);
      addToast("info", `Đang chạy lại ${failedList.length} file lỗi (giữ nguyên file đã xong)...`);
    } catch (e: any) {
      addToast("error", `Lỗi chạy lại file lỗi: ${e}`);
    } finally {
      setSubmittingJob(false);
    }
  };

  const handleCancelActiveJob = async () => {
    if (!activeJobId) return;
    setCancellingJob(true);
    try {
      await api.kisorCancelJob(activeJobId);
      addToast("info", "Đã gửi yêu cầu hủy — sẽ dừng sau template hiện tại.");
    } catch (e: any) {
      setCancellingJob(false);
      addToast("error", `Không hủy được job: ${e}`);
    }
  };

  const handleInspectJob = async (jobId: string) => {
    try {
      logOffsetRef.current = 0;
      stickToBottomRef.current = true;
      const status = await api.kisorGetJob(jobId, 0);
      logOffsetRef.current = status.log?.length || 0;
      setJobLogs(status.log || []);
      setActiveJob(status);
      setActiveJobId(jobId);
    } catch (e: any) {
      addToast("error", `Không đọc được job: ${e}`);
    }
  };

  const handleDownloadZip = async (jobId: string) => {
    try {
      const savedPath = await api.kisorDownloadJobZip(jobId);
      addToast("success", `Đã lưu file ZIP tại: ${savedPath}`);
      await api.openFolder(savedPath);
    } catch (e: any) {
      addToast("error", `Lỗi tải ZIP: ${e}`);
    }
  };

  const handleDeleteJob = async (jobId: string) => {
    const ok = window.confirm(
      "Bạn có chắc muốn xóa job này khỏi danh sách?\n(Chỉ xóa lịch sử job trong bộ nhớ API, không xóa file Word trên đĩa.)"
    );
    if (!ok) return;

    try {
      await api.kisorDeleteJob(jobId);
      setJobsHistory((prev) => prev.filter((j) => j.job_id !== jobId));
      if (activeJobId === jobId) {
        setActiveJobId(null);
        setActiveJob(null);
        setJobLogs([]);
      }
      addToast("info", "Đã xóa job khỏi danh sách.");
    } catch (e: any) {
      addToast("error", `Lỗi xóa job: ${e}`);
    }
  };

  const handleTestConnectionInSettings = async () => {
    const normalized = normalizeApiUrl(config.kisor_api_url);
    if (normalized !== config.kisor_api_url) {
      setConfig((prev) => ({ ...prev, kisor_api_url: normalized }));
    }
    const err = validateApiUrl(normalized);
    if (err) {
      setUrlTestResult({ ok: false, message: err });
      return;
    }

    setTestingUrl(true);
    setUrlTestResult(null);
    try {
      const res = await api.kisorHealthWithUrl(normalized);
      setUrlTestResult({
        ok: true,
        message: `Kết nối thành công — KisorDoc API v${res.version} đang hoạt động.`,
      });
    } catch (e: any) {
      setUrlTestResult({
        ok: false,
        message: `Không kết nối được: ${String(e)}`,
      });
    } finally {
      setTestingUrl(false);
    }
  };

  const loadExcelTargets = async () => {
    try {
      const targets = await api.kisorMscExcelTargets();
      setExcelTargets(targets);
      if (targets.length > 0) {
        const preferredFile =
          targets.find((t) => t.file.toLowerCase().includes("dulieumuasam")) ||
          targets[0];
        setTargetFile((prev) => prev || preferredFile.file);
        setCleanFile((prev) => prev || preferredFile.file);
        setExtractTargetFile((prev) => prev || preferredFile.file);
        const preferredSheet =
          preferredFile.sheets.find((s) => s.name === "GoiThau") ||
          preferredFile.sheets.find(
            (s) => !["config", "options", "workflow"].includes(s.name.trim().toLowerCase())
          ) ||
          preferredFile.sheets[0];
        const sName = preferredSheet ? preferredSheet.name : "";
        setTargetSheet((prev) => prev || sName);
        setCleanSheet((prev) => prev || sName);
        setExtractTargetSheet((prev) => prev || sName);
      }
    } catch (e) {
      console.error("Load excel targets error:", e);
    }
  };

  const formatBytes = (bytes: number): string => {
    if (!bytes || bytes <= 0) return "0 B";
    if (bytes < 1024) return `${bytes} B`;
    if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
    return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
  };

  const loadCheckpoints = async () => {
    setLoadingCheckpoints(true);
    try {
      const res = await api.kisorListCheckpoints();
      setCheckpoints(res);
    } catch (e) {
      console.error("Load checkpoints error:", e);
    } finally {
      setLoadingCheckpoints(false);
    }
  };

  const handleUndoCheckpoint = async (checkpointId: string) => {
    setUndoingId(checkpointId);
    try {
      let res = await api.kisorUndoCheckpoint(checkpointId, false);
      if (res.needs_confirm) {
        const confirmed = await ask(
          res.message ||
            "File đã được chỉnh sửa thủ công sau thời điểm sao lưu. Hoàn tác sẽ ghi đè phần sửa tay. Bạn có chắc chắn muốn hoàn tác?",
          { title: "Cảnh báo ghi đè chỉnh sửa tay", kind: "warning" }
        );
        if (!confirmed) {
          return;
        }
        res = await api.kisorUndoCheckpoint(checkpointId, true);
      }
      if (res.ok) {
        addToast(
          "success",
          `Đã hoàn tác về bản sao lưu (${(res.restored_files || []).join(", ")})!`
        );
        await Promise.all([loadCheckpoints(), refreshKisorApi(false, false)]);
        if (cleanPreview && cleanFile && cleanSheet) {
          try {
            const refreshed = await api.kisorExcelCleanPreview({
              filename: cleanFile,
              sheet_name: cleanSheet,
              key_column: cleanKeyCol,
            });
            setCleanPreview(refreshed);
            setSelectedChangeIds(new Set(refreshed.changes.map((c) => c.change_id)));
          } catch {
            setCleanPreview(null);
          }
        }
      }
    } catch (e: any) {
      addToast("error", `Lỗi hoàn tác: ${e}`);
    } finally {
      setUndoingId(null);
    }
  };

  const handleDeleteCheckpoint = async (checkpointId: string) => {
    try {
      await api.kisorDeleteCheckpoint(checkpointId);
      addToast("info", "Đã xóa bản sao lưu.");
      await loadCheckpoints();
    } catch (e: any) {
      addToast("error", `Lỗi xóa bản sao lưu: ${e}`);
    }
  };

  const handleClearAllCheckpoints = async () => {
    const confirmed = await ask(
      "Xóa toàn bộ các bản sao lưu hiện có trên ổ đĩa? (Thao tác này không làm ảnh hưởng file dữ liệu gốc nhưng sẽ không thể hoàn tác các lượt sửa cũ)",
      { title: "Xác nhận xóa bản sao lưu", kind: "warning" }
    );
    if (!confirmed) return;
    try {
      const res = await api.kisorClearCheckpoints();
      addToast("success", `Đã xóa ${res.deleted_count} bản sao lưu!`);
      await loadCheckpoints();
    } catch (e: any) {
      addToast("error", `Lỗi xóa toàn bộ bản sao lưu: ${e}`);
    }
  };

  const handleCleanPreview = async () => {
    if (!cleanFile || !cleanSheet) {
      addToast("warn", "Vui lòng chọn File Excel và Sheet cần quét làm sạch!");
      return;
    }
    setCleanScanning(true);
    setLastCleanResult(null);
    try {
      const res = await api.kisorExcelCleanPreview({
        filename: cleanFile,
        sheet_name: cleanSheet,
        key_column: cleanKeyCol,
      });
      setCleanPreview(res);
      setSelectedChangeIds(new Set(res.changes.map((c) => c.change_id)));
      setRemoveEmptyRows(false);
      addToast(
        "info",
        `Đã quét ${res.total_data_rows} dòng: ${res.changes.length} ô cần chuẩn hóa, ${res.ambiguous_cells.length} ô mơ hồ bỏ qua.`
      );
    } catch (e: any) {
      addToast("error", `Lỗi quét Excel: ${e}`);
    } finally {
      setCleanScanning(false);
    }
  };

  const handleCleanApply = async () => {
    if (!cleanPreview || !cleanFile || !cleanSheet) return;
    const count = selectedChangeIds.size;
    const delRows = removeEmptyRows ? cleanPreview.empty_rows.length : 0;
    if (count === 0 && delRows === 0) {
      addToast("warn", "Chưa chọn thay đổi nào để áp dụng!");
      return;
    }
    const mergeOrFormulaWarn =
      delRows > 0
        ? `\n\n⚠️ Lưu ý: Xóa dòng trống có thể làm lệch vùng ô gộp (${
            cleanPreview.merged_ranges_count || 0
          } vùng) hoặc công thức tham chiếu dòng (${
            cleanPreview.formula_cells_count || 0
          } ô công thức). Chỉ bật khi chắc chắn!`
        : "";
    const confirmed = await ask(
      `Áp dụng chuẩn hóa ${count} ô${delRows > 0 ? ` và xóa ${delRows} dòng trống` : ""} trong '${cleanFile}' (sheet '${cleanSheet}')?${mergeOrFormulaWarn}\n\nHệ thống sẽ tự động chụp bản sao lưu trước khi ghi để bạn có thể Hoàn tác 1 click.`,
      { title: "Xác nhận làm sạch Excel", kind: delRows > 0 ? "warning" : "info" }
    );
    if (!confirmed) return;

    setCleanApplying(true);
    try {
      const res = await api.kisorExcelCleanApply({
        filename: cleanFile,
        sheet_name: cleanSheet,
        key_column: cleanKeyCol,
        selected_change_ids: Array.from(selectedChangeIds),
        remove_empty_rows: removeEmptyRows,
        expected_sha256: cleanPreview.file_sha256 || "",
      });
      setLastCleanResult(res);
      addToast(
        "success",
        `Đã chuẩn hóa ${res.applied_count} ô trong ${res.file} (${res.sheet})!`
      );
      const [refreshed] = await Promise.all([
        api.kisorExcelCleanPreview({
          filename: cleanFile,
          sheet_name: cleanSheet,
          key_column: cleanKeyCol,
        }),
        refreshKisorApi(false, false),
        loadCheckpoints(),
      ]);
      setCleanPreview(refreshed);
      setSelectedChangeIds(new Set(refreshed.changes.map((c) => c.change_id)));
      setRemoveEmptyRows(false);
    } catch (e: any) {
      addToast("error", `Lỗi áp dụng làm sạch Excel: ${e}`);
    } finally {
      setCleanApplying(false);
    }
  };

  const handleMscLookup = async () => {
    const trimmed = mscCode.trim().toUpperCase();
    if (!trimmed) {
      addToast("warn", "Vui lòng nhập số Kế hoạch (PL...) hoặc TBMT (IB...)!");
      return;
    }
    setMscLoading(true);
    setMscResult(null);
    setLastPushResult(null);
    try {
      const [res] = await Promise.all([
        api.kisorMscLookup(trimmed),
        excelTargets.length === 0 ? loadExcelTargets() : Promise.resolve(),
      ]);
      setMscResult(res);
      setMscItemIdx(0);
      const firstFields = res.items[0]?.fields || {};
      setMscEditedFields({ ...firstFields });
      if (firstFields["KHLCNT_ID"]) {
        setMatchValue(String(firstFields["KHLCNT_ID"]));
      }
      addToast("success", `Đã tải dữ liệu ${res.kind} '${res.code}' (${res.items.length} gói)!`);
    } catch (e: any) {
      addToast("error", `Lỗi tra cứu Mua sắm công: ${e}`);
    } finally {
      setMscLoading(false);
    }
  };

  const handleSelectMscItem = (idx: number) => {
    setMscItemIdx(idx);
    const fields = mscResult?.items[idx]?.fields || {};
    setMscEditedFields({ ...fields });
    if (fields["KHLCNT_ID"]) {
      setMatchValue(String(fields["KHLCNT_ID"]));
    }
  };

  const handlePushToExcel = async () => {
    if (!targetFile || !targetSheet) {
      addToast("warn", "Vui lòng chọn File Excel và Sheet đích!");
      return;
    }
    setPushingExcel(true);
    setLastPushResult(null);
    try {
      const res = await api.kisorMscPushToExcel({
        filename: targetFile,
        sheet_name: targetSheet,
        fields: mscEditedFields,
        match_column: writeMode === "update" ? matchColumn : "",
        match_value: writeMode === "update" ? matchValue : "",
      });
      setLastPushResult(res);
      addToast(
        "success",
        `${res.action === "updated" ? "Đã cập nhật" : "Đã thêm"} dòng ${res.row_index} trong ${res.file} (${res.sheet})!`
      );
      await refreshKisorApi(false, false);
    } catch (e: any) {
      addToast("error", `Lỗi ghi Excel: ${e}`);
    } finally {
      setPushingExcel(false);
    }
  };

  const handleSaveDesktopSettings = async () => {
    const normalized = normalizeApiUrl(config.kisor_api_url);
    const err = validateApiUrl(normalized);
    if (err) {
      addToast("error", err);
      return;
    }

    setSavingDesktop(true);
    try {
      const toSave: AppConfig = {
        kisor_api_url: normalized,
        output_dir: config.output_dir.trim(),
        theme: config.theme || "notion",
      };
      await api.saveSettings(toSave);
      const reloaded = await api.getSettings();
      setConfig(reloaded);
      setSavedConfig(reloaded);
      addToast("success", "Đã lưu cấu hình Desktop (settings.json)!");
      await refreshKisorApi();
    } catch (e: any) {
      addToast("error", `Lỗi lưu cấu hình Desktop: ${e}`);
    } finally {
      setSavingDesktop(false);
    }
  };

  const handleSaveProjectSettings = async () => {
    setSavingProject(true);
    try {
      const saved = await api.kisorSaveProjectConfig({
        project_path: projectConfig.project_path.trim(),
        data_folder: projectConfig.data_folder.trim(),
        template_folder: projectConfig.template_folder.trim(),
        file_folder: projectConfig.file_folder.trim(),
      });
      setProjectConfig(saved);
      setSavedProjectConfig(saved);
      setSelectedOption("");
      setPackages([]);
      setSelectedPackage("");
      setTemplates([]);
      setSelectedTemplates([]);
      addToast("success", "Đã lưu cấu hình Dự án (.env) và tải lại dữ liệu!");
      await refreshKisorApi(true);
    } catch (e: any) {
      addToast("error", `Lỗi lưu cấu hình Dự án: ${e}`);
    } finally {
      setSavingProject(false);
    }
  };

  const handlePickDirectory = async (target: "zip" | "project") => {
    try {
      const selected = await openDialog({ directory: true, multiple: false });
      if (typeof selected === "string" && selected) {
        if (target === "zip") {
          setConfig((prev) => ({ ...prev, output_dir: selected }));
        } else {
          setProjectConfig((prev) => ({ ...prev, project_path: selected }));
        }
      }
    } catch (e: any) {
      addToast("error", `Lỗi chọn thư mục: ${e}`);
    }
  };

  const filteredPackages = packages.filter((p) =>
    p.label.toLowerCase().includes(packageSearch.toLowerCase())
  );
  const filteredTemplates = templates.filter(
    (t) =>
      t.name.toLowerCase().includes(templateSearch.toLowerCase()) ||
      t.file.toLowerCase().includes(templateSearch.toLowerCase())
  );

  const totalCount = activeJob?.total_count || activeJob?.result?.total || 0;
  const completedCount =
    activeJob?.completed_count ??
    (activeJob?.result ? activeJob.result.succeeded + activeJob.result.failed : 0);
  const progressPct =
    totalCount > 0 ? Math.min(100, Math.round((completedCount / totalCount) * 100)) : 0;
  const isJobRunning =
    activeJob?.status === "pending" || activeJob?.status === "running";
  const failedTemplates =
    activeJob?.result?.files
      ?.filter((f) => !f.success)
      .map((f) => f.template_name) ?? [];

  return (
    <div className="app-container" data-theme={config.theme || "notion"}>
      <ToastContainer toasts={toasts} onDismiss={removeToast} />

      <aside className={`sidebar ${sidebarCollapsed ? "collapsed" : ""}`}>
        <div className="logo-box">
          <div className="logo-icon">
            <Sparkles size={20} color="#fff" />
          </div>
          {!sidebarCollapsed && (
            <div className="logo-text">
              <span className="brand-name">KisorDoc</span>
              <span className="brand-sub">Desktop Studio</span>
            </div>
          )}
          <button
            className="sidebar-toggle-btn"
            onClick={() => setSidebarCollapsed(!sidebarCollapsed)}
            title={sidebarCollapsed ? "Mở rộng menu" : "Thu gọn menu"}
          >
            {sidebarCollapsed ? <PanelLeft size={18} /> : <PanelLeftClose size={18} />}
          </button>
        </div>

        <nav className="nav-menu">
          <button
            className={`nav-item ${activeTab === "generate" ? "active" : ""}`}
            onClick={() => setActiveTab("generate")}
            title="Sinh văn bản"
          >
            <FileText size={19} />
            {!sidebarCollapsed && <span>Sinh văn bản</span>}
          </button>
          <button
            className={`nav-item ${activeTab === "jobs" ? "active" : ""}`}
            onClick={() => setActiveTab("jobs")}
            title="Log & Kết quả"
          >
            <ListOrdered size={19} />
            {!sidebarCollapsed && <span>Log & Kết quả</span>}
          </button>
          <button
            className={`nav-item ${activeTab === "tools" ? "active" : ""}`}
            onClick={() => {
              setActiveTab("tools");
              if (excelTargets.length === 0) loadExcelTargets();
              loadAiConfig();
              if (!ocrStatus) loadOcrStatus();
            }}
            title="Công cụ"
          >
            <Wrench size={19} />
            {!sidebarCollapsed && <span>Công cụ</span>}
          </button>
          <button
            className={`nav-item ${activeTab === "settings" ? "active" : ""}`}
            onClick={() => {
              setActiveTab("settings");
              loadCheckpoints();
              loadAiConfig();
            }}
            title="Cài đặt"
          >
            <Settings size={19} />
            {!sidebarCollapsed && <span>Cài đặt</span>}
          </button>
        </nav>

        <div
          className="sidebar-status"
          title={
            apiStatus?.ok
              ? `API v${apiStatus.version || "?"} Online`
              : "API Offline"
          }
        >
          <span
            className={`status-dot ${apiStatus?.ok ? "online" : "offline"}`}
          />
          {!sidebarCollapsed && (
            <span>
              {apiStatus?.ok
                ? `API v${apiStatus.version || "?"} Online`
                : "API Offline"}
            </span>
          )}
        </div>
      </aside>

      <main className="main-content">
        <header className="top-header">
          <div>
            <h1>
              {activeTab === "generate" && "Sinh Văn Bản Tự Động (KisorDoc)"}
              {activeTab === "jobs" && "Log & Kết Quả Xử Lý"}
              {activeTab === "tools" && "Công Cụ Dữ Liệu & Mua Sắm Công"}
              {activeTab === "settings" && "Cấu Hình Hệ Thống"}
            </h1>
            <p className="subtitle">
              {activeTab === "generate" &&
                "Chọn quy trình, gói dữ liệu (theo cột Show) và template Word (theo cột Name)"}
              {activeTab === "jobs" &&
                "Theo dõi tiến trình, xem log chi tiết, hủy job hoặc mở thư mục đầu ra"}
              {activeTab === "tools" &&
                "Làm sạch & chuẩn hóa Excel offline (kèm sao lưu hoàn tác 1 click) hoặc tra cứu công khai từ Mua sắm công"}
              {activeTab === "settings" &&
                "Quản lý kết nối KisorDoc API, thư mục dự án (.env) và bản sao lưu hoàn tác (Checkpoint)"}
            </p>
          </div>
          <div style={{ display: "flex", gap: "10px", alignItems: "center" }}>
            <button
              className="secondary-btn"
              onClick={() => refreshKisorApi(false, true)}
              disabled={checkingApi}
              title="Đọc lại toàn bộ dữ liệu Excel, danh sách gói thầu và template từ API"
            >
              <RotateCw size={15} className={checkingApi ? "spin" : ""} />
              {checkingApi ? "Đang nạp..." : "Nạp lại dữ liệu"}
            </button>
          </div>
        </header>

        <div className="content-scroll">
          {activeTab === "generate" && (
            <div style={{ display: "flex", flexDirection: "column", gap: "18px" }}>
              {apiStatus && !apiStatus.ok && (
                <div
                  className="panel-card"
                  style={{
                    borderColor: "#fecaca",
                    backgroundColor: "#fef2f2",
                    color: "#991b1b",
                  }}
                >
                  <strong>Không kết nối được KisorDoc API ({config.kisor_api_url})</strong>
                  <p style={{ marginTop: "6px", fontSize: "13px" }}>
                    Hãy chạy <code>python api.py</code> (hoặc{" "}
                    <code>uvicorn api:app --host 127.0.0.1 --port 8000</code>) ở thư mục gốc
                    KisorDoc rồi bấm "Kết nối API".
                  </p>
                </div>
              )}

              <div className="generate-grid">
                <div className="panel-card">
                  <h3 style={{ marginBottom: "14px" }}>1. Chọn Quy Trình & Dữ Liệu</h3>

                  <div className="form-group">
                    <label>Quy trình (Option)</label>
                    <select
                      className="text-input"
                      value={selectedOption}
                      onChange={(e) => setSelectedOption(e.target.value)}
                    >
                      {options.length === 0 && <option value="">-- Chưa có Option --</option>}
                      {options.map((opt) => (
                        <option key={opt.key} value={opt.key}>
                          {opt.label}
                        </option>
                      ))}
                    </select>
                  </div>

                  <div className="form-group" style={{ marginTop: "14px" }}>
                    <label>Tìm kiếm gói thầu / dữ liệu ({packages.length})</label>
                    <input
                      type="text"
                      className="text-input"
                      placeholder="Gõ để lọc gói dữ liệu..."
                      value={packageSearch}
                      onChange={(e) => setPackageSearch(e.target.value)}
                    />
                  </div>

                  <div className="form-group" style={{ marginTop: "10px" }}>
                    <label>Chọn Dữ liệu</label>
                    <select
                      className="text-input package-select-box"
                      size={8}
                      value={selectedPackage}
                      onChange={(e) => {
                        const nextPkg = e.target.value;
                        setSelectedPackage(nextPkg);
                        if (isRepeatOption) {
                          reloadRepeatMembers(nextPkg, selectedRepeatGroup);
                        }
                      }}
                    >
                      {filteredPackages.map((pkg, idx) => (
                        <option key={`${pkg.id}_${idx}`} value={pkg.label}>
                          {pkg.label}
                        </option>
                      ))}
                    </select>
                  </div>

                  {isRepeatOption && (
                    <div className="form-group" style={{ marginTop: "14px" }}>
                      <label>Chọn Nhóm lặp ({repeatGroups.length})</label>
                      <select
                        className="text-input"
                        value={selectedRepeatGroup}
                        onChange={(e) => {
                          const nextGrp = e.target.value;
                          setSelectedRepeatGroup(nextGrp);
                          reloadRepeatMembers(selectedPackage, nextGrp);
                        }}
                      >
                        {repeatGroups.length === 0 && (
                          <option value="">-- Không có nhóm lặp --</option>
                        )}
                        {repeatGroups.map((g) => (
                          <option key={g} value={g}>
                            {g}
                          </option>
                        ))}
                      </select>
                    </div>
                  )}

                  <div className="form-group" style={{ marginTop: "14px" }}>
                    <label>Phân vùng dòng Config (tùy chọn, VD: 2-97)</label>
                    <input
                      type="text"
                      className="text-input"
                      placeholder="Để trống để dùng mặc định"
                      value={configRowRange}
                      onChange={(e) => setConfigRowRange(e.target.value)}
                    />
                  </div>
                </div>

                <div className="panel-card">
                  <div
                    style={{
                      display: "flex",
                      justifyContent: "space-between",
                      alignItems: "center",
                      flexWrap: "wrap",
                      gap: "8px",
                      marginBottom: "12px",
                    }}
                  >
                    <h3 style={{ margin: 0 }}>
                      {isRepeatOption
                        ? `2. Chọn Đối tượng lặp (${selectedTemplates.length}/${templates.length} người)`
                        : `2. Chọn Template (${selectedTemplates.length}/${templates.length})`}
                    </h3>
                    <div style={{ display: "flex", gap: "8px" }}>
                      <button
                        className="secondary-btn sm-btn"
                        onClick={() =>
                          setSelectedTemplates(filteredTemplates.map((t) => t.file))
                        }
                        disabled={filteredTemplates.length === 0}
                      >
                        <CheckSquare size={14} /> Chọn tất cả (đang lọc)
                      </button>
                      <button
                        className="secondary-btn sm-btn"
                        onClick={() => setSelectedTemplates([])}
                        disabled={selectedTemplates.length === 0}
                      >
                        <Square size={14} /> Bỏ chọn
                      </button>
                    </div>
                  </div>

                  <input
                    type="text"
                    className="text-input"
                    placeholder="🔍 Tìm kiếm nhanh template..."
                    value={templateSearch}
                    onChange={(e) => setTemplateSearch(e.target.value)}
                    style={{ marginBottom: "12px" }}
                  />

                  <div className="template-list-box">
                    {loadingMeta ? (
                      <div style={{ padding: "16px", color: "var(--text-muted)" }}>
                        Đang tải danh sách template...
                      </div>
                    ) : filteredTemplates.length === 0 ? (
                      <div style={{ padding: "16px", color: "var(--text-muted)" }}>
                        Không có template nào phù hợp.
                      </div>
                    ) : (
                      filteredTemplates.map((tpl) => {
                        const checked = selectedTemplates.includes(tpl.file);
                        return (
                          <label
                            key={tpl.file}
                            className={`template-row ${checked ? "selected" : ""}`}
                            title={tpl.file}
                          >
                            <input
                              type="checkbox"
                              checked={checked}
                              onChange={(e) => {
                                if (e.target.checked) {
                                  setSelectedTemplates((prev) => [...prev, tpl.file]);
                                } else {
                                  setSelectedTemplates((prev) =>
                                    prev.filter((item) => item !== tpl.file)
                                  );
                                }
                              }}
                            />
                            <div style={{ minWidth: 0, flex: 1 }}>
                              <div
                                style={{
                                  fontSize: "14px",
                                  fontWeight: 500,
                                  color: "var(--text-main)",
                                }}
                              >
                                {tpl.name}
                              </div>
                              {tpl.name !== tpl.file && (
                                <div style={{ fontSize: "12px", color: "var(--text-muted)" }}>
                                  {tpl.file}
                                </div>
                              )}
                            </div>
                          </label>
                        );
                      })
                    )}
                  </div>

                  <div style={{ display: "flex", gap: "10px", marginTop: "16px", flexWrap: "wrap" }}>
                    {!isRepeatOption && (
                      <button
                        className="secondary-btn"
                        style={{ flex: 1, justifyContent: "center" }}
                        onClick={handleValidatePlaceholders}
                        disabled={validatingPlaceholders || selectedTemplates.length === 0}
                        title="Quét các biến {{...}} trong template và đối chiếu với dữ liệu Excel"
                      >
                        <Search size={16} />
                        {validatingPlaceholders ? "Đang quét..." : "Quét Placeholder"}
                      </button>
                    )}
                    <button
                      className="secondary-btn"
                      style={{ flex: 1, justifyContent: "center" }}
                      onClick={handleAuditPackage}
                      disabled={auditingPackage || !selectedOption || !selectedPackage}
                      title="Rà soát bất thường logic của gói thầu (ô giá dạng chuỗi, lệch tiền số vs tiền chữ, ngược trình tự ngày, thiếu trường theo hình thức LCNT)"
                    >
                      <Bot size={16} />
                      {auditingPackage ? "Đang rà soát..." : "AI rà soát gói"}
                    </button>
                    <button
                      className="secondary-btn"
                      style={{ flex: 1, justifyContent: "center" }}
                      onClick={() => handleRunGenerate(true)}
                      disabled={submittingJob || selectedTemplates.length === 0}
                    >
                      <Search size={16} /> Kiểm tra (Dry-run)
                    </button>
                    <button
                      className="primary-btn"
                      style={{ flex: 1.4, justifyContent: "center" }}
                      onClick={() => handleRunGenerate(false)}
                      disabled={submittingJob || selectedTemplates.length === 0}
                    >
                      <Play size={16} /> Chạy Sinh Văn Bản
                    </button>
                  </div>
                </div>
              </div>

              {placeholderReport && (
                <div className="panel-card" style={{ marginBottom: 0 }}>
                  <div
                    style={{
                      display: "flex",
                      justifyContent: "space-between",
                      alignItems: "center",
                      marginBottom: "10px",
                    }}
                  >
                    <h3 style={{ margin: 0 }}>
                      Kết quả Quét Placeholder ({placeholderReport.checked_templates} template)
                    </h3>
                    <button
                      className="secondary-btn sm-btn"
                      onClick={() => setPlaceholderReport(null)}
                    >
                      Đóng
                    </button>
                  </div>

                  {!placeholderReport.has_issues ? (
                    <div className="conn-banner ok" style={{ marginTop: 0 }}>
                      <CheckCircle size={16} />
                      <span>
                        Tất cả placeholder trong {placeholderReport.checked_templates} template đều có dữ liệu đầy đủ!
                      </span>
                    </div>
                  ) : (
                    <div style={{ display: "flex", flexDirection: "column", gap: "10px" }}>
                      {placeholderReport.not_found_templates.length > 0 && (
                        <div className="conn-banner err" style={{ marginTop: 0, display: "block" }}>
                          <strong>Không tìm thấy file template:</strong>{" "}
                          {placeholderReport.not_found_templates.join(", ")}
                        </div>
                      )}
                      {placeholderReport.missing_by_template.length > 0 && (
                        <div className="conn-banner err" style={{ marginTop: 0, display: "block" }}>
                          <strong>❌ Biến thiếu trong Excel / Tables:</strong>
                          <ul style={{ margin: "6px 0 0 18px" }}>
                            {placeholderReport.missing_by_template.map((item) => (
                              <li key={item.template}>
                                <b>{item.template}:</b> <code>{item.vars.join(", ")}</code>
                              </li>
                            ))}
                          </ul>
                        </div>
                      )}
                      {placeholderReport.empty_by_template.length > 0 && (
                        <div
                          className="conn-banner"
                          style={{
                            marginTop: 0,
                            display: "block",
                            backgroundColor: "#fffbeb",
                            color: "#92400e",
                            border: "1px solid #fde68a",
                          }}
                        >
                          <strong>⚠️ Biến có key nhưng ô Excel đang trống:</strong>
                          <ul style={{ margin: "6px 0 0 18px" }}>
                            {placeholderReport.empty_by_template.map((item) => (
                              <li key={item.template}>
                                <b>{item.template}:</b> <code>{item.vars.join(", ")}</code>
                              </li>
                            ))}
                          </ul>
                        </div>
                      )}
                    </div>
                  )}

                  {placeholderReport.unused_columns.length > 0 && (
                    <details style={{ marginTop: "12px", fontSize: "13px", color: "var(--text-muted)" }}>
                      <summary style={{ cursor: "pointer", fontWeight: 600 }}>
                        Cột/biến Excel có dữ liệu nhưng chưa được dùng ({placeholderReport.unused_columns.length})
                      </summary>
                      <div style={{ marginTop: "6px", lineHeight: 1.6 }}>
                        {placeholderReport.unused_columns.map((col) => (
                          <code key={col} style={{ marginRight: "8px" }}>
                            {col}
                          </code>
                        ))}
                      </div>
                    </details>
                  )}
                </div>
              )}

              {auditReport && (
                <div className="panel-card" style={{ marginBottom: 0 }}>
                  <div
                    style={{
                      display: "flex",
                      justifyContent: "space-between",
                      alignItems: "center",
                      marginBottom: "10px",
                      flexWrap: "wrap",
                      gap: "8px",
                    }}
                  >
                    <div>
                      <h3 style={{ margin: 0, display: "flex", alignItems: "center", gap: "8px" }}>
                        <Bot size={17} /> Kết Quả Rà Soát Logic Gói: {auditReport.package_label}
                      </h3>
                      <div style={{ fontSize: "0.78rem", opacity: 0.78, marginTop: "2px" }}>
                        Sheet <code>{auditReport.sheet}</code> ({auditReport.filled_columns_count}{" "}
                        cột đã nhập / {auditReport.empty_columns_count} cột trống)
                        {auditReport.usage && (
                          <>
                            {" "}
                            • Model: <code>{auditReport.usage.model}</code> • Tokens:{" "}
                            <strong>{auditReport.usage.prompt_tokens}</strong> in +{" "}
                            <strong>{auditReport.usage.completion_tokens}</strong> out ={" "}
                            <strong>{auditReport.usage.total_tokens}</strong> • Chi phí:{" "}
                            <strong>
                              {!auditReport.usage.is_cloud
                                ? "$0 (Local)"
                                : auditReport.usage.cost_known
                                ? `$${auditReport.usage.estimated_cost_usd.toFixed(6)}`
                                : "Chưa có bảng giá"}
                            </strong>
                          </>
                        )}
                      </div>
                    </div>
                    <button
                      className="secondary-btn sm-btn"
                      onClick={() => setAuditReport(null)}
                    >
                      Đóng
                    </button>
                  </div>

                  {auditReport.issues.length === 0 ? (
                    <div className="conn-banner ok" style={{ marginTop: 0 }}>
                      <CheckCircle size={16} />
                      <span>{auditReport.summary}</span>
                    </div>
                  ) : (
                    <div style={{ display: "flex", flexDirection: "column", gap: "8px" }}>
                      <div style={{ fontSize: "0.85rem", fontWeight: 500 }}>
                        {auditReport.summary}
                      </div>
                      {auditReport.issues.map((it, idx) => {
                        const isErr = it.severity === "error";
                        const isWarn = it.severity === "warning";
                        const borderCol = isErr
                          ? "rgba(220, 38, 38, 0.4)"
                          : isWarn
                          ? "rgba(217, 119, 6, 0.4)"
                          : "rgba(37, 99, 235, 0.35)";
                        const bgCol = isErr
                          ? "rgba(220, 38, 38, 0.06)"
                          : isWarn
                          ? "rgba(217, 119, 6, 0.06)"
                          : "rgba(37, 99, 235, 0.05)";
                        return (
                          <div
                            key={idx}
                            style={{
                              border: `1px solid ${borderCol}`,
                              background: bgCol,
                              borderRadius: "8px",
                              padding: "8px 12px",
                              fontSize: "0.84rem",
                            }}
                          >
                            <div style={{ display: "flex", gap: "8px", alignItems: "center", flexWrap: "wrap" }}>
                              <strong>
                                {isErr ? "❌ Lỗi:" : isWarn ? "⚠️ Cảnh báo:" : "ℹ️ Lưu ý:"}{" "}
                                <code>{it.field}</code>
                              </strong>
                              <span
                                style={{
                                  fontSize: "0.7rem",
                                  padding: "1px 6px",
                                  borderRadius: "999px",
                                  border: "1px solid var(--border-color)",
                                  opacity: 0.8,
                                }}
                              >
                                {it.source === "rule" ? "Quy tắc chính xác" : "AI phân tích"}
                              </span>
                            </div>
                            <div style={{ marginTop: "4px" }}>{it.message}</div>
                            {it.suggestion && (
                              <div style={{ marginTop: "4px", fontSize: "0.8rem", opacity: 0.85 }}>
                                💡 <strong>Gợi ý:</strong> {it.suggestion}
                              </div>
                            )}
                          </div>
                        );
                      })}
                    </div>
                  )}
                </div>
              )}
            </div>
          )}

          {activeTab === "jobs" && (
            <div style={{ display: "flex", flexDirection: "column", gap: "18px" }}>
              {activeJob && (
                <div className="panel-card">
                  <div
                    style={{
                      display: "flex",
                      justifyContent: "space-between",
                      alignItems: "center",
                      flexWrap: "wrap",
                      gap: "10px",
                      marginBottom: "12px",
                    }}
                  >
                    <div>
                      <h3 style={{ margin: 0 }}>
                        Job: <code>{activeJob.job_id.slice(0, 8)}</code> —{" "}
                        {activeJob.status.toUpperCase()}
                      </h3>
                      {activeJob.result && (
                        <p style={{ fontSize: "13px", color: "var(--text-muted)", marginTop: "4px" }}>
                          Thành công: {activeJob.result.succeeded}/{activeJob.result.total} • Lỗi:{" "}
                          {activeJob.result.failed} • Thời gian:{" "}
                          {activeJob.result.duration_seconds.toFixed(2)}s
                        </p>
                      )}
                    </div>
                    <div style={{ display: "flex", gap: "8px", flexWrap: "wrap" }}>
                      {isJobRunning && (
                        <button
                          className="danger-btn sm-btn"
                          onClick={handleCancelActiveJob}
                          disabled={cancellingJob}
                        >
                          <StopIcon size={14} />
                          {cancellingJob ? "Đang hủy..." : "Hủy job"}
                        </button>
                      )}
                      {!isJobRunning && failedTemplates.length > 0 && (
                        <button
                          className="danger-btn sm-btn"
                          onClick={handleRetryFailedJob}
                          disabled={submittingJob}
                          title="Chỉ chạy lại các file bị lỗi/chưa xong, giữ nguyên các file đã tạo"
                        >
                          <RotateCw size={14} />
                          Chạy lại chỉ file lỗi ({failedTemplates.length})
                        </button>
                      )}
                      {(activeJob.status === "done" ||
                        activeJob.status === "cancelled") &&
                        (activeJob.result?.output_paths?.length ?? 0) > 0 && (
                          <button
                            className="primary-btn sm-btn"
                            onClick={() => handleDownloadZip(activeJob.job_id)}
                          >
                            <Download size={14} /> Tải ZIP Output
                          </button>
                        )}
                      {activeJob.result?.output_paths?.[0] && (
                        <button
                          className="secondary-btn sm-btn"
                          onClick={() => api.openFolder(activeJob.result!.output_paths[0])}
                        >
                          <FolderOpen size={14} /> Mở thư mục
                        </button>
                      )}
                    </div>
                  </div>

                  {totalCount > 0 && (
                    <div className="progress-wrap">
                      <div className="progress-header">
                        <span>
                          Đã xử lý: {completedCount} / {totalCount} template
                        </span>
                        <span>{progressPct}%</span>
                      </div>
                      <div className="progress-track">
                        <div
                          className={`progress-fill ${activeJob.status}`}
                          style={{ width: `${progressPct}%` }}
                        />
                      </div>
                    </div>
                  )}

                  {activeJob.result?.files && activeJob.result.files.length > 0 && (
                    <div className="file-results-wrap">
                      <table className="file-results-table">
                        <thead>
                          <tr>
                            <th>Template / File</th>
                            <th>Trạng thái</th>
                            <th style={{ width: "190px" }}>Thao tác</th>
                          </tr>
                        </thead>
                        <tbody>
                          {activeJob.result.files.map((f, idx) => {
                            const fileName = f.output_path
                              ? f.output_path.split(/[\\/]/).pop()
                              : null;
                            return (
                              <tr key={`${f.template_name}_${idx}`}>
                                <td>
                                  <div style={{ fontWeight: 500 }}>{f.template_name}</div>
                                  {fileName && (
                                    <div style={{ fontSize: "11.5px", color: "var(--text-muted)" }}>
                                      {fileName}
                                    </div>
                                  )}
                                </td>
                                <td>
                                  {f.success ? (
                                    <span style={{ color: "#16a34a", fontWeight: 600 }}>
                                      ✓ Thành công
                                    </span>
                                  ) : (
                                    <span style={{ color: "#dc2626", fontWeight: 500 }}>
                                      ✗ {f.error || "Lỗi"}
                                    </span>
                                  )}
                                </td>
                                <td>
                                  {f.success && f.output_path ? (
                                    <div style={{ display: "flex", gap: "6px" }}>
                                      <button
                                        className="secondary-btn sm-btn"
                                        onClick={() => api.openFile(f.output_path!)}
                                      >
                                        <FileText size={13} /> Mở file
                                      </button>
                                      <button
                                        className="secondary-btn sm-btn"
                                        onClick={() => api.openFolder(f.output_path!)}
                                      >
                                        <FolderOpen size={13} /> Thư mục
                                      </button>
                                    </div>
                                  ) : (
                                    <span style={{ color: "var(--text-muted)", fontSize: "12px" }}>
                                      —
                                    </span>
                                  )}
                                </td>
                              </tr>
                            );
                          })}
                        </tbody>
                      </table>
                    </div>
                  )}

                  <div
                    ref={logBoxRef}
                    onScroll={handleLogScroll}
                    className="log-box"
                  >
                    {jobLogs.length === 0 ? (
                      <div style={{ color: "#94a3b8" }}>Đang chờ log...</div>
                    ) : (
                      jobLogs.map((ev, idx) => {
                        const lvl = (ev.level || "info").toLowerCase();
                        const lineClass =
                          lvl === "error"
                            ? "log-line-error"
                            : lvl === "warning"
                            ? "log-line-warning"
                            : lvl === "success"
                            ? "log-line-success"
                            : "log-line-info";
                        return (
                          <div key={idx} className={lineClass}>
                            <span style={{ opacity: 0.7 }}>[{lvl}]</span>{" "}
                            {ev.message || JSON.stringify(ev)}
                          </div>
                        );
                      })
                    )}
                  </div>
                </div>
              )}

              <div className="panel-card">
                <div
                  style={{
                    display: "flex",
                    justifyContent: "space-between",
                    alignItems: "center",
                    marginBottom: "12px",
                  }}
                >
                  <h3 style={{ margin: 0 }}>Lịch Sử Job Gần Đây</h3>
                  <button className="secondary-btn sm-btn" onClick={() => refreshKisorApi(false)}>
                    <RotateCw size={14} /> Làm mới
                  </button>
                </div>

                {jobsHistory.length === 0 ? (
                  <p style={{ color: "var(--text-muted)", fontSize: "14px" }}>
                    Chưa có job nào được chạy.
                  </p>
                ) : (
                  <div style={{ display: "flex", flexDirection: "column", gap: "8px" }}>
                    {jobsHistory.map((job) => (
                      <div
                        key={job.job_id}
                        style={{
                          display: "flex",
                          justifyContent: "space-between",
                          alignItems: "center",
                          padding: "10px 12px",
                          border: "1px solid var(--border-color)",
                          borderRadius: "8px",
                          gap: "12px",
                        }}
                      >
                        <div style={{ minWidth: 0 }}>
                          <div style={{ fontWeight: 600, fontSize: "14px" }}>
                            {job.option} — {job.package_id} ({job.templates.length} template)
                          </div>
                          <div style={{ fontSize: "12px", color: "var(--text-muted)" }}>
                            ID: {job.job_id.slice(0, 8)} • Trạng thái: {job.status} • Tạo lúc:{" "}
                            {new Date(job.created_at).toLocaleString("vi-VN")}
                          </div>
                        </div>
                        <div style={{ display: "flex", gap: "8px", flexShrink: 0 }}>
                          <button
                            className="secondary-btn sm-btn"
                            onClick={() => handleInspectJob(job.job_id)}
                          >
                            Xem log
                          </button>
                          {(job.status === "done" ||
                            job.status === "cancelled") &&
                            job.has_files !== false && (
                            <button
                              className="secondary-btn sm-btn"
                              onClick={() => handleDownloadZip(job.job_id)}
                            >
                              <Download size={14} /> ZIP
                            </button>
                          )}
                          <button
                            className="secondary-btn sm-btn"
                            onClick={() => handleDeleteJob(job.job_id)}
                            title="Xóa job khỏi danh sách"
                          >
                            <Trash2 size={14} />
                          </button>
                        </div>
                      </div>
                    ))}
                  </div>
                )}
              </div>
            </div>
          )}

          {activeTab === "tools" && (
            <div style={{ display: "flex", flexDirection: "column", gap: "18px" }}>
              {/* Thanh chuyển công cụ */}
              <div style={{ display: "flex", gap: "10px", flexWrap: "wrap" }}>
                <button
                  type="button"
                  className={toolMode === "cleaner" ? "primary-btn" : "secondary-btn"}
                  onClick={() => setToolMode("cleaner")}
                >
                  <CleanIcon size={15} />
                  Làm sạch & Chuẩn hóa Excel (Offline)
                </button>
                <button
                  type="button"
                  className={toolMode === "ai_extract" ? "primary-btn" : "secondary-btn"}
                  onClick={() => {
                    setToolMode("ai_extract");
                    if (excelTargets.length === 0) loadExcelTargets();
                    loadAiConfig();
                    if (!ocrStatus) loadOcrStatus();
                  }}
                >
                  <FileUp size={15} />
                  Đọc PDF / Ảnh → Đẩy vào Excel (AI)
                </button>
                <button
                  type="button"
                  className={toolMode === "msc" ? "primary-btn" : "secondary-btn"}
                  onClick={() => setToolMode("msc")}
                >
                  <Search size={15} />
                  Tra cứu Mua sắm công → Excel
                </button>
              </div>

              {toolMode === "ai_extract" && (
                <>
                  <div className="panel-card" style={{ marginBottom: 0 }}>
                    <div
                      style={{
                        display: "flex",
                        justifyContent: "space-between",
                        alignItems: "center",
                        marginBottom: "12px",
                        flexWrap: "wrap",
                        gap: "8px",
                      }}
                    >
                      <h3 style={{ margin: 0 }}>
                        Bóc Tách Hồ Sơ PDF / Ảnh → Dòng Excel (BYOK AI & Offline OCR)
                      </h3>
                      <div style={{ display: "flex", gap: "8px", alignItems: "center", flexWrap: "wrap" }}>
                        <span
                          style={{
                            fontSize: "0.76rem",
                            padding: "3px 9px",
                            borderRadius: "999px",
                            border: "1px solid var(--border-color)",
                          }}
                        >
                          AI: <strong>{savedAiConfig.ai_provider}</strong> /{" "}
                          <code>{savedAiConfig.ai_model}</code>
                        </span>
                        {ocrStatus && (
                          <span
                            style={{
                              fontSize: "0.76rem",
                              padding: "3px 9px",
                              borderRadius: "999px",
                              background: ocrStatus.has_vietnamese
                                ? "rgba(22, 163, 74, 0.12)"
                                : "rgba(217, 119, 6, 0.12)",
                              color: ocrStatus.has_vietnamese ? "#15803d" : "#b45309",
                            }}
                            title={ocrStatus.install_hint || "Đã có WinRT OCR Tiếng Việt"}
                          >
                            WinRT OCR:{" "}
                            {ocrStatus.has_vietnamese
                              ? "✓ Có Tiếng Việt (vi-VN)"
                              : `Chưa có vi-VN (${ocrStatus.languages.join(", ") || "trống"})`}
                          </span>
                        )}
                      </div>
                    </div>

                    <div className="form-group">
                      <label>1. Chọn tệp tài liệu (Quyết định phê duyệt KHLCNT, Báo giá, TBMT, Hợp đồng...)</label>
                      <div style={{ display: "flex", gap: "8px", flexWrap: "wrap" }}>
                        <input
                          type="text"
                          className="text-input"
                          style={{ flex: 1, minWidth: "260px" }}
                          value={extractDocPath}
                          onChange={(e) => setExtractDocPath(e.target.value)}
                          placeholder="Chọn file .pdf, .png, .jpg, .jpeg, .webp (tối đa theo giới hạn trong Cài đặt)..."
                        />
                        <button
                          type="button"
                          className="secondary-btn"
                          onClick={handlePickExtractDocument}
                        >
                          <FolderOpen size={15} /> Chọn PDF / Ảnh
                        </button>
                      </div>
                    </div>

                    <div
                      style={{
                        display: "grid",
                        gridTemplateColumns: "repeat(auto-fit, minmax(200px, 1fr))",
                        gap: "12px",
                        marginTop: "12px",
                        alignItems: "end",
                      }}
                    >
                      <div className="form-group">
                        <label>2. File Excel đích</label>
                        <select
                          className="text-input"
                          value={extractTargetFile}
                          onChange={(e) => {
                            const f = e.target.value;
                            setExtractTargetFile(f);
                            setExtractResult(null);
                            const found = excelTargets.find((t) => t.file === f);
                            const pref =
                              found?.sheets.find((s) => s.name === "GoiThau") ||
                              found?.sheets.find(
                                (s) =>
                                  !["config", "options", "workflow"].includes(
                                    s.name.trim().toLowerCase()
                                  )
                              ) ||
                              found?.sheets[0];
                            setExtractTargetSheet(pref?.name || "");
                          }}
                        >
                          {excelTargets.map((t) => (
                            <option key={t.file} value={t.file}>
                              {t.file}
                            </option>
                          ))}
                        </select>
                      </div>

                      <div className="form-group">
                        <label>3. Sheet đích (AI sẽ map đúng tên cột của sheet này)</label>
                        <select
                          className="text-input"
                          value={extractTargetSheet}
                          onChange={(e) => {
                            setExtractTargetSheet(e.target.value);
                            setExtractResult(null);
                          }}
                        >
                          {(
                            excelTargets.find((t) => t.file === extractTargetFile)?.sheets || []
                          )
                            .filter(
                              (s) =>
                                !["config", "options", "workflow"].includes(
                                  s.name.trim().toLowerCase()
                                )
                            )
                            .map((s) => (
                              <option key={s.name} value={s.name}>
                                {s.name} ({s.columns.length} cột)
                              </option>
                            ))}
                        </select>
                      </div>

                      <div className="form-group">
                        <label>4. Chế độ đọc tài liệu</label>
                        <select
                          className="text-input"
                          value={extractMode}
                          onChange={(e) =>
                            setExtractMode(e.target.value as "auto" | "vision" | "ocr_text")
                          }
                        >
                          <option value="auto">
                            Tự động (Gemini dùng Vision; model khác dùng pypdf/WinRT OCR)
                          </option>
                          <option value="vision">AI Vision trực tiếp (Đọc cả bảng scan & dấu)</option>
                          <option value="ocr_text">
                            OCR / Text Offline trước → Gửi văn bản cho AI (Tiết kiệm token)
                          </option>
                        </select>
                      </div>

                      <div>
                        <button
                          type="button"
                          className="primary-btn"
                          style={{ width: "100%", justifyContent: "center" }}
                          onClick={handleRunAiExtract}
                          disabled={
                            extractLoading ||
                            !extractDocPath.trim() ||
                            !extractTargetFile ||
                            !extractTargetSheet
                          }
                        >
                          <Bot size={15} />
                          {extractLoading ? "Đang đọc & phân tích..." : "Phân Tích Bằng AI"}
                        </button>
                      </div>
                    </div>

                    {savedAiConfig.ai_provider !== "ollama" && (
                      <div
                        className="field-hint"
                        style={{
                          marginTop: "12px",
                          padding: "8px 10px",
                          borderRadius: "8px",
                          border: "1px solid rgba(217, 119, 6, 0.35)",
                          background: "rgba(217, 119, 6, 0.07)",
                        }}
                      >
                        ⚠️ <strong>Cảnh báo dữ liệu nhạy cảm:</strong> Tài liệu bạn chọn sẽ được gửi
                        tới <strong>{savedAiConfig.ai_provider}</strong> (giới hạn tối đa{" "}
                        {savedAiConfig.ai_max_file_mb} MB / {savedAiConfig.ai_max_pdf_pages} trang
                        PDF) và hệ thống sẽ hỏi xác nhận mỗi lần gửi. Với hồ sơ mật không được ra
                        khỏi máy, hãy chuyển sang <strong>Ollama (Chạy cục bộ)</strong> trong Cài đặt.
                      </div>
                    )}

                    {ocrStatus &&
                      !ocrStatus.has_vietnamese &&
                      (extractMode === "ocr_text" || savedAiConfig.ai_provider !== "gemini") && (
                        <div
                          className="field-hint"
                          style={{
                            marginTop: "8px",
                            padding: "8px 10px",
                            borderRadius: "8px",
                            border: "1px solid rgba(220, 38, 38, 0.3)",
                            background: "rgba(220, 38, 38, 0.05)",
                          }}
                        >
                          ℹ️ {ocrStatus.install_hint}
                        </div>
                      )}
                  </div>

                  {extractResult && (
                    <div className="generate-grid">
                      {/* Cột trái: Bảng các cột đã bóc tách */}
                      <div className="panel-card" style={{ marginBottom: 0 }}>
                        <div
                          style={{
                            display: "flex",
                            justifyContent: "space-between",
                            alignItems: "flex-start",
                            gap: "8px",
                            flexWrap: "wrap",
                            marginBottom: "10px",
                          }}
                        >
                          <div>
                            <h3 style={{ margin: 0 }}>
                              Kết Quả Bóc Tách: {extractResult.doc_type} (
                              {Object.keys(extractEditedFields).length} cột)
                            </h3>
                            {extractResult.summary && (
                              <div style={{ fontSize: "0.83rem", marginTop: "3px", opacity: 0.85 }}>
                                {extractResult.summary}
                              </div>
                            )}
                          </div>
                          <span style={{ fontSize: "0.75rem", opacity: 0.78 }}>
                            Phương thức: <code>{extractResult.method_used}</code>
                          </span>
                        </div>

                        {/* Banner Token & Chi phí */}
                        <div
                          style={{
                            fontSize: "0.79rem",
                            padding: "7px 10px",
                            borderRadius: "8px",
                            background: "var(--bg-muted, rgba(0,0,0,0.03))",
                            border: "1px solid var(--border-color)",
                            marginBottom: "10px",
                          }}
                        >
                          Model: <code>{extractResult.usage.model}</code> ({extractResult.usage.latency_ms}{" "}
                          ms) • Tokens: <strong>{extractResult.usage.prompt_tokens}</strong> in +{" "}
                          <strong>{extractResult.usage.completion_tokens}</strong> out ={" "}
                          <strong>{extractResult.usage.total_tokens}</strong> tổng • Chi phí ước
                          tính:{" "}
                          <strong>
                            {!extractResult.usage.is_cloud
                              ? "$0 (Chạy cục bộ)"
                              : extractResult.usage.cost_known
                              ? `$${extractResult.usage.estimated_cost_usd.toFixed(6)}`
                              : "Chưa có bảng giá tham khảo"}
                          </strong>
                        </div>

                        {extractResult.warnings.map((w, i) => (
                          <div
                            key={i}
                            className="field-hint"
                            style={{ color: "#b45309", marginBottom: "8px" }}
                          >
                            ⚠️ {w}
                          </div>
                        ))}

                        {extractResult.notes.length > 0 && (
                          <ul
                            style={{
                              margin: "0 0 10px 0",
                              paddingLeft: "18px",
                              fontSize: "0.81rem",
                              opacity: 0.88,
                            }}
                          >
                            {extractResult.notes.map((n, idx) => (
                              <li key={idx}>{n}</li>
                            ))}
                          </ul>
                        )}

                        <div
                          style={{
                            display: "flex",
                            flexDirection: "column",
                            gap: "8px",
                            maxHeight: "420px",
                            overflowY: "auto",
                            paddingRight: "4px",
                          }}
                        >
                          {Object.entries(extractEditedFields).map(([col, val]) => {
                            const conf = extractResult.confidence[col] || "medium";
                            const confColor =
                              conf === "high"
                                ? "#15803d"
                                : conf === "low"
                                ? "#d97706"
                                : "#2563eb";
                            return (
                              <div
                                key={col}
                                style={{
                                  display: "grid",
                                  gridTemplateColumns: "minmax(150px, 0.9fr) 1.4fr auto",
                                  gap: "8px",
                                  alignItems: "center",
                                }}
                              >
                                <div style={{ fontSize: "0.82rem", fontWeight: 500 }}>
                                  {col}{" "}
                                  <span style={{ fontSize: "0.7rem", color: confColor }}>
                                    ({conf === "high" ? "Cao" : conf === "low" ? "Thấp" : "TB"})
                                  </span>
                                </div>
                                <input
                                  type="text"
                                  className="text-input"
                                  value={String(val ?? "")}
                                  onChange={(e) => {
                                    const raw = e.target.value;
                                    const origWasNum = typeof extractResult.fields[col] === "number";
                                    const parsedVal =
                                      origWasNum && /^-?\d+$/.test(raw.trim())
                                        ? Number(raw.trim())
                                        : raw;
                                    setExtractEditedFields((prev) => ({
                                      ...prev,
                                      [col]: parsedVal,
                                    }));
                                  }}
                                />
                                <button
                                  type="button"
                                  className="secondary-btn"
                                  style={{ padding: "4px 8px" }}
                                  title="Bỏ cột này khỏi lượt ghi"
                                  onClick={() =>
                                    setExtractEditedFields((prev) => {
                                      const next = { ...prev };
                                      delete next[col];
                                      return next;
                                    })
                                  }
                                >
                                  <Trash2 size={13} />
                                </button>
                              </div>
                            );
                          })}
                        </div>

                        {/* Bổ sung thêm cột thủ công từ sheet nếu muốn */}
                        <div style={{ display: "flex", gap: "8px", marginTop: "12px" }}>
                          <select
                            className="text-input"
                            style={{ flex: 1 }}
                            value={extractAddCol}
                            onChange={(e) => setExtractAddCol(e.target.value)}
                          >
                            <option value="">-- Thêm cột khác trong sheet '{extractResult.target_sheet}' --</option>
                            {extractResult.sheet_columns
                              .filter((c) => c !== "TT" && !(c in extractEditedFields))
                              .map((c) => (
                                <option key={c} value={c}>
                                  {c}
                                </option>
                              ))}
                          </select>
                          <button
                            type="button"
                            className="secondary-btn"
                            disabled={!extractAddCol}
                            onClick={() => {
                              if (!extractAddCol) return;
                              setExtractEditedFields((prev) => ({ ...prev, [extractAddCol]: "" }));
                              setExtractAddCol("");
                            }}
                          >
                            <Plus size={14} /> Thêm cột
                          </button>
                        </div>
                      </div>

                      {/* Cột phải: Chọn chế độ ghi vào Excel & Hoàn tác */}
                      <div className="panel-card" style={{ marginBottom: 0 }}>
                        <h3 style={{ marginTop: 0 }}>
                          Đẩy Vào Excel: <code>{extractTargetFile}</code> ({extractTargetSheet})
                        </h3>
                        <div className="form-group">
                          <label>Chế độ ghi dòng</label>
                          <select
                            className="text-input"
                            value={extractWriteMode}
                            onChange={(e) =>
                              setExtractWriteMode(e.target.value as "append" | "update")
                            }
                          >
                            <option value="append">
                              Thêm 1 dòng mới vào cuối bảng (Tự tăng cột TT)
                            </option>
                            <option value="update">
                              Cập nhật dòng trùng cột đối chiếu (Thêm mới nếu chưa có)
                            </option>
                          </select>
                        </div>

                        {extractWriteMode === "update" && (
                          <div
                            style={{
                              display: "grid",
                              gridTemplateColumns: "1fr 1fr",
                              gap: "10px",
                              marginTop: "12px",
                            }}
                          >
                            <div className="form-group">
                              <label>Cột đối chiếu</label>
                              <select
                                className="text-input"
                                value={extractMatchCol}
                                onChange={(e) => setExtractMatchCol(e.target.value)}
                              >
                                {extractResult.sheet_columns.map((c) => (
                                  <option key={c} value={c}>
                                    {c}
                                  </option>
                                ))}
                              </select>
                            </div>
                            <div className="form-group">
                              <label>Giá trị đối chiếu</label>
                              <input
                                type="text"
                                className="text-input"
                                value={extractMatchVal}
                                onChange={(e) => setExtractMatchVal(e.target.value)}
                                placeholder="VD: MS26-01 hoặc PL26..."
                              />
                            </div>
                          </div>
                        )}

                        <p className="field-hint" style={{ marginTop: "10px" }}>
                          Các cột giá đã được tự động chuyển sang <strong>số nguyên</strong> (tránh
                          lỗi <code>|float</code> khi sinh Word). Hệ thống tự động tạo{" "}
                          <strong>Checkpoint</strong> trước khi lưu Excel.
                        </p>

                        <div style={{ marginTop: "14px" }}>
                          <button
                            type="button"
                            className="primary-btn"
                            style={{ width: "100%", justifyContent: "center" }}
                            onClick={handlePushExtractedToExcel}
                            disabled={extractPushing}
                          >
                            {extractPushing ? "Đang sao lưu & ghi Excel..." : "Xác Nhận Đẩy Vào Excel"}
                          </button>
                        </div>

                        {extractPushResult && (
                          <div
                            className="conn-banner ok"
                            style={{
                              marginTop: "12px",
                              display: "flex",
                              justifyContent: "space-between",
                              alignItems: "center",
                              flexWrap: "wrap",
                              gap: "8px",
                            }}
                          >
                            <span>
                              <strong>
                                ✓{" "}
                                {extractPushResult.action === "updated"
                                  ? "Đã cập nhật"
                                  : "Đã thêm mới"}{" "}
                                dòng {extractPushResult.row_index}
                              </strong>{" "}
                              trong <code>{extractPushResult.file}</code> (
                              {extractPushResult.sheet}) —{" "}
                              {extractPushResult.written_columns.length} cột đã ghi!
                            </span>
                            {extractPushResult.checkpoint_id && (
                              <button
                                type="button"
                                className="secondary-btn"
                                style={{ padding: "4px 10px", fontSize: "0.8rem" }}
                                onClick={() =>
                                  handleUndoCheckpoint(extractPushResult.checkpoint_id!)
                                }
                                disabled={undoingId === extractPushResult.checkpoint_id}
                              >
                                <RotateCcw size={13} /> Hoàn tác ngay
                              </button>
                            )}
                          </div>
                        )}
                      </div>
                    </div>
                  )}
                </>
              )}

              {toolMode === "cleaner" && (
                <>
                  <div className="panel-card" style={{ marginBottom: 0 }}>
                    <div
                      style={{
                        display: "flex",
                        justifyContent: "space-between",
                        alignItems: "center",
                        marginBottom: "12px",
                        flexWrap: "wrap",
                        gap: "8px",
                      }}
                    >
                      <h3 style={{ margin: 0 }}>
                        Làm Sạch & Chuẩn Hóa Excel Offline (Có Sao Lưu Hoàn Tác)
                      </h3>
                      <button
                        type="button"
                        className="secondary-btn"
                        style={{ padding: "4px 10px", fontSize: "0.8rem" }}
                        onClick={loadExcelTargets}
                        title="Tải lại danh sách file Excel trong DATA_FOLDER"
                      >
                        <RotateCw size={13} /> Tải lại danh sách file
                      </button>
                    </div>

                    <div
                      style={{
                        display: "grid",
                        gridTemplateColumns: "repeat(auto-fit, minmax(210px, 1fr))",
                        gap: "12px",
                        alignItems: "end",
                      }}
                    >
                      <div className="form-group">
                        <label>File Excel (DATA_FOLDER)</label>
                        <select
                          className="text-input"
                          value={cleanFile}
                          onChange={(e) => {
                            const f = e.target.value;
                            setCleanFile(f);
                            setCleanPreview(null);
                            setLastCleanResult(null);
                            const found = excelTargets.find((t) => t.file === f);
                            const firstValid =
                              found?.sheets.find(
                                (s) =>
                                  !["config", "options", "workflow"].includes(
                                    s.name.trim().toLowerCase()
                                  )
                              ) || found?.sheets[0];
                            setCleanSheet(firstValid?.name || "");
                            setCleanKeyCol("");
                          }}
                        >
                          {excelTargets.length === 0 && (
                            <option value="">-- Chưa tải danh sách file --</option>
                          )}
                          {excelTargets.map((t) => (
                            <option key={t.file} value={t.file}>
                              {t.file}
                            </option>
                          ))}
                        </select>
                      </div>

                      <div className="form-group">
                        <label>Sheet dữ liệu cần làm sạch</label>
                        <select
                          className="text-input"
                          value={cleanSheet}
                          onChange={(e) => {
                            setCleanSheet(e.target.value);
                            setCleanPreview(null);
                            setLastCleanResult(null);
                            setCleanKeyCol("");
                          }}
                        >
                          {(
                            excelTargets.find((t) => t.file === cleanFile)?.sheets || []
                          )
                            .filter(
                              (s) =>
                                !["config", "options", "workflow"].includes(
                                  s.name.trim().toLowerCase()
                                )
                            )
                            .map((s) => (
                              <option key={s.name} value={s.name}>
                                {s.name} ({s.columns.length} cột)
                              </option>
                            ))}
                        </select>
                      </div>

                      <div className="form-group">
                        <label>Cột khóa kiểm tra trùng lặp</label>
                        <select
                          className="text-input"
                          value={cleanKeyCol}
                          onChange={(e) => setCleanKeyCol(e.target.value)}
                        >
                          <option value="">-- Tự động nhận diện (GoiThau_ID / TBMT...) --</option>
                          {(
                            excelTargets
                              .find((t) => t.file === cleanFile)
                              ?.sheets.find((s) => s.name === cleanSheet)?.columns || []
                          ).map((col) => (
                            <option key={col} value={col}>
                              {col}
                            </option>
                          ))}
                        </select>
                      </div>

                      <div>
                        <button
                          type="button"
                          className="primary-btn"
                          style={{ width: "100%", justifyContent: "center" }}
                          onClick={handleCleanPreview}
                          disabled={cleanScanning || !cleanFile || !cleanSheet}
                        >
                          <Search size={15} />
                          {cleanScanning ? "Đang quét..." : "Quét & Xem Trước Thay Đổi"}
                        </button>
                      </div>
                    </div>

                    <p className="field-hint" style={{ marginTop: "10px" }}>
                      Tự động ép kiểu số thực cho các cột giá dạng chuỗi (VD:{" "}
                      <code>"2.521.105.560"</code> → số thật, trị lỗi <code>|float</code>), xóa khoảng
                      trắng thừa, chuyển mã <code>TCVN3 / VNI → Unicode</code>, chuẩn hóa ngày{" "}
                      <code>dd/MM/yyyy</code>, SĐT/CCCD/MST.{" "}
                      <strong>Các ô mơ hồ (như ngày 03/04/2026, số "1,5") sẽ được bỏ qua và báo riêng</strong>{" "}
                      thay vì tự đoán.
                    </p>

                    {lastCleanResult && (
                      <div
                        className="conn-banner ok"
                        style={{
                          marginTop: "12px",
                          display: "flex",
                          justifyContent: "space-between",
                          alignItems: "center",
                          flexWrap: "wrap",
                          gap: "10px",
                        }}
                      >
                        <span>
                          <strong>
                            ✓ Đã chuẩn hóa {lastCleanResult.applied_count} ô
                            {lastCleanResult.deleted_empty_rows > 0
                              ? ` và xóa ${lastCleanResult.deleted_empty_rows} dòng trống`
                              : ""}
                          </strong>{" "}
                          trong <code>{lastCleanResult.file}</code> ({lastCleanResult.sheet}). Dữ liệu
                          KisorDoc đã được nạp lại!
                        </span>
                        {lastCleanResult.checkpoint_id && (
                          <button
                            type="button"
                            className="secondary-btn"
                            style={{ padding: "4px 10px", fontSize: "0.82rem" }}
                            onClick={() => handleUndoCheckpoint(lastCleanResult.checkpoint_id!)}
                            disabled={undoingId === lastCleanResult.checkpoint_id}
                          >
                            <RotateCcw size={14} />
                            {undoingId === lastCleanResult.checkpoint_id
                              ? "Đang hoàn tác..."
                              : "Hoàn tác ngay (1 click)"}
                          </button>
                        )}
                      </div>
                    )}
                  </div>

                  {cleanPreview && (
                    <div style={{ display: "flex", flexDirection: "column", gap: "16px" }}>
                      {/* Thẻ tóm tắt kết quả quét */}
                      <div className="panel-card" style={{ marginBottom: 0 }}>
                        <div
                          style={{
                            display: "flex",
                            justifyContent: "space-between",
                            alignItems: "center",
                            flexWrap: "wrap",
                            gap: "12px",
                          }}
                        >
                          <div style={{ display: "flex", gap: "16px", flexWrap: "wrap", fontSize: "0.88rem" }}>
                            <span>
                              Dòng dữ liệu: <strong>{cleanPreview.total_data_rows}</strong>
                            </span>
                            <span>
                              Ô đề xuất sửa:{" "}
                              <strong style={{ color: "var(--accent)" }}>
                                {cleanPreview.changes.length}
                              </strong>{" "}
                              (đang chọn {selectedChangeIds.size})
                            </span>
                            <span>
                              Ô mơ hồ bỏ qua:{" "}
                              <strong
                                style={{
                                  color:
                                    cleanPreview.ambiguous_cells.length > 0
                                      ? "#d97706"
                                      : "inherit",
                                }}
                              >
                                {cleanPreview.ambiguous_cells.length}
                              </strong>
                            </span>
                            <span>
                              Nhóm trùng lặp:{" "}
                              <strong
                                style={{
                                  color:
                                    cleanPreview.duplicate_groups.length > 0
                                      ? "#dc2626"
                                      : "inherit",
                                }}
                              >
                                {cleanPreview.duplicate_groups.length}
                              </strong>
                            </span>
                            <span>
                              Dòng trống xen giữa: <strong>{cleanPreview.empty_rows.length}</strong>
                            </span>
                          </div>

                          {(cleanPreview.changes.length > 0 || cleanPreview.empty_rows.length > 0) && (
                            <button
                              type="button"
                              className="primary-btn"
                              onClick={handleCleanApply}
                              disabled={
                                cleanApplying ||
                                (selectedChangeIds.size === 0 &&
                                  (!removeEmptyRows || cleanPreview.empty_rows.length === 0))
                              }
                            >
                              <CheckCircle size={15} />
                              {cleanApplying
                                ? "Đang sao lưu & ghi..."
                                : `Xác Nhận Áp Dụng (${selectedChangeIds.size} ô)`}
                            </button>
                          )}
                        </div>

                        {cleanPreview.empty_rows.length > 0 && (
                          <div style={{ marginTop: "10px" }}>
                            <label
                              style={{
                                display: "inline-flex",
                                alignItems: "center",
                                gap: "8px",
                                fontSize: "0.85rem",
                                cursor: "pointer",
                              }}
                            >
                              <input
                                type="checkbox"
                                checked={removeEmptyRows}
                                onChange={(e) => setRemoveEmptyRows(e.target.checked)}
                              />
                              Xóa luôn {cleanPreview.empty_rows.length} dòng trống hoàn toàn xen giữa (dòng:{" "}
                              {cleanPreview.empty_rows.slice(0, 15).join(", ")}
                              {cleanPreview.empty_rows.length > 15 ? "..." : ""})
                            </label>
                            {removeEmptyRows && (
                              <div
                                className="field-hint"
                                style={{ color: "#d97706", marginTop: "4px" }}
                              >
                                ⚠️ Việc xóa dòng có thể làm lệch vùng ô gộp (
                                {cleanPreview.merged_ranges_count || 0} vùng) hoặc công thức tham chiếu
                                chéo ({cleanPreview.formula_cells_count || 0} ô). Chỉ bật khi chắc chắn
                                (có thể Hoàn tác qua Checkpoint).
                              </div>
                            )}
                          </div>
                        )}

                        {cleanPreview.changes.length === 0 &&
                          cleanPreview.ambiguous_cells.length === 0 &&
                          cleanPreview.duplicate_groups.length === 0 && (
                            <div className="conn-banner ok" style={{ marginTop: "12px" }}>
                              <CheckCircle size={16} />
                              <span>
                                Sheet <strong>{cleanPreview.sheet}</strong> đã sạch chuẩn, không phát
                                hiện ô lỗi định dạng hay dòng trùng lặp!
                              </span>
                            </div>
                          )}
                      </div>

                      {/* Bảng 1: Danh sách thay đổi đề xuất */}
                      {cleanPreview.changes.length > 0 && (
                        <div className="panel-card" style={{ marginBottom: 0 }}>
                          <div
                            style={{
                              display: "flex",
                              justifyContent: "space-between",
                              alignItems: "center",
                              marginBottom: "10px",
                            }}
                          >
                            <h3 style={{ margin: 0 }}>
                              1. Danh Sách Ô Đề Xuất Chuẩn Hóa ({cleanPreview.changes.length})
                            </h3>
                            <div style={{ display: "flex", gap: "8px" }}>
                              <button
                                type="button"
                                className="secondary-btn"
                                style={{ padding: "4px 10px", fontSize: "0.8rem" }}
                                onClick={() =>
                                  setSelectedChangeIds(
                                    new Set(cleanPreview.changes.map((c) => c.change_id))
                                  )
                                }
                              >
                                <CheckSquare size={13} /> Chọn tất cả
                              </button>
                              <button
                                type="button"
                                className="secondary-btn"
                                style={{ padding: "4px 10px", fontSize: "0.8rem" }}
                                onClick={() => setSelectedChangeIds(new Set())}
                              >
                                <Square size={13} /> Bỏ chọn
                              </button>
                            </div>
                          </div>

                          <div
                            style={{
                              maxHeight: "360px",
                              overflowY: "auto",
                              border: "1px solid var(--border-color)",
                              borderRadius: "8px",
                            }}
                          >
                            <table
                              style={{
                                width: "100%",
                                borderCollapse: "collapse",
                                fontSize: "0.83rem",
                              }}
                            >
                              <thead>
                                <tr
                                  style={{
                                    textAlign: "left",
                                    borderBottom: "1px solid var(--border-color)",
                                    background: "var(--bg-muted, rgba(0,0,0,0.03))",
                                  }}
                                >
                                  <th style={{ padding: "8px 10px", width: "36px" }}>Chọn</th>
                                  <th style={{ padding: "8px 10px", width: "68px" }}>Ô</th>
                                  <th style={{ padding: "8px 10px" }}>Cột</th>
                                  <th style={{ padding: "8px 10px" }}>Giá trị cũ</th>
                                  <th style={{ padding: "8px 10px" }}>Giá trị mới</th>
                                  <th style={{ padding: "8px 10px" }}>Thao tác</th>
                                </tr>
                              </thead>
                              <tbody>
                                {cleanPreview.changes.map((ch) => {
                                  const checked = selectedChangeIds.has(ch.change_id);
                                  return (
                                    <tr
                                      key={ch.change_id}
                                      style={{
                                        borderBottom: "1px solid var(--border-color)",
                                        opacity: checked ? 1 : 0.55,
                                      }}
                                    >
                                      <td style={{ padding: "6px 10px" }}>
                                        <input
                                          type="checkbox"
                                          checked={checked}
                                          onChange={() => {
                                            setSelectedChangeIds((prev) => {
                                              const next = new Set(prev);
                                              if (next.has(ch.change_id)) next.delete(ch.change_id);
                                              else next.add(ch.change_id);
                                              return next;
                                            });
                                          }}
                                        />
                                      </td>
                                      <td style={{ padding: "6px 10px", fontFamily: "monospace" }}>
                                        {ch.cell}
                                      </td>
                                      <td style={{ padding: "6px 10px", fontWeight: 500 }}>
                                        {ch.column_name}
                                      </td>
                                      <td style={{ padding: "6px 10px", color: "#b91c1c" }}>
                                        <code>{ch.old_value}</code>{" "}
                                        <span style={{ fontSize: "0.73rem", opacity: 0.7 }}>
                                          ({ch.old_type})
                                        </span>
                                      </td>
                                      <td style={{ padding: "6px 10px", color: "#15803d" }}>
                                        <code>{ch.new_display}</code>{" "}
                                        <span style={{ fontSize: "0.73rem", opacity: 0.7 }}>
                                          ({ch.new_type})
                                        </span>
                                      </td>
                                      <td style={{ padding: "6px 10px" }}>{ch.reason}</td>
                                    </tr>
                                  );
                                })}
                              </tbody>
                            </table>
                          </div>
                        </div>
                      )}

                      {/* Bảng 2: Danh sách ô mơ hồ bị bỏ qua */}
                      {cleanPreview.ambiguous_cells.length > 0 && (
                        <div className="panel-card" style={{ marginBottom: 0 }}>
                          <h3
                            style={{
                              margin: "0 0 8px 0",
                              display: "flex",
                              alignItems: "center",
                              gap: "8px",
                            }}
                          >
                            <ShieldAlert size={17} style={{ color: "#d97706" }} />
                            Ô Mơ Hồ Đã Bỏ Qua — Không Tự Đoán ({cleanPreview.ambiguous_cells.length})
                          </h3>
                          <p className="field-hint" style={{ marginBottom: "10px" }}>
                            Các ô dưới đây có định dạng không rõ ràng (VD: ngày cả 2 số ≤ 12, số có 1
                            dấu phẩy/chấm). Bộ làm sạch <strong>giữ nguyên</strong> để bạn tự kiểm tra
                            trong Excel.
                          </p>
                          <div
                            style={{
                              maxHeight: "260px",
                              overflowY: "auto",
                              border: "1px solid var(--border-color)",
                              borderRadius: "8px",
                            }}
                          >
                            <table
                              style={{
                                width: "100%",
                                borderCollapse: "collapse",
                                fontSize: "0.83rem",
                              }}
                            >
                              <thead>
                                <tr
                                  style={{
                                    textAlign: "left",
                                    borderBottom: "1px solid var(--border-color)",
                                  }}
                                >
                                  <th style={{ padding: "8px 10px", width: "70px" }}>Ô</th>
                                  <th style={{ padding: "8px 10px" }}>Cột</th>
                                  <th style={{ padding: "8px 10px" }}>Giá trị hiện tại</th>
                                  <th style={{ padding: "8px 10px" }}>Lý do bỏ qua</th>
                                </tr>
                              </thead>
                              <tbody>
                                {cleanPreview.ambiguous_cells.map((amb, idx) => (
                                  <tr
                                    key={`${amb.cell}_${idx}`}
                                    style={{ borderBottom: "1px solid var(--border-color)" }}
                                  >
                                    <td style={{ padding: "6px 10px", fontFamily: "monospace" }}>
                                      {amb.cell}
                                    </td>
                                    <td style={{ padding: "6px 10px", fontWeight: 500 }}>
                                      {amb.column_name}
                                    </td>
                                    <td style={{ padding: "6px 10px" }}>
                                      <code>{amb.value}</code>
                                    </td>
                                    <td style={{ padding: "6px 10px" }}>{amb.reason}</td>
                                  </tr>
                                ))}
                              </tbody>
                            </table>
                          </div>
                        </div>
                      )}

                      {/* Bảng 3: Cảnh báo dòng trùng lặp */}
                      {cleanPreview.duplicate_groups.length > 0 && (
                        <div className="panel-card" style={{ marginBottom: 0 }}>
                          <h3 style={{ margin: "0 0 8px 0", color: "#dc2626" }}>
                            Phát Hiện Trùng Khóa ({cleanPreview.key_column_used}) —{" "}
                            {cleanPreview.duplicate_groups.length} nhóm
                          </h3>
                          <ul style={{ margin: 0, paddingLeft: "20px", fontSize: "0.85rem" }}>
                            {cleanPreview.duplicate_groups.map((dg) => (
                              <li key={dg.key_value} style={{ marginBottom: "4px" }}>
                                Giá trị <code>{dg.key_value}</code> lặp lại tại các dòng:{" "}
                                <strong>{dg.rows.join(", ")}</strong>
                              </li>
                            ))}
                          </ul>
                        </div>
                      )}
                    </div>
                  )}
                </>
              )}

              {toolMode === "msc" && (
                <>
              <div className="panel-card" style={{ marginBottom: 0 }}>
                <h3 style={{ marginBottom: "10px" }}>1. Tra Cứu Từ Cổng Mua Sắm Công (Công Khai)</h3>
                <div style={{ display: "flex", gap: "10px", flexWrap: "wrap" }}>
                  <input
                    type="text"
                    className="text-input"
                    style={{ flex: 1, minWidth: "260px" }}
                    placeholder="Nhập số KHLCNT (VD: PL2600442119) hoặc số TBMT (VD: IB2600123456)..."
                    value={mscCode}
                    onChange={(e) => setMscCode(e.target.value)}
                    onKeyDown={(e) => {
                      if (e.key === "Enter") handleMscLookup();
                    }}
                  />
                  <button
                    className="primary-btn"
                    onClick={handleMscLookup}
                    disabled={mscLoading}
                  >
                    <Search size={15} />
                    {mscLoading ? "Đang tra cứu..." : "Tra cứu Mua sắm công"}
                  </button>
                </div>
                <p className="field-hint" style={{ marginTop: "8px" }}>
                  Truy vấn trực tiếp dữ liệu công khai từ <code>muasamcong.mof.gov.vn</code>, không cần đăng nhập.
                </p>
              </div>

              {mscResult && (
                <div className="generate-grid">
                  {/* Cột trái: Xem trước & chỉnh sửa trường dữ liệu */}
                  <div className="panel-card">
                    <h3 style={{ marginBottom: "8px" }}>
                      2. Dữ Liệu Lấy Được ({mscResult.kind}: {mscResult.code})
                    </h3>
                    <p className="field-hint" style={{ marginBottom: "12px" }}>
                      <b>{mscResult.title}</b>
                      {mscResult.investor ? ` • Chủ đầu tư: ${mscResult.investor}` : ""}
                      {mscResult.public_date ? ` • Đăng tải: ${mscResult.public_date}` : ""}
                    </p>

                    {mscResult.items.length > 1 && (
                      <div className="form-group" style={{ marginBottom: "12px" }}>
                        <label>Chọn gói thầu trong KHLCNT ({mscResult.items.length} gói)</label>
                        <select
                          className="text-input"
                          value={mscItemIdx}
                          onChange={(e) => handleSelectMscItem(Number(e.target.value))}
                        >
                          {mscResult.items.map((it, idx) => (
                            <option key={idx} value={idx}>
                              {it.label}
                            </option>
                          ))}
                        </select>
                      </div>
                    )}

                    <div className="file-results-wrap" style={{ maxHeight: "360px" }}>
                      <table className="file-results-table">
                        <thead>
                          <tr>
                            <th style={{ width: "38%" }}>Cột Excel</th>
                            <th>Giá trị sẽ ghi</th>
                          </tr>
                        </thead>
                        <tbody>
                          {Object.entries(mscEditedFields).map(([k, v]) => (
                            <tr key={k}>
                              <td style={{ fontWeight: 600 }}>{k}</td>
                              <td>
                                <input
                                  type="text"
                                  className="text-input"
                                  style={{ padding: "5px 8px", fontSize: "13px" }}
                                  value={String(v ?? "")}
                                  onChange={(e) =>
                                    setMscEditedFields((prev) => ({
                                      ...prev,
                                      [k]: e.target.value,
                                    }))
                                  }
                                />
                              </td>
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    </div>
                  </div>

                  {/* Cột phải: Chọn file Excel & Đẩy dòng */}
                  <div className="panel-card">
                    <div
                      style={{
                        display: "flex",
                        justifyContent: "space-between",
                        alignItems: "center",
                        marginBottom: "12px",
                      }}
                    >
                      <h3 style={{ margin: 0 }}>3. Đẩy Vào File Excel</h3>
                      <button
                        className="secondary-btn sm-btn"
                        onClick={loadExcelTargets}
                      >
                        <RotateCw size={13} /> Quét lại Excel
                      </button>
                    </div>

                    <div className="form-group">
                      <label>File Excel đích (trong DATA_FOLDER)</label>
                      <select
                        className="text-input"
                        value={targetFile}
                        onChange={(e) => {
                          const f = e.target.value;
                          setTargetFile(f);
                          const found = excelTargets.find((t) => t.file === f);
                          const s =
                            found?.sheets.find((x) => x.name === "GoiThau") ||
                            found?.sheets[0];
                          setTargetSheet(s ? s.name : "");
                        }}
                      >
                        {excelTargets.length === 0 && (
                          <option value="">-- Không có file Excel --</option>
                        )}
                        {excelTargets.map((t) => (
                          <option key={t.file} value={t.file}>
                            {t.file}
                          </option>
                        ))}
                      </select>
                    </div>

                    <div className="form-group" style={{ marginTop: "12px" }}>
                      <label>Sheet đích</label>
                      <select
                        className="text-input"
                        value={targetSheet}
                        onChange={(e) => setTargetSheet(e.target.value)}
                      >
                        {(excelTargets.find((t) => t.file === targetFile)?.sheets || []).map(
                          (s) => (
                            <option key={s.name} value={s.name}>
                              {s.name} ({s.columns.length} cột)
                            </option>
                          )
                        )}
                      </select>
                    </div>

                    <div className="form-group" style={{ marginTop: "12px" }}>
                      <label>Chế độ ghi</label>
                      <select
                        className="text-input"
                        value={writeMode}
                        onChange={(e) =>
                          setWriteMode(e.target.value as "append" | "update")
                        }
                      >
                        <option value="append">Thêm 1 dòng mới vào cuối bảng</option>
                        <option value="update">Cập nhật dòng khớp theo cột (nếu có)</option>
                      </select>
                    </div>

                    {writeMode === "update" && (
                      <div
                        style={{
                          display: "grid",
                          gridTemplateColumns: "1fr 1fr",
                          gap: "10px",
                          marginTop: "12px",
                        }}
                      >
                        <div className="form-group">
                          <label>Cột đối chiếu</label>
                          <select
                            className="text-input"
                            value={matchColumn}
                            onChange={(e) => setMatchColumn(e.target.value)}
                          >
                            {(
                              excelTargets
                                .find((t) => t.file === targetFile)
                                ?.sheets.find((s) => s.name === targetSheet)?.columns || []
                            ).map((col) => (
                              <option key={col} value={col}>
                                {col}
                              </option>
                            ))}
                          </select>
                        </div>
                        <div className="form-group">
                          <label>Giá trị đối chiếu</label>
                          <input
                            type="text"
                            className="text-input"
                            value={matchValue}
                            onChange={(e) => setMatchValue(e.target.value)}
                            placeholder="VD: PL2600442119"
                          />
                        </div>
                      </div>
                    )}

                    <div style={{ marginTop: "16px" }}>
                      <button
                        className="primary-btn"
                        style={{ width: "100%", justifyContent: "center" }}
                        onClick={handlePushToExcel}
                        disabled={pushingExcel || !targetFile || !targetSheet}
                      >
                        {pushingExcel ? "Đang ghi vào Excel..." : "Đẩy Vào 1 Dòng Excel"}
                      </button>
                    </div>

                    {lastPushResult && (
                      <div
                        className="conn-banner ok"
                        style={{
                          display: "flex",
                          justifyContent: "space-between",
                          alignItems: "center",
                          flexWrap: "wrap",
                          gap: "8px",
                        }}
                      >
                        <span>
                          <strong>
                            ✓ {lastPushResult.action === "updated" ? "Đã cập nhật" : "Đã thêm mới"} dòng{" "}
                            {lastPushResult.row_index}
                          </strong>{" "}
                          trong <code>{lastPushResult.file}</code> ({lastPushResult.sheet}) —{" "}
                          {lastPushResult.written_columns.length} cột đã ghi. Dữ liệu đã được nạp lại!
                        </span>
                        {lastPushResult.checkpoint_id && (
                          <button
                            type="button"
                            className="secondary-btn"
                            style={{ padding: "4px 10px", fontSize: "0.8rem" }}
                            onClick={() => handleUndoCheckpoint(lastPushResult.checkpoint_id!)}
                            disabled={undoingId === lastPushResult.checkpoint_id}
                          >
                            <RotateCcw size={13} /> Hoàn tác
                          </button>
                        )}
                      </div>
                    )}
                  </div>
                </div>
              )}
                </>
              )}
            </div>
          )}

          {activeTab === "settings" && (
            <div className="settings-grid">
              <div className="settings-col">
                {/* Card 1: Desktop settings.json */}
                <div className="panel-card" style={{ marginBottom: 0 }}>
                  <div
                    style={{
                      display: "flex",
                      justifyContent: "space-between",
                      alignItems: "center",
                      marginBottom: "14px",
                    }}
                  >
                    <h3 style={{ margin: 0 }}>1. Kết Nối & Lưu ZIP (settings.json)</h3>
                    {hasUnsavedDesktopChanges && (
                      <span className="badge-unsaved">Chưa lưu</span>
                    )}
                  </div>

                  <div className="form-group">
                    <label>KisorDoc FastAPI URL</label>
                    <div style={{ display: "flex", gap: "8px", flexWrap: "wrap" }}>
                      <input
                        type="text"
                        className={`text-input ${apiUrlError ? "input-error" : ""}`}
                        style={{ flex: 1, minWidth: "240px" }}
                        value={config.kisor_api_url}
                        onChange={(e) => {
                          setUrlTestResult(null);
                          setConfig((prev) => ({ ...prev, kisor_api_url: e.target.value }));
                        }}
                        onBlur={() => {
                          const norm = normalizeApiUrl(config.kisor_api_url);
                          if (norm && norm !== config.kisor_api_url) {
                            setConfig((prev) => ({ ...prev, kisor_api_url: norm }));
                          }
                        }}
                        placeholder={DEFAULT_API_URL}
                      />
                      <button
                        type="button"
                        className="secondary-btn"
                        onClick={() => {
                          setUrlTestResult(null);
                          setConfig((prev) => ({ ...prev, kisor_api_url: DEFAULT_API_URL }));
                        }}
                      >
                        Dùng mặc định
                      </button>
                      <button
                        type="button"
                        className="secondary-btn"
                        onClick={handleTestConnectionInSettings}
                        disabled={testingUrl || Boolean(apiUrlError)}
                      >
                        <Wifi size={15} />
                        {testingUrl ? "Đang kiểm tra..." : "Kiểm tra kết nối"}
                      </button>
                    </div>
                    {apiUrlError && <span className="field-error">{apiUrlError}</span>}
                    {urlTestResult && (
                      <div className={`conn-banner ${urlTestResult.ok ? "ok" : "err"}`}>
                        {urlTestResult.ok ? <CheckCircle size={16} /> : <XCircle size={16} />}
                        <span>{urlTestResult.message}</span>
                      </div>
                    )}
                  </div>

                  <div className="form-group" style={{ marginTop: "14px" }}>
                    <label>Thư mục lưu file ZIP tải về</label>
                    <div style={{ display: "flex", gap: "8px" }}>
                      <input
                        type="text"
                        className="text-input"
                        value={config.output_dir}
                        onChange={(e) =>
                          setConfig((prev) => ({ ...prev, output_dir: e.target.value }))
                        }
                      />
                      <button
                        type="button"
                        className="secondary-btn"
                        onClick={() => handlePickDirectory("zip")}
                      >
                        <FolderOpen size={15} /> Chọn
                      </button>
                    </div>
                    <span className="field-hint">
                      Chỉ dùng để lưu file <code>.zip</code> khi bấm "Tải ZIP Output" (không phải thư mục{" "}
                      <code>3. Files</code> nơi KisorDoc sinh file Word). Nếu để trống sẽ tự lưu vào{" "}
                      <code>Documents\KisorDoc_Outputs</code>.
                    </span>
                  </div>

                  <div style={{ marginTop: "16px" }}>
                    <button
                      className="primary-btn"
                      onClick={handleSaveDesktopSettings}
                      disabled={!hasUnsavedDesktopChanges || Boolean(apiUrlError) || savingDesktop}
                    >
                      {savingDesktop ? "Đang lưu..." : "Lưu Cấu Hình Desktop"}
                    </button>
                  </div>
                </div>

                {/* Card 2: Backend .env */}
                <div className="panel-card" style={{ marginBottom: 0 }}>
                  <div
                    style={{
                      display: "flex",
                      justifyContent: "space-between",
                      alignItems: "center",
                      marginBottom: "14px",
                    }}
                  >
                    <h3 style={{ margin: 0 }}>2. Cấu Hình Thư Mục Dự Án (.env Backend)</h3>
                    {hasUnsavedProjectChanges && (
                      <span className="badge-unsaved">Chưa lưu</span>
                    )}
                  </div>

                  <div className="form-group">
                    <label>Thư mục gốc dự án (PROJECT_PATH)</label>
                    <div style={{ display: "flex", gap: "8px" }}>
                      <input
                        type="text"
                        className="text-input"
                        value={projectConfig.project_path}
                        onChange={(e) =>
                          setProjectConfig((prev) => ({ ...prev, project_path: e.target.value }))
                        }
                        placeholder="VD: D:\Antigravity\1. Tu dong xu ly tai lieu"
                      />
                      <button
                        type="button"
                        className="secondary-btn"
                        onClick={() => handlePickDirectory("project")}
                      >
                        <FolderOpen size={15} /> Chọn
                      </button>
                    </div>
                  </div>

                  <div
                    style={{
                      display: "grid",
                      gridTemplateColumns: "repeat(auto-fit, minmax(180px, 1fr))",
                      gap: "12px",
                      marginTop: "14px",
                    }}
                  >
                    <div className="form-group">
                      <label>Thư mục Data (DATA_FOLDER)</label>
                      <input
                        type="text"
                        className="text-input"
                        value={projectConfig.data_folder}
                        onChange={(e) =>
                          setProjectConfig((prev) => ({ ...prev, data_folder: e.target.value }))
                        }
                      />
                    </div>
                    <div className="form-group">
                      <label>Thư mục Templates (TEMPLATE_FOLDER)</label>
                      <input
                        type="text"
                        className="text-input"
                        value={projectConfig.template_folder}
                        onChange={(e) =>
                          setProjectConfig((prev) => ({
                            ...prev,
                            template_folder: e.target.value,
                          }))
                        }
                      />
                    </div>
                    <div className="form-group">
                      <label>Thư mục Output (FILE_FOLDER)</label>
                      <input
                        type="text"
                        className="text-input"
                        value={projectConfig.file_folder}
                        onChange={(e) =>
                          setProjectConfig((prev) => ({ ...prev, file_folder: e.target.value }))
                        }
                      />
                    </div>
                  </div>

                  <p className="field-hint" style={{ marginTop: "10px" }}>
                    Lưu trực tiếp vào file <code>.env</code> trên máy chủ localhost và tự động tải lại danh sách
                    Quy trình / Gói dữ liệu / Template.
                  </p>

                  <div style={{ marginTop: "16px" }}>
                    <button
                      className="primary-btn"
                      onClick={handleSaveProjectSettings}
                      disabled={!hasUnsavedProjectChanges || !apiStatus?.ok || savingProject}
                    >
                      {savingProject ? "Đang lưu..." : "Lưu Cấu Hình Dự Án (.env)"}
                    </button>
                  </div>
                </div>
              </div>

              {/* Cột phải: Giao diện (Theme) */}
              <div className="settings-col">
                <div className="panel-card" style={{ marginBottom: 0 }}>
                  <div
                    style={{
                      display: "flex",
                      justifyContent: "space-between",
                      alignItems: "center",
                      marginBottom: "14px",
                    }}
                  >
                    <h3 style={{ margin: 0 }}>Giao Diện (Theme)</h3>
                    {(config.theme || "notion") !== (savedConfig.theme || "notion") && (
                      <span className="badge-unsaved">Chưa lưu</span>
                    )}
                  </div>

                  <div className="form-group">
                    <label>Chọn phong cách hiển thị</label>
                    <select
                      className="text-input"
                      value={config.theme || "notion"}
                      onChange={(e) =>
                        setConfig((prev) => ({ ...prev, theme: e.target.value }))
                      }
                    >
                      <option value="notion">Notion — Sáng ấm (Mặc định)</option>
                      <option value="linear">Linear — Tối tối giản</option>
                      <option value="classic">Classic — Sidebar tối, nền sáng</option>
                    </select>
                    <span className="field-hint">
                      Xem trước ngay lập tức; bấm lưu để ghi nhớ vào <code>settings.json</code>.
                    </span>
                  </div>

                  <div style={{ marginTop: "16px" }}>
                    <button
                      className="primary-btn"
                      onClick={handleSaveDesktopSettings}
                      disabled={!hasUnsavedDesktopChanges || Boolean(apiUrlError) || savingDesktop}
                    >
                      {savingDesktop ? "Đang lưu..." : "Lưu Giao Diện"}
                    </button>
                  </div>
                </div>

                {/* Card: Trợ Lý AI (BYOK — Windows DPAPI) */}
                <div className="panel-card" style={{ marginBottom: 0 }}>
                  <div
                    style={{
                      display: "flex",
                      justifyContent: "space-between",
                      alignItems: "center",
                      marginBottom: "12px",
                      flexWrap: "wrap",
                      gap: "8px",
                    }}
                  >
                    <h3 style={{ margin: 0, display: "flex", alignItems: "center", gap: "8px" }}>
                      <KeyRound size={17} /> Trợ Lý AI (BYOK)
                    </h3>
                    <div style={{ display: "flex", gap: "6px", alignItems: "center" }}>
                      <span
                        style={{
                          fontSize: "0.75rem",
                          padding: "2px 8px",
                          borderRadius: "999px",
                          fontWeight: 600,
                          background:
                            aiConfig.ai_provider === "ollama"
                              ? "rgba(22, 163, 74, 0.14)"
                              : "rgba(217, 119, 6, 0.14)",
                          color: aiConfig.ai_provider === "ollama" ? "#15803d" : "#b45309",
                        }}
                      >
                        {aiConfig.ai_provider === "ollama" ? "Offline / Nội bộ" : "Cloud API"}
                      </span>
                      {hasUnsavedAiChanges && <span className="badge-unsaved">Chưa lưu</span>}
                    </div>
                  </div>

                  <div className="form-group">
                    <label>Nhà cung cấp AI (Provider)</label>
                    <select
                      className="text-input"
                      value={aiConfig.ai_provider}
                      onChange={(e) => {
                        const nextProv = e.target.value;
                        const preset = AI_PROVIDER_PRESETS[nextProv];
                        setAiTestBanner(null);
                        setFetchedAiModels([]);
                        setAiConfig((prev) => ({
                          ...prev,
                          ai_provider: nextProv,
                          ai_base_url: "",
                          ai_model: preset?.defaultModel || "",
                          has_api_key: prev.saved_providers.includes(nextProv),
                        }));
                      }}
                    >
                      {Object.entries(AI_PROVIDER_PRESETS).map(([key, info]) => (
                        <option key={key} value={key}>
                          {info.label}
                        </option>
                      ))}
                    </select>
                  </div>

                  <div
                    style={{
                      display: "grid",
                      gridTemplateColumns: "repeat(auto-fit, minmax(180px, 1fr))",
                      gap: "12px",
                      marginTop: "12px",
                    }}
                  >
                    <div className="form-group">
                      <div
                        style={{
                          display: "flex",
                          justifyContent: "space-between",
                          alignItems: "center",
                          marginBottom: "4px",
                        }}
                      >
                        <label style={{ marginBottom: 0 }}>Chọn nhanh Model</label>
                        <button
                          type="button"
                          className="secondary-btn"
                          style={{ padding: "2px 8px", fontSize: "0.74rem" }}
                          onClick={handleFetchAiModels}
                          disabled={loadingAiModels || !apiStatus?.ok}
                          title="Truy vấn trực tiếp danh sách model khả dụng từ API Key hiện tại"
                        >
                          <RotateCw size={12} />
                          {loadingAiModels ? "Đang tải..." : "Tải DS từ API"}
                        </button>
                      </div>
                      <select
                        className="text-input"
                        value={
                          fetchedAiModels.length > 0
                            ? fetchedAiModels.includes(aiConfig.ai_model)
                              ? aiConfig.ai_model
                              : "__custom__"
                            : (
                                AI_PROVIDER_PRESETS[aiConfig.ai_provider]?.suggestedModels || []
                              ).some((m) => m.id === aiConfig.ai_model)
                            ? aiConfig.ai_model
                            : "__custom__"
                        }
                        onChange={(e) => {
                          if (e.target.value !== "__custom__") {
                            setAiTestBanner(null);
                            setAiConfig((prev) => ({ ...prev, ai_model: e.target.value }));
                          }
                        }}
                      >
                        {fetchedAiModels.length > 0
                          ? fetchedAiModels.map((m) => (
                              <option key={m} value={m}>
                                {m}
                              </option>
                            ))
                          : (
                              AI_PROVIDER_PRESETS[aiConfig.ai_provider]?.suggestedModels || []
                            ).map((m) => (
                              <option key={m.id} value={m.id}>
                                {m.label}
                              </option>
                            ))}
                        <option value="__custom__">-- Nhập mã model tùy chỉnh bên dưới --</option>
                      </select>
                      <input
                        type="text"
                        className="text-input"
                        style={{ marginTop: "6px" }}
                        value={aiConfig.ai_model}
                        onChange={(e) => {
                          setAiTestBanner(null);
                          setAiConfig((prev) => ({ ...prev, ai_model: e.target.value }));
                        }}
                        placeholder={
                          AI_PROVIDER_PRESETS[aiConfig.ai_provider]?.defaultModel || ""
                        }
                      />
                    </div>

                    <div className="form-group">
                      <label>Base URL (Để trống = Mặc định)</label>
                      <input
                        type="text"
                        className="text-input"
                        value={aiConfig.ai_base_url}
                        onChange={(e) => {
                          setAiTestBanner(null);
                          setAiConfig((prev) => ({ ...prev, ai_base_url: e.target.value }));
                        }}
                        placeholder={
                          AI_PROVIDER_PRESETS[aiConfig.ai_provider]?.baseUrlPlaceholder || ""
                        }
                      />
                    </div>
                  </div>

                  <div className="form-group" style={{ marginTop: "12px" }}>
                    <div
                      style={{
                        display: "flex",
                        justifyContent: "space-between",
                        alignItems: "center",
                        marginBottom: "4px",
                      }}
                    >
                      <label style={{ marginBottom: 0 }}>
                        API Key{" "}
                        {!AI_PROVIDER_PRESETS[aiConfig.ai_provider]?.requiresKey &&
                          "(Không bắt buộc với Ollama)"}
                      </label>
                      <span
                        style={{
                          fontSize: "0.75rem",
                          fontWeight: 600,
                          color: aiConfig.saved_providers.includes(aiConfig.ai_provider)
                            ? "#15803d"
                            : "var(--text-muted, #6b7280)",
                        }}
                      >
                        {aiConfig.saved_providers.includes(aiConfig.ai_provider)
                          ? "✓ Đã lưu mã hóa (DPAPI)"
                          : AI_PROVIDER_PRESETS[aiConfig.ai_provider]?.requiresKey
                          ? "Chưa lưu Key"
                          : "Local"}
                      </span>
                    </div>

                    <div style={{ display: "flex", gap: "8px" }}>
                      <input
                        type="password"
                        autoComplete="off"
                        className="text-input"
                        style={{ flex: 1 }}
                        value={draftAiKey}
                        onChange={(e) => {
                          setAiTestBanner(null);
                          setDraftAiKey(e.target.value);
                        }}
                        placeholder={
                          aiConfig.saved_providers.includes(aiConfig.ai_provider)
                            ? "Đã lưu Key trong DPAPI Vault — nhập mới nếu muốn thay đổi..."
                            : AI_PROVIDER_PRESETS[aiConfig.ai_provider]?.requiresKey
                            ? "Nhập API Key của bạn (sẽ mã hóa bằng Windows DPAPI)..."
                            : "Để trống nếu Ollama chạy nội bộ không đặt mật khẩu"
                        }
                      />
                      {aiConfig.saved_providers.includes(aiConfig.ai_provider) && (
                        <button
                          type="button"
                          className="secondary-btn"
                          style={{ color: "#dc2626" }}
                          onClick={handleClearAiKey}
                          title="Xóa API Key của nhà cung cấp này khỏi ai_vault.dat"
                        >
                          <Trash2 size={14} /> Xóa Key
                        </button>
                      )}
                    </div>

                    <span className="field-hint">
                      🔒 <strong>Ghi chú DPAPI:</strong> Key được mã hóa bằng{" "}
                      <code>Windows DPAPI</code> gắn với tài khoản Windows hiện tại (lưu tại{" "}
                      <code>ai_vault.dat</code>, không lưu chữ thường). Đổi máy hoặc đổi tài khoản
                      Windows sẽ cần nhập lại key.
                    </span>
                  </div>

                  {aiConfig.ai_provider !== "ollama" && (
                    <div
                      className="field-hint"
                      style={{
                        marginTop: "10px",
                        padding: "8px 10px",
                        borderRadius: "8px",
                        border: "1px solid rgba(217, 119, 6, 0.35)",
                        background: "rgba(217, 119, 6, 0.07)",
                      }}
                    >
                      ⚠️ <strong>Lưu ý dữ liệu nhạy cảm:</strong> Khi dùng tính năng đọc file/rà soát
                      bằng Cloud AI, nội dung gửi đi sẽ truyền trực tiếp tới máy chủ của nhà cung cấp
                      theo key của bạn. Với hồ sơ mật không được rời khỏi máy, hãy chọn{" "}
                      <strong>Ollama (Chạy cục bộ)</strong>.
                    </div>
                  )}

                  <div
                    style={{
                      display: "grid",
                      gridTemplateColumns: "repeat(auto-fit, minmax(150px, 1fr))",
                      gap: "12px",
                      marginTop: "12px",
                    }}
                  >
                    <div className="form-group">
                      <label>Giới hạn file tối đa (MB)</label>
                      <input
                        type="number"
                        min={1}
                        max={100}
                        className="text-input"
                        value={aiConfig.ai_max_file_mb}
                        onChange={(e) =>
                          setAiConfig((prev) => ({
                            ...prev,
                            ai_max_file_mb: Math.max(1, Number(e.target.value) || 15),
                          }))
                        }
                      />
                    </div>
                    <div className="form-group">
                      <label>Giới hạn trang PDF tối đa</label>
                      <input
                        type="number"
                        min={1}
                        max={200}
                        className="text-input"
                        value={aiConfig.ai_max_pdf_pages}
                        onChange={(e) =>
                          setAiConfig((prev) => ({
                            ...prev,
                            ai_max_pdf_pages: Math.max(1, Number(e.target.value) || 20),
                          }))
                        }
                      />
                    </div>
                  </div>

                  <label
                    style={{
                      display: "flex",
                      alignItems: "center",
                      gap: "8px",
                      marginTop: "10px",
                      fontSize: "0.84rem",
                      cursor: "pointer",
                    }}
                  >
                    <input
                      type="checkbox"
                      checked={aiConfig.ai_confirm_before_write}
                      onChange={(e) =>
                        setAiConfig((prev) => ({
                          ...prev,
                          ai_confirm_before_write: e.target.checked,
                        }))
                      }
                    />
                    Luôn hỏi xác nhận trước khi AI sửa file Excel / Word (Khuyên bật)
                  </label>

                  <div style={{ display: "flex", gap: "8px", flexWrap: "wrap", marginTop: "14px" }}>
                    <button
                      type="button"
                      className="primary-btn"
                      onClick={handleSaveAiConfig}
                      disabled={!hasUnsavedAiChanges || savingAiConfig}
                    >
                      {savingAiConfig ? "Đang lưu..." : "Lưu Cấu Hình AI"}
                    </button>
                    <button
                      type="button"
                      className="secondary-btn"
                      onClick={handleTestAiConnection}
                      disabled={testingAi || !apiStatus?.ok}
                    >
                      <Wifi size={15} />
                      {testingAi ? "Đang kiểm tra..." : "Kiểm tra kết nối AI"}
                    </button>
                  </div>

                  {aiTestBanner && (
                    <div
                      className={`conn-banner ${aiTestBanner.ok ? "ok" : "err"}`}
                      style={{ marginTop: "12px", display: "block" }}
                    >
                      <div style={{ display: "flex", alignItems: "center", gap: "6px" }}>
                        {aiTestBanner.ok ? <CheckCircle size={16} /> : <XCircle size={16} />}
                        <span>{aiTestBanner.message}</span>
                      </div>
                      {aiTestBanner.detail && (
                        <div style={{ marginTop: "6px", fontSize: "0.78rem", opacity: 0.88 }}>
                          Tokens: <strong>{aiTestBanner.detail.prompt_tokens}</strong> in +{" "}
                          <strong>{aiTestBanner.detail.completion_tokens}</strong> out ={" "}
                          <strong>{aiTestBanner.detail.total_tokens}</strong> tổng • Chi phí ước
                          tính:{" "}
                          <strong>
                            {!aiTestBanner.detail.is_cloud
                              ? "$0 (Chạy cục bộ)"
                              : aiTestBanner.detail.cost_known
                              ? `$${aiTestBanner.detail.estimated_cost_usd.toFixed(6)}`
                              : "Chưa có bảng giá tham khảo"}
                          </strong>
                        </div>
                      )}
                    </div>
                  )}
                </div>

                {/* Card: Quản lý Bản Sao Lưu & Hoàn Tác (Checkpoint) */}
                <div className="panel-card" style={{ marginBottom: 0 }}>
                  <div
                    style={{
                      display: "flex",
                      justifyContent: "space-between",
                      alignItems: "center",
                      marginBottom: "10px",
                      flexWrap: "wrap",
                      gap: "8px",
                    }}
                  >
                    <h3 style={{ margin: 0 }}>Bản Sao Lưu & Hoàn Tác (Checkpoint)</h3>
                    <div style={{ display: "flex", gap: "6px" }}>
                      <button
                        type="button"
                        className="secondary-btn"
                        style={{ padding: "4px 8px", fontSize: "0.78rem" }}
                        onClick={loadCheckpoints}
                        disabled={loadingCheckpoints}
                      >
                        <RotateCw size={13} /> Làm mới
                      </button>
                      {checkpoints?.backup_dir && (
                        <button
                          type="button"
                          className="secondary-btn"
                          style={{ padding: "4px 8px", fontSize: "0.78rem" }}
                          onClick={() => api.openFolder(checkpoints.backup_dir)}
                          title={checkpoints.backup_dir}
                        >
                          <FolderOpen size={13} /> Mở thư mục
                        </button>
                      )}
                      {(checkpoints?.count || 0) > 0 && (
                        <button
                          type="button"
                          className="secondary-btn"
                          style={{ padding: "4px 8px", fontSize: "0.78rem", color: "#dc2626" }}
                          onClick={handleClearAllCheckpoints}
                        >
                          <Trash2 size={13} /> Xóa tất cả
                        </button>
                      )}
                    </div>
                  </div>

                  <p className="field-hint" style={{ marginBottom: "10px" }}>
                    Tự động lưu trước mỗi thao tác ghi Excel/Word (giữ tối đa 10 bản hoặc 100 MB). Đang có{" "}
                    <strong>{checkpoints?.count || 0}</strong> bản sao lưu (
                    <strong>{formatBytes(checkpoints?.total_size_bytes || 0)}</strong>). Bạn có thể xóa tay bất
                    cứ lúc nào nếu hồ sơ chứa dữ liệu nhạy cảm.
                  </p>

                  {checkpoints && checkpoints.items.length > 0 ? (
                    <div
                      style={{
                        display: "flex",
                        flexDirection: "column",
                        gap: "8px",
                        maxHeight: "300px",
                        overflowY: "auto",
                      }}
                    >
                      {checkpoints.items.map((cp) => (
                        <div
                          key={cp.checkpoint_id}
                          style={{
                            border: "1px solid var(--border-color)",
                            borderRadius: "8px",
                            padding: "8px 10px",
                            display: "flex",
                            justifyContent: "space-between",
                            alignItems: "center",
                            gap: "8px",
                          }}
                        >
                          <div style={{ minWidth: 0, flex: 1 }}>
                            <div
                              style={{
                                fontWeight: 600,
                                fontSize: "0.83rem",
                                whiteSpace: "nowrap",
                                overflow: "hidden",
                                textOverflow: "ellipsis",
                              }}
                              title={cp.label}
                            >
                              {cp.label}
                            </div>
                            <div style={{ fontSize: "0.75rem", opacity: 0.75 }}>
                              {cp.timestamp.replace("T", " ").slice(0, 19)} •{" "}
                              {formatBytes(cp.size_bytes)} • {cp.files.join(", ")}
                            </div>
                          </div>
                          <div style={{ display: "flex", gap: "6px", flexShrink: 0 }}>
                            <button
                              type="button"
                              className="secondary-btn"
                              style={{ padding: "4px 8px", fontSize: "0.78rem" }}
                              onClick={() => handleUndoCheckpoint(cp.checkpoint_id)}
                              disabled={undoingId === cp.checkpoint_id}
                              title="Khôi phục file về thời điểm trước thao tác này"
                            >
                              <RotateCcw size={13} />
                              {undoingId === cp.checkpoint_id ? "..." : "Hoàn tác"}
                            </button>
                            <button
                              type="button"
                              className="secondary-btn"
                              style={{ padding: "4px 8px", fontSize: "0.78rem" }}
                              onClick={() => handleDeleteCheckpoint(cp.checkpoint_id)}
                              title="Xóa bản sao lưu này"
                            >
                              <Trash2 size={13} />
                            </button>
                          </div>
                        </div>
                      ))}
                    </div>
                  ) : (
                    <div className="field-hint" style={{ fontStyle: "italic" }}>
                      Chưa có bản sao lưu nào.
                    </div>
                  )}
                </div>
              </div>
            </div>
          )}
        </div>
      </main>
    </div>
  );
}

export default App;
