import { useState, useEffect, useRef } from "react";
import { open as openDialog } from "@tauri-apps/plugin-dialog";
import {
  FileText,
  ListOrdered,
  Users,
  Globe,
  Settings,
  PanelLeftClose,
  PanelLeft,
  RotateCw,
  CheckCircle,
  XCircle,
  Clock,
  FolderOpen,
  Play,
  Search,
  Download,
  Trash2,
  CheckSquare,
  Square,
  Sparkles,
  KeyRound,
  Monitor,
  Eye,
  EyeOff,
} from "lucide-react";
import {
  api,
  AppConfig,
  ProxyItem,
  KisorOption,
  KisorPackage,
  KisorJobStatus,
  KisorJobSummary,
  KisorLogEvent,
} from "./api";
import { AccountManager } from "./components/AccountManager";
import { ProxyManager } from "./components/ProxyManager";
import { ToastContainer, ToastItem } from "./components/Toast";
import "./App.css";

type TabId = "generate" | "jobs" | "accounts" | "proxies" | "settings";

function App() {
  const [activeTab, setActiveTab] = useState<TabId>("generate");
  const [sidebarCollapsed, setSidebarCollapsed] = useState(false);
  const [toasts, setToasts] = useState<ToastItem[]>([]);

  // Config & Proxies (shared with Muse AccountManager / ProxyManager)
  const [config, setConfig] = useState<AppConfig>({
    kisor_api_url: "http://127.0.0.1:8000",
    output_dir: "",
    chrome_path: null,
    chrome_profile_dir: "",
    active_proxy_id: null,
  });
  const [proxies, setProxies] = useState<ProxyItem[]>([]);

  // KisorDoc API connection state
  const [apiStatus, setApiStatus] = useState<{
    ok: boolean;
    version?: string;
    error?: string;
  } | null>(null);
  const [checkingApi, setCheckingApi] = useState(false);

  // KisorDoc Generate states
  const [options, setOptions] = useState<KisorOption[]>([]);
  const [selectedOption, setSelectedOption] = useState<string>("");
  const [packages, setPackages] = useState<KisorPackage[]>([]);
  const [selectedPackage, setSelectedPackage] = useState<string>("");
  const [packageSearch, setPackageSearch] = useState("");
  const [templates, setTemplates] = useState<string[]>([]);
  const [selectedTemplates, setSelectedTemplates] = useState<string[]>([]);
  const [templateSearch, setTemplateSearch] = useState("");
  const [configRowRange, setConfigRowRange] = useState("");
  const [loadingMeta, setLoadingMeta] = useState(false);

  // Job & Log states
  const [activeJobId, setActiveJobId] = useState<string | null>(null);
  const [activeJob, setActiveJob] = useState<KisorJobStatus | null>(null);
  const [jobLogs, setJobLogs] = useState<KisorLogEvent[]>([]);
  const [jobsHistory, setJobsHistory] = useState<KisorJobSummary[]>([]);
  const [submittingJob, setSubmittingJob] = useState(false);
  const logOffsetRef = useRef<number>(0);

  // Muse Session Check states (kept intact from xitrum-AI-studio)
  const [museSessionTab, setMuseSessionTab] = useState<"browser" | "cookie">("browser");
  const [sessionChecking, setSessionChecking] = useState(false);
  const [sessionStatus, setSessionStatus] = useState<{ ok: boolean; message: string } | null>(null);
  const [cookieHatchSess, setCookieHatchSess] = useState("");
  const [cookieHatchNative, setCookieHatchNative] = useState("");
  const [cookieHatchGw, setCookieHatchGw] = useState("");
  const [cookieHatchVml, setCookieHatchVml] = useState("");
  const [showCookies, setShowCookies] = useState(false);
  const [cookieChecking, setCookieChecking] = useState(false);
  const [cookieStatus, setCookieStatus] = useState<{
    ok: boolean;
    message: string;
    checked_at?: number;
  } | null>(null);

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

  // Load initial settings, proxies, and check KisorDoc API
  useEffect(() => {
    const init = async () => {
      try {
        const [cfg, pxList] = await Promise.all([
          api.getSettings(),
          api.listProxies(),
        ]);
        setConfig(cfg);
        setProxies(pxList);
      } catch (e) {
        console.error("Init settings error:", e);
      }
      await refreshKisorApi();
    };
    init();
  }, []);

  const refreshKisorApi = async () => {
    setCheckingApi(true);
    try {
      const health = await api.kisorHealth();
      setApiStatus({ ok: true, version: health.version });
      const opts = await api.kisorGetOptions();
      setOptions(opts);
      if (opts.length > 0 && !selectedOption) {
        setSelectedOption(opts[0].key);
      }
      const jobs = await api.kisorListJobs(20);
      setJobsHistory(jobs);
    } catch (e: any) {
      setApiStatus({ ok: false, error: String(e) });
    } finally {
      setCheckingApi(false);
    }
  };

  // Load packages & templates when selectedOption changes
  useEffect(() => {
    if (!selectedOption) return;
    const loadOptionData = async () => {
      setLoadingMeta(true);
      try {
        const [pkgs, tpls] = await Promise.all([
          api.kisorGetPackages(selectedOption),
          api.kisorGetTemplates(selectedOption),
        ]);
        setPackages(pkgs);
        setSelectedPackage(pkgs.length > 0 ? pkgs[0].label : "");
        setTemplates(tpls);
        setSelectedTemplates([]);
      } catch (e: any) {
        addToast("error", `Lỗi tải dữ liệu cho ${selectedOption}: ${e}`);
      } finally {
        setLoadingMeta(false);
      }
    };
    loadOptionData();
  }, [selectedOption]);

  // Poll active job logs incrementally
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
        if (status.status === "done" || status.status === "failed") {
          const jobs = await api.kisorListJobs(20);
          setJobsHistory(jobs);
          if (status.status === "done") {
            addToast("success", "Hoàn thành xử lý tài liệu!");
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
        dry_run: dryRun,
      });
      logOffsetRef.current = 0;
      setJobLogs([]);
      setActiveJob(null);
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

  const handleInspectJob = async (jobId: string) => {
    try {
      logOffsetRef.current = 0;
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

  // Muse Session handlers
  const handleCheckMuseBrowser = async () => {
    setSessionChecking(true);
    setSessionStatus(null);
    try {
      const res = await api.checkMuseSession();
      setSessionStatus(res);
      addToast(res.ok ? "success" : "warn", res.message);
    } catch (e: any) {
      setSessionStatus({ ok: false, message: String(e) });
      addToast("error", `Lỗi kiểm tra Muse: ${e}`);
    } finally {
      setSessionChecking(false);
    }
  };

  const handleCheckMuseCookie = async () => {
    setCookieChecking(true);
    setCookieStatus(null);
    try {
      const res = await api.checkMuseSessionByCookie({
        hatchSess: cookieHatchSess,
        hatchNativeAuthDevice: cookieHatchNative,
        hatchGw: cookieHatchGw || undefined,
        hatchVml: cookieHatchVml || undefined,
      });
      setCookieStatus(res);
      addToast(res.ok ? "success" : "warn", res.message);
    } catch (e: any) {
      addToast("error", `Lỗi kiểm tra cookie Muse: ${e}`);
    } finally {
      setCookieChecking(false);
    }
  };

  const handleSaveSettings = async () => {
    try {
      await api.saveSettings(config);
      addToast("success", "Đã lưu cấu hình thành công!");
      await refreshKisorApi();
    } catch (e: any) {
      addToast("error", `Lỗi lưu cấu hình: ${e}`);
    }
  };

  const handlePickDirectory = async (field: "output_dir" | "chrome_profile_dir") => {
    try {
      const selected = await openDialog({ directory: true, multiple: false });
      if (typeof selected === "string" && selected) {
        setConfig((prev) => ({ ...prev, [field]: selected }));
      }
    } catch (e: any) {
      addToast("error", `Lỗi chọn thư mục: ${e}`);
    }
  };

  const filteredPackages = packages.filter((p) =>
    p.label.toLowerCase().includes(packageSearch.toLowerCase())
  );
  const filteredTemplates = templates.filter((t) =>
    t.toLowerCase().includes(templateSearch.toLowerCase())
  );

  return (
    <div className="app-container">
      <ToastContainer toasts={toasts} onDismiss={removeToast} />

      {/* Sidebar */}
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
            className={`nav-item ${activeTab === "accounts" ? "active" : ""}`}
            onClick={() => setActiveTab("accounts")}
            title="Tài khoản Muse"
          >
            <Users size={19} />
            {!sidebarCollapsed && <span>Tài khoản Muse</span>}
          </button>
          <button
            className={`nav-item ${activeTab === "proxies" ? "active" : ""}`}
            onClick={() => setActiveTab("proxies")}
            title="Quản lý Proxy"
          >
            <Globe size={19} />
            {!sidebarCollapsed && <span>Proxy</span>}
          </button>
          <button
            className={`nav-item ${activeTab === "settings" ? "active" : ""}`}
            onClick={() => setActiveTab("settings")}
            title="Cài đặt"
          >
            <Settings size={19} />
            {!sidebarCollapsed && <span>Cài đặt</span>}
          </button>
        </nav>

        {!sidebarCollapsed && (
          <div style={{ marginTop: "auto", padding: "10px 8px", fontSize: "12px", color: "#64748b" }}>
            <div style={{ display: "flex", alignItems: "center", gap: "6px" }}>
              <span
                style={{
                  width: 8,
                  height: 8,
                  borderRadius: "50%",
                  backgroundColor: apiStatus?.ok ? "#22c55e" : "#ef4444",
                  display: "inline-block",
                }}
              />
              <span>
                {apiStatus?.ok
                  ? `API v${apiStatus.version || "?"} Online`
                  : "API Offline"}
              </span>
            </div>
          </div>
        )}
      </aside>

      {/* Main Content */}
      <main className="main-content">
        <header className="top-header">
          <div>
            <h1>
              {activeTab === "generate" && "Sinh Văn Bản Tự Động (KisorDoc)"}
              {activeTab === "jobs" && "Log & Kết Quả Xử Lý"}
              {activeTab === "accounts" && "Quản Lý Tài Khoản & Phiên Muse.ai"}
              {activeTab === "proxies" && "Quản Lý Proxy"}
              {activeTab === "settings" && "Cấu Hình Hệ Thống"}
            </h1>
            <p className="subtitle">
              {activeTab === "generate" &&
                "Chọn quy trình, gói dữ liệu và template Word để trộn dữ liệu hàng loạt"}
              {activeTab === "jobs" &&
                "Theo dõi tiến trình, xem log chi tiết và mở thư mục file đầu ra"}
              {activeTab === "accounts" &&
                "Kết nối tài khoản Muse.ai, kiểm tra phiên trình duyệt hoặc cookie"}
              {activeTab === "proxies" &&
                "Cấu hình danh sách proxy cho trình duyệt kiểm tra phiên Muse"}
              {activeTab === "settings" &&
                "Thiết lập địa chỉ KisorDoc FastAPI, thư mục output và Chrome profile"}
            </p>
          </div>
          <div style={{ display: "flex", gap: "10px", alignItems: "center" }}>
            <button
              className="secondary-btn"
              onClick={refreshKisorApi}
              disabled={checkingApi}
            >
              <RotateCw size={15} className={checkingApi ? "spin" : ""} />
              {checkingApi ? "Đang kết nối..." : "Kết nối API"}
            </button>
          </div>
        </header>

        <div className="content-scroll">
          {/* TAB 1: GENERATE */}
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
                    Hãy chạy <code>python runner.py</code> hoặc{" "}
                    <code>uvicorn api:app --host 0.0.0.0 --port 8000</code> ở thư mục gốc
                    KisorDoc rồi bấm "Kết nối API".
                  </p>
                </div>
              )}

              <div
                style={{
                  display: "grid",
                  gridTemplateColumns: "1fr 1.2fr",
                  gap: "18px",
                  alignItems: "start",
                }}
              >
                {/* Left Column: Option + Package */}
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
                      className="text-input"
                      size={8}
                      value={selectedPackage}
                      onChange={(e) => setSelectedPackage(e.target.value)}
                      style={{ height: "200px", padding: "6px" }}
                    >
                      {filteredPackages.map((pkg) => (
                        <option key={pkg.id} value={pkg.label}>
                          {pkg.label}
                        </option>
                      ))}
                    </select>
                  </div>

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

                {/* Right Column: Templates & Run */}
                <div className="panel-card">
                  <div
                    style={{
                      display: "flex",
                      justifyContent: "space-between",
                      alignItems: "center",
                      marginBottom: "12px",
                    }}
                  >
                    <h3 style={{ margin: 0 }}>
                      2. Chọn Template ({selectedTemplates.length}/{templates.length})
                    </h3>
                    <div style={{ display: "flex", gap: "8px" }}>
                      <button
                        className="secondary-btn sm-btn"
                        onClick={() => setSelectedTemplates([...filteredTemplates])}
                        disabled={filteredTemplates.length === 0}
                      >
                        <CheckSquare size={14} /> Chọn tất cả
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

                  <div
                    style={{
                      maxHeight: "280px",
                      overflowY: "auto",
                      border: "1px solid var(--border-color)",
                      borderRadius: "8px",
                      padding: "8px",
                      display: "flex",
                      flexDirection: "column",
                      gap: "6px",
                    }}
                  >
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
                        const checked = selectedTemplates.includes(tpl);
                        return (
                          <label
                            key={tpl}
                            style={{
                              display: "flex",
                              alignItems: "center",
                              gap: "10px",
                              padding: "6px 10px",
                              borderRadius: "6px",
                              cursor: "pointer",
                              backgroundColor: checked ? "#eff6ff" : "transparent",
                            }}
                          >
                            <input
                              type="checkbox"
                              checked={checked}
                              onChange={(e) => {
                                if (e.target.checked) {
                                  setSelectedTemplates((prev) => [...prev, tpl]);
                                } else {
                                  setSelectedTemplates((prev) =>
                                    prev.filter((item) => item !== tpl)
                                  );
                                }
                              }}
                            />
                            <span style={{ fontSize: "14px" }}>{tpl}</span>
                          </label>
                        );
                      })
                    )}
                  </div>

                  <div style={{ display: "flex", gap: "12px", marginTop: "16px" }}>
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
                      style={{ flex: 1.5, justifyContent: "center" }}
                      onClick={() => handleRunGenerate(false)}
                      disabled={submittingJob || selectedTemplates.length === 0}
                    >
                      <Play size={16} /> Chạy Sinh Văn Bản
                    </button>
                  </div>
                </div>
              </div>
            </div>
          )}

          {/* TAB 2: JOBS & LOGS */}
          {activeTab === "jobs" && (
            <div style={{ display: "flex", flexDirection: "column", gap: "18px" }}>
              {activeJob && (
                <div className="panel-card">
                  <div
                    style={{
                      display: "flex",
                      justifyContent: "space-between",
                      alignItems: "center",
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
                    <div style={{ display: "flex", gap: "8px" }}>
                      {activeJob.status === "done" && (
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

                  <div
                    style={{
                      backgroundColor: "#0f172a",
                      color: "#e2e8f0",
                      borderRadius: "8px",
                      padding: "12px",
                      maxHeight: "260px",
                      overflowY: "auto",
                      fontFamily: "monospace",
                      fontSize: "12.5px",
                      lineHeight: 1.6,
                    }}
                  >
                    {jobLogs.length === 0 ? (
                      <div style={{ color: "#94a3b8" }}>Đang chờ log...</div>
                    ) : (
                      jobLogs.map((ev, idx) => (
                        <div key={idx}>
                          <span style={{ color: "#64748b" }}>[{ev.level || "info"}]</span>{" "}
                          {ev.message || JSON.stringify(ev)}
                        </div>
                      ))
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
                  <button className="secondary-btn sm-btn" onClick={refreshKisorApi}>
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
                        }}
                      >
                        <div>
                          <div style={{ fontWeight: 600, fontSize: "14px" }}>
                            {job.option} — {job.package_id} ({job.templates.length} template)
                          </div>
                          <div style={{ fontSize: "12px", color: "var(--text-muted)" }}>
                            ID: {job.job_id.slice(0, 8)} • Trạng thái: {job.status} • Tạo lúc:{" "}
                            {new Date(job.created_at).toLocaleString("vi-VN")}
                          </div>
                        </div>
                        <div style={{ display: "flex", gap: "8px" }}>
                          <button
                            className="secondary-btn sm-btn"
                            onClick={() => handleInspectJob(job.job_id)}
                          >
                            Xem log
                          </button>
                          {job.status === "done" && (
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
                            title="Xóa job"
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

          {/* TAB 3: ACCOUNTS (MUSE - GIỮ NGUYÊN TỪ XITRUM-AI-STUDIO) */}
          {activeTab === "accounts" && (
            <div style={{ display: "flex", flexDirection: "column", gap: "18px" }}>
              {/* Muse Session Check Card */}
              <div className="panel-card">
                <h3 style={{ marginBottom: "12px" }}>Kiểm Tra Phiên Đăng Nhập Muse.ai</h3>
                <div style={{ display: "flex", gap: "8px", marginBottom: "14px" }}>
                  <button
                    className={museSessionTab === "browser" ? "primary-btn sm-btn" : "secondary-btn sm-btn"}
                    onClick={() => setMuseSessionTab("browser")}
                  >
                    <Monitor size={14} /> Trình duyệt (Chrome Profile)
                  </button>
                  <button
                    className={museSessionTab === "cookie" ? "primary-btn sm-btn" : "secondary-btn sm-btn"}
                    onClick={() => setMuseSessionTab("cookie")}
                  >
                    <KeyRound size={14} /> Kiểm tra qua Cookie
                  </button>
                </div>

                {museSessionTab === "browser" ? (
                  <div>
                    <p style={{ fontSize: "13px", color: "var(--text-muted)", marginBottom: "12px" }}>
                      Mở sidecar Node.js để kiểm tra phiên Muse.ai trên Chrome Profile cấu hình trong Cài đặt.
                    </p>
                    <button
                      className="primary-btn"
                      onClick={handleCheckMuseBrowser}
                      disabled={sessionChecking}
                    >
                      <RotateCw size={15} className={sessionChecking ? "spin" : ""} />
                      {sessionChecking ? "Đang kiểm tra..." : "Kiểm tra phiên Muse (Browser)"}
                    </button>
                    {sessionStatus && (
                      <div
                        style={{
                          marginTop: "12px",
                          padding: "10px 12px",
                          borderRadius: "8px",
                          backgroundColor: sessionStatus.ok ? "#f0fdf4" : "#fef2f2",
                          color: sessionStatus.ok ? "#166534" : "#991b1b",
                          display: "flex",
                          alignItems: "center",
                          gap: "8px",
                          fontSize: "13.5px",
                        }}
                      >
                        {sessionStatus.ok ? <CheckCircle size={16} /> : <XCircle size={16} />}
                        <span>{sessionStatus.message}</span>
                      </div>
                    )}
                  </div>
                ) : (
                  <div style={{ display: "flex", flexDirection: "column", gap: "10px" }}>
                    <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: "10px" }}>
                      <div className="form-group">
                        <label>hatch_sess *</label>
                        <input
                          type={showCookies ? "text" : "password"}
                          className="text-input"
                          value={cookieHatchSess}
                          onChange={(e) => setCookieHatchSess(e.target.value)}
                          placeholder="Giá trị cookie hatch_sess"
                        />
                      </div>
                      <div className="form-group">
                        <label>hatch_native_auth_device *</label>
                        <input
                          type={showCookies ? "text" : "password"}
                          className="text-input"
                          value={cookieHatchNative}
                          onChange={(e) => setCookieHatchNative(e.target.value)}
                          placeholder="Giá trị cookie hatch_native_auth_device"
                        />
                      </div>
                      <div className="form-group">
                        <label>hatch_gw (tùy chọn)</label>
                        <input
                          type={showCookies ? "text" : "password"}
                          className="text-input"
                          value={cookieHatchGw}
                          onChange={(e) => setCookieHatchGw(e.target.value)}
                        />
                      </div>
                      <div className="form-group">
                        <label>hatch_vml (tùy chọn)</label>
                        <input
                          type={showCookies ? "text" : "password"}
                          className="text-input"
                          value={cookieHatchVml}
                          onChange={(e) => setCookieHatchVml(e.target.value)}
                        />
                      </div>
                    </div>

                    <div style={{ display: "flex", gap: "10px", alignItems: "center" }}>
                      <button
                        className="primary-btn"
                        onClick={handleCheckMuseCookie}
                        disabled={cookieChecking}
                      >
                        <Clock size={15} />
                        {cookieChecking ? "Đang kiểm tra Cookie..." : "Kiểm tra Cookie Muse"}
                      </button>
                      <button
                        className="secondary-btn sm-btn"
                        onClick={() => setShowCookies(!showCookies)}
                      >
                        {showCookies ? <EyeOff size={14} /> : <Eye size={14} />}
                        {showCookies ? "Ẩn" : "Hiện"}
                      </button>
                    </div>

                    {cookieStatus && (
                      <div
                        style={{
                          padding: "10px 12px",
                          borderRadius: "8px",
                          backgroundColor: cookieStatus.ok ? "#f0fdf4" : "#fef2f2",
                          color: cookieStatus.ok ? "#166534" : "#991b1b",
                          display: "flex",
                          alignItems: "center",
                          gap: "8px",
                          fontSize: "13.5px",
                        }}
                      >
                        {cookieStatus.ok ? <CheckCircle size={16} /> : <XCircle size={16} />}
                        <span>{cookieStatus.message}</span>
                      </div>
                    )}
                  </div>
                )}
              </div>

              <AccountManager onAddToast={addToast} proxies={proxies} />
            </div>
          )}

          {/* TAB 4: PROXIES */}
          {activeTab === "proxies" && (
            <ProxyManager
              onAddToast={addToast}
              config={config}
              onUpdateConfig={setConfig}
            />
          )}

          {/* TAB 5: SETTINGS */}
          {activeTab === "settings" && (
            <div className="panel-card" style={{ maxWidth: "760px" }}>
              <h3 style={{ marginBottom: "16px" }}>Cấu Hình KisorDoc & Muse</h3>

              <div className="form-group">
                <label>KisorDoc FastAPI URL</label>
                <input
                  type="text"
                  className="text-input"
                  value={config.kisor_api_url}
                  onChange={(e) =>
                    setConfig((prev) => ({ ...prev, kisor_api_url: e.target.value }))
                  }
                  placeholder="http://127.0.0.1:8000"
                />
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
                    className="secondary-btn"
                    onClick={() => handlePickDirectory("output_dir")}
                  >
                    <FolderOpen size={15} /> Chọn
                  </button>
                </div>
              </div>

              <div className="form-group" style={{ marginTop: "14px" }}>
                <label>Thư mục Chrome Profile (cho Muse.ai)</label>
                <div style={{ display: "flex", gap: "8px" }}>
                  <input
                    type="text"
                    className="text-input"
                    value={config.chrome_profile_dir}
                    onChange={(e) =>
                      setConfig((prev) => ({ ...prev, chrome_profile_dir: e.target.value }))
                    }
                  />
                  <button
                    className="secondary-btn"
                    onClick={() => handlePickDirectory("chrome_profile_dir")}
                  >
                    <FolderOpen size={15} /> Chọn
                  </button>
                </div>
              </div>

              <div className="form-group" style={{ marginTop: "14px" }}>
                <label>Đường dẫn Chrome / Edge tùy chỉnh (để trống = tự động)</label>
                <input
                  type="text"
                  className="text-input"
                  value={config.chrome_path || ""}
                  onChange={(e) =>
                    setConfig((prev) => ({
                      ...prev,
                      chrome_path: e.target.value.trim() || null,
                    }))
                  }
                  placeholder="C:\Program Files\Google\Chrome\Application\chrome.exe"
                />
              </div>

              <div style={{ marginTop: "20px" }}>
                <button className="primary-btn" onClick={handleSaveSettings}>
                  Lưu Cấu Hình
                </button>
              </div>
            </div>
          )}
        </div>
      </main>
    </div>
  );
}

export default App;
