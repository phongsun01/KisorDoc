import { useState, useRef, useEffect } from "react";
import { open as openDialog, ask } from "@tauri-apps/plugin-dialog";
import {
  FolderOpen,
  Play,
  Square as StopIcon,
  RotateCw,
  CheckCircle,
  AlertTriangle,
  FileSpreadsheet,
  Globe,
  Bot,
  ShieldAlert,
  Sparkles,
  XCircle,
  RotateCcw,
  Plus,
  Trash2,
} from "lucide-react";
import {
  api,
  AiConfigView,
  HsmtParseResponse,
  HsmtPrepareResponse,
  HsmtExtractBatchResponse,
  HsmtResultResponse,
  HsmtExcelPreviewResponse,
  MscExcelTarget,
  MscPushExcelResult,
} from "../api";

interface HsmtTabProps {
  savedAiConfig: AiConfigView | null;
  providerPresets: Record<
    string,
    {
      label: string;
      requiresKey: boolean;
    }
  >;
  hintCode: string;
  onClearHintCode: () => void;
  onGoSettings: () => void;
  onAfterExcelWrite: () => void;
  onUndoCheckpoint: (checkpointId: string) => Promise<void>;
  addToast: (type: "success" | "error" | "info" | "warn", message: string) => void;
}

const CHUNK_LABELS: Record<string, string> = {
  "01_e_bdl": "1. E-BDL (Chương II)",
  "02_nang_luc_kinh_nghiem": "2. Năng lực & KN (C.III Mục 2)",
  "03_pham_vi_va_tieu_chuan": "3. Phạm vi & Tiêu chuẩn (Mục 3,4 + Mẫu 01)",
  "04_chuong_v_yeu_cau_chung": "4. Chương V — Yêu cầu chung",
  "05_chuong_v_tskt": "5. Chương V — Thông số kỹ thuật",
  "06_e_dkct": "6. E-ĐKCT (Chương VII)",
};

const TANG_LABELS: Record<string, string> = {
  C_loai_thang: "Tầng C — Lỗi loại thẳng",
  A_truoc_dong_thau: "Tầng A — Trước đóng thầu",
  B_doi_chieu_ky_hd: "Tầng B — Đối chiếu & Ký HĐ",
};

export function HsmtTab({
  savedAiConfig,
  providerPresets,
  hintCode,
  onClearHintCode,
  onGoSettings,
  onAfterExcelWrite,
  onUndoCheckpoint,
  addToast,
}: HsmtTabProps) {
  const [pkgDir, setPkgDir] = useState<string>("");
  const [ocrFallback, setOcrFallback] = useState<boolean>(true);
  const [nganSach, setNganSach] = useState<number>(30000);

  const [parsing, setParsing] = useState<boolean>(false);
  const [parseRes, setParseRes] = useState<HsmtParseResponse | null>(null);
  const [prepRes, setPrepRes] = useState<HsmtPrepareResponse | null>(null);

  const [runningQueue, setRunningQueue] = useState<boolean>(false);
  const [activeBatchId, setActiveBatchId] = useState<string | null>(null);
  const [queueProgress, setQueueProgress] = useState<{ done: number; total: number } | null>(null);
  const [batchRuns, setBatchRuns] = useState<Record<string, HsmtExtractBatchResponse>>({});
  const [batchErrors, setBatchErrors] = useState<Record<string, string>>({});
  const [sessionTokens, setSessionTokens] = useState<number>(0);
  const [sessionCostUsd, setSessionCostUsd] = useState<number>(0);
  const stopRef = useRef<boolean>(false);

  const [checkingResult, setCheckingResult] = useState<boolean>(false);
  const [resultView, setResultView] = useState<HsmtResultResponse | null>(null);
  const [detailSubTab, setDetailSubTab] = useState<"flags" | "review" | "checklist">("flags");
  const [checklistFilter, setChecklistFilter] = useState<string>("ALL");

  // Giai đoạn 4: Liên thông dữ liệu sang Excel KisorDoc (DATA_FOLDER + Checkpoint)
  const [excelTargets, setExcelTargets] = useState<MscExcelTarget[]>([]);
  const [targetFile, setTargetFile] = useState<string>("");
  const [targetSheet, setTargetSheet] = useState<string>("");
  const [loadingPreview, setLoadingPreview] = useState<boolean>(false);
  const [excelPreview, setExcelPreview] = useState<HsmtExcelPreviewResponse | null>(null);
  const [editedFields, setEditedFields] = useState<Record<string, string | number>>({});
  const [newColToAdd, setNewColToAdd] = useState<string>("");
  const [writeMode, setWriteMode] = useState<"append" | "update">("append");
  const [matchCol, setMatchCol] = useState<string>("");
  const [matchVal, setMatchVal] = useState<string>("");
  const [pushingExcel, setPushingExcel] = useState<boolean>(false);
  const [pushResult, setPushResult] = useState<MscPushExcelResult | null>(null);
  const [undoing, setUndoing] = useState<boolean>(false);

  const loadTargets = async () => {
    try {
      const list = await api.kisorMscExcelTargets();
      setExcelTargets(list);
      if (list.length > 0 && !targetFile) {
        const preferredFile = list.find((t) => t.file.toLowerCase().includes("dulieu")) || list[0];
        setTargetFile(preferredFile.file);
        const preferredSheet =
          preferredFile.sheets.find((s) => s.name === "GoiThau") || preferredFile.sheets[0];
        setTargetSheet(preferredSheet ? preferredSheet.name : "");
      }
    } catch {
      // Bỏ qua nếu chưa cấu hình DATA_FOLDER
    }
  };

  const loadExistingFolderState = async (dir: string, silent = false) => {
    const trimmed = dir.trim();
    if (!trimmed) return;
    try {
      const existing = await api.hsmtGetResult(trimmed);
      if (existing.parsed_summary) {
        setParseRes({
          pkg_dir: existing.pkg_dir,
          parsed_dir: `${existing.pkg_dir}/_parsed`,
          summary: existing.parsed_summary,
          report: "",
          ocr_fallback: ocrFallback,
          ocr_status: null,
          ocr_applied: [],
          written_files: [],
        });
      }
      if (existing.has_prepared) {
        const prep = await api.hsmtPrepare({ pkgDir: trimmed, nganSach });
        setPrepRes(prep);
      }
      if (existing.exists) {
        setResultView(existing);
        if (!silent) {
          addToast("info", `Đã nạp kết quả bóc tách lưu sẵn của gói ${existing.ma_tbmt || ""}`);
        }
      } else if (existing.has_parsed && !silent) {
        addToast("info", "Đã nạp cấu trúc gói E-HSMT đã phân tích trước đó.");
      }
    } catch {
      // Thư mục mới chưa parse: bỏ qua im lặng
    }
  };

  useEffect(() => {
    loadTargets();
    return () => {
      stopRef.current = true;
    };
  }, []);

  const handleLoadExcelPreview = async () => {
    const dir = pkgDir.trim();
    if (!dir || !targetFile || !targetSheet) {
      addToast("error", "Vui lòng chọn thư mục gói đã phân tích và file/sheet Excel đích.");
      return;
    }
    setLoadingPreview(true);
    setPushResult(null);
    try {
      const prev = await api.hsmtExcelPreview({
        pkgDir: dir,
        targetFilename: targetFile,
        targetSheet,
      });
      setExcelPreview(prev);
      setEditedFields({ ...prev.fields });
      if (prev.suggested_match_column) {
        setMatchCol(prev.suggested_match_column);
        setMatchVal(prev.suggested_match_value);
      }
      const remainingCols = prev.sheet_columns.filter((c) => c !== "TT" && !(c in prev.fields));
      setNewColToAdd(remainingCols[0] || "");
      addToast(
        "info",
        `Đã đối chiếu ${Object.keys(prev.fields).length} cột phù hợp với sheet '${targetSheet}'.`
      );
    } catch (e) {
      addToast("error", `Lỗi tạo bản xem trước Excel: ${e}`);
    } finally {
      setLoadingPreview(false);
    }
  };

  const handlePushToKisorExcel = async () => {
    if (!targetFile || !targetSheet || Object.keys(editedFields).length === 0) return;
    if (savedAiConfig?.ai_confirm_before_write !== false) {
      const confirmed = await ask(
        `Xác nhận ${
          writeMode === "update" ? `cập nhật dòng khớp (${matchCol} = ${matchVal})` : "thêm 1 dòng mới"
        } gồm ${Object.keys(editedFields).length} cột vào file '${targetFile}' (sheet '${targetSheet}')?\n\n` +
          `Hệ thống sẽ tự động chụp bản sao lưu (Checkpoint) trước khi ghi để bạn có thể Hoàn tác 1 click.`,
        {
          title: "Xác nhận ghi dữ liệu E-HSMT vào Excel KisorDoc",
          kind: "info",
          okLabel: "Ghi vào Excel",
          cancelLabel: "Hủy",
        }
      );
      if (!confirmed) return;
    }

    setPushingExcel(true);
    try {
      const res = await api.kisorMscPushToExcel({
        filename: targetFile,
        sheet_name: targetSheet,
        fields: editedFields,
        match_column: writeMode === "update" ? matchCol : "",
        match_value: writeMode === "update" ? matchVal : "",
      });
      setPushResult(res);
      onAfterExcelWrite();
      addToast(
        "success",
        `${res.action === "updated" ? "Đã cập nhật" : "Đã thêm mới"} dòng ${res.row_index} vào ${res.file} (${res.sheet}).`
      );
      (res.warnings || []).forEach((w) => addToast("warn", w));
    } catch (e) {
      addToast("error", `Lỗi ghi dữ liệu vào Excel: ${e}`);
    } finally {
      setPushingExcel(false);
    }
  };

  const handlePickFolder = async () => {
    try {
      const selected = await openDialog({
        directory: true,
        multiple: false,
        title: hintCode
          ? `Chọn thư mục chứa E-HSMT của gói ${hintCode}`
          : "Chọn thư mục gói E-HSMT (chứa PDF webform + File_IB*.zip)",
      });
      if (typeof selected === "string" && selected.trim()) {
        setPkgDir(selected);
        setParseRes(null);
        setPrepRes(null);
        setResultView(null);
        setBatchRuns({});
        setBatchErrors({});
        await loadExistingFolderState(selected, false);
      }
    } catch (e) {
      addToast("error", `Không thể mở hộp thoại chọn thư mục: ${e}`);
    }
  };

  const handleParseAndPrepare = async () => {
    const dir = pkgDir.trim();
    if (!dir) {
      addToast("error", "Vui lòng chọn hoặc nhập đường dẫn thư mục gói E-HSMT trước.");
      return;
    }
    setParsing(true);
    setBatchErrors({});
    try {
      const pRes = await api.hsmtParse({
        pkgDir: dir,
        ocrFallback,
      });
      setParseRes(pRes);

      const prRes = await api.hsmtPrepare({
        pkgDir: dir,
        nganSach,
      });
      setPrepRes(prRes);

      // Kiểm tra xem đã có ket_qua.json cũ chưa
      const existing = await api.hsmtGetResult(dir);
      if (existing.exists) {
        setResultView(existing);
      }

      addToast(
        "success",
        `Đã phân tích cấu trúc (${prRes.lo.length} lô, ${pRes.summary.so_dong_tskt} dòng TSKT thô).`
      );
    } catch (e) {
      addToast("error", `Lỗi phân tích cấu trúc E-HSMT: ${e}`);
    } finally {
      setParsing(false);
    }
  };

  const confirmCloudBeforeAi = async (batchCount: number, estTokens: number): Promise<boolean> => {
    if (!savedAiConfig) {
      addToast("error", "Chưa tải được cấu hình AI. Vui lòng kiểm tra tab Cài đặt.");
      return false;
    }
    const activeProv = savedAiConfig.ai_provider || "gemini";
    const provInfo = providerPresets[activeProv];
    if (provInfo?.requiresKey && !savedAiConfig.has_api_key) {
      addToast(
        "error",
        `Chưa lưu API Key cho ${provInfo.label}. Vui lòng nhập và bấm 'Lưu Cấu Hình AI' trong tab Cài đặt trước!`
      );
      onGoSettings();
      return false;
    }

    const isLocalOllama = activeProv === "ollama";
    if (!isLocalOllama) {
      const confirmed = await ask(
        `Bạn sắp gửi ${batchCount} lô văn bản E-HSMT (~${estTokens.toLocaleString()} tokens ước tính) tới ${
          provInfo?.label || activeProv
        } (model: ${savedAiConfig.ai_model}).\n\n` +
          `⚠️ Lưu ý bảo mật & chi phí: Dù E-HSMT thường là tài liệu công khai, nếu đây là bản dự thảo nội bộ nhạy cảm chưa đăng tải, hãy hủy và chuyển sang Ollama (Chạy cục bộ) trong tab Cài đặt.\n\n` +
          `Tiếp tục chạy bóc tách AI?`,
        {
          title: "Xác nhận gửi lô E-HSMT lên Cloud AI",
          kind: "warning",
          okLabel: "Tiếp tục chạy AI",
          cancelLabel: "Hủy",
        }
      );
      return confirmed;
    }
    return true;
  };

  const runBatches = async (targetBatches: { id: string; force: boolean; estTokens: number }[]) => {
    if (!prepRes || targetBatches.length === 0) return;
    const dir = pkgDir.trim();
    const totalEst = targetBatches.reduce((acc, b) => acc + b.estTokens, 0);

    const ok = await confirmCloudBeforeAi(targetBatches.length, totalEst);
    if (!ok) return;

    stopRef.current = false;
    setRunningQueue(true);
    setQueueProgress({ done: 0, total: targetBatches.length });

    let completed = 0;
    let anySuccess = false;

    try {
      for (const item of targetBatches) {
        if (stopRef.current) {
          addToast("info", "Đã dừng hàng đợi theo yêu cầu. Các lô đã chạy xong vẫn được giữ nguyên.");
          break;
        }
        setActiveBatchId(item.id);
        setBatchErrors((prev) => {
          const cp = { ...prev };
          delete cp[item.id];
          return cp;
        });

        try {
          const res = await api.hsmtExtractBatch({
            pkgDir: dir,
            lo: item.id,
            maxRetries: 2,
            force: item.force,
          });
          anySuccess = true;
          setBatchRuns((prev) => ({ ...prev, [item.id]: res }));
          setSessionTokens((prev) => prev + (res.usage?.total_tokens || 0));
          setSessionCostUsd((prev) => prev + (res.usage?.estimated_cost_usd || 0));
        } catch (err) {
          const msg = String(err);
          setBatchErrors((prev) => ({ ...prev, [item.id]: msg }));
          addToast("error", `Lỗi ở lô ${item.id}: ${msg}`);
        }

        completed += 1;
        setQueueProgress({ done: completed, total: targetBatches.length });
      }

      // Cập nhật lại trạng thái lô từ prepare (offline, rất nhanh)
      const refreshedPrep = await api.hsmtPrepare({ pkgDir: dir, nganSach });
      setPrepRes(refreshedPrep);

      // Tự động tổng hợp và xuất Excel/HTML nếu có ít nhất 1 lô thành công
      if (anySuccess) {
        setCheckingResult(true);
        try {
          const checked = await api.hsmtCheck(dir);
          setResultView(checked);
          addToast(
            "success",
            `Đã tổng hợp kết quả & xuất TSKT_SO_SANH.xlsx (${checked.thong_ke?.so_yeu_cau || 0} yêu cầu).`
          );
        } finally {
          setCheckingResult(false);
        }
      }
    } finally {
      setActiveBatchId(null);
      setRunningQueue(false);
    }
  };

  const handleRunPendingBatches = async () => {
    if (!prepRes) return;
    const pending = prepRes.lo
      .filter((l) => !l.da_co_ket_qua)
      .map((l) => ({
        id: l.id,
        force: false,
        estTokens: l.uoc_tinh_prompt_tokens + l.uoc_tinh_completion_tokens,
      }));
    if (pending.length === 0) {
      addToast("info", "Tất cả các lô đều đã có kết quả. Bấm 'Tổng hợp & Xuất Excel/HTML' hoặc chạy lại từng lô nếu cần.");
      return;
    }
    await runBatches(pending);
  };

  const handleCheckAndExport = async () => {
    const dir = pkgDir.trim();
    if (!dir) return;
    setCheckingResult(true);
    try {
      const checked = await api.hsmtCheck(dir);
      setResultView(checked);
      addToast(
        "success",
        `Đã xuất TSKT_SO_SANH.xlsx và TOM_TAT.html (${checked.thong_ke?.so_yeu_cau || 0} yêu cầu, ${
          checked.co?.length || 0
        } cờ).`
      );
    } catch (e) {
      addToast("error", `Lỗi tổng hợp & xuất báo cáo: ${e}`);
    } finally {
      setCheckingResult(false);
    }
  };

  const summary = parseRes?.summary;
  const tk = resultView?.thong_ke;
  const filteredChecklist = (resultView?.checklist || []).filter(
    (item) => checklistFilter === "ALL" || item.tang === checklistFilter
  );

  return (
    <div style={{ display: "flex", flexDirection: "column", gap: "18px" }}>
      {hintCode && (
        <div
          style={{
            padding: "10px 14px",
            borderRadius: "8px",
            background: "var(--row-selected)",
            border: "1px solid var(--primary)",
            display: "flex",
            justifyContent: "space-between",
            alignItems: "center",
            gap: "12px",
          }}
        >
          <span style={{ fontSize: "13.5px" }}>
            Đang chuyển tiếp từ <b>Mua sắm công</b> cho mã gói <code>{hintCode}</code> — hãy chọn thư mục chứa bộ file E-HSMT (PDF webform + <code>File_{hintCode}*.zip</code>) đã tải về máy để bắt đầu bóc tách.
          </span>
          <button className="secondary-btn sm-btn" onClick={onClearHintCode}>
            Ẩn gợi ý
          </button>
        </div>
      )}

      {/* KHU VỰC 1: CHỌN THƯ MỤC GÓI & PARSE OFFLINE */}
      <div className="panel-card" style={{ marginBottom: 0 }}>
        <h3 style={{ marginBottom: "10px" }}>1. Chọn Thư Mục Gói E-HSMT & Phân Tích Cấu Trúc (Offline)</h3>
        <div style={{ display: "flex", gap: "10px", flexWrap: "wrap", marginBottom: "10px" }}>
          <input
            type="text"
            className="text-input"
            style={{ flex: 1, minWidth: "280px" }}
            placeholder="Đường dẫn thư mục gói E-HSMT (VD: D:\DauThau\HSMT-HSDT\IB2600622367)..."
            value={pkgDir}
            onChange={(e) => setPkgDir(e.target.value)}
          />
          <button className="secondary-btn" onClick={handlePickFolder} disabled={parsing || runningQueue}>
            <FolderOpen size={15} /> Chọn thư mục...
          </button>
          <button
            className="primary-btn"
            onClick={handleParseAndPrepare}
            disabled={parsing || runningQueue || !pkgDir.trim()}
          >
            <Sparkles size={15} />
            {parsing ? "Đang phân tích..." : "1. Phân tích cấu trúc & Chia lô (Offline)"}
          </button>
        </div>

        <div
          style={{
            display: "flex",
            gap: "20px",
            flexWrap: "wrap",
            alignItems: "center",
            fontSize: "13px",
            color: "var(--text-muted)",
          }}
        >
          <label style={{ display: "flex", alignItems: "center", gap: "6px", cursor: "pointer" }}>
            <input
              type="checkbox"
              checked={ocrFallback}
              onChange={(e) => setOcrFallback(e.target.checked)}
              disabled={parsing || runningQueue}
            />
            <span>Tự động OCR trang PDF scan thiếu lớp chữ (Windows WinRT OCR Offline)</span>
          </label>

          <div style={{ display: "flex", alignItems: "center", gap: "6px" }}>
            <span>Cỡ mỗi lô đọc AI:</span>
            <select
              className="text-input"
              style={{ width: "auto", padding: "4px 8px", fontSize: "12.5px" }}
              value={nganSach}
              onChange={(e) => setNganSach(Number(e.target.value))}
              disabled={parsing || runningQueue}
            >
              <option value={30000}>30.000 ký tự (~10k token — Khuyến nghị Cloud)</option>
              <option value={20000}>20.000 ký tự (~6.5k token — Cân bằng)</option>
              <option value={15000}>15.000 ký tự (~5k token — Gọn cho Ollama Local)</option>
            </select>
          </div>
        </div>

        {summary && (
          <div style={{ marginTop: "14px", borderTop: "1px solid var(--border-color)", paddingTop: "14px" }}>
            <div
              style={{
                display: "grid",
                gridTemplateColumns: "repeat(auto-fit, minmax(210px, 1fr))",
                gap: "10px",
                marginBottom: "12px",
              }}
            >
              <div
                style={{
                  padding: "10px 12px",
                  borderRadius: "8px",
                  background: "var(--surface-subtle)",
                  border: "1px solid var(--border-color)",
                }}
              >
                <div style={{ fontSize: "12px", color: "var(--text-muted)" }}>Mã E-TBMT / Thư mục</div>
                <div style={{ fontWeight: 700, fontSize: "14px", marginTop: "2px" }}>
                  {summary.meta?.ma_tbmt || summary.goi}
                </div>
                <div style={{ fontSize: "12px", color: "var(--text-muted)", marginTop: "3px" }}>
                  {summary.meta?.ten_goi_thau || "Chưa rõ tên gói trên trang bìa"}
                </div>
              </div>

              <div
                style={{
                  padding: "10px 12px",
                  borderRadius: "8px",
                  background: "var(--surface-subtle)",
                  border: "1px solid var(--border-color)",
                }}
              >
                <div style={{ fontSize: "12px", color: "var(--text-muted)" }}>Phương pháp đánh giá</div>
                <div style={{ fontWeight: 600, fontSize: "13.5px", marginTop: "2px" }}>
                  {prepRes?.phuong_phap_danh_gia || "Chạy chia lô để nhận diện"}
                </div>
                {prepRes && (
                  <span
                    style={{
                      display: "inline-block",
                      marginTop: "4px",
                      padding: "2px 7px",
                      borderRadius: "999px",
                      fontSize: "11.5px",
                      background:
                        prepRes.pham_vi_mvp === "trong_pham_vi"
                          ? "var(--banner-ok-bg)"
                          : "var(--badge-unsaved-bg)",
                      color:
                        prepRes.pham_vi_mvp === "trong_pham_vi"
                          ? "var(--banner-ok-text)"
                          : "var(--badge-unsaved-text)",
                    }}
                  >
                    {prepRes.pham_vi_mvp === "trong_pham_vi"
                      ? "Đạt/không đạt (Trong phạm vi chuẩn)"
                      : "Ngoài phạm vi chuẩn (Có chấm điểm / 2 túi)"}
                  </span>
                )}
              </div>

              <div
                style={{
                  padding: "10px 12px",
                  borderRadius: "8px",
                  background: "var(--surface-subtle)",
                  border: "1px solid var(--border-color)",
                }}
              >
                <div style={{ fontSize: "12px", color: "var(--text-muted)" }}>Tài liệu & Dòng TSKT thô</div>
                <div style={{ fontWeight: 700, fontSize: "14px", marginTop: "2px" }}>
                  {summary.tai_lieu.length} tài liệu • {summary.so_dong_tskt} dòng TSKT
                </div>
                <div style={{ fontSize: "12px", color: "var(--text-muted)", marginTop: "3px" }}>
                  Phần/lô: {summary.phan_lo.length > 0 ? summary.phan_lo.map((p) => p.code).join(", ") : "Không chia phần"}
                </div>
              </div>
            </div>

            {/* 6 Chunks */}
            <div
              style={{
                display: "grid",
                gridTemplateColumns: "repeat(auto-fit, minmax(220px, 1fr))",
                gap: "8px",
                marginBottom: summary.canh_bao.length > 0 ? "12px" : 0,
              }}
            >
              {Object.entries(CHUNK_LABELS).map(([ck, label]) => {
                const count = summary.chunk?.[ck] ?? 0;
                return (
                  <div
                    key={ck}
                    style={{
                      padding: "7px 10px",
                      borderRadius: "6px",
                      border: "1px solid var(--border-color)",
                      display: "flex",
                      justifyContent: "space-between",
                      alignItems: "center",
                      fontSize: "12.5px",
                    }}
                  >
                    <span>{label}</span>
                    <b style={{ color: count > 0 ? "var(--primary)" : "var(--text-muted)" }}>{count} khối</b>
                  </div>
                );
              })}
            </div>

            {summary.canh_bao.length > 0 && (
              <div
                style={{
                  padding: "10px 12px",
                  borderRadius: "8px",
                  background: "var(--badge-unsaved-bg)",
                  color: "var(--badge-unsaved-text)",
                  border: "1px solid var(--badge-unsaved-border)",
                  fontSize: "12.5px",
                }}
              >
                <b>Lưu ý khi đọc tài liệu ({summary.canh_bao.length}):</b>
                <ul style={{ margin: "4px 0 0 18px", padding: 0 }}>
                  {summary.canh_bao.map((w, idx) => (
                    <li key={idx}>{w}</li>
                  ))}
                </ul>
              </div>
            )}
          </div>
        )}
      </div>

      {/* KHU VỰC 2: BÓC TÁCH YÊU CẦU THEO LÔ BẰNG AI (BYOK) */}
      {prepRes && (
        <div className="panel-card" style={{ marginBottom: 0 }}>
          <div
            style={{
              display: "flex",
              justifyContent: "space-between",
              alignItems: "center",
              flexWrap: "wrap",
              gap: "10px",
              marginBottom: "10px",
            }}
          >
            <div>
              <h3 style={{ margin: 0 }}>
                2. Bóc Tách Yêu Cầu Từng Lô Bằng AI ({prepRes.uoc_tinh_token.so_lo_da_co_ket_qua}/
                {prepRes.uoc_tinh_token.tong_so_lo} lô đã có kết quả)
              </h3>
              <p className="field-hint" style={{ marginTop: "4px" }}>
                Model đang chọn:{" "}
                <b>
                  {savedAiConfig
                    ? `${savedAiConfig.ai_provider} / ${savedAiConfig.ai_model}`
                    : "Chưa cấu hình"}
                </b>{" "}
                • Ước tính lô chưa chạy:{" "}
                <b>~{prepRes.uoc_tinh_token.total_tokens_uoc_tinh.toLocaleString()} tokens</b>
                {sessionTokens > 0 && (
                  <>
                    {" "}
                    • Phiên này đã dùng: <b>{sessionTokens.toLocaleString()} tokens</b> (~$
                    {sessionCostUsd.toFixed(5)})
                  </>
                )}
              </p>
            </div>

            <div style={{ display: "flex", gap: "8px", flexWrap: "wrap" }}>
              {!runningQueue ? (
                <button
                  className="primary-btn"
                  onClick={handleRunPendingBatches}
                  disabled={checkingResult || prepRes.lo.length === 0}
                >
                  <Bot size={15} />
                  2. Chạy AI các lô chưa có ({prepRes.uoc_tinh_token.so_lo_chua_chay})
                </button>
              ) : (
                <button
                  className="danger-btn"
                  onClick={() => {
                    stopRef.current = true;
                  }}
                >
                  <StopIcon size={14} /> Dừng sau lô đang chạy
                </button>
              )}

              <button
                className="secondary-btn"
                onClick={handleCheckAndExport}
                disabled={runningQueue || checkingResult}
                title="Gộp kết quả các lô hiện có, chạy bộ cờ tất định, lập Checklist 3 tầng và xuất TSKT_SO_SANH.xlsx + TOM_TAT.html"
              >
                <FileSpreadsheet size={15} />
                {checkingResult ? "Đang xuất..." : "3. Tổng hợp & Xuất Excel / HTML"}
              </button>
            </div>
          </div>

          {runningQueue && queueProgress && (
            <div
              style={{
                marginBottom: "12px",
                padding: "9px 12px",
                borderRadius: "8px",
                background: "var(--surface-subtle)",
                border: "1px solid var(--border-color)",
                fontSize: "13px",
                display: "flex",
                justifyContent: "space-between",
                alignItems: "center",
              }}
            >
              <span>
                <RotateCw size={13} className="spin" style={{ marginRight: "6px", verticalAlign: "middle" }} />
                Đang trích xuất & kiểm chứng <code>{activeBatchId}</code> (Đã xong {queueProgress.done}/
                {queueProgress.total} lô)...
              </span>
              <b>{Math.round((queueProgress.done / Math.max(1, queueProgress.total)) * 100)}%</b>
            </div>
          )}

          <div className="file-results-wrap" style={{ maxHeight: "310px" }}>
            <table className="file-results-table">
              <thead>
                <tr>
                  <th>Mã lô</th>
                  <th>Chunk</th>
                  <th>Khối / Ký tự</th>
                  <th>Ước tính Token</th>
                  <th>Trạng thái</th>
                  <th>Chi tiết lần chạy</th>
                  <th style={{ width: "110px" }}>Thao tác</th>
                </tr>
              </thead>
              <tbody>
                {prepRes.lo.map((batch) => {
                  const isRunningThis = activeBatchId === batch.id;
                  const runInfo = batchRuns[batch.id];
                  const errMsg = batchErrors[batch.id];
                  const done = batch.da_co_ket_qua || Boolean(runInfo?.ok);
                  const estTok = batch.uoc_tinh_prompt_tokens + batch.uoc_tinh_completion_tokens;

                  return (
                    <tr key={batch.id}>
                      <td>
                        <code>{batch.id}</code>
                      </td>
                      <td style={{ fontSize: "12.5px" }}>{CHUNK_LABELS[batch.chunk] || batch.chunk_title}</td>
                      <td style={{ fontSize: "12.5px" }}>
                        {batch.so_khoi} khối • {batch.so_ky_tu.toLocaleString()} kt
                      </td>
                      <td style={{ fontSize: "12.5px" }}>~{estTok.toLocaleString()}</td>
                      <td>
                        {isRunningThis ? (
                          <span style={{ color: "var(--primary)", fontWeight: 600, fontSize: "12.5px" }}>
                            <RotateCw size={12} className="spin" /> Đang chạy AI...
                          </span>
                        ) : errMsg ? (
                          <span style={{ color: "var(--danger)", fontWeight: 600, fontSize: "12.5px" }}>
                            <XCircle size={12} /> Lỗi
                          </span>
                        ) : done ? (
                          <span style={{ color: "var(--semantic-success)", fontWeight: 600, fontSize: "12.5px" }}>
                            <CheckCircle size={12} /> Đã có kết quả
                          </span>
                        ) : (
                          <span style={{ color: "var(--text-muted)", fontSize: "12.5px" }}>Chưa chạy</span>
                        )}
                      </td>
                      <td style={{ fontSize: "12px", color: "var(--text-muted)" }}>
                        {errMsg ? (
                          <span style={{ color: "var(--danger)" }}>{errMsg}</span>
                        ) : runInfo ? (
                          <span>
                            {runInfo.save_result.so_yeu_cau} YC • lệch quote:{" "}
                            {runInfo.save_result.so_quote_khong_khop} • {runInfo.attempts} vòng ($
                            {runInfo.usage.estimated_cost_usd.toFixed(5)})
                          </span>
                        ) : done ? (
                          <span>Đã lưu trên đĩa (llm/{batch.id}.json)</span>
                        ) : (
                          "—"
                        )}
                      </td>
                      <td>
                        <button
                          className="secondary-btn sm-btn"
                          disabled={runningQueue || checkingResult}
                          onClick={() =>
                            runBatches([{ id: batch.id, force: done, estTokens: estTok }])
                          }
                          title={done ? "Gọi AI trích xuất lại lô này (ghi đè)" : "Chạy AI riêng cho lô này"}
                        >
                          <Play size={12} /> {done ? "Chạy lại" : "Chạy lô"}
                        </button>
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        </div>
      )}

      {/* KHU VỰC 3: XEM KẾT QUẢ TỔNG HỢP, CỜ PHÁP LÝ, CHECKLIST & MỞ FILE */}
      {resultView && resultView.exists && tk && (
        <div className="panel-card" style={{ marginBottom: 0 }}>
          <div
            style={{
              display: "flex",
              justifyContent: "space-between",
              alignItems: "center",
              flexWrap: "wrap",
              gap: "10px",
              marginBottom: "14px",
            }}
          >
            <div>
              <h3 style={{ margin: 0 }}>3. Kết Quả Bóc Tách, Cờ Rà Soát & Checklist Nộp Thầu</h3>
              <p className="field-hint" style={{ marginTop: "4px" }}>
                {tk.lo_chua_co_ket_qua.length > 0 ? (
                  <span style={{ color: "var(--semantic-warning)", fontWeight: 600 }}>
                    Còn {tk.lo_chua_co_ket_qua.length}/{tk.so_lo} lô chưa chạy AI — bảng dưới gồm các lô đã chạy + cờ tất định.
                  </span>
                ) : (
                  <span>Đã tổng hợp trọn vẹn {tk.so_lo}/{tk.so_lo} lô của gói E-HSMT.</span>
                )}
              </p>
            </div>

            <div style={{ display: "flex", gap: "8px", flexWrap: "wrap" }}>
              {resultView.files?.tskt_xlsx && (
                <button
                  className="primary-btn"
                  onClick={() => api.openFile(resultView.files!.tskt_xlsx)}
                >
                  <FileSpreadsheet size={15} /> Mở TSKT_SO_SANH.xlsx
                </button>
              )}
              {resultView.files?.tom_tat_html && (
                <button
                  className="secondary-btn"
                  onClick={() => api.openFile(resultView.files!.tom_tat_html)}
                >
                  <Globe size={15} /> Mở TOM_TAT.html
                </button>
              )}
              {(resultView.files?.extra_files || []).map((ef, i) => (
                <button
                  key={ef}
                  className="secondary-btn"
                  onClick={() => api.openFile(ef)}
                  title={ef}
                >
                  <FileSpreadsheet size={15} /> Mở biểu mẫu HSMT #{i + 1}
                </button>
              ))}
              {resultView.files?.extract_dir && (
                <button
                  className="secondary-btn"
                  onClick={() => api.openFolder(resultView.files!.extract_dir)}
                >
                  <FolderOpen size={15} /> Thư mục kết quả
                </button>
              )}
            </div>
          </div>

          {/* 4 Thẻ thống kê tổng quan */}
          <div
            style={{
              display: "grid",
              gridTemplateColumns: "repeat(auto-fit, minmax(195px, 1fr))",
              gap: "10px",
              marginBottom: "14px",
            }}
          >
            <div
              style={{
                padding: "10px 12px",
                borderRadius: "8px",
                background: "var(--surface-subtle)",
                border: "1px solid var(--border-color)",
              }}
            >
              <div style={{ fontSize: "12px", color: "var(--text-muted)" }}>Yêu cầu & Thông số</div>
              <div style={{ fontSize: "18px", fontWeight: 700, marginTop: "2px" }}>
                {tk.so_yeu_cau} YC / {tk.so_thong_so} TS
              </div>
              <div style={{ fontSize: "12px", color: "var(--text-muted)" }}>
                Khớp nguyên văn quote:{" "}
                <b>{tk.ty_le_quote_khop != null ? `${(tk.ty_le_quote_khop * 100).toFixed(1)}%` : "—"}</b>
              </div>
            </div>

            <div
              style={{
                padding: "10px 12px",
                borderRadius: "8px",
                background: "var(--surface-subtle)",
                border: "1px solid var(--border-color)",
              }}
            >
              <div style={{ fontSize: "12px", color: "var(--text-muted)" }}>Sheet Can_xem (Cần người duyệt)</div>
              <div
                style={{
                  fontSize: "18px",
                  fontWeight: 700,
                  marginTop: "2px",
                  color: tk.so_can_xem > 0 ? "var(--semantic-warning)" : "var(--semantic-success)",
                }}
              >
                {tk.so_can_xem} dòng cần xem
              </div>
              <div style={{ fontSize: "12px", color: "var(--text-muted)" }}>
                Trong đó {tk.so_needs_review} yêu cầu gắn <code>needs_review</code>
              </div>
            </div>

            <div
              style={{
                padding: "10px 12px",
                borderRadius: "8px",
                background: "var(--surface-subtle)",
                border: "1px solid var(--border-color)",
              }}
            >
              <div style={{ fontSize: "12px", color: "var(--text-muted)" }}>Cờ bất thường / Làm rõ HSMT</div>
              <div style={{ fontSize: "15px", fontWeight: 700, marginTop: "4px" }}>
                <span style={{ color: "var(--danger)" }}>Chặn: {tk.so_co?.chan || 0}</span> •{" "}
                <span style={{ color: "var(--semantic-warning)" }}>Cần xem: {tk.so_co?.can_xem || 0}</span> •{" "}
                <span>TK: {tk.so_co?.tham_khao || 0}</span>
              </div>
              <div style={{ fontSize: "12px", color: "var(--text-muted)", marginTop: "2px" }}>
                Tổng cộng {resultView.co?.length || 0} cờ phát hiện
              </div>
            </div>

            <div
              style={{
                padding: "10px 12px",
                borderRadius: "8px",
                background: "var(--surface-subtle)",
                border: "1px solid var(--border-color)",
              }}
            >
              <div style={{ fontSize: "12px", color: "var(--text-muted)" }}>Checklist nộp thầu 3 tầng</div>
              <div style={{ fontSize: "14.5px", fontWeight: 700, marginTop: "4px" }}>
                <span style={{ color: "var(--danger)" }}>
                  C: {tk.checklist?.C_loai_thang || 0}
                </span>{" "}
                • A: {tk.checklist?.A_truoc_dong_thau || 0} • B: {tk.checklist?.B_doi_chieu_ky_hd || 0}
              </div>
              <div style={{ fontSize: "12px", color: "var(--text-muted)", marginTop: "2px" }}>
                C = Lỗi loại thẳng • A = Trước đóng thầu
              </div>
            </div>
          </div>

          {/* Thanh chuyển sub-tab xem nhanh */}
          <div style={{ display: "flex", gap: "8px", marginBottom: "12px", flexWrap: "wrap" }}>
            <button
              className={detailSubTab === "flags" ? "primary-btn sm-btn" : "secondary-btn sm-btn"}
              onClick={() => setDetailSubTab("flags")}
            >
              <ShieldAlert size={14} /> Cờ cảnh báo & Làm rõ ({resultView.co?.length || 0})
            </button>
            <button
              className={detailSubTab === "review" ? "primary-btn sm-btn" : "secondary-btn sm-btn"}
              onClick={() => setDetailSubTab("review")}
            >
              <AlertTriangle size={14} /> Dòng cần xem lại (
              {(resultView.needs_review_items?.length || 0) + (resultView.hang_doi_duyet?.length || 0)})
            </button>
            <button
              className={detailSubTab === "checklist" ? "primary-btn sm-btn" : "secondary-btn sm-btn"}
              onClick={() => setDetailSubTab("checklist")}
            >
              <CheckCircle size={14} /> Checklist 3 tầng ({resultView.checklist?.length || 0})
            </button>
          </div>

          {/* Sub-tab 1: Cờ cảnh báo */}
          {detailSubTab === "flags" && (
            <div className="file-results-wrap" style={{ maxHeight: "380px" }}>
              {(resultView.co || []).length === 0 ? (
                <p className="field-hint" style={{ padding: "12px" }}>
                  Không phát hiện cờ bất thường nào trong các khối đã quét.
                </p>
              ) : (
                <table className="file-results-table">
                  <thead>
                    <tr>
                      <th style={{ width: "95px" }}>Mức</th>
                      <th style={{ width: "170px" }}>Loại cờ</th>
                      <th>Giải thích & Đề xuất hỏi làm rõ CĐT</th>
                      <th style={{ width: "32%" }}>Nguyên văn [block_id]</th>
                    </tr>
                  </thead>
                  <tbody>
                    {(resultView.co || []).map((flag, idx) => (
                      <tr key={`${flag.block_id}_${idx}`}>
                        <td>
                          <span
                            style={{
                              padding: "2px 8px",
                              borderRadius: "999px",
                              fontSize: "11.5px",
                              fontWeight: 600,
                              background:
                                flag.muc === "chan"
                                  ? "var(--banner-err-bg)"
                                  : flag.muc === "can_xem"
                                  ? "var(--badge-unsaved-bg)"
                                  : "var(--surface-subtle)",
                              color:
                                flag.muc === "chan"
                                  ? "var(--banner-err-text)"
                                  : flag.muc === "can_xem"
                                  ? "var(--badge-unsaved-text)"
                                  : "var(--text-muted)",
                            }}
                          >
                            {flag.muc === "chan" ? "Chặn" : flag.muc === "can_xem" ? "Cần xem" : "Tham khảo"}
                          </span>
                        </td>
                        <td style={{ fontWeight: 600, fontSize: "12.5px" }}>{flag.loai_co_ten}</td>
                        <td style={{ fontSize: "12.5px" }}>
                          <div>{flag.giai_thich}</div>
                          {flag.de_xuat_lam_ro && (
                            <div style={{ color: "var(--primary)", marginTop: "4px" }}>
                              <b>Gợi ý làm rõ:</b> {flag.de_xuat_lam_ro}
                            </div>
                          )}
                        </td>
                        <td style={{ fontSize: "12px", color: "var(--text-muted)" }}>
                          <div>
                            <code>[{flag.block_id}]</code> {flag.nguon}
                          </div>
                          <div style={{ marginTop: "3px", fontStyle: "italic" }}>
                            "{flag.quote.slice(0, 260)}
                            {flag.quote.length > 260 ? "…" : ""}"
                          </div>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              )}
            </div>
          )}

          {/* Sub-tab 2: Dòng needs_review & khối nghi sót */}
          {detailSubTab === "review" && (
            <div className="file-results-wrap" style={{ maxHeight: "380px" }}>
              {(resultView.needs_review_items || []).length === 0 &&
              (resultView.hang_doi_duyet || []).length === 0 ? (
                <p className="field-hint" style={{ padding: "12px" }}>
                  Không có yêu cầu lệch quote hay khối nghi bỏ sót ưu tiên cao/trung bình.
                </p>
              ) : (
                <table className="file-results-table">
                  <thead>
                    <tr>
                      <th style={{ width: "130px" }}>Phân loại</th>
                      <th>Nội dung / Văn bản khối</th>
                      <th style={{ width: "28%" }}>Lý do cần kiểm tra</th>
                      <th style={{ width: "160px" }}>Nguồn [block_id]</th>
                    </tr>
                  </thead>
                  <tbody>
                    {(resultView.needs_review_items || []).map((yc) => (
                      <tr key={yc.id}>
                        <td>
                          <span style={{ color: "var(--danger)", fontWeight: 600, fontSize: "12px" }}>
                            Yêu cầu ({yc.id})
                          </span>
                        </td>
                        <td style={{ fontSize: "12.5px" }}>
                          <div>
                            <b>{yc.noi_dung}</b>
                          </div>
                          <div style={{ fontSize: "12px", color: "var(--text-muted)", fontStyle: "italic" }}>
                            "{yc.quote.slice(0, 220)}"
                          </div>
                        </td>
                        <td style={{ fontSize: "12px", color: "var(--semantic-warning)" }}>
                          {(yc.ly_do_xem_lai || []).join("; ")}
                        </td>
                        <td style={{ fontSize: "12px" }}>
                          <code>[{yc.block_id}]</code> {yc.nguon}
                        </td>
                      </tr>
                    ))}
                    {(resultView.hang_doi_duyet || []).map((h) => (
                      <tr key={`hd_${h.block_id}`}>
                        <td>
                          <span style={{ color: "var(--semantic-warning)", fontWeight: 600, fontSize: "12px" }}>
                            Khối nghi sót ({h.uu_tien})
                          </span>
                        </td>
                        <td style={{ fontSize: "12.5px" }}>{h.van_ban.slice(0, 260)}</td>
                        <td style={{ fontSize: "12px", color: "var(--text-muted)" }}>{h.ly_do}</td>
                        <td style={{ fontSize: "12px" }}>
                          <code>[{h.block_id}]</code> {h.nguon}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              )}
            </div>
          )}

          {/* Sub-tab 3: Checklist 3 tầng */}
          {detailSubTab === "checklist" && (
            <div>
              <div style={{ display: "flex", gap: "8px", marginBottom: "8px", alignItems: "center" }}>
                <span style={{ fontSize: "12.5px", color: "var(--text-muted)" }}>Lọc tầng:</span>
                {[
                  { key: "ALL", label: "Tất cả" },
                  { key: "C_loai_thang", label: "Tầng C (Loại thẳng)" },
                  { key: "A_truoc_dong_thau", label: "Tầng A (Trước đóng thầu)" },
                  { key: "B_doi_chieu_ky_hd", label: "Tầng B (Đối chiếu & Ký HĐ)" },
                ].map((opt) => (
                  <button
                    key={opt.key}
                    className={checklistFilter === opt.key ? "primary-btn sm-btn" : "secondary-btn sm-btn"}
                    onClick={() => setChecklistFilter(opt.key)}
                  >
                    {opt.label}
                  </button>
                ))}
              </div>
              <div className="file-results-wrap" style={{ maxHeight: "360px" }}>
                {filteredChecklist.length === 0 ? (
                  <p className="field-hint" style={{ padding: "12px" }}>
                    Chưa có mục checklist nào ở tầng đang chọn.
                  </p>
                ) : (
                  <table className="file-results-table">
                    <thead>
                      <tr>
                        <th style={{ width: "210px" }}>Tầng</th>
                        <th>Nội dung việc phải kiểm / chuẩn bị</th>
                        <th style={{ width: "140px" }}>Hình thức nộp</th>
                        <th style={{ width: "150px" }}>Khối nguồn</th>
                      </tr>
                    </thead>
                    <tbody>
                      {filteredChecklist.map((row, idx) => (
                        <tr key={`${row.block_id}_${idx}`}>
                          <td style={{ fontSize: "12px", fontWeight: 600 }}>
                            <span
                              style={{
                                color:
                                  row.tang === "C_loai_thang"
                                    ? "var(--danger)"
                                    : row.tang === "A_truoc_dong_thau"
                                    ? "var(--primary)"
                                    : "var(--text-main)",
                              }}
                            >
                              {TANG_LABELS[row.tang] || row.tang}
                            </span>
                          </td>
                          <td style={{ fontSize: "12.5px" }}>{row.noi_dung}</td>
                          <td style={{ fontSize: "12px", color: "var(--text-muted)" }}>
                            {row.hinh_thuc_nop || "—"}
                          </td>
                          <td style={{ fontSize: "12px" }}>
                            <code>[{row.block_id}]</code>
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                )}
              </div>
            </div>
          )}
        </div>
      )}

      {/* KHU VỰC 4: LIÊN THÔNG DỮ LIỆU GÓI THẦU SANG EXCEL KISORDOC */}
      {summary && (
        <div className="panel-card" style={{ marginBottom: 0 }}>
          <div
            style={{
              display: "flex",
              justifyContent: "space-between",
              alignItems: "center",
              flexWrap: "wrap",
              gap: "10px",
              marginBottom: "10px",
            }}
          >
            <div>
              <h3 style={{ margin: 0 }}>4. Đẩy Thông Tin Gói Thầu Sang Excel KisorDoc (Có Checkpoint Hoàn Tác)</h3>
              <p className="field-hint" style={{ marginTop: "4px" }}>
                Trích tự động Mã TBMT, Tên gói, Chủ đầu tư, Hình thức/Phương thức LCNT, QĐ phê duyệt HSMT, Danh mục hàng hóa... sang sheet trong <code>DATA_FOLDER</code> để sinh văn bản Word.
              </p>
            </div>
            <button className="secondary-btn sm-btn" onClick={loadTargets}>
              <RotateCw size={13} /> Quét lại file Excel
            </button>
          </div>

          <div
            style={{
              display: "grid",
              gridTemplateColumns: "repeat(auto-fit, minmax(210px, 1fr))",
              gap: "10px",
              alignItems: "end",
              marginBottom: "12px",
            }}
          >
            <div className="form-group" style={{ marginBottom: 0 }}>
              <label>File Excel đích (DATA_FOLDER)</label>
              <select
                className="text-input"
                value={targetFile}
                onChange={(e) => {
                  const f = e.target.value;
                  setTargetFile(f);
                  setExcelPreview(null);
                  const found = excelTargets.find((t) => t.file === f);
                  const s = found?.sheets.find((x) => x.name === "GoiThau") || found?.sheets[0];
                  setTargetSheet(s ? s.name : "");
                }}
              >
                {excelTargets.length === 0 && <option value="">(Chưa có file .xlsx trong DATA_FOLDER)</option>}
                {excelTargets.map((t) => (
                  <option key={t.file} value={t.file}>
                    {t.file}
                  </option>
                ))}
              </select>
            </div>

            <div className="form-group" style={{ marginBottom: 0 }}>
              <label>Sheet đích</label>
              <select
                className="text-input"
                value={targetSheet}
                onChange={(e) => {
                  setTargetSheet(e.target.value);
                  setExcelPreview(null);
                }}
              >
                {(excelTargets.find((t) => t.file === targetFile)?.sheets || []).map((s) => (
                  <option key={s.name} value={s.name}>
                    {s.name} ({s.columns.length} cột)
                  </option>
                ))}
              </select>
            </div>

            <div>
              <button
                className="secondary-btn"
                style={{ width: "100%", justifyContent: "center" }}
                onClick={handleLoadExcelPreview}
                disabled={loadingPreview || !targetFile || !targetSheet}
              >
                <FileSpreadsheet size={15} />
                {loadingPreview ? "Đang đối chiếu cột..." : "Xem trước các cột sẽ ghi"}
              </button>
            </div>
          </div>

          {excelPreview && (
            <div style={{ borderTop: "1px solid var(--border-color)", paddingTop: "12px" }}>
              {excelPreview.notes.length > 0 && (
                <div className="field-hint" style={{ marginBottom: "10px" }}>
                  {excelPreview.notes.join(" • ")}
                </div>
              )}

              <div className="file-results-wrap" style={{ maxHeight: "290px", marginBottom: "12px" }}>
                <table className="file-results-table">
                  <thead>
                    <tr>
                      <th style={{ width: "32%" }}>Cột trong {excelPreview.target_sheet}</th>
                      <th>Giá trị (có thể chỉnh sửa trước khi ghi)</th>
                      <th style={{ width: "54px" }}>Xóa</th>
                    </tr>
                  </thead>
                  <tbody>
                    {Object.entries(editedFields).map(([col, val]) => (
                      <tr key={col}>
                        <td style={{ fontWeight: 600, fontSize: "12.5px" }}>{col}</td>
                        <td>
                          <input
                            type="text"
                            className="text-input"
                            style={{ padding: "5px 8px", fontSize: "12.5px" }}
                            value={String(val ?? "")}
                            onChange={(e) =>
                              setEditedFields((prev) => ({
                                ...prev,
                                [col]: e.target.value,
                              }))
                            }
                          />
                        </td>
                        <td>
                          <button
                            className="secondary-btn sm-btn"
                            title="Bỏ không ghi cột này"
                            onClick={() =>
                              setEditedFields((prev) => {
                                const cp = { ...prev };
                                delete cp[col];
                                return cp;
                              })
                            }
                          >
                            <Trash2 size={12} />
                          </button>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>

              {/* Thêm cột khác trong sheet nếu cần */}
              <div
                style={{
                  display: "flex",
                  gap: "10px",
                  flexWrap: "wrap",
                  alignItems: "center",
                  justifyContent: "space-between",
                  marginBottom: "12px",
                }}
              >
                <div style={{ display: "flex", gap: "8px", alignItems: "center" }}>
                  <select
                    className="text-input"
                    style={{ width: "auto", padding: "5px 8px", fontSize: "12.5px" }}
                    value={newColToAdd}
                    onChange={(e) => setNewColToAdd(e.target.value)}
                  >
                    {excelPreview.sheet_columns
                      .filter((c) => c !== "TT" && !(c in editedFields))
                      .map((c) => (
                        <option key={c} value={c}>
                          + {c}
                        </option>
                      ))}
                  </select>
                  <button
                    className="secondary-btn sm-btn"
                    disabled={!newColToAdd}
                    onClick={() => {
                      if (!newColToAdd) return;
                      setEditedFields((prev) => ({ ...prev, [newColToAdd]: "" }));
                      const rem = excelPreview.sheet_columns.filter(
                        (c) => c !== "TT" && c !== newColToAdd && !(c in editedFields)
                      );
                      setNewColToAdd(rem[0] || "");
                    }}
                  >
                    <Plus size={12} /> Thêm cột
                  </button>
                </div>

                <div style={{ display: "flex", gap: "10px", alignItems: "center", flexWrap: "wrap" }}>
                  <select
                    className="text-input"
                    style={{ width: "auto", padding: "5px 8px", fontSize: "12.5px" }}
                    value={writeMode}
                    onChange={(e) => setWriteMode(e.target.value as "append" | "update")}
                  >
                    <option value="append">Thêm 1 dòng mới cuối bảng</option>
                    <option value="update">Cập nhật dòng trùng khóa (nếu có)</option>
                  </select>

                  {writeMode === "update" && (
                    <>
                      <select
                        className="text-input"
                        style={{ width: "auto", padding: "5px 8px", fontSize: "12.5px" }}
                        value={matchCol}
                        onChange={(e) => setMatchCol(e.target.value)}
                      >
                        {excelPreview.sheet_columns.map((c) => (
                          <option key={c} value={c}>
                            Khóa: {c}
                          </option>
                        ))}
                      </select>
                      <input
                        type="text"
                        className="text-input"
                        style={{ width: "160px", padding: "5px 8px", fontSize: "12.5px" }}
                        placeholder="Giá trị đối chiếu..."
                        value={matchVal}
                        onChange={(e) => setMatchVal(e.target.value)}
                      />
                    </>
                  )}

                  <button
                    className="primary-btn"
                    disabled={pushingExcel || Object.keys(editedFields).length === 0}
                    onClick={handlePushToKisorExcel}
                  >
                    <FileSpreadsheet size={15} />
                    {pushingExcel ? "Đang ghi Excel..." : "Xác nhận Đẩy Vào Excel"}
                  </button>
                </div>
              </div>

              {pushResult && (
                <div style={{ display: "flex", flexDirection: "column", gap: "8px" }}>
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
                        ✓ {pushResult.action === "updated" ? "Đã cập nhật" : "Đã thêm mới"} dòng{" "}
                        {pushResult.row_index}
                      </strong>{" "}
                      trong <code>{pushResult.file}</code> ({pushResult.sheet}) —{" "}
                      {pushResult.written_columns.length} cột đã ghi.
                    </span>
                    {pushResult.checkpoint_id && (
                      <button
                        type="button"
                        className="secondary-btn sm-btn"
                        disabled={undoing}
                        onClick={async () => {
                          setUndoing(true);
                          try {
                            await onUndoCheckpoint(pushResult.checkpoint_id!);
                            setPushResult(null);
                          } finally {
                            setUndoing(false);
                          }
                        }}
                      >
                        <RotateCcw size={13} /> Hoàn tác 1 click
                      </button>
                    )}
                  </div>
                  {(pushResult.warnings || []).map((w, idx) => (
                    <div
                      key={idx}
                      style={{
                        fontSize: "12.5px",
                        color: "#b45309",
                        background: "rgba(245, 158, 11, 0.1)",
                        border: "1px solid rgba(245, 158, 11, 0.35)",
                        borderRadius: "8px",
                        padding: "8px 12px",
                      }}
                    >
                      ⚠️ {w}
                    </div>
                  ))}
                </div>
              )}
            </div>
          )}
        </div>
      )}
    </div>
  );
}
