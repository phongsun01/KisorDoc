# Kế hoạch tích hợp phân hệ Bóc tách E-HSMT (`eliteDesk/bid_core`) vào KisorDoc

- **Ngày lập:** 16/12/2026
- **Nguồn tham chiếu:** `docs/eliteDesk-main/` (`bid_core/parser/`, `bid_core/extract/`, `references/`, `skills/hsmt-analyze/`), `docs/plan-ai-integration.md`
- **Mục tiêu:** Đưa năng lực đọc, chia 6 chunk, bóc tách yêu cầu/TSKT có kiểm chứng `quote`, gắn cờ bất thường và xuất `TSKT_SO_SANH.xlsx` / `TOM_TAT.html` vào KisorDoc Desktop & FastAPI theo mô hình **tab riêng (`Bóc tách HSMT`)**, dùng lại toàn bộ hạ tầng BYOK (`kisorlib/ai_client.py`), DPAPI Vault và `_require_loopback` sẵn có.

---

## Tổng quan lộ trình (4 Giai đoạn)

| Giai đoạn | Nội dung chính | Dùng AI Key | Trạng thái |
|---|---|---|---|
| **GĐ 1 — Nền tảng Parser & Chia lô (Offline)** | Đưa `bid_core/parser/` + phần tất định của `bid_core/extract/` vào KisorDoc; API `/hsmt/parse`, `/hsmt/prepare` | Không cần | ✅ Hoàn thành |
| **GĐ 2 — Bóc tách AI theo lô (BYOK) & Kiểm chứng** | Nối vòng lặp LLM qua `kisorlib/ai_client.py` (Gemini / DeepSeek / Ollama...), kiểm schema + `quote` + độ phủ, tự sửa 1–2 vòng | Có (hoặc Ollama) | ✅ Hoàn thành |
| **GĐ 3 — Tổng hợp, Cờ, Checklist & Desktop UI** | Endpoint `/hsmt/check`, xuất `TSKT_SO_SANH.xlsx` & `TOM_TAT.html`; thêm tab `Bóc tách HSMT` + nút nối từ tab `Mua sắm công` | Tùy chọn | ✅ Hoàn thành |
| **GĐ 4 — Liên thông KisorDoc & Kiểm thử thật** | Đẩy dữ liệu TSKT/yêu cầu sang Excel KisorDoc (có Checkpoint); test tự động + thử thật trên 2–3 gói E-HSMT thực tế | Có | ✅ Hoàn thành (`v5.11.0`) |

---

## Kiến trúc tích hợp

```mermaid
flowchart TD
    subgraph Desktop ["KisorDoc Desktop (Tauri + React/Vite)"]
        MSC["Tab: Mua sắm công<br>(Tra cứu PL/IB → Nút 'Mở ở Bóc tách HSMT')"]
        HSMT_UI["Tab mới: Bóc tách HSMT<br>(Chọn gói, xem 6 chunk, chạy AI từng lô, xem Cờ/Checklist)"]
        BRIDGE["Tauri Commands / HTTP Loopback"]
    end

    subgraph Backend ["KisorDoc API (FastAPI 127.0.0.1:8000)"]
        API["Endpoints /hsmt/* (_require_loopback)"]
        SVC["kisorlib/hsmt_service.py<br>(Điều phối Parse → Prepare → AI Loop → Check)"]
        CORE["bid_core (parser + extract tất định)<br>Kiểm quote, độ phủ, cờ, checklist, xuất Excel/HTML"]
        OCR["kisorlib/ocr_offline.py<br>(pypdfium2 render → WinRT OCR cho trang scan)"]
        AI["kisorlib/ai_client.py + ai_extract._extract_json_object<br>(call_ai + bóc JSON + đo token/chi phí)"]
        SNAP["kisorlib/msc_client.py + checkpoint.py<br>(list_excel_targets / write_msc_to_excel + Undo)"]
    end

    MSC -->|Truyền mã IB / thư mục| HSMT_UI
    HSMT_UI <--> BRIDGE
    BRIDGE <-->|HTTP Loopback + X-AI-API-Key| API
    API --> SVC
    SVC --> CORE
    CORE -.->|Fallback khi trang_khong_chu| OCR
    SVC --> AI
    SVC --> SNAP
```

---

## Nguyên tắc kỹ thuật & bảo mật

1. **Giấy phép thư viện:** Chỉ bổ sung `pypdfium2>=4.30` (Apache-2.0/BSD) và `jsonschema>=4.22` (MIT) vào `requirements.txt`. Không dùng `pymupdf` (AGPL).
2. **Loopback & BYOK:** Mọi endpoint `/hsmt/*` bắt buộc qua `_require_loopback(request)`. API Key chỉ nhận qua header `X-AI-API-Key`, không lưu vào đĩa phía Python, không ghi log.
3. **Cảnh báo dữ liệu nhạy cảm & chi phí:** Trước khi chạy AI cho cả gói, bắt buộc hiển thị:
   - Số lô cần chạy, ước tính ký tự/token và chi phí dự kiến;
   - Cảnh báo nếu đang dùng Cloud Provider (gợi ý chuyển sang **Ollama local** nếu là gói nhạy cảm).
4. **Không bỏ qua lớp kiểm chứng tất định:** Mọi JSON do `ai_client.py` trả về đều phải đi qua `save_lo()` để kiểm JSON Schema, khớp `quote` với `block_id`, và cảnh báo độ phủ. Dòng không khớp hoặc độ tin cậy thấp bắt buộc giữ `needs_review = true`.
5. **Tách khỏi `bid_core/law` (tạm thời):** Nếu chưa đưa submodule `vendor/law-wiki-bidding-v2` vào KisorDoc, giữ cơ chế fallback sẵn có của `co.py` (`"chưa kiểm được căn cứ"`), bổ sung kho luật ở bước mở rộng sau.
6. **Quy ước lưu trữ (`JSON + Excel` theo gói trước, `SQLite` để mở rộng sau):**
   - File `.md` (`_parsed/extract/lo/*.md`) **chỉ dùng làm dữ liệu trung gian đầu vào** cho LLM đọc theo lô, không dùng để lưu kết quả cuối.
   - Ở GĐ 1–4, toàn bộ kết quả có cấu trúc lưu gọn theo từng thư mục gói tại `_parsed/extract/llm/*.json` và `_parsed/extract/ket_qua.json`, kèm file xuất cho người dùng là `TSKT_SO_SANH.xlsx` và `TOM_TAT.html` (dễ mở lại qua `GET /hsmt/result`, dễ sao lưu/xóa theo gói).
   - Việc lập chỉ mục CSDL **SQLite** (tham chiếu `bid_core/schema.sql`) để quản lý lịch sử nhiều gói, lưu quyết định duyệt `Can_xem` và tìm kiếm toàn văn chéo các gói sẽ đặt ở phần **Mở rộng sau GĐ 4**.

---

## Chi tiết từng Giai đoạn

### Giai đoạn 1 — Đưa lõi `bid_core` vào KisorDoc & API Parse/Prepare (Offline)

**Mục tiêu:** Chạy được bước đọc E-HSMT, chia 6 chunk, nhận diện phương pháp đánh giá và chia lô ngay trên backend KisorDoc mà chưa cần gọi AI.

- [x] **1.1. Đóng gói module lõi & dependencies:**
  - [x] Cập nhật `requirements.txt`: thêm `pypdfium2>=4.30`, `jsonschema>=4.22`.
  - [x] Đưa `bid_core/parser/`, `bid_core/extract/` và các file tham chiếu cần thiết (`bid_core/references/hsmt_extract.schema.json`, `bid_core/references/trich-yeu-cau.md`) vào cấu trúc gói Python của KisorDoc.
  - [x] Xử lý trường hợp `bid_core.law` không có dữ liệu `law-wiki-bidding-v2` tại runtime để `co.py` chạy an toàn với fallback `"chưa kiểm được căn cứ"`.
- [x] **1.2. Tạo lớp dịch vụ `kisorlib/hsmt_service.py` (kèm tận dụng OCR Offline sẵn có):**
  - [x] `parse_hsmt_package(pkg_dir: str, lots: list[str] | None = None, ocr_fallback: bool = True)`: gọi `parse_package` + `write_outputs`, trả tóm tắt số tài liệu, cảnh báo `can_ocr`, danh sách phần/lô, số khối theo 6 chunk và số dòng `SpecRow`.
  - [x] **Tận dụng `kisorlib/ocr_offline.py` cho PDF scan:** Thay vì dừng hẳn khi gặp tài liệu/trang không có lớp chữ (`can_ocr` / `trang_khong_chu`) như `eliteDesk` gốc, cho phép tùy chọn dùng `pypdfium2` render các trang thiếu chữ ra ảnh tạm rồi đẩy qua `run_winrt_ocr_on_images()` (kèm kiểm tra gói tiếng Việt bằng `check_winrt_ocr_vi()`) để tạo `Block` văn bản và đọc tiếp.
  - [x] `prepare_hsmt_batches(pkg_dir: str, ngan_sach: int = 30_000)`: gọi `prepare()`, trả `phuong_phap_danh_gia`, `pham_vi_mvp`, danh sách các lô (`lo/*.md`), trạng thái lô nào đã có kết quả trong `llm/*.json` và ước tính token cho các lô chưa chạy.
- [x] **1.3. Thêm endpoint vào `api.py` (`_require_loopback`):**
  - [x] `POST /hsmt/parse` — parse thư mục gói E-HSMT (có cờ `ocr_fallback` cho trang scan).
  - [x] `POST /hsmt/prepare` — chia lô và trả manifest + ước tính token.
- [x] **1.4. Kiểm thử GĐ 1:**
  - [x] Viết unit test `tests/test_hsmt_service.py` cho GĐ 1 (`parse`, `ocr_fallback` + WinRT OCR thật, `prepare`, fallback thiếu `law-wiki`, `/hsmt/parse`, `/hsmt/prepare`, `_require_loopback`) & chạy `pytest` toàn repo pass 100% (320 passed).

**Tiêu chí xong GĐ 1:** Gọi `/hsmt/parse` và `/hsmt/prepare` trên một bộ E-HSMT thật (có PDF webform + `File_IB*.zip`) tạo được `_parsed/` và các file lô `lo/*.md`; nếu gặp PDF scan thì xử lý được qua fallback `run_winrt_ocr_on_images()` (hoặc trả cảnh báo rõ khi máy chưa có gói OCR `vi-VN` / người dùng tắt OCR).

---

### Giai đoạn 2 — Cầu nối AI BYOK theo lô (`kisorlib/ai_client.py` ↔ `save_lo`)

**Mục tiêu:** Tự động hóa bước đọc từng lô bằng model người dùng đã cấu hình trong tab Cài đặt (Gemini / DeepSeek / Groq / OpenAI-compatible / Ollama).

- [x] **2.1. Adapter gọi AI cho từng lô trong `kisorlib/hsmt_service.py`:**
  - [x] Đọc nội dung hướng dẫn `bid_core/references/trich-yeu-cau.md` + schema `bid_core/references/hsmt_extract.schema.json` làm system/instruction prompt (kèm chế độ API tự động).
  - [x] Đọc nội dung file `_parsed/extract/lo/<lo_id>.md` làm user prompt.
  - [x] Gọi `call_ai(...)` từ `kisorlib/ai_client.py` và **tái sử dụng trực tiếp `_extract_json_object()` từ `kisorlib/ai_extract.py`** để gỡ fence ` ```json ... ``` ` / tách object JSON sạch trước khi đưa vào `save_lo()`.
- [x] **2.2. Vòng lặp tự sửa (Self-correction tối đa 1–2 lần):**
  - [x] Gọi `save_lo(pkg_dir, lo_id, parsed_json)`:
    - Nếu lỗi cú pháp JSON, lỗi JSON Schema, có `quote` không khớp nguyên văn (tự gửi kèm nguyên văn thật của `[block_id]` liên quan để LLM sửa) hoặc sót `khoi_da_doc` → gửi lại lỗi cụ thể cho `call_ai()` yêu cầu sửa rồi gọi lại `save_lo()`.
    - Giữ lại `best_saved` nếu lần thử sửa sau vô tình làm hỏng JSON; cộng dồn thống kê `prompt_tokens`, `completion_tokens`, `estimated_cost_usd` và `attempts_log`.
- [x] **2.3. Chạy bất đồng bộ / theo lô để tránh timeout HTTP:**
  - [x] Endpoint `POST /hsmt/extract-batch` (`_require_loopback`, nhận `X-AI-API-Key` qua header, hỗ trợ bỏ qua lô đã chạy khi `force=False` để Dừng/Tiếp tục mượt mà).

**Tiêu chí xong GĐ 2:** Chạy thành công `extract-batch` trên đủ các lô của 1 gói E-HSMT bằng Gemini hoặc Ollama; kết quả được `save_lo()` chấp nhận, ghi xuống `_parsed/extract/llm/*.json` và báo đúng token/chi phí.

---

### Giai đoạn 3 — Tổng hợp, Kiểm tra, Xuất báo cáo & Giao diện Desktop

**Mục tiêu:** Hoàn chỉnh tab **`Bóc tách HSMT`** trên KisorDoc Desktop để người dùng thao tác trọn vẹn không cần dòng lệnh.

- [x] **3.1. Endpoint tổng hợp & mở kết quả trong `api.py`:**
  - [x] `POST /hsmt/check` — gọi `bid_core.extract.check(pkg_dir)` qua `check_and_export_hsmt()`, trả thống kê: phương pháp đánh giá, số yêu cầu/thông số, tỷ lệ khớp quote, số dòng `Can_xem`, số cờ (`chan`, `can_xem`, `tham_khao`), checklist A/B/C và đường dẫn tới `ket_qua.json`, `TSKT_SO_SANH.xlsx`, `TOM_TAT.html`.
  - [x] `GET /hsmt/result?pkg_dir=...` — đọc lại `ket_qua.json` (kèm cờ `has_parsed`, `has_prepared`, `parsed_summary`) để khôi phục ngay trạng thái trên UI khi chọn lại thư mục gói đã từng chạy.
- [x] **3.2. Thiết kế tab mới `Bóc tách HSMT` (`tabId = "hsmt"`) trong `desktop/src/App.tsx` & `desktop/src/components/HsmtTab.tsx` (kèm Tauri commands Rust):**
  - [x] **Khu vực 1 — Chọn gói & Parse:** Chọn thư mục gói E-HSMT (dialog Tauri), tùy chọn bật/tắt WinRT OCR fallback & cỡ lô (`ngan_sach`), nút **Phân tích cấu trúc & Chia lô (Offline)** → hiện Mã TBMT, Phương pháp đánh giá, Phạm vi MVP, 6 chunk (số khối), dòng TSKT thô và cảnh báo.
  - [x] **Khu vực 2 — Bóc tách AI theo lô:** Hiện danh sách lô, trạng thái từng lô (`Chưa chạy` / `Đã có kết quả` / `Đang chạy` / `Lỗi`), ước tính token/chi phí, hộp thoại cảnh báo bảo mật Cloud AI, nút **Chạy AI các lô chưa có**, **Chạy lại** từng lô và nút **Dừng sau lô đang chạy**.
  - [x] **Khu vực 3 — Xem kết quả & Xuất file:**
    - 4 thẻ tổng quan: Yêu cầu/Thông số & tỷ lệ khớp quote, dòng `Can_xem`, Cờ `Chặn` / `Cần xem` / `Tham khảo`, Checklist tầng C / A / B.
    - 3 bảng xem nhanh ngay trên app: **Cờ cảnh báo & Làm rõ**, **Dòng cần xem lại (`needs_review` & khối nghi sót)**, và **Checklist 3 tầng** (có bộ lọc tầng C/A/B).
    - Nút **Mở `TSKT_SO_SANH.xlsx`**, **Mở `TOM_TAT.html`**, mở biểu mẫu HSMT phụ (nếu có) và **Thư mục kết quả**.
- [x] **3.3. Nối mạch từ tab `Mua sắm công` (`msc`):**
  - [x] Sau khi tra cứu xong mã `IB...` / `PL...` trên tab `Mua sắm công`, thêm nút **"Mở ở Bóc tách HSMT"** chuyển thẳng sang tab `hsmt` kèm gợi ý mã gói.

**Tiêu chí xong GĐ 3:** Người dùng thao tác trọn luồng trên Desktop App từ chọn thư mục → Parse → Chạy AI → Xem cờ/checklist → Mở file Excel `TSKT_SO_SANH.xlsx` và `TOM_TAT.html`.

---

### Giai đoạn 4 — Liên thông KisorDoc & Kiểm thử nghiệm thu

**Mục tiêu:** Đảm bảo chất lượng kỹ thuật, không làm vỡ tính năng cũ của KisorDoc và có thể tận dụng dữ liệu E-HSMT cho luồng sinh Word (nếu cần).

- [x] **4.1. Liên thông dữ liệu sang Excel KisorDoc (tái sử dụng hạ tầng `ai_extract` & `msc_client`):**
  - [x] Map thông tin chung gói thầu từ `ket_qua.json` / `package.json` (Mã TBMT, Tên gói, Chủ đầu tư, Địa chỉ CĐT, QĐ phê duyệt HSMT, Nguồn vốn, Hình thức/Phương thức LCNT, Hình thức HĐ, Thời gian thực hiện HĐ, Giá/Bảo đảm/Tạm ứng, Phần & Danh mục hàng hóa Chương V) qua `preview_hsmt_to_excel_fields()` và endpoint `POST /hsmt/excel-preview`.
  - [x] **Tái sử dụng các hàm chuẩn hóa có sẵn** qua `_postprocess_fields()` (`_clean_price_value`, `_clean_date_value`, `_clean_mst_value`, `clean_text_whitespace`, `number_to_vietnamese_words`).
  - [x] **Tái sử dụng luồng Preview → Confirm → Checkpoint → Ghi Excel** qua `list_excel_targets()` và `write_msc_to_excel()` (`kisorlib/msc_client.py` + `kisorlib/checkpoint.py`) ngay ở Khu vực 4 của `HsmtTab.tsx` kèm nút Hoàn tác 1 click.
- [x] **4.2. Kiểm thử tự động (`pytest` + `cargo check` + `npm run build`):**
  - [x] Hoàn thiện `tests/test_hsmt_service.py` (12 bài test bao phủ GĐ 1 → GĐ 4, gồm test đẩy Excel + Hoàn tác trùng 100% byte gốc & chặn non-loopback `403` cho toàn bộ `/hsmt/*`).
  - [x] Đảm bảo toàn bộ test suite cũ của KisorDoc vẫn pass 100% (**`327 passed`**), `npm run build` và `cargo check` pass sạch.
- [x] **4.3. Kiểm chứng chạy thật:**
  - [x] Chạy thử thực tế trên **3 bộ E-HSMT thật** (`IB2600617857` — đơn lô 391 dòng TSKT; `IB2600622133` — đơn lô 79 dòng TSKT; `IB2600622367` — 2 phần/lô 118 dòng TSKT) đối chiếu trực tiếp với `DuLieuMuaSam.xlsx` (`GoiThau` & `KHLCNT`).
  - [x] Ghi nhận: tỷ lệ khớp `quote` **100% (`1.0`)** trên cả 3 gói (`594`, `260`, `315` yêu cầu), thời gian xử lý trọn luồng parse + prepare + check + xuất Excel/HTML + map cột `2.09s – 3.52s`/gói, file `TSKT_SO_SANH.xlsx` đủ 6 sheet chuẩn mở sạch trên `openpyxl`, map tự động `15–16` cột `GoiThau` (`QĐ phê duyệt HSMT`: `296/QĐ-BV PCK`, `3619/QĐ-BVBĐ-KD&ĐT`, `Hình thức LCNT`: `Đấu thầu rộng rãi`...).
  - [x] Cập nhật `VERSION` (`5.11.0`) và `CHANGELOG.md`.

---

## Rủi ro cần theo dõi khi triển khai

1. **Giới hạn context & chất lượng JSON của model nhỏ:** Model nhẹ/Ollama nhỏ có thể trích thiếu hoặc sai cấu trúc JSON với lô `30.000` ký tự. *Giải pháp:* cho phép cấu hình `ngan_sach` ký tự/lô (mặc định `30_000`, giảm xuống `15_000–20_000` nếu dùng Ollama local).
2. **File `.doc` cũ trong `File_IB*.zip`:** `bid_core/parser` chưa đọc trực tiếp `.doc` nhị phân (trừ khi có bản `.docx` trong `chuyen_doi/`). *Giải pháp:* hiển thị cảnh báo rõ trên UI danh sách file `khong_ho_tro` / `can_ocr` ngay sau bước Parse để người dùng chuyển sang `.docx` trước khi chạy AI.

---

## Mở rộng sau Giai đoạn 4 (Backlog HSMT)

- [ ] **Chỉ mục SQLite quản lý nhiều gói (`bid_core/schema.sql`):** Lập chỉ mục các gói đã bóc vào SQLite cục bộ để xem danh sách lịch sử gói ngay khi mở app, lưu bền vững quyết định duyệt cột I sheet `Can_xem` (`duyet.py`) và tìm kiếm toàn văn thông số kỹ thuật / cờ bất thường xuyên suốt các gói cũ.
- [ ] **Tích hợp kho luật `law-wiki-bidding-v2` (`bid_core/law`):** Đóng gói kèm dữ liệu Điều/khoản hiệu lực để `co.py` tự động điền nguyên văn và kiểm trạng thái hiệu lực căn cứ pháp lý cho các cờ bất thường.

---

## Nhật ký cập nhật tiến độ

| Ngày | Giai đoạn | Mục hoàn thành | Ghi chú |
|---|---|---|---|
| 16/12/2026 | — | Lập kế hoạch tích hợp Bóc tách E-HSMT vào KisorDoc (`docs/plan-hsmt-integration.md`) | Đã bổ sung quy ước lưu trữ JSON/Excel, fallback WinRT OCR và tái sử dụng `_extract_json_object` / `write_msc_to_excel` |
| 16/12/2026 | GĐ 1 | Hoàn thành đóng gói `bid_core/`, `kisorlib/hsmt_service.py` (kèm fallback `pypdfium2` + WinRT OCR), endpoint `POST /hsmt/parse` & `POST /hsmt/prepare`, `tests/test_hsmt_service.py` | Toàn bộ test suite pass (`320 passed`) |
| 16/12/2026 | GĐ 2 | Hoàn thành `extract_hsmt_batch()` (BYOK `call_ai` + `_extract_json_object` + vòng tự sửa JSON/Schema/`quote`/`khoi_da_doc` + giữ `best_saved` + cache `force=False`) & endpoint `POST /hsmt/extract-batch` | Toàn bộ test suite pass (`325 passed`) |
| 16/12/2026 | GĐ 3 | Hoàn thành `check_and_export_hsmt()`, `get_hsmt_result()`, `POST /hsmt/check`, `GET /hsmt/result`, 5 Tauri commands Rust, component `HsmtTab.tsx` & nút nối từ tab `Mua sắm công` | `pytest` (`326 passed`), `npm run build` & `cargo check` pass sạch |
| 16/12/2026 | GĐ 4 | Hoàn thành `preview_hsmt_to_excel_fields()`, `POST /hsmt/excel-preview`, Khu vực 4 Đẩy vào Excel + Hoàn tác 1 click trên `HsmtTab.tsx`, kiểm chứng trên 3 gói E-HSMT thật (`IB2600617857`, `IB2600622133`, `IB2600622367`), nâng `VERSION` lên `5.11.0` & cập nhật `CHANGELOG.md` | `pytest` (`327 passed`), `npm run build` & `cargo check` pass sạch |
