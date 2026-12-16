# Kế hoạch nâng cấp KisorDoc: Làm sạch dữ liệu, Tích hợp AI (BYOK) & Trợ lý Template

- **Ngày lập:** 11/12/2026 (Cập nhật rút gọn còn 3 đợt triển khai trọng tâm + Backlog)
- **Tham chiếu kiến trúc:** `docs/docs-reverse-rainyai/`, `docs/docs-reverse-phan-mem-ho-tro-van-phong/` & `docs/docs-reverse-chuan-hoa-the-thuc/`
- **Mục tiêu:** Giải quyết dứt điểm các bài toán sát lõi sinh hồ sơ đấu thầu của KisorDoc theo thứ tự **dùng được ngay sau từng đợt**, không ôm đồm thành bộ phần mềm văn phòng cồng kềnh.

---

## Tổng quan tiến độ (3 Đợt trọng tâm — tách 2A & 2B)

| Đợt | Nội dung chính | Yêu cầu API Key | Trạng thái |
|---|---|---|---|
| **Đợt 1** | Làm sạch Excel offline + Hệ thống Checkpoint/Undo (nền tảng ghi file an toàn) | Không cần | ✅ Hoàn thành (`v5.7.0`) |
| **Đợt 2A** | Nền tảng BYOK (DPAPI Vault + AI Client đa provider + Đo token/chi phí + Cảnh báo cloud) | Có (hoặc Ollama local) | ✅ Hoàn thành (`v5.8.0`) |
| **Đợt 2B** | OCR Offline (WinRT) + Đọc PDF/Ảnh đẩy vào Excel + Rà soát dữ liệu gói | Có (hoặc Ollama local) | ✅ Hoàn thành (`v5.9.0`) |
| **Đợt 3** | Trợ lý Template `.docx` (sửa lỗi Jinja2, chuyển `.docx` → Template) + Chuẩn hóa NĐ 30 & Soát chính tả offline | Tùy chọn | ✅ Hoàn thành (`v5.10.0`) |
| **Để sau** | Backlog: Chat Agent, công cụ PDF độc lập, so sánh `.docx`, tìm kiếm toàn văn, UX Dock/Live COM | — | ⏸️ Chờ sau Đợt 3 |

> [!NOTE]
> **Đã loại bỏ khỏi phạm vi (Out of Scope):** Tính năng **mã hóa tệp AEAD (Argon2 + ChaCha20-Poly1305)** bị bỏ hẳn vì hồ sơ đấu thầu không cần mã hóa kiểu này, rủi ro quên mật khẩu sẽ làm mất vĩnh viễn hồ sơ.

---

## Kiến trúc tổng thể (Đợt 1 → Đợt 3)

```mermaid
flowchart TD
    subgraph Desktop ["KisorDoc Desktop (Tauri + React/Vite)"]
        UI["React UI<br>(Cài đặt AI / Công cụ / Tạo hồ sơ)"]
        VAULT["Rust DPAPI Vault<br>(Mã hóa API Key -> ai_vault.dat)"]
        BRIDGE["Tauri Commands<br>(ai_settings, excel_clean, ai_extract, checkpoint)"]
    end

    subgraph Backend ["KisorDoc API (FastAPI 127.0.0.1:8000 - Loopback)"]
        SNAP["kisorlib/checkpoint.py<br>(Sao lưu & Hoàn tác 1 click)"]
        CLEAN["kisorlib/excel_cleaner.py<br>(Làm sạch & chuẩn hóa Excel offline)"]
        ORCH["kisorlib/ai_client.py<br>(Gemini / DeepSeek / Groq / Ollama + Đo token)"]
        FEAT["kisorlib/ai_extract.py & ai_template.py<br>(Đọc PDF/Ảnh, Rà soát gói, Sửa Template, NĐ 30)"]
    end

    LLM["AI Provider (BYOK)<br>Cloud LLM hoặc Ollama Local"]

    UI <--> BRIDGE
    BRIDGE --> VAULT
    BRIDGE <-->|HTTP Loopback + X-AI-API-Key| ORCH
    BRIDGE <-->|HTTP Loopback| CLEAN
    CLEAN --> SNAP
    FEAT --> SNAP
    ORCH <--> LLM
    ORCH <--> FEAT
```

---

## Nguyên tắc kỹ thuật & bảo mật đã chốt trước khi code

1. **BYOK & Loopback tuyệt đối:** Không có server trung gian; toàn bộ endpoint `/ai/*`, `/excel/*`, `/checkpoints/*` bắt buộc đi qua `_require_loopback`. API Key chỉ truyền qua header `X-AI-API-Key` trong bộ nhớ, tuyệt đối không ghi log.
2. **Bảo vệ API Key bằng Windows DPAPI (`ai_vault.rs`):** Mã hóa bằng `CryptProtectData` với entropy riêng (`KisorDoc.Desktop.AiKeyVault.v1`). **Ghi chú bắt buộc trên UI:** *Key mã hóa gắn với tài khoản Windows hiện tại; đổi máy hoặc đổi tài khoản Windows sẽ cần nhập lại key.*
3. **Checkpoint / Undo & Mặc định xác nhận trước khi ghi:**
   - Mọi thao tác sửa `.xlsx` / `.docx` đều chụp bản sao lưu trước khi ghi và **mặc định bật hộp thoại xem trước & xác nhận** (ai muốn chạy nhanh có thể tự tắt trong Cài đặt).
   - Lưu thêm dấu vết (`mtime` / `sha256`) của file ngay sau khi công cụ ghi xong; khi bấm **Hoàn tác**, nếu phát hiện file đã bị người dùng sửa tay mới hơn bản sao lưu thì **cảnh báo rõ và yêu cầu xác nhận** trước khi ghi đè.
   - Thư mục lưu checkpoint do người dùng kiểm soát (mặc định trong thư mục cấu hình có thể mở thẳng), giới hạn dung lượng/số bản và có nút **Xóa toàn bộ bản sao lưu** (vì bản sao lưu chứa dữ liệu hồ sơ nhạy cảm).
4. **Cảnh báo dữ liệu nhạy cảm nhất quán:** Với hồ sơ đấu thầu (nhất là hồ sơ bệnh viện chứa tên nhà thầu, MST, giá), **hiển thị cảnh báo rõ mỗi lần gửi file lên cloud LLM** (không ẩn vĩnh viễn sau một lần xác nhận) và gợi ý chuyển sang **Ollama local** nếu không muốn dữ liệu rời khỏi máy.
5. **Kiểm soát chi phí & giới hạn file:** Giới hạn kích thước/số trang file gửi lên AI (mặc định tối đa `15 MB` / `20 trang`, có thể chỉnh) và hiển thị **số token + chi phí ước tính** sau mỗi lượt gọi.
6. **Bản quyền thư viện PDF (tránh AGPL):** Không dùng `pymupdf` (giấy phép **AGPL** gây vướng nếu sau này đóng gói phát hành/thương mại); ưu tiên thư viện giấy phép mở thân thiện như `pypdf` / `pdfplumber` (MIT/BSD) để đọc text PDF điện tử.
7. **Bắt buộc kiểm chứng chạy thật & phát hành từng đợt:** Không coi là xong nếu mới chỉ qua unit test giả lập — mỗi đợt đều có mục **thử thật trên file/gói thật**, sau đó nâng `VERSION`, ghi `CHANGELOG.md`, tạo tag và đẩy lên GitHub.

---

## Đợt 1 — Làm sạch Excel Offline & Hệ thống Checkpoint/Undo

> *Mục tiêu: Không cần API Key, sửa ngay các lỗi đã gặp thực tế (ô giá dạng chuỗi `"2.521.105.560"` gây lỗi `|float`, ngày tháng lộn xộn, dòng trùng) và dựng nền tảng sao lưu/hoàn tác dùng chung cho mọi đợt sau.*

### 1.1. Hệ thống Checkpoint / Hoàn tác (`kisorlib/checkpoint.py`)
- [x] Tạo `kisorlib/checkpoint.py`:
  - `create_checkpoint(paths, label, backup_dir)`: chụp nguyên file gốc `.xlsx`/`.docx` kèm metadata (`timestamp`, `label`, `files`, `size_bytes`, và ghi nhận `post_write_mtime` / `post_write_sha256` sau khi ghi).
  - `restore_checkpoint(checkpoint_id, force=False)`: kiểm tra nếu file trên đĩa mới hơn hoặc đã bị sửa tay khác với thời điểm sau khi ghi thì trả cảnh báo yêu cầu xác nhận (`force=True`) trước khi ghi đè; báo lỗi rõ nếu file đang mở trong Excel/Word (`PermissionError`).
  - `list_checkpoints()`, `delete_checkpoint(id)`, `clear_all_checkpoints()`, tự cắt tỉa theo giới hạn số bản/dung lượng (mặc định giữ 10 bản hoặc tối đa `100 MB`).
- [x] Thêm `GET /checkpoints`, `POST /checkpoints/{id}/undo`, `DELETE /checkpoints/{id}` và `DELETE /checkpoints` (`_require_loopback`) vào `api.py`.
- [x] Thêm mục quản lý **Bản sao lưu (Checkpoint)** trong tab **Cài đặt** (xem dung lượng đang chiếm, mở thư mục chứa, nút **Xóa tay**).

### 1.2. Công cụ Làm sạch & Chuẩn hóa Excel Offline (`kisorlib/excel_cleaner.py`)
- [x] Tạo `kisorlib/excel_cleaner.py` hỗ trợ chạy **xem trước (dry-run)** rồi mới **áp dụng** (tự chụp checkpoint trước khi ghi):
  - Ép kiểu số thực cho các cột giá có mẫu rõ ràng (VD `"2.521.105.560"` / `"2,521,105,560 đ"` → số nguyên/thực chuẩn, giải quyết triệt để lỗi `|float`).
  - Xóa khoảng trắng thừa đầu/cuối/kép trong ô text, phát hiện dòng/cột trống rác và phát hiện dòng trùng lặp theo cột khóa (VD `GoiThau_ID`, `Đăng tải TBMT`).
  - Chuẩn hóa ngày tháng có mẫu rõ ràng (VD `2026-04-03`, `31/03/2026`) về `dd/MM/yyyy`, chuẩn hóa SĐT (10 số), CCCD (12 số), mã số thuế.
  - **Nguyên tắc xử lý ô mơ hồ:** Với các giá trị mơ hồ không chắc định dạng (VD ngày `03/04/2026` khi cột lẫn định dạng US/VN, hoặc số `"1,5"` không rõ thập phân hay dấu phân cách nghìn), **bỏ qua không tự đoán** và đưa vào danh sách cảnh báo để người dùng tự kiểm tra/chỉnh tay.
  - Chuyển đổi bảng mã cũ `TCVN3 (.VnTime) / VNI Windows → Unicode` cho dữ liệu copy từ văn bản cũ.
- [x] Thêm `POST /excel/clean-preview` và `POST /excel/clean-apply` (`_require_loopback`) vào `api.py`.
- [x] Tích hợp vào tab **Công cụ** của Desktop (`desktop/src/App.tsx`): chọn file/sheet Excel → bấm **Quét & Xem trước thay đổi** → xem bảng danh sách ô sẽ sửa + mục **Ô mơ hồ bị bỏ qua** → bấm **Xác nhận áp dụng** (kèm nút **Hoàn tác 1 click** + tự nạp lại dữ liệu KisorDoc).

### 1.3. Kiểm thử, Nghiệm thu & Phát hành Đợt 1
- [x] Viết unit test `tests/test_checkpoint.py` và `tests/test_excel_cleaner.py` (gồm test `PermissionError`, test cảnh báo file bị sửa tay mới hơn bản sao lưu, test ép kiểu giá, test bỏ qua ô ngày/số mơ hồ, test hoàn tác).
- [x] Pass toàn bộ: `pytest` (26 passed), `npm run build`, `cargo check`.
- [x] **Kiểm chứng chạy thật:** Đã quét thực tế cả 4 sheet dữ liệu (`GoiThau`, `KHLCNT`, `MuaSamNho`, `TCGTTD`) của `DuLieuMuaSam.xlsx`, thử ép kiểu `"2.521.105.560"` → `2521105560` trên bản sao dự án thật → xuất `.docx` (`0. Danh muc.A-MS26-04.docx`) thành công → bấm **Hoàn tác** khôi phục trùng khớp 100% byte gốc (`74.198` bytes).
- [x] **Phát hành Đợt 1 (`v5.7.0`):** Cập nhật `VERSION`, ghi `CHANGELOG.md`, tạo `git tag` và đẩy lên GitHub.

---

## Đợt 2A — Nền tảng BYOK (DPAPI Vault, AI Client & Đo Token)

> *Mục tiêu: Dựng chắc phần nền kết nối AI an toàn (có Ollama local), đo token/chi phí và kiểm thử kết nối thật. Có thể phát hành riêng Đợt 2A trước khi làm Đợt 2B.*

### 2A.1. DPAPI Vault & Cấu hình AI phía Desktop (`desktop/src-tauri/`)
- [x] Tạo `desktop/src-tauri/src/ai_vault.rs` mã hóa API Key bằng Windows DPAPI (`CryptProtectData` / `CryptUnprotectData` với entropy `KisorDoc.Desktop.AiKeyVault.v1`) lưu vào `%LOCALAPPDATA%/.../ai_vault.dat` (hỗ trợ lưu riêng theo từng provider, zero-wipe bộ nhớ đệm sau khi giải mã).
- [x] Mở rộng `AppConfig` trong `models.rs` & `state.rs`:
  - `ai_provider`: `"gemini"` | `"deepseek"` | `"groq"` | `"openai_compatible"` | `"ollama"`
  - `ai_base_url`, `ai_model`
  - `ai_confirm_before_write`: `true` *(mặc định bật)*
  - `ai_max_file_mb`: `15`, `ai_max_pdf_pages`: `20`
- [x] Expose Tauri commands: `ai_get_config` (chỉ trả `has_api_key: bool` & `saved_providers`, không lộ plaintext key), `ai_save_config`, `ai_clear_api_key`, `ai_test_connection` (chặn nếu `kisor_api_url` không phải loopback).
- [x] Thêm thẻ **Trợ lý AI (BYOK)** trong tab **Cài đặt** (kèm ghi chú rõ: *"Key mã hóa bằng Windows DPAPI, gắn với tài khoản Windows hiện tại — đổi máy/đổi user cần nhập lại"*, lưu ý dữ liệu nhạy cảm khi chọn Cloud API, nút **Kiểm tra kết nối AI** và **Xóa Key**).

### 2A.2. AI Client & Đo chi phí Token (`kisorlib/ai_client.py`)
- [x] Tạo `kisorlib/ai_client.py` dùng `httpx` (hỗ trợ Google Gemini REST API qua header `x-goog-api-key` — không lộ key trên URL, và chuẩn OpenAI-compatible cho DeepSeek / Groq / OpenAI / Ollama).
- [x] Trả về chuẩn `AiResponse` kèm `prompt_tokens`, `completion_tokens`, `total_tokens`, `estimated_cost_usd`, `cost_known` (bảng giá tham khảo theo model, `$0` với Ollama local) để hiển thị ngay trên UI sau mỗi lượt.
- [x] Kiểm tra giới hạn kích thước/số trang file trước khi gửi (`validate_ai_file_limits`, không dùng thư viện AGPL); chuẩn hóa lỗi tiếng Việt (`401` sai key, `429` hết quota, timeout, Ollama chưa chạy) và tự che (redact) secret khỏi thông báo lỗi.
- [x] Thêm `POST /ai/test` (`_require_loopback`) vào `api.py`.

### 2A.3. Kiểm thử, Nghiệm thu & Phát hành Đợt 2A
- [x] Viết unit test `tests/test_ai_client.py` (mock HTTP, kiểm tra không lộ key trên URL & redact lỗi, test giới hạn file/trang PDF, test tính token & chi phí, test loopback) + Rust test DPAPI thật trong `ai_vault.rs`.
- [x] Pass toàn bộ: `pytest` (32 passed), `npm run build`, `cargo test` (DPAPI thật trên Windows).
- [x] **Kiểm chứng chạy thật với API Key của bạn:** Đã xác nhận thực tế trên Desktop với DPAPI Vault + `gemini-3.5-flash-lite` (`3369 ms`, phản hồi `"OK"`, `8 in + 1 out = 9` tokens, chi phí `$0.000001`).
- [x] **Phát hành Đợt 2A (`v5.8.0`, tùy chọn tách riêng):** Cập nhật `VERSION`, ghi `CHANGELOG.md`, tạo `git tag` và đẩy lên GitHub.

---

## Đợt 2B — OCR Offline, Đọc PDF/Ảnh đẩy Excel & Rà soát dữ liệu gói

> *Mục tiêu: Khai thác nền tảng BYOK ở Đợt 2A cho 2 tác vụ tiết kiệm thời gian nhất: bóc tách PDF/Ảnh vào Excel và rà soát logic gói thầu trước khi xuất hồ sơ.*

### 2B.1. OCR Offline & Bóc tách PDF/Ảnh (`kisorlib/ocr_offline.py`, `kisorlib/ai_extract.py`)
- [x] Tạo `kisorlib/ocr_offline.py` (không dùng `pymupdf` AGPL):
  - Đọc text trực tiếp từ PDF điện tử bằng `pypdf` (`pypdf>=5.0.0`, BSD-3-Clause).
  - Hỗ trợ **Windows WinRT OCR** (`Windows.Media.Ocr.OcrEngine` qua PowerShell `-EncodedCommand` UTF-8) cho PDF scan/ảnh để chạy offline với Ollama hoặc tiết kiệm token khi dùng DeepSeek/Groq.
  - Có hàm `check_winrt_ocr_vi()` kiểm tra máy đích đã cài gói ngôn ngữ tiếng Việt (`vi-VN`) hay chưa và báo hướng dẫn cụ thể nếu thiếu.
- [x] Tạo `kisorlib/ai_extract.py`:
  - `extract_document_to_row(...)`: nhận PDF/ảnh + danh sách cột thực tế từ `list_excel_targets(cfg)` → trả về JSON `{ fields, confidence, notes, warnings, usage }`; tự ép kiểu số cho cột giá có mẫu rõ ràng, tự đọc số thành chữ cho cột `... chữ` nếu thiếu và chuẩn hóa ngày/SĐT/CCCD/MST.
  - `audit_package_row(...)`: rà soát bất thường logic 2 lớp của gói đang chọn (Quy tắc tất định: tiền số vs tiền chữ, mốc thời gian ngược, ô giá dạng chuỗi trong `.xlsx`, giá trúng > giá gói; + AI rà soát theo hình thức LCNT).
- [x] Thêm `GET /ai/ocr-status`, `POST /ai/extract-to-excel-preview` và `POST /ai/audit-package` (`_require_loopback`) vào `api.py`; tái sử dụng luồng đẩy dòng của `write_msc_to_excel` (tự chụp checkpoint trước khi ghi).
- [x] Giao diện Desktop:
  - Trong tab **Công cụ**, thêm mục **Đọc PDF/Ảnh → Đẩy vào Excel (AI)**: **hiện cảnh báo bảo mật mỗi lần gửi file lên cloud provider** (kèm gợi ý chuyển sang Ollama local nếu là hồ sơ nhạy cảm), hiện bảng preview cho duyệt/sửa tay/thêm cột + thông số token/chi phí → xác nhận đẩy vào Excel + Hoàn tác 1 click + tự nạp lại dữ liệu.
  - Trong tab **Tạo hồ sơ**, thêm nút **AI rà soát gói** cạnh nút **Quét Placeholder**.

### 2B.2. Kiểm thử, Nghiệm thu & Phát hành Đợt 2B
- [x] Viết unit test `tests/test_ai_extract.py` (test `pypdf` & WinRT OCR thật trên Windows, mock JSON trả về, test ép kiểu giá/ngày/đọc số thành chữ, test quy tắc rà soát gói + xử lý `pandas.NaT`, test endpoint).
- [x] Pass toàn bộ: `pytest` (36 passed), `npm run build`, `cargo check`.
- [ ] **Kiểm chứng chạy thật (bắt buộc):**
  - [x] Đã chạy thực tế `check_winrt_ocr_vi()` & WinRT OCR qua PowerShell UTF-8 trên máy hiện tại (phát hiện máy hiện chỉ cài `en-US`, chưa cài `vi-VN` → hiển thị đúng hướng dẫn cài `Install-Language vi-VN` hoặc dùng Gemini Vision trực tiếp) + chạy rà soát tất định trên toàn bộ 13 gói thật của `DuLieuMuaSam.xlsx` (`Opt1`, `Opt2`, `Opt3`).
  - [ ] Thử thật trên Desktop với ít nhất **1 Quyết định phê duyệt KHLCNT** và **1 Báo giá** thật (PDF/ảnh), ghi nhận tỷ lệ cột map đúng thực tế, kiểm tra hiển thị token/chi phí và đẩy vào Excel + Hoàn tác thành công.
- [x] **Phát hành Đợt 2B (`v5.9.0`):** Cập nhật `VERSION`, ghi `CHANGELOG.md`, tạo `git tag` và đẩy lên GitHub.

---

## Đợt 3 — Trợ lý Template `.docx`, Chuẩn hóa NĐ 30 & Soát chính tả Offline

> *Mục tiêu: Giảm tối đa thời gian tạo và sửa lỗi template `docxtpl`/Jinja2, đồng thời chuẩn hóa văn bản đầu ra đúng thể thức hành chính Việt Nam.*

### 3.1. Trợ lý sửa lỗi & tạo Template `.docx` (`kisorlib/ai_template.py`)
- [x] `diagnose_template_error(...)`: đọc các đoạn văn/bảng chứa `{{`, `}}`, `{%`, `%}`, `<<`, `>>` trong `.docx` + danh sách biến hợp lệ từ `Config` & `Tables` (mặc định chế độ `schema_only=True` — **không gửi dữ liệu thật**) → AI giải thích nguyên nhân và trả về danh sách patch `{ patch_id, old_text, new_text, reason, occurrences }` đã kiểm chứng khớp thật trong `.docx`.
- [x] `apply_template_patches(...)`: mặc định hiện diff cho người dùng xác nhận → kiểm tra khóa `expected_sha256` → vá trực tiếp trên WordprocessingML (`<w:r>`/`<w:t>`, xử lý được cả placeholder bị Word cắt qua nhiều run XML mà vẫn giữ nguyên font/in đậm/bảng) → chạy dry-run `docxtpl` xác nhận hết lỗi cú pháp Jinja2 → chụp Checkpoint & ghi nguyên tử.
- [x] `convert_docx_to_template_preview(...)` & `convert_docx_to_template_save(...)`: đưa 1 file `.docx` mẫu có dữ liệu cứng → AI đối chiếu bộ biến `Config`/`Tables` của KisorDoc đề xuất bảng thay thế sang `{{...}}` → người dùng tick chọn/chỉnh sửa rồi xuất ra file mới `<TenFile>-Template.docx` (**chặn tuyệt đối** việc ghi đè lên file mẫu gốc).
- [x] Thêm `/ai/template/diagnose`, `/ai/template/apply-patch`, `/ai/template/convert-preview`, `/ai/template/convert-save` (`_require_loopback`) + Tauri commands & UI Desktop.

### 3.2. Chuẩn hóa NĐ 30/2020 & Soát chính tả 2 lớp (`kisorlib/docx_postprocess.py`)
- [x] Tái sử dụng tài nguyên đã kiểm chứng từ `D:\Antigravity\xlvp` (`kisorlib/spellcheck_data/` gồm `common_typos.json`, `exceptions.json`, `office_terms.txt` + quy tắc NĐ 30) để KisorDoc tự chạy độc lập.
- [x] Chuẩn hóa thể thức hành chính **100% offline** (tùy chọn chạy trên file đầu ra hoặc 1 file `.docx` bất kỳ, có xem trước + `expected_sha256` + tự chụp Checkpoint trước khi ghi):
  - Lề A4 `2-2-3-1.5`, font `Times New Roman`, dọn khoảng trắng kép / dòng trống liên tiếp / xóa đoạn trống cuối văn bản, chuẩn hóa Unicode NFC & chuyển mã `TCVN3/VNI → Unicode`.
  - Rà soát chi tiết theo NĐ 30/2020/NĐ-CP: kiểm tra cặp **Quốc hiệu – Tiêu ngữ**, định dạng ngày tháng địa danh (`<Địa danh>, ngày ... tháng ... năm ...`), số ký hiệu văn bản và khối chữ ký.
- [x] Soát chính tả tiếng Việt 2 lớp:
  - **Lớp 1 (Offline, miễn phí):** Kiểm tra **cấu trúc âm tiết tiếng Việt hợp lệ** *(âm đầu + vần + vị trí dấu thanh — bắt lỗi gõ phím như `"nghiệm thhu"`, `"đinhj"`, `"bàc"` mà không báo sai hàng loạt tên nhà thầu/tên riêng)* + từ điển `common_typos` + phát hiện lặp từ (`duplicate_word`) + từ điển ngoại lệ chuyên ngành hành chính/đấu thầu (`KHLCNT`, `TBMT`, `E-HSMT`, `KQLCNT`, `30/2020/NĐ-CP`, `05-HD/VPTW`...) cho phép người dùng tự thêm từ ngoại lệ (`LearnedSpellStore`).
  - **Lớp 2 (AI tùy chọn):** Kiểm tra câu chữ lủng củng/lặp từ sau khi trộn biến (có cảnh báo cloud mỗi lần gửi & hiển thị token/chi phí).
- [x] Thêm `POST /docx/nd30-preview`, `POST /docx/nd30-apply`, `POST /docx/spellcheck` và `POST /docx/spellcheck-exception` (`_require_loopback`).

### 3.3. Giao diện, Kiểm thử, Nghiệm thu & Phát hành Đợt 3
- [x] Thêm nút **AI giải thích & sửa lỗi** tại kết quả **Quét Placeholder** và file lỗi trong **Lịch sử Job** (kèm Modal duyệt diff, sửa tay bản vá, vá giữ định dạng XML & nút **Hoàn tác ngay**).
- [x] Tách 4 công cụ ra menu trái và bổ sung mục **Chuẩn hóa NĐ 30 / Soát chính tả `.docx`** trong tab **Trợ lý Template** + nút nhanh **`NĐ 30 / Chính tả`** trên từng file đầu ra ở **Log & Kết quả**.
- [x] Viết unit test `tests/test_ai_template.py` và `tests/test_docx_postprocess.py` (**41 pytest pass**).
- [x] Pass toàn bộ: `pytest` (41 passed), `npm run build`, `cargo check`.
- [x] **Kiểm chứng chạy thật:** Đã thử sửa lỗi thật trên bản sao `docs/9. TTr KH LCNT-Template.docx` + chạy NĐ 30 preview/apply & soát chính tả offline trên `9. TTr KH LCNT-Template.docx` (bắt đúng lỗi `'đãtiến'`, `'trình trình'`, giữ nguyên 3 bảng & hoàn tác byte-exact).
- [x] **Phát hành Đợt 3 (`v5.10.0`):** Nâng `VERSION`, ghi `CHANGELOG.md`, tạo `git tag` và đẩy lên GitHub.

---

## Backlog (Để sau — chỉ xem xét sau khi 3 đợt đầu chạy ổn định & dùng thực tế)

- [ ] **Chat Agent điều phối trọn quy trình (`kisorlib/ai_agent.py`):**
  - Chuỗi `msc_lookup` → `excel_push_row` → `validate_placeholders` → `generate`.
  - **Ràng buộc an toàn đã chốt:** Tool `kisor_query_excel` **không** cho AI tự viết câu truy vấn tự do (chỉ chọn từ danh sách thao tác đọc có sẵn: lọc theo cột, tính tổng, đếm, tìm ô trống); mặc định **bật** xác nhận trước khi AI ghi file/chạy job; giới hạn `max_steps` và hiển thị tổng token/chi phí của cả lượt.
- [ ] **Bộ công cụ PDF độc lập** (gộp/tách/xoay/nén PDF nộp Mua sắm công, watermark, đóng dấu phát hành): ưu tiên thư viện không dính AGPL (`pypdf` / `pikepdf` + `Pillow`).
- [ ] **So sánh 2 file `.docx`, gộp nhiều `.docx`, đổi tên hàng loạt & nhúng mã QR.**
- [ ] **Tìm kiếm toàn văn cục bộ trên kho hồ sơ (`Ctrl+Shift+F`):** Nếu dùng SQLite FTS5, bắt buộc lập chỉ mục thêm cột **tiếng Việt không dấu** và chuẩn hóa bỏ dấu cả từ khóa tìm kiếm để xử lý chính xác dấu tiếng Việt.
- [ ] **Mở rộng Làm sạch Excel — "Soát bảng trước khi nộp" & Tùy biến đọc số tiền** *(học từ `ChuanHoa_Excel.xlam` `[3Do]`)*:
  - Bắt lỗi công thức `SUM(...)` bỏ sót dòng liền kề hoặc ô dòng `Tổng cộng` bị gõ tay bằng số cứng thay vì công thức (hữu ích cho sheet `S.DoDa` / phụ lục giá).
  - Tùy chọn đọc số tiền bằng chữ theo phương ngữ (`ngàn`/`nghìn`, `lẻ`/`linh`, `hai mươi tư`/`bốn`, hậu tố `chẵn` hoặc `./.`).
- [ ] **Bảo mật API cục bộ bằng Token phiên (`X-Kisor-Token`) & Tải rời gói OCR dự phòng** *(học từ `OfficePartyEngine.exe`)*:
  - Sinh token phiên ngẫu nhiên giữa Tauri và FastAPI ngoài `_require_loopback` để chặn CSRF từ trình duyệt cùng máy.
  - Nếu bổ sung Tesseract dự phòng cho máy chưa có WinRT OCR `vi-VN`, cho tải gói OCR rời theo nhu cầu để giữ bộ cài gọn nhẹ.
- [ ] **Nâng cấp UX Desktop:** Cửa sổ gọn `AlwaysOnTop` / Dock cạnh Word–Excel, và tùy chọn Live Office COM để xuất PDF chuẩn font Word khi máy có cài Office.

---

## Nhật ký cập nhật tiến độ

| Ngày | Đợt | Mục hoàn thành | Ghi chú / Commit |
|---|---|---|---|
| 11/12/2026 | — | Khởi tạo & rút gọn kế hoạch thành 3 đợt trọng tâm + Backlog (`docs/plan-ai-integration.md`) | Đã chốt nguyên tắc DPAPI, AGPL, bảo mật dữ liệu nhạy cảm, đo token, kiểm chứng chạy thật, bỏ AEAD |
| 11/12/2026 | Đợt 1 | Hoàn thành `checkpoint.py`, `excel_cleaner.py`, API, UI Desktop, 27 unit tests & kiểm chứng trên `DuLieuMuaSam.xlsx` thật | Phát hành `v5.7.0` lên GitHub |
| 11/12/2026 | Đợt 2A | Hoàn thành `ai_vault.rs` (Windows DPAPI), `ai_client.py` (Gemini/DeepSeek/Groq/OpenAI/Ollama + đo token/chi phí), `POST /ai/test`, `POST /ai/models` & UI BYOK | Phát hành `v5.8.0` lên GitHub |
| 15/12/2026 | Đợt 2B | Hoàn thành `ocr_offline.py` (`pypdf` + WinRT OCR UTF-8), `ai_extract.py` (PDF/Ảnh → Excel + Rà soát gói 2 lớp), `requirements.txt`, API & UI Desktop (36 pytest pass) | Phát hành `v5.9.0` lên GitHub |
| 15/12/2026 | Đợt 3.1 | Hoàn thành `kisorlib/ai_template.py` (Chẩn đoán & vá lỗi Template `.docx` chế độ `schema_only`, xử lý split XML runs + dry-run `docxtpl` + Checkpoint Undo; Chuyển `.docx` mẫu → `<TenFile>-Template.docx`), API `/ai/template/*`, UI Desktop & `tests/test_ai_template.py` | 38 pytest + `npm run build` + `cargo check` + test trên `9. TTr KH LCNT-Template.docx` pass |
| 16/12/2026 | Đợt 3.2 | Hoàn thành `docx_postprocess.py` & `spellcheck_data/` (tái sử dụng từ `xlvp` + kiểm tra âm tiết tiếng Việt, chuẩn hóa NĐ 30 offline + Checkpoint Undo), API `/docx/*`, UI Desktop & `tests/test_docx_postprocess.py` | Phát hành `v5.10.0` lên GitHub |
