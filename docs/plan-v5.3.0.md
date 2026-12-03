# Kế hoạch triển khai v5.3.0 — Giao diện Desktop (Tauri) & API

## Checklist tiến độ

### Giai đoạn 1: Backend Python (`kisorlib/` & `api.py`)
- [x] **1.1** Thêm `cancel_event` & phát tiến trình theo từng template trong `kisorlib/generator.py` (`generate_many`) và `kisorlib/engine.py` (`generate_documents`)
- [x] **1.2** Thêm `_cancel_events`, `JobStatus.CANCELLED`, `total_count`/`completed_count` vào `JobRecord` & `JobStatusResponse`, và endpoint `POST /jobs/{job_id}/cancel` (`404` / `409` / `200` idempotent) trong `api.py`
- [x] **1.3** Thêm `GET /config` và `PUT /config` trong `api.py` (cố định `Path(__file__).resolve().parent / ".env"`, chỉ cho phép loopback `127.0.0.1`/`::1`, validate `PROJECT_PATH` & tên thư mục, backup + rollback `.env` nếu `load_config()` lỗi)

### Giai đoạn 2: Rust Tauri (`desktop/src-tauri/`)
- [x] **2.1** Thêm `KisorProjectConfig`, `cancel_job`, `get_project_config`, `save_project_config` trong `kisordoc.rs`
- [x] **2.2** Thêm fallback `output_dir` rỗng về `Documents\KisorDoc_Outputs` trong `state.rs` & `commands.rs`
- [x] **2.3** Đăng ký commands mới (`kisor_health_with_url`, `kisor_cancel_job`, `kisor_get_project_config`, `kisor_save_project_config`) trong `commands.rs` & `lib.rs`

### Giai đoạn 3: Frontend React & CSS (`desktop/src/`)
- [x] **3.1** Dọn sạch CSS chết trong `App.css`, bổ sung style cho progress bar, log màu (`info`/`warning`/`success`/`error`), badge `Chưa lưu`, ghi chú và thông báo lỗi inline
- [x] **3.2** Cập nhật `api.ts` với `KisorJobStatus` (`total_count`, `completed_count`), `KisorProjectConfig`, `kisorHealthWithUrl`, `kisorCancelJob`, `kisorGetProjectConfig`, `kisorSaveProjectConfig`
- [x] **3.3** Tab **Sinh văn bản**: đổi nút `Chọn tất cả` → `Chọn tất cả (đang lọc)`
- [x] **3.4** Tab **Log & Kết quả**: thanh tiến trình `x / tổng`, nút **Hủy job**, tô màu log theo mức độ, tự cuộn tức thời khi ở gần cuối, hộp thoại xác nhận xóa job (ghi rõ không xóa file trên đĩa)
- [x] **3.5** Sidebar: giữ chấm trạng thái API xanh/đỏ khi thu gọn sidebar
- [x] **3.6** Tab **Cài đặt**: tách 2 thẻ (`settings.json` vs `.env`), nút `Dùng mặc định`, tự thêm `http://` & validate URL ngay, nút `Kiểm tra kết nối` dùng `kisorHealthWithUrl`, ghi chú ô ZIP, badge `Chưa lưu` + disable nút Lưu khi không đổi + cảnh báo `beforeunload` khi đóng app, tự reload Options/Packages/Templates khi lưu cấu hình dự án

### Giai đoạn 4: Kiểm thử & Phát hành v5.3.0
- [x] **4.1** Bổ sung unit test cho `POST /jobs/{id}/cancel`, `generate_many` với `cancel_event`, và `PUT /config` (validate + loopback + rollback `.env`)
- [x] **4.2** Cập nhật `VERSION` (`5.3.0`) và `CHANGELOG.md`
- [x] **4.3** Chạy `pytest`, `cargo check`, `npm run build` đều Pass

### Checklist chạy tay (dành cho người dùng kiểm tra trên UI)
- [ ] Chạy 3 template → quan sát progress bar tăng `0/3 → 1/3 → 2/3 → 3/3`, log tô màu & tự cuộn
- [ ] Chạy 3 template → bấm **Hủy job** khi đang chạy template 1 → dừng sau template 1 (`1/3`, `cancelled`), file template 1 còn trên đĩa
- [ ] Vào **Cài đặt**: test URL sai, thiếu `http://`, bấm **Kiểm tra kết nối** khi chưa lưu, đổi `PROJECT_PATH` và kiểm tra tab **Sinh văn bản** tự nạp lại dữ liệu mới
