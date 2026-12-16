-- bid-assistant SQLite schema v0.2 (hạng mục 0.9): khớp quy chuẩn bóc tách E-HSMT (project-docs/boc-tach-hsmt)
PRAGMA foreign_keys = ON;

CREATE TABLE goi_thau (
  ma_tbmt TEXT PRIMARY KEY CHECK (ma_tbmt GLOB 'IB[0-9]*'),
  chu_dau_tu TEXT, ten_goi TEXT, hinh_thuc TEXT, phuong_thuc TEXT,
  phuong_phap_gia TEXT CHECK (phuong_phap_gia IN ('gia_thap_nhat','gia_danh_gia')),
  danh_gia_ky_thuat TEXT CHECK (danh_gia_ky_thuat IN ('dat_khong_dat','cham_diem')),
  loai_hop_dong TEXT, thoi_gian_thuc_hien TEXT,
  thoi_diem_dong_thau TEXT, hieu_luc_hsdt_ngay INTEGER
);

CREATE TABLE phan_lo (
  ma_phan TEXT PRIMARY KEY, ma_tbmt TEXT NOT NULL REFERENCES goi_thau,
  ten TEXT, gia_tri_bao_dam_du_thau INTEGER
);

CREATE TABLE tai_lieu (
  id TEXT PRIMARY KEY, ma_tbmt TEXT NOT NULL REFERENCES goi_thau,
  ten_file TEXT NOT NULL, sha256 TEXT NOT NULL, phien_ban INTEGER NOT NULL DEFAULT 1,
  loai TEXT CHECK (loai IN ('webform_pdf','dinh_kem')),
  nap_luc TEXT NOT NULL DEFAULT (datetime('now'))
);

CREATE TABLE khoi (
  block_id TEXT PRIMARY KEY, tai_lieu_id TEXT NOT NULL REFERENCES tai_lieu,
  loai TEXT CHECK (loai IN ('doan','tieu_de','hang_bang','o_bang')),
  trang INTEGER, duong_dan TEXT, van_ban TEXT NOT NULL
);

CREATE TABLE lan_trich (            -- mỗi lượt gọi LLM: để ghim model/prompt và log chi phí
  id INTEGER PRIMARY KEY, ma_tbmt TEXT REFERENCES goi_thau,
  model TEXT NOT NULL, prompt_version TEXT NOT NULL,
  token_vao INTEGER, token_ra INTEGER, chi_phi_usd REAL,
  luc TEXT NOT NULL DEFAULT (datetime('now'))
);

CREATE TABLE yeu_cau (
  id TEXT PRIMARY KEY, ma_tbmt TEXT NOT NULL REFERENCES goi_thau,
  lan_trich_id INTEGER REFERENCES lan_trich,
  block_id TEXT NOT NULL REFERENCES khoi, quote TEXT NOT NULL, noi_dung TEXT NOT NULL,
  chunk TEXT CHECK (chunk IN ('01_e_bdl','02_nang_luc_kinh_nghiem','03_pham_vi_va_tieu_chuan',
                               '04_chuong_v_yeu_cau_chung','05_chuong_v_tskt','06_e_dkct')),
  tang_checklist TEXT CHECK (tang_checklist IN ('A_truoc_dong_thau','B_doi_chieu_ky_hd','C_loai_thang')),
  nhom TEXT CHECK (nhom IN ('hop_le','nang_luc_kinh_nghiem','bao_dam_du_thau','pham_vi_cung_cap',
                            'tieu_chuan_danh_gia','yeu_cau_chung','cau_hinh','ky_thuat','dich_vu_bao_hanh',
                            'ho_so_nop','hop_dong','khac')),
  nhom_phu TEXT,                    -- bộ phận: "Nguồn phát tia", "Tấm nhận ảnh"...
  loai TEXT CHECK (loai IN ('bat_buoc','dieu_kien_loai_tru','ky_thuat_cot_loi','khong_bat_buoc')),
  loai_tieu_chi TEXT CHECK (loai_tieu_chi IN ('co_ban','khong_co_ban','khong_ro')),
  tieu_chi_tong_quat TEXT, phan_lo TEXT, hang_muc TEXT,
  tai_lieu_yeu_cau TEXT,            -- JSON array
  thoi_diem_ap_dung TEXT, do_tin_cay REAL,
  -- code điền:
  trang_thai_quote TEXT CHECK (trang_thai_quote IN ('khop','khop_mo','khong_khop')),
  diem_khop REAL, quote_start INTEGER, quote_end INTEGER,
  trang_thai_bang_chung TEXT CHECK (trang_thai_bang_chung IN ('du','thieu','mo_ho','can_xem')),
  needs_review INTEGER NOT NULL DEFAULT 1,
  nguon_dong TEXT CHECK (nguon_dong IN ('llm','llm_da_sua','nguoi_them','llm_sai')) DEFAULT 'llm',
  -- bất biến: quote không khớp thì bắt buộc needs_review
  CHECK (trang_thai_quote IS NOT 'khong_khop' OR needs_review = 1)
);

CREATE TABLE thong_so (
  id TEXT PRIMARY KEY, yeu_cau_id TEXT NOT NULL REFERENCES yeu_cau ON DELETE CASCADE,
  ma_phan TEXT,
  nhom_yc TEXT CHECK (nhom_yc IN ('yeu_cau_chung','cau_hinh','ky_thuat','dich_vu_bao_hanh')),
  bo_phan TEXT,
  tham_so TEXT NOT NULL, tham_so_chuan TEXT,
  toan_tu TEXT NOT NULL CHECK (toan_tu IN ('=','>=','<=','>','<','trong_khoang','bao_phu','co','khong','thuoc_danh_sach')),
  gia_tri TEXT NOT NULL, gia_tri_min REAL, gia_tri_max REAL,
  don_vi TEXT, don_vi_chuan TEXT, dieu_kien_do TEXT,
  block_id TEXT REFERENCES khoi, quote TEXT NOT NULL
);

CREATE TABLE co_phap_ly (
  id TEXT PRIMARY KEY, ma_tbmt TEXT NOT NULL REFERENCES goi_thau,
  yeu_cau_id TEXT REFERENCES yeu_cau, block_id TEXT REFERENCES khoi,
  loai_co TEXT NOT NULL, muc_do TEXT NOT NULL CHECK (muc_do IN ('chan','can_xem','tham_khao')),
  can_cu TEXT,                      -- JSON [{van_ban, dieu, khoan, trang_thai}] từ law_*
  quote TEXT, giai_thich TEXT,
  nhom_kiem_toan TEXT,              -- 8 bộ lọc của quy chuẩn bóc tách (bảo đảm dự thầu, Mẫu 04A, xuất xứ...)
  uu_tien TEXT CHECK (uu_tien IN ('high','medium','info')),
  de_xuat_lam_ro TEXT,              -- nội dung dự kiến hỏi làm rõ E-HSMT
  quyet_dinh TEXT CHECK (quyet_dinh IN ('giu_co','bo_co','chuyen_lam_ro'))
);

CREATE TABLE dong_dap_ung (
  id TEXT PRIMARY KEY, yeu_cau_id TEXT NOT NULL UNIQUE REFERENCES yeu_cau,
  stt_hsmt TEXT, gia_tri_yeu_cau TEXT,
  gia_tri_chao TEXT, hang TEXT, model TEXT,
  bang_chung TEXT,                  -- JSON [{file, trang, sha256, loai_nguon: phap_ly|hang|ncc_tu_soan, url?, ngay_tai?}]
  vi_tri_hsdt TEXT,
  ket_qua TEXT CHECK (ket_qua IN ('dap_ung','khong_dap_ung','chap_nhan_duoc','khong_ap_dung','can_lam_ro')),
  co TEXT, ghi_chu TEXT,
  CHECK (ket_qua IS NOT 'khong_ap_dung' OR ghi_chu IS NOT NULL)
);

CREATE TABLE checklist_nop_thau (  -- checklist 3 tầng
  id TEXT PRIMARY KEY, ma_tbmt TEXT NOT NULL REFERENCES goi_thau, ma_phan TEXT,
  tang TEXT NOT NULL CHECK (tang IN ('A_truoc_dong_thau','B_doi_chieu_ky_hd','C_loai_thang')),
  hinh_thuc TEXT CHECK (hinh_thuc IN ('webform','scan','doi_chieu','cam_ket')),
  hang_muc TEXT NOT NULL, nguon TEXT, yeu_cau_id TEXT REFERENCES yeu_cau,
  nguoi_phu_trach TEXT, trang_thai TEXT DEFAULT 'chua_lam', han TEXT
);

CREATE TABLE dong_cau_hinh (       -- spec 3.4.1.5; một cây cấu hình cho mỗi (gói, phần, giai đoạn, phiên bản)
  id TEXT PRIMARY KEY, parent_id TEXT REFERENCES dong_cau_hinh,
  ma_tbmt TEXT REFERENCES goi_thau, ma_phan TEXT,
  giai_doan TEXT NOT NULL CHECK (giai_doan IN ('chuan_hang','yeu_cau','chao','hop_dong')),
  vai_tro TEXT,                     -- máy chính / phụ kiện bắt buộc / phụ kiện tiêu chuẩn / vật tư ban đầu / phần mềm / dịch vụ
  ten_goc TEXT, ten_chuan_hoa TEXT,
  hang TEXT, model TEXT, ma_hs TEXT, xuat_xu TEXT, nam_san_xuat TEXT, tinh_trang TEXT,
  so_luong REAL, don_vi TEXT,
  thong_so TEXT,                    -- JSON [{ten, toan_tu, gia_tri, don_vi, dieu_kien}]
  tieu_chuan TEXT,                  -- JSON
  so_luu_hanh TEXT, phan_loai TEXT CHECK (phan_loai IN ('A','B','C','D') OR phan_loai IS NULL),
  uu_dai TEXT, cong_khai_gia TEXT,
  bang_chung TEXT,                  -- JSON [{file, trang, sha256, loai_nguon: phap_ly|hang|ncc_tu_soan, url?, ngay_tai?}]
  nguon TEXT, delta TEXT,
  yeu_cau_id TEXT REFERENCES yeu_cau, -- dòng HSMT mà dòng cấu hình đáp ứng (giai đoạn 'chao')
  xac_nhan_boi TEXT, xac_nhan_luc TEXT,
  phien_ban INTEGER NOT NULL DEFAULT 1, sha256_khoa TEXT, khoa_luc TEXT
);
CREATE TRIGGER cau_hinh_da_khoa BEFORE UPDATE ON dong_cau_hinh WHEN OLD.khoa_luc IS NOT NULL
BEGIN SELECT RAISE(ABORT,'cau hinh da khoa: tao phien ban moi'); END;

CREATE TABLE nhat_ky (              -- chỉ ghi thêm (1.11, 1.16)
  id INTEGER PRIMARY KEY, bang TEXT NOT NULL, dong_id TEXT NOT NULL,
  hanh_dong TEXT NOT NULL, gia_tri_cu TEXT, gia_tri_moi TEXT,
  ly_do TEXT, nguoi TEXT, luc TEXT NOT NULL DEFAULT (datetime('now'))
);
CREATE TRIGGER nhat_ky_khong_sua BEFORE UPDATE ON nhat_ky BEGIN SELECT RAISE(ABORT,'nhat_ky chi ghi them'); END;
CREATE TRIGGER nhat_ky_khong_xoa BEFORE DELETE ON nhat_ky BEGIN SELECT RAISE(ABORT,'nhat_ky chi ghi them'); END;
