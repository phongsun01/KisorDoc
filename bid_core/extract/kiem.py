"""Nhận kết quả LLM theo lô, kiểm schema + `quote` (1.3) và độ phủ tất định (1.4).

Bất biến (có test): dòng có `quote` không khớp luôn `needs_review = true`; LLM không điền trạng thái.
"""

from __future__ import annotations

import json
import re
from functools import lru_cache
from pathlib import Path

from .chuan_hoa import chuan_hoa
from .goi import GoiDaParse, load_goi
from .lo import compute_lo_sha256, extract_dir, kiem_manifest_khop_goi, load_manifest
from .mat_hang import gan_mat_hang, ranh_gioi
from .quote import KHONG_KHOP, KHOP_MO, verify_quote

SCHEMA_PATH = Path(__file__).resolve().parents[1] / "references" / "hsmt_extract.schema.json"
NGUONG_TIN_CAY = 0.8
# Trường do code điền: LLM điền thì bỏ, không tin
TRUONG_CODE = ("trang_thai_quote", "diem_khop", "needs_review", "ket_qua", "trang_thai_bang_chung", "mat_hang")

# câu có dấu hiệu yêu cầu hoặc toán tử số (kiểm độ phủ)
_TU_KHOA_MANH = re.compile(
    r"\b(phải|bắt buộc|không được|không chấp nhận|bị loại|loại bỏ|tối thiểu|ít nhất|chậm nhất|"
    r"trong vòng|cam kết)\b|[≥≤]|>=|<=",
    re.IGNORECASE,
)
_TU_KHOA_YEU = re.compile(r"\b(yêu cầu|đáp ứng|tối đa|không quá|không vượt|kèm theo|cung cấp|nộp)\b", re.IGNORECASE)
_SO_DON_VI = re.compile(r"\d+([.,]\d+)?\s*(%|tháng|năm|ngày|giờ|kv|ma|kw|mas|mm|cm|inch|kg|bit|gb|tb|hz|µm|lp/mm)\b",
                        re.IGNORECASE)
DO_DAI_TOI_THIEU = 15


@lru_cache(maxsize=1)
def _validator():
    import jsonschema

    schema = json.loads(SCHEMA_PATH.read_text(encoding="utf-8"))
    return jsonschema.Draft202012Validator(schema)


def schema_errors(data: dict) -> list[str]:
    out = []
    for e in sorted(_validator().iter_errors(data), key=lambda e: list(e.path)):
        where = "/".join(str(p) for p in e.path) or "(gốc)"
        out.append(f"{where}: {e.message[:200]}")
    return out


def _strip_code_fields(data: dict) -> list[str]:
    bo = []
    for yc in data.get("yeu_cau", []) or []:
        for k in TRUONG_CODE:
            if k in yc:
                yc.pop(k)
                bo.append(k)
    return sorted(set(bo))


def _kiem_quote(goi: GoiDaParse, quote: str, block_id: str) -> dict:
    k = goi.khoi.get(block_id)
    if k is None:
        return {"trang_thai_quote": KHONG_KHOP, "diem_khop": 0.0, "loi": f"block_id {block_id} không có trong HSMT"}
    res = verify_quote(quote, block_id, goi.theo_tai_lieu[k.tai_lieu], goi.vi_tri)
    return res.to_dict()


def kiem_yeu_cau(goi: GoiDaParse, yc: dict, khoi_lo: set[str] | None = None) -> dict:
    """Điền trạng thái `quote`, nguồn, `needs_review` + lý do cho một yêu cầu (đã qua schema)."""
    out = dict(yc)
    ly_do: list[str] = []
    q = _kiem_quote(goi, yc["quote"], yc["block_id"])
    out.update(q)
    if q.get("loi"):
        ly_do.append(q.pop("loi"))
        out.pop("loi", None)
    if q["trang_thai_quote"] == KHONG_KHOP:
        goi_y = q.get("block_id_goi_y")
        ly_do.append(f"quote không khớp nguyên văn khối (điểm {q['diem_khop']})"
                     + (f"; có ở khối {goi_y}" if goi_y else ""))
    elif q["trang_thai_quote"] == KHOP_MO:
        ly_do.append(f"quote chỉ khớp mờ (điểm {q['diem_khop']}), cần đối chiếu nguyên văn")
    k = goi.khoi.get(yc["block_id"])
    if k is not None:
        out["tai_lieu"] = k.tai_lieu
        out["trang"] = k.trang
        out["nguon"] = k.nguon
        thuc = goi.chunk_of(yc["block_id"])
        if thuc:
            out["chunk"] = thuc  # chunk theo parser, không theo LLM
    if khoi_lo is not None and yc["block_id"] not in khoi_lo:
        ly_do.append("khối nằm ngoài lô được giao")
    ts_out = []
    for ts in yc.get("thong_so", []) or []:
        t = dict(ts)
        bid = ts.get("block_id") or yc["block_id"]
        r = _kiem_quote(goi, ts["quote"], bid)
        r.pop("loi", None)
        t.update(r)
        if r["trang_thai_quote"] == KHONG_KHOP:
            ly_do.append(f"quote thông số '{ts['tham_so'][:40]}' không khớp")
        elif r["trang_thai_quote"] == KHOP_MO:
            ly_do.append(f"quote thông số '{ts['tham_so'][:40]}' chỉ khớp mờ (điểm {r['diem_khop']})")
        c = chuan_hoa(ts["toan_tu"], ts["gia_tri"], ts.get("don_vi"), ts["tham_so"])
        t["chuan_hoa"] = c
        if c["trang_thai"] == "can_tach":
            ly_do.append(f"thông số '{ts['tham_so'][:40]}': {c['ghi_chu'][0]}")
        ts_out.append(t)
    if ts_out:
        out["thong_so"] = ts_out
    tin_cay = yc.get("do_tin_cay")
    if tin_cay is not None and tin_cay < NGUONG_TIN_CAY:
        ly_do.append(f"độ tin cậy LLM {tin_cay} < {NGUONG_TIN_CAY}")
    if yc.get("loai_tieu_chi") == "khong_ro":
        ly_do.append("không rõ tiêu chí cơ bản hay không cơ bản")
    out["needs_review"] = bool(ly_do)
    out["ly_do_xem_lai"] = ly_do
    return out


def save_lo(pkg_dir: str | Path, lo_id: str, data: dict | str) -> dict:
    """Kiểm và lưu kết quả LLM của một lô vào `_parsed/extract/llm/<lo>.json`.

    Trả lỗi schema (không lưu) hoặc thống kê quote/độ phủ để LLM sửa ngay trong phiên.
    """
    goi = load_goi(pkg_dir)
    man = load_manifest(goi)
    lo = next((x for x in man["lo"] if x["id"] == lo_id), None)
    if lo is None:
        return {"ok": False, "loi": [f"Không có lô {lo_id}. Các lô: {[x['id'] for x in man['lo']]}"]}
    if isinstance(data, str):
        try:
            data = json.loads(data)
        except json.JSONDecodeError as e:
            return {"ok": False, "loi": [f"JSON hỏng: {e}"]}
    if not isinstance(data, dict):
        return {"ok": False, "loi": ["Kết quả lô phải là một đối tượng JSON (object)."]}
    data = dict(data)
    data.setdefault("ma_tbmt", goi.ma_tbmt or goi.parsed_dir.parent.name)
    data["lo"] = lo_id
    data.setdefault("phien_ban_prompt", man["phien_ban_prompt"])
    lo_sha = compute_lo_sha256(goi, lo["block_ids"])
    data["lo_sha256"] = lo_sha
    bo = _strip_code_fields(data)
    errs = schema_errors(data)
    if errs:
        return {"ok": False, "loi": errs[:30], "so_loi": len(errs)}
    khoi_lo = set(lo["block_ids"])
    checked = [kiem_yeu_cau(goi, yc, khoi_lo) for yc in data["yeu_cau"]]
    chua_doc = [b for b in lo["block_ids"] if b not in set(data["khoi_da_doc"])]
    p = extract_dir(goi) / "llm" / f"{lo_id}.json"
    p.parent.mkdir(parents=True, exist_ok=True)
    p.write_text(json.dumps(data, ensure_ascii=False, indent=1), encoding="utf-8")
    sai = [{"block_id": c["block_id"], "quote": c["quote"][:120], "ly_do": c["ly_do_xem_lai"]}
           for c in checked if c["trang_thai_quote"] == KHONG_KHOP
           or any(t["trang_thai_quote"] == KHONG_KHOP for t in c.get("thong_so", []))]
    return {
        "ok": True, "file": str(p), "so_yeu_cau": len(checked),
        "so_quote_khong_khop": len(sai), "quote_khong_khop": sai[:40],
        "so_khoi_chua_xac_nhan_doc": len(chua_doc), "khoi_chua_xac_nhan_doc": chua_doc[:40],
        "truong_code_da_bo": bo,
    }


def _la_ung_vien(text: str) -> str | None:
    """Mức ưu tiên nếu khối có dấu hiệu yêu cầu, None nếu không."""
    if len(text.strip()) < DO_DAI_TOI_THIEU:
        return None
    if _TU_KHOA_MANH.search(text):
        return "cao"
    if len(text.strip()) >= 2 * DO_DAI_TOI_THIEU and (_SO_DON_VI.search(text) or _TU_KHOA_YEU.search(text)):
        return "trung_binh"  # bỏ ô tiêu đề bảng ngắn kiểu "Yêu cầu cấu hình"
    return None


def kiem_do_phu(goi: GoiDaParse, yeu_cau: list[dict], khong_phai: set[str], da_doc: set[str],
                khoi_da_giao: set[str]) -> list[dict]:
    """Hàng đợi duyệt: khối có dấu hiệu yêu cầu (từ khóa, toán tử, dòng TSKT regex) mà chưa gắn yêu cầu nào."""
    phu: set[str] = set()
    for yc in yeu_cau:
        for bid, cuoi in [(yc["block_id"], yc.get("block_id_cuoi"))] + [
            (t.get("block_id") or yc["block_id"], t.get("block_id_cuoi")) for t in yc.get("thong_so", [])
        ]:
            phu.add(bid)
            if cuoi and bid in goi.khoi:
                ds = goi.theo_tai_lieu[goi.khoi[bid].tai_lieu]
                i, j = goi.vi_tri[bid], goi.vi_tri.get(cuoi, goi.vi_tri[bid])
                phu.update(k.block_id for k in ds[i:j + 1])
    tskt = {r["block_id"] for r in goi.dong_tskt}
    hang_doi = []
    for bid in khoi_da_giao:
        if bid in phu:
            continue
        k = goi.khoi.get(bid)
        if k is None:
            continue
        muc = "cao" if bid in tskt else _la_ung_vien(k.van_ban)
        if muc is None:
            continue
        ly_do = []
        if bid in tskt:
            ly_do.append("dòng TSKT do regex bóc ra nhưng chưa có yêu cầu/thông số nào")
        if bid in khong_phai:
            ly_do.append("LLM xếp là không phải yêu cầu")
            muc = "trung_binh" if bid in tskt else "thap"  # tiêu đề nhóm TSKT: vẫn xem, nhưng sau dòng bị sót
        elif bid not in da_doc:
            ly_do.append("LLM chưa xác nhận đã đọc khối này")
            muc = "cao"
        else:
            ly_do.append("có từ khóa bắt buộc/toán tử nhưng chưa gắn yêu cầu")
        hang_doi.append({
            "block_id": bid, "uu_tien": muc, "chunk": goi.chunk_of(bid), "nguon": k.nguon,
            "van_ban": k.van_ban, "ly_do": "; ".join(ly_do),
        })
    thu_tu = {"cao": 0, "trung_binh": 1, "thap": 2}
    order = {b: i for i, b in enumerate(goi.khoi)}
    hang_doi.sort(key=lambda x: (thu_tu[x["uu_tien"]], order.get(x["block_id"], 0)))
    return hang_doi


def _dem_chuan_hoa(yeu_cau: list[dict]) -> dict[str, int]:
    dem: dict[str, int] = {}
    for y in yeu_cau:
        for t in y.get("thong_so", []):
            k = t["chuan_hoa"]["trang_thai"]
            dem[k] = dem.get(k, 0) + 1
    return dem


def gop_ket_qua(pkg_dir: str | Path) -> dict:
    """Gộp mọi lô đã có kết quả: kiểm lại quote, đánh số yêu cầu, lập hàng đợi duyệt và thống kê."""
    goi = load_goi(pkg_dir)
    man = load_manifest(goi)
    ed = extract_dir(goi)
    yeu_cau: list[dict] = []
    co_llm: list[dict] = []
    khong_phai: set[str] = set()
    da_doc: set[str] = set()
    khoi_da_giao: set[str] = set()
    thieu_lo: list[str] = []
    models: set[str] = set()
    for lo in man.get("lo", []):
        missing_bids = [b for b in lo.get("block_ids", []) if b not in goi.khoi]
        if missing_bids:
            raise ValueError(
                f"Danh sách lô trong manifest.json không khớp với bản parse hiện tại (lô '{lo['id']}' có khối "
                f"{missing_bids[0]} không còn tồn tại). Vui lòng chạy lại bước Chia lô (/hsmt/prepare)."
            )
        p = ed / "llm" / f"{lo['id']}.json"
        khoi_da_giao.update(lo["block_ids"])
        if not p.exists():
            thieu_lo.append(lo["id"])
            continue
        try:
            data = json.loads(p.read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError) as exc:
            raise ValueError(
                f"File kết quả lô '{lo['id']}' bị hỏng JSON ({exc}). Vui lòng chạy trích xuất lại lô '{lo['id']}'."
            ) from exc
        if not isinstance(data, dict) or not isinstance(data.get("yeu_cau"), list):
            raise ValueError(
                f"File kết quả lô '{lo['id']}' thiếu trường bắt buộc `yeu_cau` hoặc lệch phiên bản. "
                f"Vui lòng chạy trích xuất lại lô '{lo['id']}'."
            )
        check_copy = json.loads(json.dumps(data))
        _strip_code_fields(check_copy)
        errs = schema_errors(check_copy)
        if errs:
            raise ValueError(
                f"File kết quả lô '{lo['id']}' không hợp lệ theo schema ({errs[0]}). "
                f"Vui lòng chạy trích xuất lại lô '{lo['id']}'."
            )
        live_sha = compute_lo_sha256(goi, lo["block_ids"])
        expected_sha = lo.get("content_sha256")
        actual_sha = data.get("lo_sha256")
        if not actual_sha or actual_sha != live_sha or (expected_sha and expected_sha != live_sha):
            raise ValueError(
                f"Kết quả cache của lô '{lo['id']}' thiếu mã băm hoặc không khớp với nội dung gói hiện tại. "
                f"Vui lòng chạy lại Chia lô (/hsmt/prepare) và trích xuất lại lô '{lo['id']}'."
            )
        if data.get("model"):
            models.add(data["model"])
        khoi_lo = set(lo["block_ids"])
        for yc in data["yeu_cau"]:
            c = kiem_yeu_cau(goi, yc, khoi_lo)
            c["lo"] = lo["id"]
            yeu_cau.append(c)
        for co in data.get("co_phap_ly", []) or []:
            co_llm.append({**co, "lo": lo["id"]})
        khong_phai.update(data.get("khong_phai_yeu_cau", []) or [])
        da_doc.update(data.get("khoi_da_doc", []) or [])
    kiem_manifest_khop_goi(goi, man)
    order = {b: i for i, b in enumerate(goi.khoi)}
    yeu_cau.sort(key=lambda y: order.get(y["block_id"], 10**9))
    rg = ranh_gioi(goi)
    for yc in yeu_cau:
        mh = gan_mat_hang(goi, rg, yc["block_id"], yc["quote"])
        if mh:
            yc["mat_hang"] = mh  # theo ranh giới mặt hàng của code, không theo LLM
    for i, yc in enumerate(yeu_cau, 1):
        yc["id"] = f"YC-{i:04d}"
    hang_doi = kiem_do_phu(goi, yeu_cau, khong_phai, da_doc, khoi_da_giao)
    tong_quote = sum(1 + len(y.get("thong_so", [])) for y in yeu_cau)
    khop = sum((y["trang_thai_quote"] != KHONG_KHOP) + sum(t["trang_thai_quote"] != KHONG_KHOP
                                                          for t in y.get("thong_so", [])) for y in yeu_cau)
    vi_pham = [y["id"] for y in yeu_cau if y["trang_thai_quote"] == KHONG_KHOP and not y["needs_review"]]
    if vi_pham:  # bất biến: không bao giờ trình dòng chưa kiểm như đã kiểm
        raise RuntimeError(f"Quote không khớp mà không needs_review: {vi_pham}")
    thong_ke = {
        "so_lo": len(man["lo"]), "lo_chua_co_ket_qua": thieu_lo,
        "so_yeu_cau": len(yeu_cau),
        "so_thong_so": sum(len(y.get("thong_so", [])) for y in yeu_cau),
        "chuan_hoa_thong_so": _dem_chuan_hoa(yeu_cau),
        "so_mat_hang_chuong_v_pdf": len(rg),
        "so_quote": tong_quote, "so_quote_khop": khop,
        "ty_le_quote_khop": round(khop / tong_quote, 4) if tong_quote else None,
        "so_needs_review": sum(y["needs_review"] for y in yeu_cau),
        "hang_doi_do_phu": {m: sum(h["uu_tien"] == m for h in hang_doi) for m in ("cao", "trung_binh", "thap")},
        "quote_khong_khop_ma_khong_needs_review": len(vi_pham),
    }
    return {
        "ma_tbmt": goi.ma_tbmt, "phien_ban_prompt": man["phien_ban_prompt"], "model": sorted(models),
        "parser_version": goi.summary.get("parser_version"), "phan_lo": goi.phan_lo,
        "thong_ke": thong_ke, "yeu_cau": yeu_cau, "co_llm": co_llm, "hang_doi_duyet": hang_doi,
    }
