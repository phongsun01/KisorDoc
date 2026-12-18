"""
kisorlib/msc_client.py
──────────────────────
Tra cứu dữ liệu công khai từ Cổng Mua sắm công (muasamcong.mof.gov.vn)
theo số Kế hoạch LCNT (PL...) hoặc số Thông báo mời thầu (IB...) — không cần đăng nhập —
và đẩy dữ liệu thu được vào 1 dòng trong file Excel thuộc DATA_FOLDER.
"""

from __future__ import annotations

import re
import ssl
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional

import httpx
import openpyxl

from .checkpoint import create_checkpoint, delete_checkpoint, record_post_write
from .config import AppConfig
from .excel_cleaner import PROTECTED_SYSTEM_SHEETS

_FORMULA_DANGER_PREFIXES = ("=", "+", "-", "@", "\t", "\r")


def is_protected_system_sheet(cfg: AppConfig, sheet_name: str) -> bool:
    """Kiểm tra sheet có phải sheet cấu hình hệ thống (Config, Options, Workflow, S.*...) cần chặn ghi dữ liệu gói thầu."""
    s = (sheet_name or "").strip()
    if not s:
        return True
    s_low = s.lower()
    exc_prefix = (cfg.ExceptionSheet or "S.").strip().lower()
    if exc_prefix and s_low.startswith(exc_prefix):
        return True
    configured_sys = {
        (getattr(cfg, "ConfigSheet", "") or "Config").strip().lower(),
        (getattr(cfg, "OptionSheet", "") or "Options").strip().lower(),
        (getattr(cfg, "WorkflowSheet", "") or "Workflow").strip().lower(),
    }
    return s_low in PROTECTED_SYSTEM_SHEETS or s_low in configured_sys


def _write_cell_safe(ws, row_idx: int, col_idx: int, val: Any) -> None:
    """Ghi giá trị vào ô Excel và khóa chuỗi bắt đầu bằng =, +, -, @, tab, CR để chống Formula Injection."""
    cell = ws.cell(row=row_idx, column=col_idx)
    if isinstance(val, str):
        stripped = val.lstrip(" ")
        if val.startswith(_FORMULA_DANGER_PREFIXES) or stripped.startswith(_FORMULA_DANGER_PREFIXES):
            cell.value = val
            cell.data_type = "s"
            cell.quotePrefix = True
            return
    cell.value = val

MSC_BASE = "https://muasamcong.mof.gov.vn"
MSC_HOME = f"{MSC_BASE}/web/guest/contractor-selection"
MSC_SEARCH_URL = f"{MSC_BASE}/o/egp-portal-contractor-selection-v2/services/smart/search?token="
MSC_KHLCNT_DETAIL_URL = (
    f"{MSC_BASE}/o/egp-portal-contractor-selection-v2/services/expose/lcnt/"
    "bid-po-bidp-plan-project-view/get-by-id?token="
)
MSC_TBMT_DETAIL_URL = (
    f"{MSC_BASE}/o/egp-portal-contractor-selection-v2/services/expose/lcnt/"
    "bid-po-bido-notify-contractor-view/get-by-id?token="
)
MSC_KQLCNT_BY_BID_URL = (
    f"{MSC_BASE}/o/egp-portal-contractor-selection-v2/services/expose/"
    "contractor-input-result/get-by-bid-id?token="
)

_BID_FORM_MAP = {
    "CHCT": "Chỉ định thầu",
    "CHCTRG": "Chỉ định thầu rút gọn",
    "CDTRG": "Chỉ định thầu rút gọn",
    "CDT": "Chỉ định thầu",
    "DTRR": "Đấu thầu rộng rãi",
    "DTHC": "Đấu thầu hạn chế",
    "MSTT": "Mua sắm trực tiếp",
    "CHCG": "Chào hàng cạnh tranh",
    "CHHG": "Chào hàng cạnh tranh",
    "CGTT": "Chào giá trực tuyến",
    "CGTTRG": "Chào giá trực tuyến rút gọn",
    "TTH": "Tự thực hiện",
}

_BID_MODE_MAP = {
    "1_MTHS": "Một giai đoạn một túi hồ sơ",
    "1_HS": "Một giai đoạn một túi hồ sơ",
    "1_HTHS": "Một giai đoạn hai túi hồ sơ",
    "2_GD": "Hai giai đoạn",
}

_CONTRACT_TYPE_MAP = {
    "TG": "Trọn gói",
    "DGCD": "Theo đơn giá cố định",
    "DGDC": "Theo đơn giá điều chỉnh",
    "TGTG": "Theo thời gian",
}


def _first_non_empty(*vals: Any) -> Any:
    for v in vals:
        if v is None:
            continue
        if isinstance(v, str) and not v.strip():
            continue
        return v
    return None


def _as_text(v: Any) -> str:
    if v is None:
        return ""
    if isinstance(v, list):
        return " | ".join(str(x) for x in v if x is not None)
    return str(v).strip()


def _split_datetime_vi(v: Any) -> tuple[str, str]:
    """Trả về (dd/MM/YYYY, HH:MM) từ chuỗi ISO datetime."""
    s = _as_text(v)
    if not s:
        return ("", "")
    s2 = s.replace("Z", "")
    if "." in s2:
        s2 = s2.split(".", 1)[0]
    for fmt in ("%Y-%m-%dT%H:%M:%S", "%Y-%m-%d %H:%M:%S"):
        try:
            dt = datetime.strptime(s2[:19], fmt)
            return (dt.strftime("%d/%m/%Y"), dt.strftime("%H:%M"))
        except Exception:
            pass
    for fmt in ("%Y-%m-%d", "%d/%m/%Y"):
        try:
            dt = datetime.strptime(s2[:10], fmt)
            return (dt.strftime("%d/%m/%Y"), "")
        except Exception:
            pass
    return (s, "")


def _to_number_or_str(v: Any) -> Any:
    if v is None or v == "":
        return ""
    try:
        n = float(str(v).replace(",", "").strip())
        return int(n) if abs(n - int(n)) < 1e-9 else n
    except Exception:
        return str(v).strip()


def _create_msc_client() -> httpx.Client:
    ctx = ssl.create_default_context()
    ctx.set_ciphers("DEFAULT@SECLEVEL=1")
    headers = {
        "User-Agent": (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/130.0.0.0 Safari/537.36"
        ),
        "Accept": "application/json, text/plain, */*",
        "Content-Type": "application/json",
        "Origin": MSC_BASE,
        "Referer": MSC_HOME,
    }
    client = httpx.Client(verify=ctx, timeout=25.0, follow_redirects=True, headers=headers)
    return client


def _format_bid_start(x: Dict[str, Any]) -> str:
    y = x.get("bidStartYear")
    q = x.get("bidStartQuarter")
    m = x.get("bidStartMonth")
    u = _as_text(x.get("bidStartUnit")).upper()
    if y and q:
        q_text = _as_text(q).upper().replace("Q", "")
        return f"Quý {q_text}, {y}"
    if y and m not in (None, "", 0):
        return f"Tháng {m}, {y}"
    if y and u in ("Y", "YEAR"):
        return f"Năm {y}"
    if y:
        return f"Năm {y}"
    d, _ = _split_datetime_vi(
        _first_non_empty(x.get("startDate"), x.get("bidStartDate"), x.get("publicDate"), "")
    )
    return d


def _format_cperiod(x: Dict[str, Any]) -> str:
    cperiod = _first_non_empty(x.get("cperiod"), x.get("contractPeriod"))
    unit = _as_text(_first_non_empty(x.get("cperiodUnit"), x.get("contractPeriodUnit"), "")).upper()
    if cperiod in (None, ""):
        return ""
    unit_map = {"D": "ngày", "M": "tháng", "Y": "năm", "Q": "quý"}
    return f"{cperiod} {unit_map.get(unit, unit.lower())}".strip()


def lookup_msc(code: str) -> Dict[str, Any]:
    """
    Tra cứu công khai theo mã PL... (KHLCNT) hoặc IB... (TBMT).
    Trả về dict gồm summary và danh sách items (mỗi item đã map sẵn sang tên cột GoiThau).
    """
    norm = (code or "").strip().upper()
    if re.fullmatch(r"PL\d{8,}", norm):
        kind = "PL"
        doc_type = "es-plan-project-p"
    elif re.fullmatch(r"IB\d{8,}", norm):
        kind = "IB"
        doc_type = "es-notify-contractor"
    else:
        raise ValueError("Mã tra cứu phải bắt đầu bằng PL... hoặc IB... (ít nhất 8 chữ số).")

    search_payload = [{
        "pageSize": 10,
        "pageNumber": 0,
        "query": [{
            "index": "es-contractor-selection",
            "keyWord": norm,
            "matchType": "all-1",
            "matchFields": ["notifyNo", "planNo", "bidName", "procuringEntityName"],
            "filters": [
                {"fieldName": "type", "searchType": "in", "fieldValues": [doc_type]}
            ],
        }],
    }]

    with _create_msc_client() as client:
        # Lấy guest session cookies (không cần đăng nhập)
        client.get(MSC_HOME)
        r_search = client.post(MSC_SEARCH_URL, json=search_payload)
        r_search.raise_for_status()
        content = (r_search.json().get("page") or {}).get("content") or []

        if kind == "PL":
            exact = [x for x in content if _as_text(x.get("planNo") or x.get("notifyNo")).upper() == norm]
            if not exact:
                raise ValueError(f"Không tìm thấy KHLCNT có mã '{norm}' trên Mua sắm công.")
            row0 = exact[0]
            plan_id = row0.get("id")
            r_det = client.post(MSC_KHLCNT_DETAIL_URL, json={"id": plan_id})
            r_det.raise_for_status()
            det = r_det.json() if r_det.text.strip() else {}
            v = det.get("bidPoBidpPlanProjectDetailView") or {}
            pkg_list = det.get("bidpPlanDetailToProjectList") or []

            dec_date, _ = _split_datetime_vi(_first_non_empty(v.get("decisionDate"), row0.get("decisionDate")))
            pub_date, _ = _split_datetime_vi(_first_non_empty(v.get("publicDate"), row0.get("publicDate")))

            items: List[Dict[str, Any]] = []
            for idx, pkg in enumerate(pkg_list, start=1):
                if not isinstance(pkg, dict):
                    continue
                htdt_code = _as_text(_first_non_empty(pkg.get("bidForm"), "")).upper()
                mode_code = _as_text(_first_non_empty(pkg.get("bidMode"), pkg.get("selectionMethod"), "")).upper()
                ctype_code = _as_text(_first_non_empty(pkg.get("contractType"), pkg.get("ctype"), "")).upper()
                price_val = _first_non_empty(pkg.get("bidPrice"), pkg.get("packagePrice"), pkg.get("totalBidPrice"))

                mapped = {
                    "KHLCNT_ID": norm,
                    "Số hiệu gói thầu": _as_text(_first_non_empty(pkg.get("notifyNo"), pkg.get("bidNo"), f"Gói {idx}")),
                    "Tên gói thầu": _as_text(_first_non_empty(pkg.get("name"), pkg.get("bidName"), "")),
                    "Giá gói thầu": _to_number_or_str(price_val),
                    "Nguồn vốn gói thầu": _as_text(_first_non_empty(pkg.get("capitalDetail"), pkg.get("fundSource"), v.get("investmentFunds"), "")),
                    "GoiThau_HTDT": htdt_code,
                    "Hình thức LCNT": _BID_FORM_MAP.get(htdt_code, _as_text(pkg.get("bidFormName") or htdt_code)),
                    "Phương thức đấu thầu": _BID_MODE_MAP.get(mode_code, _as_text(pkg.get("selectionMethodName") or mode_code)),
                    "Thời gian tổ chức LCNT": _as_text(_first_non_empty(pkg.get("bidTime"), pkg.get("performTime"), "")),
                    "Thời gian bắt đầu tổ chức LCNT": _format_bid_start(pkg),
                    "Hình thức hợp đồng": _CONTRACT_TYPE_MAP.get(ctype_code, _as_text(pkg.get("contractTypeName") or ctype_code)),
                    "Thời gian thực hiện gói thầu": _format_cperiod(pkg),
                }
                items.append({
                    "label": f"{idx}. {mapped['Tên gói thầu'] or mapped['Số hiệu gói thầu']}",
                    "fields": mapped,
                })

            return {
                "kind": "PL",
                "code": norm,
                "title": _as_text(_first_non_empty(v.get("name"), row0.get("name"), norm)),
                "investor": _as_text(_first_non_empty(v.get("investorName"), row0.get("investorName"), row0.get("procuringEntityName"), "")),
                "decision_no": _as_text(v.get("decisionNo")),
                "decision_date": dec_date,
                "public_date": pub_date,
                "items": items,
            }

        # kind == "IB"
        exact = [x for x in content if _as_text(x.get("notifyNo")).upper() == norm]
        if not exact:
            raise ValueError(f"Không tìm thấy TBMT có mã '{norm}' trên Mua sắm công.")
        row0 = exact[0]
        notify_id = row0.get("notifyId") or row0.get("id")
        r_det = client.post(MSC_TBMT_DETAIL_URL, json={"id": notify_id})
        r_det.raise_for_status()
        det = r_det.json() if r_det.text.strip() else {}
        m = det.get("bidoNotifyContractorM") or {}

        pub_date, pub_time = _split_datetime_vi(_first_non_empty(m.get("publicDate"), row0.get("publicDate")))
        close_date, close_time = _split_datetime_vi(_first_non_empty(m.get("bidCloseDate"), row0.get("bidCloseDate")))
        open_date, open_time = _split_datetime_vi(_first_non_empty(m.get("bidOpenDate"), row0.get("bidOpenDate")))

        htdt_code = _as_text(_first_non_empty(m.get("bidForm"), row0.get("bidForm"), "")).upper()
        mode_code = _as_text(_first_non_empty(m.get("bidMode"), row0.get("bidMode"), "")).upper()
        ctype_code = _as_text(_first_non_empty(m.get("contractType"), m.get("ctype"), "")).upper()

        mapped: Dict[str, Any] = {
            "KHLCNT_ID": _as_text(_first_non_empty(m.get("planNo"), row0.get("planNo"), "")),
            "Tên gói thầu": _as_text(_first_non_empty(m.get("bidName"), row0.get("bidName"), "")),
            "Giá gói thầu": _to_number_or_str(_first_non_empty(m.get("bidPrice"), row0.get("bidPrice"))),
            "GoiThau_HTDT": htdt_code,
            "Hình thức LCNT": _BID_FORM_MAP.get(htdt_code, htdt_code),
            "Phương thức đấu thầu": "" if htdt_code in {"CGTTRG", "CGTT", "CHHG"} else _BID_MODE_MAP.get(mode_code, mode_code),
            "Hình thức hợp đồng": _CONTRACT_TYPE_MAP.get(ctype_code, ctype_code),
            "Đăng tải TBMT": norm,
            "Ngày Đăng tải TBMT": pub_date,
            "Giờ Đăng tải TBMT": pub_time,
            "Ngày đóng thầu": close_date,
            "Giờ đóng thầu": close_time,
            "Ngày mở thầu": open_date,
            "Giờ mở thầu": open_time,
        }

        # Thử lấy KQLCNT công khai nếu có bidId
        bid_id = m.get("bidId") or row0.get("bidId")
        if bid_id:
            try:
                r_kq = client.post(MSC_KQLCNT_BY_BID_URL, json={"id": bid_id})
                if r_kq.status_code == 200 and r_kq.text.strip():
                    kq_dto = (r_kq.json() or {}).get("bideContractorInputResultDTO") or {}
                    lot_results = kq_dto.get("lotResultDTO") or []
                    if isinstance(lot_results, list) and lot_results:
                        lot0 = lot_results[0] if isinstance(lot_results[0], dict) else {}
                        contractors = lot0.get("contractorList") or []
                        if isinstance(contractors, list) and contractors:
                            c0 = contractors[0] if isinstance(contractors[0], dict) else {}
                            mapped["Tên nhà thầu"] = _as_text(_first_non_empty(c0.get("orgFullname"), c0.get("contractorName"), ""))
                            mapped["Mã số thuế NT"] = _as_text(_first_non_empty(c0.get("taxCode"), c0.get("orgCode"), ""))
                            mapped["Giá trúng thầu"] = _to_number_or_str(_first_non_empty(c0.get("bidWiningPrice"), c0.get("lotFinalPrice")))
                    dec_no = _as_text(kq_dto.get("decisionNo"))
                    dec_dt, _ = _split_datetime_vi(kq_dto.get("decisionDate"))
                    if dec_no:
                        mapped["QĐ phê duyệt KQ LCNT MSC"] = dec_no
                    if dec_dt:
                        mapped["Ngày phê duyệt KQ LCNT"] = dec_dt
            except Exception:
                pass

        return {
            "kind": "IB",
            "code": norm,
            "title": mapped["Tên gói thầu"] or norm,
            "investor": _as_text(_first_non_empty(m.get("investorName"), row0.get("investorName"), row0.get("procuringEntityName"), "")),
            "decision_no": mapped.get("QĐ phê duyệt KQ LCNT MSC", ""),
            "decision_date": mapped.get("Ngày phê duyệt KQ LCNT", ""),
            "public_date": pub_date,
            "items": [{"label": f"{norm} — {mapped['Tên gói thầu']}", "fields": mapped}],
        }


def list_excel_targets(cfg: AppConfig) -> List[Dict[str, Any]]:
    """Liệt kê các file .xlsx trong DATA_FOLDER cùng danh sách sheet và cột."""
    targets: List[Dict[str, Any]] = []
    if not cfg.data_path.is_dir():
        return targets

    exc_prefix = cfg.ExceptionSheet or "S."
    for xlsx_file in sorted(cfg.data_path.glob("*.xlsx")):
        if xlsx_file.name.startswith("~$") or xlsx_file.name.startswith(exc_prefix):
            continue
        try:
            wb = openpyxl.load_workbook(xlsx_file, read_only=True, data_only=True)
            sheets: List[Dict[str, Any]] = []
            for sname in wb.sheetnames:
                if is_protected_system_sheet(cfg, sname):
                    continue
                ws = wb[sname]
                headers: List[str] = []
                for row in ws.iter_rows(min_row=1, max_row=1, values_only=True):
                    headers = [str(c).strip() for c in row if c is not None and str(c).strip()]
                    break
                sheets.append({"name": sname, "columns": headers})
            wb.close()
            if sheets:
                targets.append({"file": xlsx_file.name, "sheets": sheets})
        except Exception:
            continue
    return targets


def _detect_xlsx_rich_parts(xlsx_path: Path, wb: Any) -> List[str]:
    """Phát hiện biểu đồ (kể cả chartEx Excel 2016+), hình ảnh, hình vẽ SmartArt/Shape, PivotTable, Slicer, Macro trong file .xlsx."""
    import zipfile

    kinds: List[str] = []
    seen: set[str] = set()

    def _add(label: str) -> None:
        if label not in seen:
            seen.add(label)
            kinds.append(label)

    try:
        with zipfile.ZipFile(xlsx_path, "r") as zf:
            for name in zf.namelist():
                low = name.lower()
                if low.startswith("xl/charts/") or low.startswith("xl/chartsheets/"):
                    _add("biểu đồ")
                elif low.startswith("xl/media/"):
                    _add("hình ảnh")
                elif low.startswith("xl/drawings/drawing") and low.endswith(".xml"):
                    _add("hình vẽ/đối tượng đồ họa")
                elif low.startswith("xl/pivottables/") or low.startswith("xl/pivotcache/"):
                    _add("PivotTable")
                elif low.startswith("xl/slicers/") or low.startswith("xl/timelines/"):
                    _add("Slicer/Timeline")
                elif low.endswith("vbaproject.bin"):
                    _add("VBA Macro")
    except Exception:
        pass

    if getattr(wb, "chartsheets", None):
        _add("biểu đồ")
    for s in getattr(wb, "worksheets", []):
        if getattr(s, "_charts", None):
            _add("biểu đồ")
        if getattr(s, "_images", None):
            _add("hình ảnh")
        if getattr(s, "_pivots", None):
            _add("PivotTable")
    return kinds


def write_msc_to_excel(
    cfg: AppConfig,
    filename: str,
    sheet_name: str,
    fields: Dict[str, Any],
    match_column: str = "",
    match_value: str = "",
) -> Dict[str, Any]:
    """
    Ghi hoặc cập nhật 1 dòng trong file Excel thuộc DATA_FOLDER.
    Chỉ ghi vào các cột đã có ở dòng tiêu đề (row 1).
    """
    clean_name = Path(filename).name
    if clean_name != filename or ".." in filename:
        raise ValueError("Tên file Excel không hợp lệ.")
    if is_protected_system_sheet(cfg, sheet_name):
        raise ValueError(
            f"Không được phép ghi dữ liệu gói thầu vào sheet cấu hình hệ thống '{sheet_name}'."
        )
    target_path = cfg.data_path / clean_name
    if not target_path.is_file():
        raise FileNotFoundError(f"Không tìm thấy file Excel: {clean_name}")

    try:
        wb = openpyxl.load_workbook(target_path)
    except PermissionError as exc:
        raise PermissionError(f"File '{clean_name}' đang được mở. Vui lòng đóng Excel trước khi ghi!") from exc

    if sheet_name not in wb.sheetnames:
        wb.close()
        raise ValueError(f"Không tìm thấy sheet '{sheet_name}' trong '{clean_name}'.")

    warnings: List[str] = []
    rich_parts = _detect_xlsx_rich_parts(target_path, wb)
    if rich_parts:
        warnings.append(
            f"Workbook '{clean_name}' có chứa {', '.join(rich_parts)}; lưu qua openpyxl có thể làm mất hoặc thay đổi đối tượng đồ họa. "
            "Bản gốc đã được lưu trong Checkpoint để Hoàn tác 1 click nếu cần."
        )

    ws = wb[sheet_name]
    col_map: Dict[str, int] = {}
    col_map_lower: Dict[str, int] = {}
    for col_idx in range(1, ws.max_column + 1):
        val = ws.cell(row=1, column=col_idx).value
        if val is not None and str(val).strip():
            h = str(val).strip()
            col_map[h] = col_idx
            col_map_lower[h.lower()] = col_idx

    if not col_map:
        wb.close()
        raise ValueError(f"Sheet '{sheet_name}' chưa có dòng tiêu đề (row 1).")

    # Tìm dòng khớp nếu có match_column + match_value
    target_row: Optional[int] = None
    action = "appended"
    m_col = match_column.strip()
    m_val = match_value.strip()
    if m_col and m_val:
        m_idx = col_map.get(m_col) or col_map_lower.get(m_col.lower())
        if m_idx is None:
            wb.close()
            raise ValueError(f"Không tìm thấy cột đối chiếu '{m_col}' trong sheet '{sheet_name}'.")
        for r_idx in range(2, ws.max_row + 1):
            cell_v = ws.cell(row=r_idx, column=m_idx).value
            if cell_v is not None and str(cell_v).strip() == m_val:
                target_row = r_idx
                action = "updated"
                break

    scan_max_col = max(ws.max_column, max(col_map.values(), default=1))
    if target_row is None:
        # Quét tới toàn bộ ws.max_column để không bao giờ ghi đè dòng có dữ liệu khi header khuyết ô ở giữa hoặc có cột phụ phía sau
        last_non_empty = 1
        for r_idx in range(2, ws.max_row + 1):
            row_has_data = False
            for c in range(1, scan_max_col + 1):
                cv = ws.cell(row=r_idx, column=c).value
                if cv is not None and not (isinstance(cv, str) and cv.strip() == ""):
                    row_has_data = True
                    break
            if row_has_data:
                last_non_empty = r_idx
        target_row = last_non_empty + 1

        # Tự tăng cột TT nếu có và chưa được truyền
        if "TT" in col_map and "TT" not in fields:
            tt_col = col_map["TT"]
            max_tt = 0
            for r_idx in range(2, target_row):
                v = ws.cell(row=r_idx, column=tt_col).value
                try:
                    max_tt = max(max_tt, int(float(v)))
                except Exception:
                    pass
            ws.cell(row=target_row, column=tt_col, value=max_tt + 1)

    written_columns: List[str] = []
    written_col_indices: set[int] = set()
    for k, v in fields.items():
        if v is None or (isinstance(v, str) and v.strip() == ""):
            continue
        c_idx = col_map.get(k) or col_map_lower.get(k.lower())
        if c_idx is not None:
            _write_cell_safe(ws, target_row, c_idx, v)
            written_columns.append(k)
            written_col_indices.add(c_idx)

    if action == "updated":
        retained_cols: List[str] = []
        for h_name, c_idx in col_map.items():
            if h_name == "TT" or c_idx in written_col_indices:
                continue
            existing_v = ws.cell(row=target_row, column=c_idx).value
            if existing_v is not None and str(existing_v).strip() != "":
                retained_cols.append(h_name)
        if retained_cols:
            preview_retained = ", ".join(retained_cols[:8]) + (
                f" (+{len(retained_cols) - 8} cột khác)" if len(retained_cols) > 8 else ""
            )
            warnings.append(
                f"Chế độ cập nhật giữ nguyên dữ liệu cũ ở {len(retained_cols)} cột không có trong bản trích xuất mới ({preview_retained})."
            )

    cp_meta = create_checkpoint(
        paths=[target_path],
        label=f"Đẩy dữ liệu MSC → {clean_name} [{sheet_name}]",
        backup_dir=cfg.checkpoint_path,
    )
    cp_id = cp_meta["checkpoint_id"]
    try:
        wb.save(target_path)
    except PermissionError as exc:
        wb.close()
        delete_checkpoint(cp_id, cfg.checkpoint_path)
        raise PermissionError(f"Không thể lưu '{clean_name}' vì file đang được mở trong Excel!") from exc
    except Exception:
        wb.close()
        delete_checkpoint(cp_id, cfg.checkpoint_path)
        raise
    wb.close()
    try:
        record_post_write(cp_id, cfg.checkpoint_path)
    except Exception:
        pass

    return {
        "ok": True,
        "action": action,
        "file": clean_name,
        "sheet": sheet_name,
        "row_index": target_row,
        "written_columns": written_columns,
        "warnings": warnings,
        "checkpoint_id": cp_id,
    }
