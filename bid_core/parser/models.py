"""Kiểu dữ liệu đầu ra của parser."""

from __future__ import annotations

from dataclasses import asdict, dataclass, field

# Trạng thái tài liệu sau khi đọc
OK = "ok"
CAN_OCR = "can_ocr"  # PDF không có lớp chữ: MVP không làm OCR HSMT
KHONG_HO_TRO = "khong_ho_tro"  # định dạng chưa đọc (.doc, ảnh...)
LOI = "loi"  # file hỏng / không mở được

TRANG_THAI_MO_TA = {
    OK: "đọc được",
    CAN_OCR: "cần OCR (PDF không có lớp chữ)",
    KHONG_HO_TRO: "định dạng chưa hỗ trợ",
    LOI: "không mở được",
}


@dataclass
class Block:
    """Một khối văn bản có định danh ổn định.

    `block_id` dạng `<mã tài liệu>:<số>` cho DOCX (số thứ tự đoạn không rỗng theo thứ tự văn bản,
    kể cả đoạn trong ô bảng) và `<mã tài liệu>:<trang>.<số>` cho PDF. Cùng file cho cùng `block_id`.
    `bat_dau`/`ket_thuc` là offset trong `ParsedDocument.text` (các khối nối bằng "\\n").
    """

    block_id: str
    loai: str  # doan | tieu_de | hang_bang | o_bang (khớp bảng `khoi`)
    van_ban: str
    trang: int | None = None
    bang: int | None = None  # bảng thứ mấy trong tài liệu (từ 1)
    hang: int | None = None  # hàng trong bảng (từ 1)
    cot: int | None = None  # cột lưới trong bảng (từ 1)
    hang_tieu_de: bool = False  # hàng lặp tiêu đề bảng (w:tblHeader)
    bat_dau: int = 0
    ket_thuc: int = 0

    @property
    def duong_dan(self) -> str:
        parts = []
        if self.trang is not None:
            parts.append(f"trang {self.trang}")
        if self.bang is not None:
            parts.append(f"bảng {self.bang}")
        if self.hang is not None:
            parts.append(f"hàng {self.hang}")
        if self.cot is not None:
            parts.append(f"cột {self.cot}")
        return ", ".join(parts)

    def to_dict(self) -> dict:
        d = {k: v for k, v in asdict(self).items() if v is not None and v is not False}
        d["duong_dan"] = self.duong_dan
        return d


@dataclass
class ParsedDocument:
    ma: str  # mã tài liệu, tiền tố của block_id (WF, CV, M3...)
    ten_file: str
    duong_dan: str
    sha256: str
    dinh_dang: str
    vai_tro: str  # webform | chuong_5 | muc_3 | muc_4 | khac
    trang_thai: str = OK
    ghi_chu: str = ""
    so_trang: int | None = None
    trang_khong_chu: list[int] = field(default_factory=list)
    blocks: list[Block] = field(default_factory=list)

    @property
    def text(self) -> str:
        return "\n".join(b.van_ban for b in self.blocks)

    def finalize(self) -> None:
        """Tính offset của từng khối trong `text`."""
        pos = 0
        for b in self.blocks:
            b.bat_dau = pos
            b.ket_thuc = pos + len(b.van_ban)
            pos = b.ket_thuc + 1

    def block(self, block_id: str) -> Block | None:
        for b in self.blocks:
            if b.block_id == block_id:
                return b
        return None

    def summary(self) -> dict:
        return {
            "ma": self.ma,
            "ten_file": self.ten_file,
            "duong_dan": self.duong_dan,
            "sha256": self.sha256,
            "dinh_dang": self.dinh_dang,
            "vai_tro": self.vai_tro,
            "trang_thai": self.trang_thai,
            "ghi_chu": self.ghi_chu,
            "so_trang": self.so_trang,
            "trang_khong_chu": self.trang_khong_chu,
            "so_khoi": len(self.blocks),
        }
