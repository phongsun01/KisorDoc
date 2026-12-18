"""
kisorlib/ocr_offline.py
───────────────────────
Trích xuất văn bản Offline cho PDF & Ảnh phục vụ Đợt 2B (KHÔNG dùng thư viện AGPL như pymupdf):
- PDF điện tử: đọc lớp văn bản Unicode trực tiếp bằng pypdf (BSD-3-Clause).
- PDF scan / Ảnh (.png, .jpg, .jpeg, .webp, .bmp, .tif): gọi Windows WinRT OCR
  (Windows.Media.Ocr.OcrEngine) qua PowerShell -EncodedCommand với đầu ra UTF-8 chuẩn.
- Cung cấp check_winrt_ocr_vi() để kiểm tra gói ngôn ngữ Tiếng Việt (vi-VN) trên máy đích
  và hướng dẫn cài đặt rõ ràng nếu máy chưa có gói vi-VN.
"""

from __future__ import annotations

import base64
import io
import json
import subprocess
import sys
import tempfile
from pathlib import Path
from typing import Any, Dict, List, Optional

SUPPORTED_DOC_EXTENSIONS = {".pdf", ".png", ".jpg", ".jpeg", ".webp", ".bmp", ".tif", ".tiff"}
MAX_WINRT_IMAGE_DIM = 2500  # WinRT OcrEngine.MaxImageDimension = 2600px; thu nhỏ về <= 2500px để an toàn tuyệt đối
MIN_DIGITAL_CHARS_PER_PAGE = 100
MIN_SUBSTANTIAL_PAGE_CHARS = 80

VI_INSTALL_HINT = (
    "Máy Windows hiện chưa cài gói ngôn ngữ OCR Tiếng Việt (vi-VN), nên WinRT OCR offline có thể mất dấu tiếng Việt. "
    "Cách cài: Mở Windows Settings → Time & language → Language & region → Add a language → 'Tiếng Việt' "
    "(tích chọn Optical character recognition), hoặc mở PowerShell quyền Administrator chạy: Install-Language vi-VN. "
    "Nếu đang dùng Google Gemini, bạn có thể chọn chế độ 'AI Vision trực tiếp' để đọc chuẩn tiếng Việt ngay mà không cần cài gói Windows."
)


def _run_powershell_utf8(ps_script: str, timeout_sec: float = 45.0) -> str:
    """
    Thực thi PowerShell bằng -EncodedCommand (UTF-16LE) và ép đầu ra Console UTF-8
    để tuyệt đối không lỗi dấu tiếng Việt hoặc lỗi nháy đơn/nháy kép trong đường dẫn file.
    """
    if sys.platform != "win32":
        raise RuntimeError("Windows WinRT OCR chỉ hỗ trợ trên hệ điều hành Windows.")

    wrapped = (
        "$ErrorActionPreference = 'Stop'\n"
        "[Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false)\n"
        "$OutputEncoding = [Console]::OutputEncoding\n"
        + ps_script
    )
    encoded = base64.b64encode(wrapped.encode("utf-16-le")).decode("ascii")
    creationflags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
    try:
        proc = subprocess.run(
            [
                "powershell.exe",
                "-NoProfile",
                "-NonInteractive",
                "-ExecutionPolicy",
                "Bypass",
                "-EncodedCommand",
                encoded,
            ],
            capture_output=True,
            timeout=timeout_sec,
            creationflags=creationflags,
        )
    except subprocess.TimeoutExpired as exc:
        # Không ném lại TimeoutExpired gốc vì exc.cmd chứa nguyên chuỗi -EncodedCommand base64 dài
        raise RuntimeError(
            f"Quá thời gian xử lý Windows WinRT OCR ({int(timeout_sec)} giây). "
            "Hãy thử giảm số trang tài liệu hoặc chuyển sang chế độ AI Vision trực tiếp."
        ) from None
    except OSError as exc:
        raise RuntimeError(f"Không thể khởi chạy PowerShell cho Windows WinRT OCR: {exc}") from exc
    stdout_text = proc.stdout.decode("utf-8", errors="replace").strip()
    stderr_text = proc.stderr.decode("utf-8", errors="replace").strip()
    if proc.returncode != 0:
        detail = stderr_text or stdout_text or f"Exit code {proc.returncode}"
        raise RuntimeError(f"Lỗi thực thi Windows WinRT OCR: {detail[:400]}")
    return stdout_text


def check_winrt_ocr_vi() -> Dict[str, Any]:
    """
    Kiểm tra trạng thái động cơ Windows WinRT OCR trên máy đích và gói ngôn ngữ Tiếng Việt (vi-VN).
    """
    if sys.platform != "win32":
        return {
            "available": False,
            "has_vietnamese": False,
            "languages": [],
            "selected_language": None,
            "install_hint": "WinRT OCR chỉ khả dụng trên Windows.",
        }

    ps_script = r"""
[Windows.Media.Ocr.OcrEngine, Windows.Foundation, ContentType = WindowsRuntime] | Out-Null
$langs = @()
foreach ($l in [Windows.Media.Ocr.OcrEngine]::AvailableRecognizerLanguages) {
    $langs += [PSCustomObject]@{
        tag = [string]$l.LanguageTag
        name = [string]$l.DisplayName
    }
}
ConvertTo-Json -InputObject @($langs) -Compress
"""
    try:
        raw = _run_powershell_utf8(ps_script, timeout_sec=15.0)
        parsed = json.loads(raw) if raw else []
        if isinstance(parsed, dict):
            parsed = [parsed]
        tags = [str(x.get("tag") or "").strip() for x in parsed if isinstance(x, dict) and x.get("tag")]
        vi_tag = next((t for t in tags if t.lower().startswith("vi")), None)
        selected = vi_tag or (tags[0] if tags else None)
        return {
            "available": len(tags) > 0,
            "has_vietnamese": vi_tag is not None,
            "languages": tags,
            "selected_language": selected,
            "install_hint": "" if vi_tag else VI_INSTALL_HINT,
        }
    except Exception as exc:
        return {
            "available": False,
            "has_vietnamese": False,
            "languages": [],
            "selected_language": None,
            "install_hint": f"Không khởi tạo được WinRT OCR ({exc}). {VI_INSTALL_HINT}",
        }


def run_winrt_ocr_on_images(image_paths: List[Path], preferred_lang: str = "vi") -> Dict[str, Any]:
    """
    Chạy Windows.Media.Ocr.OcrEngine trên danh sách file ảnh (.png/.jpg/.bmp) trong 1 phiên PowerShell duy nhất.
    Trả về {"language_used": str, "has_vietnamese": bool, "pages": [str, ...], "text": str, "warnings": [str]}.
    """
    if not image_paths:
        return {
            "language_used": "",
            "has_vietnamese": False,
            "pages": [],
            "text": "",
            "warnings": [],
        }

    # Chuẩn hóa ảnh (.webp/.tif, CMYK/RGBA, xoay EXIF, hoặc ảnh chụp điện thoại > 2500px vượt ngưỡng WinRT 2600px)
    from PIL import Image, ImageOps

    temp_dir_obj = tempfile.TemporaryDirectory(prefix="kisordoc_ocr_")
    temp_dir = Path(temp_dir_obj.name)
    try:
        prepared_paths: List[str] = []
        resized_count = 0
        for idx, img_p in enumerate(image_paths):
            p = Path(img_p).resolve()
            if not p.is_file():
                raise FileNotFoundError(f"Không tìm thấy tệp ảnh để OCR: {p.name}")
            with Image.open(p) as raw_im:
                im = ImageOps.exif_transpose(raw_im)
                needs_resize = max(im.width, im.height) > MAX_WINRT_IMAGE_DIM
                needs_convert = (
                    needs_resize
                    or p.suffix.lower() not in {".png", ".jpg", ".jpeg", ".bmp"}
                    or im.mode not in ("RGB", "L")
                    or im is not raw_im
                )
                if not needs_convert:
                    prepared_paths.append(str(p))
                else:
                    if needs_resize:
                        im = im.copy()
                        im.thumbnail((MAX_WINRT_IMAGE_DIM, MAX_WINRT_IMAGE_DIM), Image.Resampling.LANCZOS)
                        resized_count += 1
                    out_png = temp_dir / f"page_{idx}.png"
                    im.convert("RGB").save(out_png, format="PNG")
                    prepared_paths.append(str(out_png))

        paths_json = json.dumps(prepared_paths, ensure_ascii=False)
        pref_escaped = (preferred_lang or "vi").replace("'", "")

        ps_script = f"""
Add-Type -AssemblyName System.Runtime.WindowsRuntime
[Windows.Media.Ocr.OcrEngine, Windows.Foundation, ContentType = WindowsRuntime] | Out-Null
[Windows.Globalization.Language, Windows.Foundation, ContentType = WindowsRuntime] | Out-Null
[Windows.Storage.StorageFile, Windows.Storage, ContentType = WindowsRuntime] | Out-Null
[Windows.Storage.FileAccessMode, Windows.Storage, ContentType = WindowsRuntime] | Out-Null
[Windows.Graphics.Imaging.BitmapDecoder, Windows.Graphics, ContentType = WindowsRuntime] | Out-Null
[Windows.Graphics.Imaging.SoftwareBitmap, Windows.Graphics, ContentType = WindowsRuntime] | Out-Null

$asTaskGeneric = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {{
    $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1'
}})[0]

function Await-WinRT($WinRtTask, $ResultType) {{
    $asTask = $asTaskGeneric.MakeGenericMethod($ResultType)
    $netTask = $asTask.Invoke($null, @($WinRtTask))
    $netTask.Wait(-1) | Out-Null
    return $netTask.Result
}}

$avail = @([Windows.Media.Ocr.OcrEngine]::AvailableRecognizerLanguages)
if ($avail.Count -eq 0) {{
    throw "Máy Windows chưa có bất kỳ gói ngôn ngữ WinRT OCR nào."
}}

$pref = '{pref_escaped}'
$chosenLang = $avail | Where-Object {{ $_.LanguageTag.ToLower().StartsWith($pref.ToLower()) }} | Select-Object -First 1
$hasVi = ($avail | Where-Object {{ $_.LanguageTag.ToLower().StartsWith('vi') }} | Measure-Object).Count -gt 0
if (-not $chosenLang) {{
    $chosenLang = $avail[0]
}}

$engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromLanguage($chosenLang)
if (-not $engine) {{
    $engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromUserProfileLanguages()
}}
if (-not $engine) {{
    throw "Không thể khởi tạo OcrEngine cho ngôn ngữ $($chosenLang.LanguageTag)."
}}

$fileList = ConvertFrom-Json -InputObject @'
{paths_json}
'@

$pageTexts = @()
foreach ($fp in $fileList) {{
    $sFile = Await-WinRT ([Windows.Storage.StorageFile]::GetFileFromPathAsync([string]$fp)) ([Windows.Storage.StorageFile])
    $stream = Await-WinRT ($sFile.OpenAsync([Windows.Storage.FileAccessMode]::Read)) ([Windows.Storage.Streams.IRandomAccessStream])
    try {{
        $decoder = Await-WinRT ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($stream)) ([Windows.Graphics.Imaging.BitmapDecoder])
        $bitmap = Await-WinRT ($decoder.GetSoftwareBitmapAsync()) ([Windows.Graphics.Imaging.SoftwareBitmap])
        $ocrRes = Await-WinRT ($engine.RecognizeAsync($bitmap)) ([Windows.Media.Ocr.OcrResult])
        $lines = @()
        foreach ($ln in $ocrRes.Lines) {{
            $lines += [string]$ln.Text
        }}
        $pageTexts += ($lines -join "`n")
    }} finally {{
        if ($stream -ne $null) {{ $stream.Dispose() }}
    }}
}}

$outObj = [PSCustomObject]@{{
    language_used = [string]$engine.RecognizerLanguage.LanguageTag
    has_vietnamese = [bool]$hasVi
    pages = $pageTexts
}}
ConvertTo-Json -InputObject $outObj -Compress -Depth 4
"""
        dynamic_timeout = min(240.0, max(45.0, 25.0 + len(prepared_paths) * 8.0))
        raw = _run_powershell_utf8(ps_script, timeout_sec=dynamic_timeout)
        data = json.loads(raw)
        pages = data.get("pages") or []
        if isinstance(pages, str):
            pages = [pages]
        pages_clean = [str(p).strip() for p in pages]
        has_vi = bool(data.get("has_vietnamese"))
        lang_used = str(data.get("language_used") or "")
        warnings: List[str] = []
        if not has_vi:
            warnings.append(VI_INSTALL_HINT)
        if resized_count > 0:
            warnings.append(
                f"Đã tự động thu nhỏ {resized_count} ảnh độ phân giải cao về ≤ {MAX_WINRT_IMAGE_DIM}px để tương thích Windows WinRT OCR."
            )

        joined = "\n\n".join(
            f"--- Trang {i + 1} ---\n{txt}" if len(pages_clean) > 1 else txt
            for i, txt in enumerate(pages_clean)
            if txt
        )
        return {
            "language_used": lang_used,
            "has_vietnamese": has_vi,
            "pages": pages_clean,
            "text": joined.strip(),
            "warnings": warnings,
        }
    finally:
        temp_dir_obj.cleanup()


def _page_has_image_xobject(page: Any) -> bool:
    """Kiểm tra trang PDF có đối tượng XObject kiểu `/Image` nhúng bên trong không (kể cả định dạng pypdf không tự giải mã)."""
    try:
        res = page.get("/Resources")
        if hasattr(res, "get_object"):
            res = res.get_object()
        if not isinstance(res, dict):
            return False
        xobjs = res.get("/XObject")
        if hasattr(xobjs, "get_object"):
            xobjs = xobjs.get_object()
        if not isinstance(xobjs, dict):
            return False
        for obj_ref in xobjs.values():
            obj = obj_ref.get_object() if hasattr(obj_ref, "get_object") else obj_ref
            if isinstance(obj, dict) and str(obj.get("/Subtype") or "") == "/Image":
                return True
    except Exception:
        return False
    return False


def extract_text_offline(
    file_path: Path | str,
    max_pdf_pages: int = 20,
) -> Dict[str, Any]:
    """
    Trích xuất văn bản offline từ PDF hoặc Ảnh:
    - Với PDF thuần điện tử (mọi trang đều đủ lớp text): dùng pypdf trực tiếp (nhanh, giữ 100% dấu tiếng Việt).
    - Với PDF hỗn hợp (trang điện tử + trang scan phụ lục) hoặc PDF scan thuần: giữ nguyên các trang điện tử đã đủ chữ,
      đồng thời trích ảnh / render các trang thiếu chữ để chạy WinRT OCR bổ sung và ghép lại đúng thứ tự trang.
    - Với file Ảnh (.png/.jpg/.webp...): chạy WinRT OCR.
    """
    p = Path(file_path).resolve()
    if not p.is_file():
        raise FileNotFoundError(f"Không tìm thấy file: {p.name}")

    ext = p.suffix.lower()
    if ext not in SUPPORTED_DOC_EXTENSIONS:
        raise ValueError(
            f"Định dạng '{ext}' chưa được hỗ trợ. Chỉ nhận: {', '.join(sorted(SUPPORTED_DOC_EXTENSIONS))}."
        )

    if ext != ".pdf":
        ocr_res = run_winrt_ocr_on_images([p])
        return {
            "method": f"winrt_ocr ({ocr_res['language_used']})",
            "page_count": 1,
            "text": ocr_res["text"],
            "has_vietnamese_ocr": ocr_res["has_vietnamese"],
            "warnings": ocr_res["warnings"],
        }

    # Xử lý PDF bằng pypdf (BSD-3-Clause)
    from pypdf import PdfReader

    reader = PdfReader(str(p))
    total_pages = len(reader.pages)
    if total_pages > max_pdf_pages:
        raise ValueError(
            f"File PDF '{p.name}' có {total_pages} trang, vượt giới hạn cho phép ({max_pdf_pages} trang)."
        )

    per_page_texts: List[str] = []
    total_chars = 0
    digital_page_count = 0
    for page in reader.pages:
        txt = (page.extract_text() or "").strip()
        per_page_texts.append(txt)
        total_chars += len(txt)
        if len(txt) >= MIN_DIGITAL_CHARS_PER_PAGE:
            digital_page_count += 1

    digital_pages = [
        f"--- Trang {idx + 1} ---\n{txt}" for idx, txt in enumerate(per_page_texts) if txt
    ]

    # Chỉ bỏ qua bước quét ảnh trang thiếu chữ khi TẤT CẢ các trang đều có lớp chữ điện tử đầy đủ (>= 100 ký tự/trang).
    # Nếu PDF hỗn hợp (VD: 6 trang công văn/QĐ điện tử + 4 trang scan phụ lục/bảng giá), vẫn phải kiểm tra các trang thiếu chữ!
    all_pages_digital = total_pages > 0 and digital_page_count == total_pages
    if all_pages_digital:
        return {
            "method": "pypdf_text",
            "page_count": total_pages,
            "text": "\n\n".join(digital_pages).strip(),
            "has_vietnamese_ocr": True,
            "warnings": [],
        }

    # Kiểm tra các trang thiếu chữ (< 100 ký tự): trích tối đa 3 ảnh diện tích lớn nhất (hoặc render pypdfium2 nếu ảnh nén đặc biệt)
    from PIL import Image

    with tempfile.TemporaryDirectory(prefix="kisordoc_pdfimg_") as tmp_dir:
        tmp_p = Path(tmp_dir)
        extracted_imgs: List[Path] = []
        img_page_owners: List[int] = []
        pdfium_doc = None
        try:
            for p_idx, page in enumerate(reader.pages):
                if len(per_page_texts[p_idx]) >= MIN_DIGITAL_CHARS_PER_PAGE:
                    continue  # Trang này đã có lớp chữ điện tử đầy đủ
                try:
                    page_imgs = list(page.images)
                except Exception:
                    page_imgs = []
                # Giải mã và sắp xếp theo diện tích giảm dần để lấy đúng 3 ảnh nội dung lớn nhất (không lấy nhầm logo/con dấu đứng đầu)
                candidates: List[tuple[int, int, Image.Image]] = []
                for raw_idx, img_file in enumerate(page_imgs):
                    try:
                        im = Image.open(io.BytesIO(img_file.data))
                        im.load()
                        if im.width < 120 or im.height < 60:
                            im.close()
                            continue  # bỏ qua logo/icon quá nhỏ
                        candidates.append((im.width * im.height, raw_idx, im))
                    except Exception:
                        continue
                candidates.sort(key=lambda item: (-item[0], item[1]))
                page_saved = 0
                for keep_idx, (_, _, im) in enumerate(candidates[:3]):
                    try:
                        out_img = tmp_p / f"p{p_idx + 1}_i{keep_idx + 1}.png"
                        im.convert("RGB").save(out_img, format="PNG")
                        extracted_imgs.append(out_img)
                        img_page_owners.append(p_idx)
                        page_saved += 1
                    except Exception:
                        pass
                    finally:
                        im.close()
                for _, _, leftover_im in candidates[3:]:
                    leftover_im.close()

                # Dự phòng khi trang scan dùng bộ lọc ảnh đặc biệt (CCITT/JBIG2) khiến pypdf không bóc được qua page.images
                if page_saved == 0 and _page_has_image_xobject(page):
                    try:
                        import pypdfium2 as pdfium

                        if pdfium_doc is None:
                            pdfium_doc = pdfium.PdfDocument(str(p))
                        pil_render = pdfium_doc[p_idx].render(scale=2.0).to_pil()
                        if pil_render.width >= 120 and pil_render.height >= 60:
                            out_img = tmp_p / f"p{p_idx + 1}_render.png"
                            pil_render.convert("RGB").save(out_img, format="PNG")
                            extracted_imgs.append(out_img)
                            img_page_owners.append(p_idx)
                    except Exception:
                        pass
        finally:
            if pdfium_doc is not None:
                try:
                    pdfium_doc.close()
                except Exception:
                    pass

        if not extracted_imgs:
            # Các trang ít chữ không hề chứa ảnh scan (VD: QĐ 1 trang ngắn, hoặc trang cuối công văn chỉ có chữ ký "Nơi nhận")
            if total_chars >= 25:
                sparse_warns: List[str] = []
                if total_pages > 1 and total_chars < total_pages * MIN_DIGITAL_CHARS_PER_PAGE and digital_page_count == 0:
                    sparse_warns.append(
                        f"Lớp văn bản điện tử của PDF khá ít ({total_chars} ký tự / {total_pages} trang) và không có ảnh scan nhúng để OCR bổ sung."
                    )
                return {
                    "method": "pypdf_text",
                    "page_count": total_pages,
                    "text": "\n\n".join(digital_pages).strip(),
                    "has_vietnamese_ocr": True,
                    "warnings": sparse_warns,
                }
            # Không có cả chữ lẫn ảnh nhúng -> trả cảnh báo gợi ý Gemini Vision
            return {
                "method": "pypdf_empty",
                "page_count": total_pages,
                "text": "\n\n".join(digital_pages).strip(),
                "has_vietnamese_ocr": False,
                "warnings": [
                    "PDF không có lớp văn bản điện tử và không trích xuất được ảnh trang scan. "
                    "Hãy chọn chế độ 'AI Vision trực tiếp (Google Gemini)' để đọc trực tiếp file PDF này."
                ],
            }

        scan_page_set = sorted({idx + 1 for idx in img_page_owners})
        try:
            ocr_res = run_winrt_ocr_on_images(extracted_imgs)
        except Exception as exc:
            if digital_page_count > 0:
                return {
                    "method": "pypdf_text_partial",
                    "page_count": total_pages,
                    "text": "\n\n".join(digital_pages).strip(),
                    "has_vietnamese_ocr": True,
                    "warnings": [
                        f"PDF hỗn hợp có {len(scan_page_set)} trang scan (trang {', '.join(map(str, scan_page_set))}) "
                        f"nhưng không chạy được WinRT OCR ({exc}). Nội dung các trang scan này chưa được trích xuất; "
                        "hãy bật WinRT OCR hoặc dùng chế độ 'AI Vision trực tiếp (Google Gemini)'."
                    ],
                }
            raise

        ocr_by_page: Dict[int, List[str]] = {}
        for owner_idx, ocr_txt in zip(img_page_owners, ocr_res["pages"]):
            if ocr_txt:
                ocr_by_page.setdefault(owner_idx, []).append(ocr_txt)

        merged_pages: List[str] = []
        for p_idx in range(total_pages):
            dig = per_page_texts[p_idx]
            ocr_parts = "\n".join(ocr_by_page.get(p_idx, [])).strip()
            if ocr_parts and dig and dig not in ocr_parts:
                body = f"{ocr_parts}\n{dig}"
            else:
                body = ocr_parts or dig
            if body:
                merged_pages.append(f"--- Trang {p_idx + 1} ---\n{body}" if total_pages > 1 else body)

        combined_text = "\n\n".join(merged_pages).strip()
        out_warnings = list(ocr_res["warnings"])
        if digital_page_count > 0:
            out_warnings.append(
                f"PDF hỗn hợp ({digital_page_count} trang điện tử + {len(scan_page_set)} trang scan tại trang "
                f"{', '.join(map(str, scan_page_set))}); hệ thống đã chạy WinRT OCR bổ sung cho các trang scan."
            )
        elif total_chars > 0:
            out_warnings.append(
                f"PDF có lớp chữ điện tử rất ít ({total_chars} ký tự/{total_pages} trang, có thể chỉ là chân trang/tiêu đề); "
                "hệ thống đã chạy WinRT OCR bổ sung trên ảnh trang scan."
            )
        method_lbl = (
            f"pypdf_mixed+winrt_ocr ({ocr_res['language_used']})"
            if digital_page_count > 0
            else f"pypdf_images+winrt_ocr ({ocr_res['language_used']})"
        )
        return {
            "method": method_lbl,
            "page_count": total_pages,
            "text": combined_text,
            "has_vietnamese_ocr": ocr_res["has_vietnamese"],
            "warnings": out_warnings,
        }
