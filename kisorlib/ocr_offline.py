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

    # Chuẩn hóa ảnh (VD: .webp hoặc ảnh CMYK/RGBA lạ) sang PNG tạm nếu cần để BitmapDecoder của WinRT luôn đọc được
    temp_dir_obj = tempfile.TemporaryDirectory(prefix="kisordoc_ocr_")
    temp_dir = Path(temp_dir_obj.name)
    try:
        prepared_paths: List[str] = []
        for idx, img_p in enumerate(image_paths):
            p = Path(img_p).resolve()
            if not p.is_file():
                raise FileNotFoundError(f"Không tìm thấy tệp ảnh để OCR: {p.name}")
            if p.suffix.lower() in {".png", ".jpg", ".jpeg", ".bmp"}:
                prepared_paths.append(str(p))
            else:
                from PIL import Image

                out_png = temp_dir / f"page_{idx}.png"
                with Image.open(p) as im:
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
        raw = _run_powershell_utf8(ps_script, timeout_sec=60.0)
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


def extract_text_offline(
    file_path: Path | str,
    max_pdf_pages: int = 20,
) -> Dict[str, Any]:
    """
    Trích xuất văn bản offline từ PDF hoặc Ảnh:
    - Với PDF điện tử có sẵn lớp text: dùng pypdf (nhanh, giữ 100% dấu tiếng Việt kể cả khi máy chưa cài OCR vi-VN).
    - Với PDF scan (không có lớp text, có ảnh nhúng trong trang): trích ảnh từng trang qua pypdf + Pillow rồi chạy WinRT OCR.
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

    digital_pages: List[str] = []
    total_chars = 0
    for idx, page in enumerate(reader.pages):
        txt = (page.extract_text() or "").strip()
        total_chars += len(txt)
        if txt:
            digital_pages.append(f"--- Trang {idx + 1} ---\n{txt}")

    # Nếu trung bình >= 25 ký tự/trang -> coi là PDF điện tử có lớp text
    if total_chars >= max(25, total_pages * 15):
        return {
            "method": "pypdf_text",
            "page_count": total_pages,
            "text": "\n\n".join(digital_pages).strip(),
            "has_vietnamese_ocr": True,
            "warnings": [],
        }

    # PDF dạng scan (ít/không có text): trích ảnh nhúng trong từng trang PDF để chạy WinRT OCR
    from PIL import Image

    with tempfile.TemporaryDirectory(prefix="kisordoc_pdfimg_") as tmp_dir:
        tmp_p = Path(tmp_dir)
        extracted_imgs: List[Path] = []
        for p_idx, page in enumerate(reader.pages):
            try:
                page_imgs = list(page.images)
            except Exception:
                page_imgs = []
            for i_idx, img_file in enumerate(page_imgs[:3]):  # tối đa 3 ảnh lớn nhất/trang
                try:
                    with Image.open(io.BytesIO(img_file.data)) as im:
                        if im.width < 120 or im.height < 60:
                            continue  # bỏ qua logo/icon quá nhỏ
                        out_img = tmp_p / f"p{p_idx + 1}_i{i_idx + 1}.png"
                        im.convert("RGB").save(out_img, format="PNG")
                        extracted_imgs.append(out_img)
                except Exception:
                    continue

        if not extracted_imgs:
            # Không trích được ảnh scan nào -> trả về phần text ít ỏi nếu có kèm cảnh báo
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

        ocr_res = run_winrt_ocr_on_images(extracted_imgs)
        combined_text = ocr_res["text"]
        if digital_pages and not combined_text:
            combined_text = "\n\n".join(digital_pages).strip()
        return {
            "method": f"pypdf_images+winrt_ocr ({ocr_res['language_used']})",
            "page_count": total_pages,
            "text": combined_text,
            "has_vietnamese_ocr": ocr_res["has_vietnamese"],
            "warnings": ocr_res["warnings"],
        }
