"""Chuyển PDF sang Word: nhận diện theo từng trang text/scan.

- Trang có text : pdf2docx (giữ layout, bảng, ảnh).
- Trang scan ảnh: OCR (Tesseract, PaddleOCR hoặc EasyOCR) rồi dựng DOCX qua layout_ocr.
- PDF lẫn 2 loại trang được xử lý từng trang, không quyết định cả file.
"""
from __future__ import annotations

import json
import os
import queue
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import tkinter as tk
import unicodedata
import warnings
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

import cv2
import numpy as np
import pymupdf
import pytesseract
from docx import Document
from PIL import Image
from pytesseract import Output

import updater
from version import APP_VERSION

# pdf2docx import alias `fitz` cũ; PyMuPDF in cảnh báo thẳng ra luồng message
# của nó (không phải Python warnings). Chỉ tắt trong lúc import rồi khôi phục.
_saved_message_stream = pymupdf._g_out_message
pymupdf._g_out_message = None
try:
    from pdf2docx import Converter
finally:
    pymupdf._g_out_message = _saved_message_stream

TESSERACT_CANDIDATES = (
    r"C:\Program Files\Tesseract-OCR\tesseract.exe",
    r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe",
)
OCR_LANG = "vie+eng"
OCR_LANGS = ("vie+eng", "vie", "eng+vie", "vie (giữ dấu)")
BACKENDS = ("Tesseract", "PaddleOCR", "EasyOCR")
OCR_DPI = 300
LOW_SCAN_DPI = 150  # ảnh gốc dưới mức này: phóng bicubic + cảnh báo
PADDLE_TIER = "small"
DPI_CHOICES = ("200", "300")
TEXT_CHARS_PER_PAGE = 50
MODE_FRAME = "Sát bản gốc"
MODE_FLOW = "Dễ chỉnh sửa"

# Bản đóng gói: cố định cấu hình, không cho người dùng chọn lại.
FIXED_BACKEND = "Tesseract"
FIXED_MODE = MODE_FLOW
FIXED_DPI = 300
FIXED_LANG = "vie (giữ dấu)"
AUTHOR_INFO = "© 2026 Khanhnq • Máy tính gia khang • SDT 0362102648"
# Nguồn kiểm tra cập nhật: GitHub Releases của repo công khai này.
GITHUB_OWNER = "khanhnqgiakhang-bot"
GITHUB_REPO = "pdf-sang-word"
UPDATE_CHECK_DELAY_MS = 800

ROOT_DIR = Path(__file__).resolve().parent
# Khi chạy từ installer, thư mục cài đặt là nơi chứa file exe (cạnh Tesseract-OCR).
APP_DIR = Path(sys.executable).resolve().parent if getattr(sys, "frozen", False) else ROOT_DIR
PADDLE_PY = ROOT_DIR / ".venv_paddle" / "Scripts" / "python.exe"
PADDLE_WORKER = ROOT_DIR / "paddle_ocr_worker.py"


def app_temp_dir() -> Path:
    base = Path(os.environ.get("LOCALAPPDATA", tempfile.gettempdir())) / "Temp" / "opencode"
    base.mkdir(parents=True, exist_ok=True)
    return base


def find_tesseract() -> str | None:
    # Ưu tiên bản Tesseract đi cùng installer, rồi mới tới bản cài hệ thống.
    candidates = (APP_DIR / "Tesseract-OCR" / "tesseract.exe",) + TESSERACT_CANDIDATES
    for path in candidates:
        if Path(path).is_file():
            tessdata = Path(path).parent / "tessdata"
            if tessdata.is_dir():
                os.environ["TESSDATA_PREFIX"] = str(tessdata)
            return str(path)
    return None


TESSERACT_EXE = find_tesseract()
if TESSERACT_EXE:
    pytesseract.pytesseract.tesseract_cmd = TESSERACT_EXE

_EASYOCR_READER = None


def get_easyocr_reader():
    """Khởi tạo EasyOCR một lần. Vá tương thích với torchvision/Pillow mới."""
    global _EASYOCR_READER
    if _EASYOCR_READER is None:
        from PIL import Image as PILImage

        if not hasattr(PILImage, "ANTIALIAS"):
            PILImage.ANTIALIAS = PILImage.Resampling.LANCZOS

        import torchvision.models as models
        import torchvision.models.vgg as vgg

        if not hasattr(vgg, "model_urls"):
            vgg.model_urls = {
                "vgg16_bn": "https://download.pytorch.org/models/vgg16_bn-6c64b313.pth"
            }
        if not getattr(models.vgg16_bn, "_ocr_compat", False):
            original = models.vgg16_bn

            def compat(*args, pretrained=None, weights=None, **kwargs):
                if pretrained is not None:
                    weights = "DEFAULT" if pretrained else None
                return original(*args, weights=weights, **kwargs)

            compat._ocr_compat = True
            models.vgg16_bn = compat
            vgg.vgg16_bn = compat

        # EasyOCR 1.5 dùng API torch đã deprecated và luôn bật pin_memory dù chạy CPU.
        warnings.filterwarnings("ignore", category=UserWarning, message=r"torch\.quantize_per_tensor.*")
        warnings.filterwarnings(
            "ignore", category=UserWarning, message=r"'pin_memory' argument is set as true.*"
        )

        import easyocr

        _EASYOCR_READER = easyocr.Reader(["vi", "en"], gpu=False, verbose=False)
    return _EASYOCR_READER


def page_counts(pdf_path: Path) -> int:
    with pymupdf.open(pdf_path) as doc:
        return doc.page_count


_GARBLED_MARKERS = ("cid:", "\ufffd")
_WORD_RE = re.compile(r"[^\W\d_]+", re.UNICODE)
_VALID_WORD_RE = re.compile(r"[A-Za-zÀ-ỹ]+")


def page_text_needs_ocr(text: str) -> bool:
    """Trang ít chữ, hoặc có text layer rác (font VNI/TCVN3/cid) → cần OCR."""
    text = text.strip()
    if len(text) < TEXT_CHARS_PER_PAGE:
        return True
    if any(marker in text for marker in _GARBLED_MARKERS):
        return True
    if any(0xE000 <= ord(ch) <= 0xF8FF or 0x80 <= ord(ch) <= 0x9F for ch in text):
        return True
    tokens = _WORD_RE.findall(text)
    if not tokens:
        return True
    valid = sum(1 for token in tokens if _VALID_WORD_RE.fullmatch(token))
    return valid / len(tokens) < 0.6


def is_scanned_pages(pdf_path: Path) -> list[bool]:
    """Quyết định scan theo từng trang, không lấy trung bình cả file."""
    with pymupdf.open(pdf_path) as doc:
        return [page_text_needs_ocr(page.get_text()) for page in doc]


def is_scanned(pdf_path: Path) -> bool:
    """Giữ lại API cũ: coi là scan khi mọi trang đều là scan."""
    return all(is_scanned_pages(pdf_path))


def normalize_docx_text(path: Path) -> None:
    """Đưa mọi run trong DOCX về NFC, kể cả ô bảng (đường pdf2docx)."""
    document = Document(path)
    changed = False
    for paragraph in document.paragraphs:
        for run in paragraph.runs:
            fixed = unicodedata.normalize("NFC", run.text)
            if fixed != run.text:
                run.text = fixed
                changed = True
    for table in document.tables:
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    for run in paragraph.runs:
                        fixed = unicodedata.normalize("NFC", run.text)
                        if fixed != run.text:
                            run.text = fixed
                            changed = True
    if changed:
        document.save(path)


def convert_text_pdf(pdf_path: Path, out_path: Path) -> None:
    cv = Converter(str(pdf_path))
    try:
        cv.convert(
            str(out_path),
            parse_lattice_table=True,
            connected_border_tolerance=0.5,
        )
    finally:
        cv.close()
    normalize_docx_text(out_path)


def docx_is_empty(path: Path) -> bool:
    document = Document(path)
    return not (document.paragraphs or document.tables or document.inline_shapes)


def _native_dpi(page) -> float | None:
    """DPI thật của ảnh nhúng trong trang scan (None nếu trang chỉ có vector)."""
    try:
        images = page.get_images(full=True)
    except Exception:
        return None
    best: tuple[int, int, int] | None = None
    for item in images:
        try:
            info = page.parent.extract_image(item[0])
            width, height = int(info["width"]), int(info["height"])
        except Exception:
            continue
        if best is None or width * height > best[0]:
            best = (width * height, width, height)
    if best is None:
        return None
    _, width, height = best
    long_pt = max(page.rect.width, page.rect.height)
    if long_pt <= 1:
        return None
    return max(width, height) / (long_pt / 72.0)


def _render_dpi(doc, flags: list[bool], dpi: int, log=None) -> int:
    """Chọn DPI render theo ảnh gốc: chữ 5pt chỉ đọc được nếu không hạ độ phân giải.

    Scan 600 dpi render ở 300 sẽ nát dấu và nét kẻ bảng; scan 200 dpi vẫn nên
    render 300 (phóng lên vô hại). Trần 400 để không chậm gấp đôi vô ích.
    """
    if dpi < 300:
        return dpi
    for index, page in enumerate(doc):
        if index >= len(flags) or not flags[index]:
            continue
        native = _native_dpi(page)
        if native is None:
            return dpi
        chosen = int(min(400, max(dpi, round(native))))
        if chosen != dpi and log is not None:
            log(f"Ảnh gốc {native:.0f} dpi → render {chosen} dpi", "info")
        return chosen
    return dpi


def _low_scan_dpi(page) -> int | None:
    """DPI thật nếu trang scan có ảnh gốc dưới LOW_SCAN_DPI, ngược lại None.

    Tính theo khung đặt ảnh chứ không theo cả trang (ảnh nhỏ trên trang lớn không
    phải là ảnh mờ). PDF nhiều lớp (nền thô + mặt nạ chữ nét) không bị coi là mờ.
    """
    try:
        infos = [i for i in page.get_image_info() if i["width"] > 0 and i["height"] > 0]
        areas = [abs(pymupdf.Rect(i["bbox"]) & page.rect) for i in infos]
        if not infos or sum(areas) < 0.5 * abs(page.rect):
            return None
        biggest = max(areas)
        dpi = 0.0
        for info, area in zip(infos, areas):
            if area < 0.5 * biggest:
                continue
            box = pymupdf.Rect(info["bbox"])
            dpi = max(dpi, max(info["width"], info["height"]) * 72 / max(box.width, box.height))
        # Mặt nạ chữ (stencil/SMask) không có trong get_image_info.
        long_in = max(page.rect.width, page.rect.height) / 72
        for item in page.get_images(full=True):
            sides = [item[2], item[3]]
            if item[1]:
                for key in ("Width", "Height"):
                    kind, value = page.parent.xref_get_key(item[1], key)
                    if kind == "int":
                        sides.append(int(value))
            dpi = max(dpi, max(sides) / long_in)
    except Exception:
        return None
    return round(dpi) if 0 < round(dpi) < LOW_SCAN_DPI else None


def _render_page(page, scale: float, colorspace, low_dpi: int | None = None) -> Image.Image:
    """Render trang; ảnh gốc mờ thì render đúng DPI gốc rồi phóng bicubic.

    Để PyMuPDF tự phóng ảnh 72–120 dpi làm rụng dấu tiếng Việt nhiều hơn hẳn.
    """
    mode = "L" if colorspace.n == 1 else "RGB"
    base = low_dpi / 72 if low_dpi else scale
    pix = page.get_pixmap(matrix=pymupdf.Matrix(base, base), colorspace=colorspace)
    image = Image.frombytes(mode, (pix.width, pix.height), pix.samples)
    if not low_dpi:
        return image
    target = (page.rect * pymupdf.Matrix(scale, scale)).irect
    array = cv2.resize(
        np.array(image), (target.width, target.height), interpolation=cv2.INTER_CUBIC
    )
    return Image.fromarray(array)


def _projection_skew(gray: np.ndarray) -> float | None:
    """Góc nghiêng (độ) làm hàng chữ/đường kẻ ngang sắc nét nhất.

    minAreaRect trên toàn bộ nét mực bị bảng biểu và vệt scan kéo lệch (đo trên
    `Baocao TH.pdf`: minAreaRect trả -0.62° trong khi trang gần như thẳng, làm
    đường kẻ ngang của bảng nhòe hết). Quét góc ±4° ở ảnh thu nhỏ rồi chọn góc
    có hình chiếu ngang "dồn hàng" nhất là ổn định hơn cho cả trang chữ và bảng.
    """
    height, width = gray.shape
    if min(height, width) < 200:
        return None
    factor = 1200.0 / max(height, width)
    small = (
        cv2.resize(gray, None, fx=factor, fy=factor, interpolation=cv2.INTER_AREA)
        if factor < 1
        else gray
    )
    edge = int(min(small.shape) * 0.03)
    roi = small[edge : small.shape[0] - edge, edge : small.shape[1] - edge]
    ink = (roi < 160).astype(np.float32)
    if roi.size == 0 or ink.sum() < 200:
        return None
    center = (ink.shape[1] / 2, ink.shape[0] / 2)

    def score(angle: float) -> float:
        matrix = cv2.getRotationMatrix2D(center, angle, 1.0)
        rotated = cv2.warpAffine(
            ink, matrix, (ink.shape[1], ink.shape[0]), flags=cv2.INTER_NEAREST
        )
        profile = rotated.sum(axis=1)
        return float(np.square(profile).sum())

    base = score(0.0)
    best_angle, best = 0.0, base
    for angle in np.arange(-4.0, 4.001, 0.1):
        value = score(float(angle))
        if value > best:
            best_angle, best = float(angle), value
    for angle in np.arange(best_angle - 0.09, best_angle + 0.091, 0.02):
        value = score(float(angle))
        if value > best:
            best_angle, best = float(angle), value
    # Dưới 0.12° coi như thẳng; đòi hỏi cải thiện rõ để khỏi xoay theo nhiễu.
    if abs(best_angle) < 0.12 or best < base * 1.01:
        return None
    return best_angle


def _rotation_params(image: Image.Image) -> tuple[int, float | None, tuple[float, float] | None]:
    """Tính một lần: góc OSD + góc deskew + tâm, dùng cho cả 2 bản ảnh của trang."""
    gray_image = image.convert("L") if image.mode != "L" else image
    rotate = 0
    try:
        osd = pytesseract.image_to_osd(gray_image, output_type=Output.DICT)
        angle = int(osd.get("rotate", 0))
        if angle in (90, 180, 270):
            rotate = angle
    except Exception:
        pass

    working = gray_image.rotate(rotate, expand=True, fillcolor=255) if rotate else gray_image
    gray = np.array(working)
    skew = _projection_skew(gray)
    if skew is None:
        return rotate, None, None
    # Tâm minAreaRect cũ không còn dùng; giữ tâm ảnh để phép xoay đối xứng.
    return rotate, skew, (float(gray.shape[1]) / 2, float(gray.shape[0]) / 2)


def _apply_rotation(image: Image.Image, rotate: int, skew, center) -> Image.Image:
    """Áp phép biến đổi đã tính để ảnh xám (OCR) và ảnh màu (overlay) khớp nhau."""
    fill = (255, 255, 255) if image.mode == "RGB" else 255
    if rotate:
        image = image.rotate(rotate, expand=True, fillcolor=fill)
    if skew is not None and center is not None:
        matrix = cv2.getRotationMatrix2D(center, skew, 1.0)
        array = cv2.warpAffine(np.array(image), matrix, (image.width, image.height), borderValue=fill)
        image = Image.fromarray(array)
    return image


def _preprocess(image: Image.Image) -> Image.Image:
    """API một ảnh, giữ lại cho smoke test/caller cũ."""
    return _apply_rotation(image, *_rotation_params(image))


def paddle_pages(images: list[Image.Image], progress=None, cancel=None) -> list[list]:
    """Gọi PaddleOCR trong venv riêng; trả về Word theo từng trang."""
    from layout_ocr import Word, _mark_bold

    if not PADDLE_PY.is_file() or not PADDLE_WORKER.is_file():
        raise RuntimeError(
            "Chưa có môi trường PaddleOCR. Chạy:\n"
            'py -3.12 -m venv ".venv_paddle" rồi cài paddleocr==3.7.0 và onnxruntime'
        )

    work = Path(tempfile.mkdtemp(prefix="paddle_", dir=app_temp_dir()))
    try:
        image_list = []
        for number, image in enumerate(images, start=1):
            path = work / f"page_{number:04d}.png"
            image.save(path)
            image_list.append(str(path))
        jobs = work / "images.json"
        result = work / "words.json"
        jobs.write_text(json.dumps(image_list), encoding="utf-8")

        stderr_path = work / "stderr.txt"
        with stderr_path.open("wb") as stderr_file:
            process = subprocess.Popen(
                [str(PADDLE_PY), "-u", str(PADDLE_WORKER), str(jobs), str(result), PADDLE_TIER],
                stdout=subprocess.PIPE,
                stderr=stderr_file,
                text=True,
                encoding="utf-8",
                errors="replace",
            )
            assert process.stdout is not None
            for line in process.stdout:
                if cancel is not None and cancel.is_set():
                    process.terminate()
                    process.wait()
                    raise InterruptedError("Đã hủy.")
                line = line.strip()
                if line.startswith("PAGE "):
                    if progress is not None:
                        progress(int(line.split()[1]))
                elif line.startswith("ERROR "):
                    raise RuntimeError(line[6:])
            process.wait()

        if cancel is not None and cancel.is_set():
            raise InterruptedError("Đã hủy.")
        if process.returncode != 0:
            detail = stderr_path.read_text(encoding="utf-8", errors="replace")[-600:]
            raise RuntimeError(f"PaddleOCR lỗi (mã {process.returncode}): {detail}")
        if not result.is_file():
            raise RuntimeError("PaddleOCR không trả kết quả.")

        raw_pages = json.loads(result.read_text(encoding="utf-8"))
        pages: list[list] = []
        for raw, image in zip(raw_pages, images):
            words = [
                Word(
                    float(item["left"]),
                    float(item["top"]),
                    float(item["right"]),
                    float(item["bottom"]),
                    str(item["text"]),
                    float(item["conf"]),
                    int(item.get("block", 0)),
                    int(item.get("par", 0)),
                    int(item.get("line", 0)),
                    suspect=float(item["conf"]) < 30.0,
                )
                for item in raw
                if str(item.get("text", "")).strip()
            ]
            _mark_bold(words, np.array(image))
            pages.append(words)
        return pages
    finally:
        shutil.rmtree(work, ignore_errors=True)


def convert_scanned_pdf(
    pdf_path: Path,
    out_path: Path,
    backend: str = "Tesseract",
    dpi: int = OCR_DPI,
    lang: str = OCR_LANG,
    mode: str = MODE_FRAME,
    page_flags: list[bool] | None = None,
    progress=None,
    cancel=None,
    log=None,
) -> None:
    """OCR các trang scan; trang có text lấy word có tọa độ thẳng từ PDF."""
    from layout_ocr import (
        build_docx,
        enhance_for_ocr,
        refine_low_conf,
        remove_long_lines,
        verify_docx,
        words_from_easyocr,
        words_from_pdf_text,
        words_from_tesseract,
    )

    use_easyocr = backend == "EasyOCR"
    use_paddle = backend == "PaddleOCR"
    if backend == "Tesseract" and not TESSERACT_EXE:
        raise RuntimeError(
            "Không tìm thấy Tesseract. Cài đặt rồi chạy lại:\n"
            "winget install -e --id UB-Mannheim.TesseractOCR"
        )

    reader = get_easyocr_reader() if use_easyocr else None
    if use_easyocr:
        import numpy as _np

    config = "--psm 3 -c preserve_interword_spaces=1"
    if lang == "vie (giữ dấu)":
        # đo trên scan tiếng Việt: vie+eng/psm3 rụng dấu ("Tieng ... dâu"),
        # vie/psm6 giữ đúng "Tiếng ... dấu". Đổi lang thật trước khi OCR.
        lang = "vie"
        config = "--psm 6 -c preserve_interword_spaces=1"
    pages: list[list] = []
    paddle_indices: list[int] = []
    paddle_images: list[Image.Image] = []
    widths: list[float] = []
    sizes: list[tuple[float, float]] = []
    color_pages: list[Image.Image | None] = []
    with pymupdf.open(pdf_path) as doc:
        flags = page_flags or [True] * doc.page_count
        dpi = _render_dpi(doc, flags, dpi, log)
        scale = dpi / 72
        low_dpis = [_low_scan_dpi(page) if flags[i] else None for i, page in enumerate(doc)]
        if log is not None and any(low_dpis):
            numbers = [i + 1 for i, value in enumerate(low_dpis) if value]
            shown = ", ".join(map(str, numbers[:10])) + (", ..." if len(numbers) > 10 else "")
            log(
                f"CẢNH BÁO: ảnh gốc mờ, chỉ {min(v for v in low_dpis if v)} dpi "
                f"(trang {shown}) → chữ dễ sai, nên scan lại ở 300 dpi.",
                "err",
            )
        for index, page in enumerate(doc):
            if cancel is not None and cancel.is_set():
                raise InterruptedError("Đã hủy.")
            if not flags[index]:
                words = words_from_pdf_text(page, scale)
                color_pages.append(None)
            else:
                gray_raw = _render_page(page, scale, pymupdf.csGRAY, low_dpis[index])
                rotate, skew, center = _rotation_params(gray_raw)
                image = _apply_rotation(gray_raw, rotate, skew, center)
                # Xóa nét kẻ bảng trước khi OCR (psm 3 bỏ trang nếu có lưới),
                # nhưng giữ ảnh màu gốc cho detect_tables và overlay.
                ocr_image = remove_long_lines(image)
                if use_paddle:
                    words = []
                    paddle_indices.append(index)
                    paddle_images.append(ocr_image)
                elif use_easyocr:
                    words = words_from_easyocr(reader, _np.array(ocr_image.convert("RGB")))
                else:
                    # Đo trên scan tiếng Việt: làm phẳng nền ngay lượt đầu giúp
                    # chữ nhỏ/dấu không bị nát; refine_low_conf tự enhance lại
                    # từ ảnh gốc nên truyền ocr_image, không truyền ảnh đã enhance.
                    first_pass = Image.fromarray(enhance_for_ocr(np.array(ocr_image)))
                    words = words_from_tesseract(first_pass, lang, config)
                    words = refine_low_conf(words, ocr_image, lang)
                # Luôn render ảnh màu: build_docx cần nó để tìm lưới bảng thật,
                # dù chế độ flow không vẽ overlay ảnh.
                color_raw = _render_page(page, scale, pymupdf.csRGB, low_dpis[index])
                color_pages.append(_apply_rotation(color_raw, rotate, skew, center))
            pages.append(words)
            widths.append(float(page.rect.width * scale))
            sizes.append((float(page.rect.width), float(page.rect.height)))
            if progress is not None and (not use_paddle or not flags[index]):
                progress(index + 1)

    if use_paddle and paddle_images:
        batches = paddle_pages(
            paddle_images,
            progress=(lambda n: progress(paddle_indices[n - 1] + 1)) if progress else None,
            cancel=cancel,
        )
        for index, words in zip(paddle_indices, batches):
            pages[index] = words

    internal_mode = "frame" if mode == MODE_FRAME else "flow"
    tables = build_docx(
        pages, out_path, dpi, widths, sizes, internal_mode,
        color_pages if any(page is not None for page in color_pages) else None,
    )
    if log is not None:
        for warning in verify_docx(out_path, pages, sizes, tables, color_pages):
            log(f"KIỂM TRA: {warning}", "err")


class App:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title(f"PDF sang Word {APP_VERSION}")
        self.root.geometry("620x500")
        self.root.minsize(560, 420)

        self.files: list[Path] = []
        self.last_outputs: list[Path] = []
        self.running = False
        self.cancel_event = threading.Event()
        self.q: queue.Queue[tuple[str, str]] = queue.Queue()

        self.update_info: updater.UpdateInfo | None = None
        self.update_prompted = False
        self.update_prompt_pending = False
        self.update_ready_pending: Path | None = None
        self.update_window: tk.Toplevel | None = None
        self.update_bar: ttk.Progressbar | None = None
        self.update_label: tk.StringVar | None = None

        self._build_ui()
        self._log(f"PDF sang Word {APP_VERSION}")
        self.root.after(100, self._poll)
        self.root.after(UPDATE_CHECK_DELAY_MS, self._check_updates)

    def _build_ui(self) -> None:
        tk.Label(
            self.root, text="Chọn file PDF (có text, scan ảnh hoặc lẫn cả hai)",
            font=("Segoe UI", 11, "bold"),
        ).pack(anchor="w", padx=10, pady=6)

        top = ttk.Frame(self.root)
        top.pack(fill="x", padx=10)
        ttk.Button(top, text="Thêm PDF...", command=self._add_files).pack(side="left")
        ttk.Button(top, text="Xóa danh sách", command=self._clear_files).pack(side="left", padx=6)

        self.listbox = tk.Listbox(self.root, height=6)
        self.listbox.pack(fill="x", padx=10, pady=4)

        tk.Label(
            self.root,
            text=(
                "Cấu hình cố định: Dễ chỉnh sửa • Tesseract • 300 DPI • Tiếng Việt (giữ dấu)\n"
                "Bấm Chuyển → chọn nơi lưu file .docx (nhiều PDF: chọn thư mục)."
            ),
            foreground="#1b5e20",
            font=("Segoe UI", 9),
            justify="left",
        ).pack(anchor="w", padx=10, pady=4)

        self.progress = ttk.Progressbar(self.root, mode="determinate")
        self.progress.pack(fill="x", padx=10, pady=8)
        self.progress_label = tk.StringVar(value="")
        tk.Label(self.root, textvariable=self.progress_label).pack(anchor="w", padx=10)

        buttons = ttk.Frame(self.root)
        buttons.pack(pady=4)
        self.convert_btn = ttk.Button(buttons, text="Bắt đầu chuyển", command=self._start)
        self.convert_btn.pack(side="left")
        self.cancel_btn = ttk.Button(
            buttons, text="Hủy", command=self._cancel, state="disabled"
        )
        self.cancel_btn.pack(side="left", padx=6)

        self.log_box = tk.Text(self.root, height=8, state="disabled", wrap="word")
        self.log_box.pack(fill="both", expand=True, padx=10, pady=6)

        tk.Label(
            self.root,
            text=AUTHOR_INFO,
            foreground="#616161",
            font=("Segoe UI", 8),
        ).pack(anchor="e", padx=10, pady=(0, 4))

        if not TESSERACT_EXE:
            self._log("CẢNH BÁO: chưa có Tesseract → trang scan sẽ báo lỗi.", "err")

    def _check_updates(self) -> None:
        """Chỉ bản cài (frozen) mới tự kiểm tra; chạy nền để không chặn GUI."""
        if not getattr(sys, "frozen", False):
            return
        if "--no-update-check" in sys.argv or os.environ.get("PDF2WORD_NO_UPDATE") == "1":
            return
        threading.Thread(target=self._update_check_worker, daemon=True).start()

    def _update_check_worker(self) -> None:
        try:
            info = updater.fetch_latest(GITHUB_OWNER, GITHUB_REPO)
        except Exception as exc:
            self._log(f"Không kiểm tra được cập nhật: {exc}")
            return
        if info is not None and updater.is_newer(info.version, APP_VERSION):
            self.update_info = info
            self.q.put(("UPDATE_AVAILABLE", info.version))

    def _prompt_update(self) -> None:
        if self.update_info is None or self.update_prompted:
            return
        if self.running:
            # Đang chuyển PDF: hỏi lại sau khi xong, tránh treo tiến trình.
            self.update_prompt_pending = True
            return
        self.update_prompted = True
        info = self.update_info
        notes = re.sub(r"\s+", " ", info.notes).strip()
        if len(notes) > 400:
            notes = notes[:400] + "..."
        detail = f"Bản hiện tại: {APP_VERSION}\nBản mới: {info.version}"
        if notes:
            detail += f"\n\n{notes}"
        detail += "\n\nCập nhật ngay? Ứng dụng sẽ tải bộ cài, cài bản mới rồi tự đóng và mở lại."
        if messagebox.askyesno("Có bản cập nhật", detail):
            self._log(f"Đang tải bản cập nhật {info.version}...")
            threading.Thread(
                target=self._update_download_worker, args=(info,), daemon=True
            ).start()
        else:
            self._log("Bỏ qua cập nhật. Mở lại ứng dụng để kiểm tra tiếp.")

    def _update_download_worker(self, info: updater.UpdateInfo) -> None:
        dest = app_temp_dir() / "updates" / info.asset_name
        try:
            updater.download(
                info.asset_url,
                dest,
                progress=lambda done, total: self.q.put(
                    ("UPDATE_PROGRESS", json.dumps({"done": done, "total": total}))
                ),
            )
        except Exception as exc:
            self.q.put(("UPDATE_ERROR", str(exc)))
            return
        self.q.put(("UPDATE_READY", str(dest)))

    def _open_update_window(self) -> None:
        window = tk.Toplevel(self.root)
        window.title("Đang cập nhật")
        window.geometry("460x150")
        window.resizable(False, False)
        window.transient(self.root)
        window.protocol("WM_DELETE_WINDOW", lambda: None)
        version = self.update_info.version if self.update_info else ""
        tk.Label(
            window,
            text=f"Đang tải PDF sang Word {version}...",
            font=("Segoe UI", 10, "bold"),
        ).pack(pady=(16, 6))
        self.update_bar = ttk.Progressbar(window, mode="determinate", maximum=100)
        self.update_bar.pack(fill="x", padx=20)
        self.update_label = tk.StringVar(value="0%")
        tk.Label(window, textvariable=self.update_label).pack(pady=6)
        self.update_window = window

    def _update_progress(self, payload: str) -> None:
        try:
            data = json.loads(payload)
            done = int(data.get("done", 0))
            total = int(data.get("total", 0))
        except (ValueError, TypeError):
            return
        if self.update_window is None:
            self._open_update_window()
        if total > 0 and self.update_bar is not None and self.update_label is not None:
            percent = min(100, int(done * 100 / total))
            self.update_bar["value"] = percent
            self.update_label.set(
                f"{done / 1048576:.1f} / {total / 1048576:.1f} MB ({percent}%)"
            )

    def _finish_update(self, installer: Path) -> bool:
        if self.update_window is not None:
            self.update_window.destroy()
            self.update_window = None
        if self.running:
            # Không đóng app giữa lúc chuyển PDF; cài ngay sau khi xong.
            self.update_ready_pending = installer
            self._log(
                "Đã tải xong bản cập nhật; sẽ cài sau khi chuyển PDF xong.", "ok"
            )
            return False
        self._log(f"Đã tải xong. Đang chạy bộ cài {installer.name}...", "ok")
        try:
            subprocess.Popen(
                [str(installer), "/SILENT", "/CLOSEAPPLICATIONS"],
                close_fds=True,
            )
        except Exception as exc:
            messagebox.showerror("Lỗi cập nhật", f"Không chạy được bộ cài:\n{exc}")
            return False
        # Thoát để bộ cài thay được file exe đang chạy.
        self.root.after(300, self.root.destroy)
        return True

    def _update_failed(self, message: str) -> None:
        if self.update_window is not None:
            self.update_window.destroy()
            self.update_window = None
        self._log(f"LỖI cập nhật: {message}", "err")
        messagebox.showerror("Lỗi cập nhật", f"Không tải/cài được bản mới:\n{message}")

    def _offer_open_outputs(self) -> None:
        """Hỏi mở file Word (1 file) hoặc thư mục chứa file (nhiều file)."""
        outputs = [p for p in self.last_outputs if p.exists()]
        if not outputs or self.running:
            return
        if len(outputs) == 1:
            target = outputs[0]
            title = "Mở file Word"
            question = f"Đã chuyển xong:\n{target.name}\n\nMở file Word ngay?"
        else:
            target = outputs[0].parent
            title = "Mở thư mục"
            question = (
                f"Đã chuyển xong {len(outputs)} file Word.\n\n"
                "Mở thư mục chứa các file này?"
            )
        if not messagebox.askyesno(title, question):
            return
        try:
            os.startfile(str(target))
        except OSError as exc:
            messagebox.showerror(
                "Không mở được", f"Không mở được:\n{target}\n\n{exc}"
            )
            return
        self._log(f"Đã mở: {target}", "ok")

    def _log(self, text: str, level: str = "info") -> None:
        self.q.put((level, text))

    def _add_files(self) -> None:
        paths = filedialog.askopenfilenames(title="Chọn PDF", filetypes=[("PDF", "*.pdf")])
        for path in paths:
            item = Path(path)
            if item not in self.files:
                self.files.append(item)
                self.listbox.insert("end", item.name)
        if paths:
            self._log(f"Đã chọn {len(self.files)} file.")

    def _clear_files(self) -> None:
        self.files.clear()
        self.listbox.delete(0, "end")

    def _ask_targets(self) -> list[Path] | None:
        """Hỏi nơi lưu ngay trên luồng GUI; trả None nếu người dùng hủy."""
        if len(self.files) == 1:
            pdf = self.files[0]
            chosen = filedialog.asksaveasfilename(
                title="Chọn nơi lưu file DOCX",
                defaultextension=".docx",
                initialdir=str(pdf.parent),
                initialfile=f"{pdf.stem}.docx",
                filetypes=[("Tài liệu Word", "*.docx")],
            )
            if not chosen:
                return None
            out = Path(chosen)
            if out.suffix.lower() != ".docx":
                out = Path(f"{out}.docx")
            return [out]

        directory = filedialog.askdirectory(
            title="Chọn thư mục lưu các file DOCX",
            initialdir=str(self.files[0].parent),
        )
        if not directory:
            return None
        folder = Path(directory)
        return [folder / f"{pdf.stem}.docx" for pdf in self.files]

    def _start(self) -> None:
        if not self.files:
            messagebox.showwarning("Chưa chọn file", "Hãy thêm ít nhất một file PDF.")
            return
        targets = self._ask_targets()
        if targets is None:
            return
        existing = [p for p in targets if p.exists()]
        if existing and not messagebox.askokcancel(
            "Ghi đè", f"Có {len(existing)} file .docx trùng tên. Tiếp tục sẽ ghi đè. Chuyển?"
        ):
            return

        try:
            total_pages = sum(page_counts(p) for p in self.files)
        except Exception as exc:
            messagebox.showerror("Lỗi PDF", str(exc))
            return

        self.running = True
        self.cancel_event.clear()
        self.last_outputs = []
        self.convert_btn.config(state="disabled")
        self.cancel_btn.config(state="normal")
        self.progress["maximum"] = max(1, total_pages)
        self.progress["value"] = 0
        self.progress_label.set(f"0/{total_pages} trang")
        options = (FIXED_BACKEND, FIXED_MODE, FIXED_DPI, FIXED_LANG, total_pages)
        self._log(
            "Cấu hình: Dễ chỉnh sửa | Tesseract | 300 DPI | Tiếng Việt (giữ dấu)"
        )
        threading.Thread(
            target=self._worker,
            args=(list(zip(self.files, targets)), options),
            daemon=True,
        ).start()

    def _cancel(self) -> None:
        self.cancel_event.set()
        self._log("Đang hủy... sẽ dừng sau trang hiện tại.")

    def _worker(self, jobs: list[tuple[Path, Path]], options) -> None:
        backend, mode, dpi, lang, total_pages = options
        done_pages = 0
        for index, (pdf_path, out_path) in enumerate(jobs, start=1):
            if self.cancel_event.is_set():
                break
            name = pdf_path.name
            try:
                flags = is_scanned_pages(pdf_path)
                count = len(flags)
                scanned = sum(flags)
                kind = (
                    "đều là scan" if scanned == count
                    else "đều có text" if scanned == 0
                    else f"lẫn {scanned}/{count} trang scan"
                )
                self._log(f"[{index}/{len(jobs)}] {name}: {kind}")
                progress = lambda page_no: self.q.put(("PAGE", str(done_pages + page_no)))

                if scanned == 0:
                    convert_text_pdf(pdf_path, out_path)
                    if docx_is_empty(out_path):
                        self._log("pdf2docx trả rỗng → thử OCR lại toàn bộ.", "err")
                        convert_scanned_pdf(
                            pdf_path, out_path, backend, dpi, lang, mode,
                            [True] * count, progress, self.cancel_event, self._log,
                        )
                else:
                    convert_scanned_pdf(
                        pdf_path, out_path, backend, dpi, lang, mode, flags,
                        progress, self.cancel_event, self._log,
                    )
                done_pages += count
                self.last_outputs.append(out_path)
                self._log(f"Xong: {out_path}", "ok")
            except InterruptedError:
                self.q.put(("CANCELLED", ""))
                return
            except Exception as exc:
                self._log(f"LỖI {name}: {exc}", "err")
        self.q.put(("DONE", str(done_pages)))

    def _poll(self) -> None:
        while True:
            try:
                tag, text = self.q.get_nowait()
            except queue.Empty:
                break

            if tag == "PAGE":
                current = int(text)
                self.progress["value"] = current
                self.progress_label.set(f"{current}/{self.progress['maximum']} trang")
            elif tag in ("DONE", "CANCELLED"):
                self.running = False
                self.convert_btn.config(state="normal")
                self.cancel_btn.config(state="disabled")
                self._log("Đã hủy." if tag == "CANCELLED" else "Hoàn tất.", "ok")
                if self.update_ready_pending is not None:
                    installer = self.update_ready_pending
                    self.update_ready_pending = None
                    if self._finish_update(installer):
                        return
                if self.update_prompt_pending:
                    self.update_prompt_pending = False
                    self.root.after(200, self._prompt_update)
                if tag == "DONE" and self.last_outputs:
                    self.root.after(250, self._offer_open_outputs)
            elif tag == "UPDATE_AVAILABLE":
                self._prompt_update()
            elif tag == "UPDATE_PROGRESS":
                self._update_progress(text)
            elif tag == "UPDATE_ERROR":
                self._update_failed(text)
            elif tag == "UPDATE_READY":
                if self._finish_update(Path(text)):
                    return
            else:
                self.log_box.config(state="normal")
                self.log_box.insert("end", text + "\n", tag)
                self.log_box.see("end")
                self.log_box.config(state="disabled")

        self.root.after(100, self._poll)


def _selftest() -> None:
    """Kiểm tra bản đóng gói: OCR tiếng Việt + dựng DOCX, không mở GUI."""
    from PIL import ImageDraw, ImageFont

    work = app_temp_dir() / "selftest"
    work.mkdir(parents=True, exist_ok=True)
    image_path = work / "page.png"
    pdf_path = work / "selftest.pdf"
    docx_path = work / "selftest.docx"

    image = Image.new("RGB", (1600, 400), "white")
    draw = ImageDraw.Draw(image)
    font_path = Path(r"C:\Windows\Fonts\segoeui.ttf")
    font = ImageFont.truetype(str(font_path), 36) if font_path.is_file() else ImageFont.load_default()
    draw.text((40, 40), "Tiếng Việt giữ dấu", font=font, fill="black")
    image.save(image_path)

    with pymupdf.open() as doc:
        page = doc.new_page(width=595, height=842)
        # Giữ đúng tỉ lệ ảnh, không kéo dãn toàn trang làm OCR mất chữ.
        page.insert_image(pymupdf.Rect(40, 60, 540, 185), filename=str(image_path))
        doc.save(pdf_path)

    flags = is_scanned_pages(pdf_path)
    if flags != [True]:
        raise RuntimeError("Selftest: PDF mẫu không được coi là scan.")
    convert_scanned_pdf(
        pdf_path, docx_path, FIXED_BACKEND, FIXED_DPI, FIXED_LANG, FIXED_MODE, flags
    )
    if not docx_path.is_file() or docx_path.stat().st_size == 0:
        raise RuntimeError("Selftest: không tạo được DOCX.")
    document = Document(docx_path)
    text = " ".join(run.text for p in document.paragraphs for run in p.runs)
    text += " " + " ".join(c.text for t in document.tables for row in t.rows for c in row.cells)
    if "Tiếng" not in unicodedata.normalize("NFC", text):
        raise RuntimeError("Selftest: DOCX không có nội dung OCR mẫu.")
    print(f"SELFTEST OK: {docx_path} ({docx_path.stat().st_size} bytes)")


def main() -> None:
    if "--selftest" in sys.argv:
        _selftest()
        return
    root = tk.Tk()
    App(root)
    root.mainloop()


if __name__ == "__main__":
    main()
