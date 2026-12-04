"""Dựng DOCX từ bounding box OCR.

Hai chế độ:
- ``frame``: mỗi khối chữ là một frame neo tuyệt đối vào trang (sát bản gốc).
- ``flow``: gộp dòng thành đoạn, thụt lề/tab stop theo tọa độ (dễ chỉnh sửa).

Mỗi trang PDF là một section riêng, lấy đúng kích thước từ PDF nguồn.
"""
from __future__ import annotations

import bisect
import io
import re
import statistics
import unicodedata
from collections import Counter
from dataclasses import dataclass, field
from pathlib import Path

import cv2
import numpy as np
import pytesseract
from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Emu, Inches, Pt, RGBColor
from docx.text.paragraph import Paragraph
from PIL import Image, ImageFont
from pytesseract import Output

FONT_PATH = r"C:\Windows\Fonts\times.ttf"
MAX_FONT_PT = 48.0
MIN_FONT_PT = 6.0
FLOW_MARGIN_IN = 0.5
FLOW_LINE_GAP_RATIO = 1.0
FLOW_LEFT_TOL_RATIO = 1.0
COLUMN_GAP_MIN_IN = 0.35
COLUMN_GAP_MIN_FRAC = 0.03
LIST_MARKER_RE = re.compile(r"^(?:[•‣◦·\-–*]|\(?\d{1,3}[.)]|[a-zA-Z][.)]|\(?[ivxlcdmIVXLCDM]{1,5}[.)])$")
SUSPECT_CONF = 30.0
OCR_LANG: str | None = None  # ngôn ngữ Tesseract đang dùng (đặt bởi refine_low_conf)
TABLE_MIN_WIDTH_PX = 120
TABLE_MIN_HEIGHT_PX = 60
TABLE_MIN_LINE_FRAC = 0.45
TBLPR_ORDER = (
    "tblStyle", "tblpPr", "tblOverlap", "bidiVisual", "tblStyleRowBandSize",
    "tblStyleColBandSize", "tblW", "jc", "tblCellSpacing", "tblInd",
    "tblBorders", "shd", "tblLayout", "tblCellMar", "tblLook",
    "tblCaption", "tblDescription",
)
FONT_ALIASES = {
    "Times-Roman": "Times New Roman",
    "Times-Bold": "Times New Roman",
    "Times-Italic": "Times New Roman",
    "Times-BoldItalic": "Times New Roman",
    "Helvetica": "Arial",
    "Helvetica-Bold": "Arial",
    "Helvetica-Oblique": "Arial",
    "Helvetica-BoldOblique": "Arial",
    "Helv": "Arial",
    "ArialMT": "Arial",
    "Arial-BoldMT": "Arial",
}


@dataclass
class Word:
    left: float
    top: float
    right: float
    bottom: float
    text: str
    conf: float
    block: int = 0
    par: int = 0
    line: int = 0
    bold: bool = False
    suspect: bool = False
    # Có giá trị khi lấy từ span PDF; OCR để None → vẫn đo font như cũ.
    font: str | None = None
    size_pt: float | None = None
    italic: bool = False
    color: int | None = None  # 0xRRGGBB từ PyMuPDF
    # Ghi chú cần người dùng soát (sai định dạng CCCD/ngày/tháng trong bảng).
    note: str | None = None

    def __post_init__(self) -> None:
        # OCR hay trả dấu tiếng Việt ở dạng tổ hợp (e + ◌̂). NFC gộp lại để
        # Word hiển thị và tìm kiếm đúng, áp dụng cho mọi nguồn (Tesseract,
        # Paddle, EasyOCR, PDF text) vì tất cả đều đi qua Word.
        self.text = unicodedata.normalize("NFC", str(self.text))

    @property
    def height(self) -> float:
        return max(1.0, self.bottom - self.top)


@dataclass
class Block:
    lines: list[list[Word]] = field(default_factory=list)
    block: int = 0
    par: int = 0

    @property
    def left(self) -> float:
        return min(w.left for line in self.lines for w in line)

    @property
    def right(self) -> float:
        return max(w.right for line in self.lines for w in line)

    @property
    def top(self) -> float:
        return min(w.top for line in self.lines for w in line)

    @property
    def bottom(self) -> float:
        return max(w.bottom for line in self.lines for w in line)

    @property
    def height_px(self) -> float:
        heights = [w.height for line in self.lines for w in line]
        return statistics.median(heights) if heights else 12.0


@dataclass
class TableGrid:
    """Lưới bảng thật: đường kẻ (px), từ trong ô, ô gộp (rowspan, colspan).

    `cells`/`spans` chỉ có khoá ở ô góc trên-trái; `owner` ánh xạ mọi vị trí
    lưới về ô gốc để từ rơi vào ô nào cũng quy về đúng ô đã gộp.
    """

    x_lines: list[float]
    y_lines: list[float]
    cells: dict[tuple[int, int], list[Word]] = field(default_factory=dict)
    spans: dict[tuple[int, int], tuple[int, int]] = field(default_factory=dict)
    owner: dict[tuple[int, int], tuple[int, int]] = field(default_factory=dict)

    @property
    def left(self) -> float:
        return self.x_lines[0]

    @property
    def right(self) -> float:
        return self.x_lines[-1]

    @property
    def top(self) -> float:
        return self.y_lines[0]

    @property
    def bottom(self) -> float:
        return self.y_lines[-1]

    def cell_box(self, row: int, col: int) -> tuple[float, float, float, float]:
        """Hộp (trái, trên, phải, dưới) của ô đã gộp tại góc trên-trái."""
        rowspan, colspan = self.spans.get((row, col), (1, 1))
        return (
            self.x_lines[col],
            self.y_lines[row],
            self.x_lines[min(col + colspan, len(self.x_lines) - 1)],
            self.y_lines[min(row + rowspan, len(self.y_lines) - 1)],
        )

    def cell_index(self, word: Word) -> tuple[int, int] | None:
        cx, cy = (word.left + word.right) / 2, (word.top + word.bottom) / 2
        if not (self.left <= cx <= self.right and self.top <= cy <= self.bottom):
            return None
        row = bisect.bisect_right(self.y_lines, cy) - 1
        col = bisect.bisect_right(self.x_lines, cx) - 1
        if not (0 <= row < len(self.y_lines) - 1 and 0 <= col < len(self.x_lines) - 1):
            return None
        return self.owner.get((row, col), (row, col))

    def merged_cells(self) -> list[tuple[int, int]]:
        """Các ô góc trên-trái, đọc theo hàng rồi cột."""
        return sorted(self.cells) if self.cells else sorted(self.spans)


def _darkness(gray: np.ndarray, box: tuple[float, float, float, float]) -> float:
    x0, y0, x1, y1 = (int(v) for v in box)
    crop = gray[max(0, y0) : max(0, y1), max(0, x0) : max(0, x1)]
    return float((255 - crop).mean() / 255) if crop.size else 0.0


def _stroke_width(binary: np.ndarray, box: tuple[float, float, float, float]) -> float | None:
    """Độ dày nét trung vị của một từ (px) qua distance transform trên xương nét."""
    x0, y0, x1, y1 = (int(v) for v in box)
    crop = binary[max(0, y0) : max(0, y1), max(0, x0) : max(0, x1)]
    if crop.size == 0 or not crop.any():
        return None
    dist = cv2.distanceTransform(crop, cv2.DIST_L2, 3)
    # Ô cắt sát nét (không còn pixel nền) làm distanceTransform trả giá trị rác
    # rất lớn; trung vị khi đó tràn float32 và in RuntimeWarning. Kẹp theo kích
    # thước ô là đủ vì nét dày thật không thể quá nửa ô.
    dist = np.clip(dist, 0.0, float(max(crop.shape)))
    ridge = (dist >= cv2.dilate(dist, np.ones((3, 3), np.uint8))) & (dist >= 1)
    values = dist[ridge]
    return 2.0 * float(np.median(values)) if values.size else None


BOLD_STRONG = 1.45  # nét dày hơn 1.45× trung vị trang → đậm chắc chắn
BOLD_WEAK = 1.15  # đậm nếu nằm sát một từ đậm chắc chắn trong cùng dòng


def _mark_bold(words: list[Word], gray: np.ndarray) -> None:
    """Đậm = nét chữ dày hơn hẳn; đo độ dày nét thay vì độ tối trung bình của box
    (độ tối bị dấu, chiều cao chữ và khoảng trắng làm nhiễu)."""
    if not words or gray.size == 0:
        return
    if gray.ndim == 3:
        gray = cv2.cvtColor(gray, cv2.COLOR_RGB2GRAY)
    binary = cv2.threshold(gray, 0, 255, cv2.THRESH_BINARY_INV + cv2.THRESH_OTSU)[1]
    scores: list[float | None] = [
        None if w.text in ("-", "–", "—", "•") else _stroke_width(binary, (w.left, w.top, w.right, w.bottom))
        for w in words
    ]
    known = [v for v in scores if v]
    if not known:
        return
    median = statistics.median(known)
    ratio = [(v / median if v else 0.0) for v in scores]
    for word, value in zip(words, ratio):
        word.bold = value >= BOLD_STRONG
    # Mở rộng một bước sang từ kề bên (từ ngắn/viết hoa hay đo thấp hơn).
    heights = statistics.median(w.height for w in words)
    order = sorted(range(len(words)), key=lambda i: (words[i].top + words[i].bottom) / 2)
    lines: list[list[int]] = []
    for i in order:
        c = (words[i].top + words[i].bottom) / 2
        if lines and abs(c - statistics.mean((words[j].top + words[j].bottom) / 2 for j in lines[-1])) <= 0.5 * heights:
            lines[-1].append(i)
        else:
            lines.append([i])
    strong = {i for i, w in enumerate(words) if w.bold}
    for line in lines:
        line.sort(key=lambda i: words[i].left)
        for pos, i in enumerate(line):
            if i in strong or ratio[i] < BOLD_WEAK:
                continue
            neighbours = [line[p] for p in (pos - 1, pos + 1) if 0 <= p < len(line)]
            if any(n in strong for n in neighbours):
                words[i].bold = True
        # Dòng toàn chữ HOA mà phần lớn đã đậm (quốc hiệu, tiêu đề) → đậm cả dòng.
        letters = [i for i in line if any(c.isalpha() for c in words[i].text)]
        if len(letters) >= 2 and all(words[i].text.isupper() for i in letters):
            if sum(1 for i in letters if i in strong) >= 0.3 * len(letters):
                for i in letters:
                    words[i].bold = True


def words_from_tesseract(image, lang: str, config: str) -> list[Word]:
    """Giữ lại cả từ độ tin cậy thấp nhưng đánh dấu để tô đỏ."""
    gray = np.array(image)
    data = pytesseract.image_to_data(image, lang=lang, config=config, output_type=Output.DICT)
    words: list[Word] = []
    for i, text in enumerate(data["text"]):
        text = text.strip()
        try:
            conf = float(data["conf"][i])
        except (TypeError, ValueError):
            continue
        if not text:
            continue
        left, top, width, height = (int(data[key][i]) for key in ("left", "top", "width", "height"))
        words.append(
            Word(
                left,
                top,
                left + width,
                top + height,
                text,
                conf,
                int(data["block_num"][i]),
                int(data["par_num"][i]),
                int(data["line_num"][i]),
                suspect=conf < SUSPECT_CONF,
            )
        )
    _mark_bold(words, gray)
    return words


def enhance_for_ocr(gray: np.ndarray) -> np.ndarray:
    """Làm phẳng nền và kéo giãn tương phản: mực xám nhạt/scan mờ đọc tốt hơn.

    Ngưỡng tối được lấy trên **vùng có mực**: nếu lấy percentile trên cả trang
    thì trang nhiều khoảng trắng (ít hơn 1% mực) bị coi trắng là mức tối và
    toàn bộ ảnh chuyển thành đen.
    """
    background = cv2.GaussianBlur(cv2.dilate(gray, np.ones((15, 15), np.uint8)), (0, 0), 20)
    flat = cv2.divide(gray, background, scale=255)
    dark = flat[flat < 240]
    low = float(np.percentile(dark, 2)) if dark.size else 0.0
    scaled = np.clip((flat.astype(np.float32) - low) / max(1.0, 235.0 - low), 0, 1)
    return (scaled ** 1.6 * 255).astype(np.uint8)


def refine_low_conf(
    words: list[Word], image, lang: str, threshold: float = 60.0, gain: float = 15.0
) -> list[Word]:
    """OCR lại từng cụm từ độ tin cậy thấp (psm 7 trên ảnh tăng tương phản).

    Chỉ thay khi kết quả mới tốt hơn rõ rệt, nên không làm xấu đi chữ đã đúng.
    """
    global OCR_LANG
    OCR_LANG = lang
    gray = np.array(image.convert("L")) if hasattr(image, "convert") else np.array(image)
    enhanced = enhance_for_ocr(gray)
    low = sorted(
        (w for w in words if w.conf < threshold and w.text not in ("-", "–", "—", "•")),
        key=lambda w: ((w.top + w.bottom) / 2, w.left),
    )
    groups: list[list[Word]] = []
    for word in low:
        if groups:
            last = groups[-1][-1]
            if (
                abs((word.top + word.bottom) / 2 - (last.top + last.bottom) / 2) < 0.5 * max(word.height, last.height)
                and word.left - last.right < 2.5 * max(word.height, last.height)
            ):
                groups[-1].append(word)
                continue
        groups.append([word])

    replaced: dict[int, list[Word]] = {}
    for group in groups:
        height = max(w.height for w in group)
        pad = int(0.3 * height)
        x0 = max(0, int(min(w.left for w in group)) - pad)
        y0 = max(0, int(min(w.top for w in group)) - pad)
        x1 = min(enhanced.shape[1], int(max(w.right for w in group)) + pad)
        y1 = min(enhanced.shape[0], int(max(w.bottom for w in group)) + pad)
        crop = cv2.copyMakeBorder(enhanced[y0:y1, x0:x1], 20, 20, 20, 20, cv2.BORDER_CONSTANT, value=255)
        try:
            data = pytesseract.image_to_data(
                Image.fromarray(crop), lang=lang, config="--psm 7", output_type=Output.DICT
            )
        except Exception:
            continue
        found: list[Word] = []
        for i, text in enumerate(data["text"]):
            text = text.strip()
            try:
                conf = float(data["conf"][i])
            except (TypeError, ValueError):
                continue
            if not text or conf < 0:
                continue
            left = x0 + int(data["left"][i]) - 20
            top = y0 + int(data["top"][i]) - 20
            found.append(
                Word(left, top, left + int(data["width"][i]), top + int(data["height"][i]), text, conf)
            )
        if not found:
            continue
        old = statistics.mean(w.conf for w in group)
        new = statistics.mean(w.conf for w in found)
        old_text = " ".join(w.text for w in group)
        new_text = " ".join(w.text for w in found)
        old_core = re.sub(r"\W", "", old_text).lower()
        new_core = re.sub(r"\W", "", new_text).lower()
        # Chặn thay sai: chỉ khác dấu câu, hoặc chữ biến thành số (ty → 1y).
        if (
            not new_core
            or old_core == new_core
            or any(ch.isdigit() for ch in new_core) != any(ch.isdigit() for ch in old_core)
            or len(new_text.split()) > len(old_text.split()) + 1
        ):
            continue
        if new >= old + gain and new >= 55:
            template = group[0]
            for item in found:
                item.block, item.par, item.line = template.block, template.par, template.line
                item.suspect = item.conf < SUSPECT_CONF
            for w in group:
                replaced[id(w)] = []
            replaced[id(group[0])] = found
    if not replaced:
        return words
    out: list[Word] = []
    for w in words:
        out.extend(replaced.get(id(w), [w]))
    return out


def ocr_crop(enhanced: np.ndarray, box: tuple[int, int, int, int], lang: str, psm: int = 6,
             whitelist: str | None = None, scale: float = 1.0) -> list[Word]:
    """OCR một vùng cắt từ ảnh đã tăng tương phản; trả Word theo tọa độ trang.

    ``scale`` phóng to vùng cắt trước khi OCR: chữ trong bảng biểu mẫu chỉ cao
    ~20px ở 300 dpi (≈5pt) nên Tesseract đọc "Nam" thành rỗng, "27" thành
    "bài"; phóng 2× đọc đúng cả hai.
    """
    x0, y0, x1, y1 = box
    x0, y0 = max(0, x0), max(0, y0)
    x1, y1 = min(enhanced.shape[1], x1), min(enhanced.shape[0], y1)
    if x1 - x0 < 8 or y1 - y0 < 8:
        return []
    crop = enhanced[y0:y1, x0:x1]
    # Xóa nét kẻ dài còn sót trong ô để không bị đọc thành "|" / "I".
    binary = cv2.threshold(crop, 0, 255, cv2.THRESH_BINARY_INV + cv2.THRESH_OTSU)[1]
    lines = cv2.morphologyEx(binary, cv2.MORPH_OPEN, cv2.getStructuringElement(cv2.MORPH_RECT, (max(30, (x1 - x0) // 2), 1)))
    lines |= cv2.morphologyEx(binary, cv2.MORPH_OPEN, cv2.getStructuringElement(cv2.MORPH_RECT, (1, max(30, (y1 - y0) * 2 // 3))))
    crop = crop.copy()
    crop[cv2.dilate(lines, np.ones((3, 3), np.uint8)) > 0] = 255
    if scale != 1.0:
        crop = cv2.resize(crop, None, fx=scale, fy=scale, interpolation=cv2.INTER_CUBIC)
    crop = cv2.copyMakeBorder(crop, 20, 20, 20, 20, cv2.BORDER_CONSTANT, value=255)
    try:
        data = pytesseract.image_to_data(
            Image.fromarray(crop), lang=lang, config=f"--psm {psm} -c preserve_interword_spaces=1"
            + (f" -c tessedit_char_whitelist={whitelist}" if whitelist else ""),
            output_type=Output.DICT,
        )
    except Exception:
        return []
    out: list[Word] = []
    for i, text in enumerate(data["text"]):
        text = text.strip()
        try:
            conf = float(data["conf"][i])
        except (TypeError, ValueError):
            continue
        if not text or conf < 0 or re.fullmatch(r"[|\\/_.\-—~:;,]+", text):
            continue
        left = x0 + int((int(data["left"][i]) - 20) / scale)
        top = y0 + int((int(data["top"][i]) - 20) / scale)
        word = Word(
            left,
            top,
            left + int(int(data["width"][i]) / scale),
            top + int(int(data["height"][i]) / scale),
            text,
            conf,
        )
        word.suspect = conf < SUSPECT_CONF
        out.append(word)
    return out


DATE_RE = re.compile(r"^(\d{1,2})\s*[/.\-]\s*(\d{1,2})\s*[/.\-]\s*(\d{2,4})$")
MONTH_RE = re.compile(r"^(\d{1,2})\s*[/.\-]\s*(\d{4})$")
DIGIT_ID_RE = re.compile(r"^\d{9,12}$")
NUMBER_RE = re.compile(r"^\d[\d\s.,\-]*$")
NUMERIC_WHITELIST = "0123456789/.,-"


def cell_value_kind(text: str) -> str | None:
    """Loại giá trị của một ô: date / id / number (None nếu là chữ)."""
    text = text.strip()
    if not text:
        return None
    if valid_numeric_value(text, "date"):
        return "date"
    if valid_numeric_value(text, "id"):
        return "id"
    if valid_numeric_value(text, "number"):
        return "number"
    return None


def valid_numeric_value(text: str, kind: str) -> bool:
    """Kiểm tra định dạng cố định (CCCD 9–12 số, ngày dd/mm/yyyy, tháng mm/yyyy).

    Kiểm tra cả khoảng hợp lệ (ngày 1–31, tháng 1–12), không chỉ đếm số: OCR
    hay đọc "0" thành "8"/"9" nên `88/19/2826` vẫn khớp mẫu nhưng vô nghĩa.
    """
    text = text.strip()
    if not text:
        return True
    if kind == "date":
        match = DATE_RE.match(text)
        if match:
            day, month = int(match.group(1)), int(match.group(2))
            return 1 <= day <= 31 and 1 <= month <= 12
        match = MONTH_RE.match(text)
        return bool(match) and 1 <= int(match.group(1)) <= 12
    if kind == "id":
        return bool(DIGIT_ID_RE.match(text.replace(" ", "")))
    if kind == "number":
        return bool(NUMBER_RE.match(text))
    return True


def _data_row_indexes(grid: "TableGrid") -> list[int]:
    """Hàng dữ liệu khi bảng không có hàng đánh số: cột đầu là số, hàng thưa ô."""
    rows = len(grid.y_lines) - 1
    cols = len(grid.x_lines) - 1
    first: dict[int, str] = {}
    filled = [0] * rows
    for (row, col), words in grid.cells.items():
        text = " ".join(word.text for word in words).strip()
        if not text:
            continue
        filled[row] += 1
        if col == 0 and row not in first:
            first[row] = text
    limit = max(3, cols // 2)
    return [
        row
        for row in range(rows)
        if re.fullmatch(r"\d{1,3}", first.get(row, "")) and filled[row] < limit
    ]


SUMMARY_RE = re.compile(r"(?i)^(tổng( cộng)?|cộng)$")


def _is_summary_row(grid: "TableGrid", row: int) -> bool:
    """Hàng tổng cộng ("Tổng", "Cộng") không phải hàng dữ liệu → không đánh STT."""
    for (cell_row, _col), words in grid.cells.items():
        if cell_row != row:
            continue
        text = " ".join(word.text for word in words).strip()
        if SUMMARY_RE.match(text):
            return True
    return False


def _numbering_row(grid: "TableGrid") -> int | None:
    """Hàng đánh số cột (1, 2, 3, ...) ngay trên hàng dữ liệu đầu tiên."""
    rows = len(grid.y_lines) - 1
    cols = len(grid.x_lines) - 1
    if rows < 2 or cols < 3:
        return None
    texts: list[list[str]] = [[] for _ in range(rows)]
    simple = [True] * rows
    for (row, col), words in grid.cells.items():
        if grid.spans.get((row, col), (1, 1)) != (1, 1):
            simple[row] = False
        if words:
            texts[row].append("".join(word.text for word in words).strip())
    for row in range(rows):
        if not simple[row]:
            continue
        # Đọc theo đúng cột để kiểm tra dãy 1..n (ô trống vẫn tính là sai lệch).
        hits = 0
        for col in range(cols):
            words = grid.cells.get((row, col), [])
            text = "".join(word.text for word in words).strip()
            if text.isdigit() and int(text) == col + 1:
                hits += 1
        if hits >= max(4, int(0.6 * cols)):
            return row
    return None


def _set_cell_text(grid: "TableGrid", key: tuple[int, int], text: str) -> None:
    """Ghi đè nội dung một ô, giữ hộp của từ đầu tiên để cỡ chữ không đổi."""
    text = unicodedata.normalize("NFC", text)
    words = grid.cells.get(key) or []
    if words:
        first = words[0]
        first.text = text
        # Giá trị đã được sửa theo cấu trúc bảng, không còn là chữ OCR nghi ngờ.
        first.conf = max(first.conf, 90.0)
        first.suspect = False
        grid.cells[key] = [first]
        return
    left, top, right, bottom = grid.cell_box(*key)
    pad = max(2, int((bottom - top) * 0.25))
    grid.cells[key] = [
        Word(int(left) + 4, int(top) + pad, int(right) - 4, int(bottom) - pad, text, 90.0)
    ]


def _ink_bands(region: np.ndarray, gap: int = 6, min_ink: int = 3) -> list[tuple[int, int]]:
    """Dải hàng có mực trong ô; mỗi dải là một dòng chữ (tung độ tương đối)."""
    if region.size == 0:
        return []
    ink = (region < 170).sum(axis=1)
    rows = np.flatnonzero(ink >= min_ink)
    if rows.size == 0:
        return []
    bands: list[tuple[int, int]] = []
    start = previous = int(rows[0])
    for raw in rows[1:]:
        value = int(raw)
        if value - previous > gap:
            bands.append((start, previous))
            start = value
        previous = value
    bands.append((start, previous))
    return [(a, b) for a, b in bands if b - a >= 5]


def _word_score(words: list[Word]) -> float:
    """Điểm tin cậy trung bình của một lần đọc ô (-1 nếu không đọc được gì)."""
    return sum(word.conf for word in words) / len(words) if words else -1.0


def _ocr_cell(enhanced: np.ndarray, box: tuple[int, int, int, int], lang: str, hb: float,
              whitelist: str | None = None) -> list[Word]:
    """OCR một ô; đọc cả ô và đọc từng dòng rồi giữ bản tin cậy hơn.

    Đo trên `Baocao TH.pdf`: ô tiêu đề nhiều dòng đọc psm 6 cả ô tốt hơn hẳn
    (91.6 vs 24.0 cho "Chuyên môn kỹ thuật bậc cao/trung"), còn ô hẹp "STT"
    chỉ đọc được khi cắt đúng dải chữ (89.0 vs 22.0). Ô một dòng (phần lớn ô
    dữ liệu) chỉ cần cắt dải chữ nên chạy 1 lượt.
    """
    x0, y0, x1, y1 = box
    # Chữ trong biểu mẫu chỉ cao ~20px ở 300 dpi (≈5pt), phóng 2× mới rõ.
    scale = 2.0 if (y1 - y0) <= 240 else 1.0
    bands = _ink_bands(enhanced[y0:y1, x0:x1])
    if len(bands) == 1 and bands[0][1] - bands[0][0] <= 1.3 * hb:
        start, end = bands[0]
        return ocr_crop(
            enhanced,
            (x0, y0 + start - 2, x1, y0 + end + 3),
            lang,
            psm=7,
            whitelist=whitelist,
            scale=scale,
        )
    whole = ocr_crop(enhanced, box, lang, psm=6, whitelist=whitelist, scale=scale)
    if not 1 <= len(bands) <= 3:
        return whole
    band_words: list[Word] = []
    for start, end in bands:
        band_words.extend(
            ocr_crop(
                enhanced,
                (x0, y0 + start - 2, x1, y0 + end + 3),
                lang,
                psm=7,
                whitelist=whitelist,
                scale=scale,
            )
        )
    return band_words if _word_score(band_words) > _word_score(whole) else whole


def _merge_words(words: list[Word]) -> list[Word]:
    """Gộp các mảnh của một giá trị số ("10,000,0" + "00") thành một từ."""
    if len(words) <= 1:
        return words
    text = "".join(word.text for word in words)
    first = words[0]
    return [
        Word(
            min(word.left for word in words),
            min(word.top for word in words),
            max(word.right for word in words),
            max(word.bottom for word in words),
            text,
            min(word.conf for word in words),
        )
    ]


def ocr_table_cells(image, grids: list["TableGrid"], dpi: int, hb: float) -> None:
    """OCR lại từng ô đã gộp; cột số dùng charset hẹp và kiểm tra định dạng.

    OCR cả trang đọc nét kẻ thành "|", "I", "l" và cắt chữ ở ô hẹp (đo trên
    `Baocao TH.pdf`: "NamII", "10,00000l", "Ngày bất"). Cắt đúng hộp ô, đọc
    từng dòng, rồi cột số chạy lại với ``0123456789/.,-`` để khỏi lẫn 1/l/I và
    0/O/(; con dấu màu bị xóa khỏi ảnh OCR để chữ trong dấu không lọt vào ô.
    """
    if not grids:
        return
    array_rgb = np.array(image.convert("RGB"))
    gray = cv2.cvtColor(array_rgb, cv2.COLOR_RGB2GRAY).copy()
    # Mực dấu mộc/chữ ký (đỏ, xanh) làm Tesseract đọc ra số vô nghĩa trong ô.
    # Ảnh màu gốc vẫn được chèn lại dạng ảnh nổi trong add_page_overlays.
    spread = array_rgb.max(axis=2).astype(np.int16) - array_rgb.min(axis=2).astype(np.int16)
    gray[spread > 45] = 255
    enhanced = enhance_for_ocr(gray)
    lang = OCR_LANG or "vie"
    for grid in grids:
        rows, cols = len(grid.y_lines) - 1, len(grid.x_lines) - 1
        for (row, col), (rowspan, colspan) in grid.spans.items():
            left, top, right, bottom = grid.cell_box(row, col)
            box = (int(left) + 4, int(top) + 4, int(right) - 4, int(bottom) - 4)
            if box[2] - box[0] < 10 or box[3] - box[1] < 8:
                continue
            region = enhanced[box[1] : box[3], box[0] : box[2]]
            if region.size == 0 or float((region < 160).mean()) < 0.004:
                grid.cells[(row, col)] = []
                continue
            grid.cells[(row, col)] = _ocr_cell(enhanced, box, lang, hb)

        numbering = _numbering_row(grid)
        data_rows = []
        locked: set[tuple[int, int]] = set()
        if numbering is not None:
            # Hàng đánh số in đúng dãy 1..n; sửa chỗ OCR đọc "$"→8, "l3"→13.
            for col in range(cols):
                _set_cell_text(grid, (numbering, col), str(col + 1))
                locked.add((numbering, col))
            data_rows = [
                row for row in range(numbering + 1, rows)
                if any(grid.cells.get((row, col)) for col in range(cols))
                and not _is_summary_row(grid, row)
            ]
            # Cột đầu của bảng đánh số là STT: số thứ tự chạy 1, 2, 3... theo hàng,
            # không cần OCR (ô hẹp 40px đọc "1" thành "]").
            for ordinal, row in enumerate(data_rows, 1):
                if grid.owner.get((row, 0)) == (row, 0):
                    _set_cell_text(grid, (row, 0), str(ordinal))
                    locked.add((row, 0))
        else:
            data_rows = _data_row_indexes(grid)

        kinds: dict[int, str] = {}
        for col in range(cols):
            values = []
            for row in data_rows:
                key = grid.owner.get((row, col))
                if key != (row, col):
                    continue
                text = "".join(word.text for word in grid.cells.get(key, [])).strip()
                if text:
                    values.append(text)
            counted = [kind for kind in (cell_value_kind(v) for v in values) if kind]
            if counted and len(counted) >= 0.6 * len(values):
                kinds[col] = Counter(counted).most_common(1)[0][0]
            elif values and not any(re.search(r"[^\W\d_]", value) for value in values):
                # Không có chữ cái nào → cột số; OCR cả trang hay đọc số 1 thành
                # "]" / "¬" nên chốt lại bằng charset hẹp.
                kinds[col] = "number"

        for (row, col), (rowspan, colspan) in grid.spans.items():
            kind = kinds.get(col)
            if (row, col) in locked:
                continue
            left, top, right, bottom = grid.cell_box(row, col)
            box = (int(left) + 4, int(top) + 4, int(right) - 4, int(bottom) - 4)
            if box[2] - box[0] < 10 or box[3] - box[1] < 8:
                continue
            if kind is not None:
                words = _merge_words(
                    _ocr_cell(enhanced, box, lang, hb, whitelist=NUMERIC_WHITELIST)
                )
                if words:
                    grid.cells[(row, col)] = words
            if kind is not None and row in data_rows:
                text = "".join(word.text for word in grid.cells.get((row, col), []))
                if text.strip() and not valid_numeric_value(text, kind):
                    for word in grid.cells.get((row, col), []):
                        word.note = f"sai định dạng {kind}"


def words_from_easyocr(reader, array: np.ndarray) -> list[Word]:
    words: list[Word] = []
    gray = cv2.cvtColor(array, cv2.COLOR_RGB2GRAY) if array.ndim == 3 else array
    for polygon, text, conf in reader.readtext(array):
        text = text.strip()
        if not text:
            continue
        xs = [point[0] for point in polygon]
        ys = [point[1] for point in polygon]
        words.append(
            Word(
                min(xs),
                min(ys),
                max(xs),
                max(ys),
                text,
                conf * 100,
                suspect=conf * 100 < SUSPECT_CONF,
            )
        )
    _mark_bold(words, gray)
    return words


def words_from_pdf_text(page, scale: float) -> list[Word]:
    """Word có tọa độ + đúng font/cỡ chữ/đậm/nghiêng/màu từ span của PDF."""
    spans: list[dict] = []
    for block in page.get_text("dict").get("blocks", []):
        if block.get("type") != 0:
            continue
        for line in block.get("lines", []):
            for span in line.get("spans", []):
                if not str(span.get("text", "")).strip():
                    continue
                x0, y0, x1, y1 = (float(v) * scale for v in span["bbox"])
                flags = int(span.get("flags", 0))
                spans.append(
                    {
                        "box": (x0, y0, x1, y1),
                        "font": FONT_ALIASES.get(
                            str(span.get("font", "")).split("+")[-1],
                            str(span.get("font", "")).split("+")[-1] or None,
                        ),
                        "size_pt": float(span.get("size", 0)) or None,
                        "bold": bool(flags & 16),  # PDF flag bit 4 = bold
                        "italic": bool(flags & 2),  # bit 1 = italic
                        "color": int(span.get("color", 0)),
                    }
                )

    result: list[Word] = []
    for x0, y0, x1, y1, text, *_ in page.get_text("words"):
        box = (x0 * scale, y0 * scale, x1 * scale, y1 * scale)
        cx, cy = (box[0] + box[2]) / 2, (box[1] + box[3]) / 2
        match = next(
            (
                s
                for s in spans
                if s["box"][0] - 1 <= cx <= s["box"][2] + 1
                and s["box"][1] - 1 <= cy <= s["box"][3] + 1
            ),
            None,
        )
        result.append(
            Word(
                *box,
                str(text),
                100.0,
                bold=match["bold"] if match else False,
                font=match["font"] if match else None,
                size_pt=match["size_pt"] if match else None,
                italic=match["italic"] if match else False,
                color=match["color"] if match else None,
            )
        )
    return result


def _sort_lines(lines: list[list[Word]]) -> list[list[Word]]:
    for line in lines:
        line.sort(key=lambda w: w.left)
    lines.sort(key=lambda line: min(w.top for w in line))
    return lines


def _lines_by_coords(words: list[Word]) -> list[list[Word]]:
    lines: list[list[Word]] = []
    centers: list[float] = []
    heights: list[float] = []
    for word in sorted(words, key=lambda w: (w.top + w.bottom) / 2):
        center = (word.top + word.bottom) / 2
        for index, line in enumerate(lines):
            if abs(center - centers[index]) <= 0.6 * max(word.height, heights[index]):
                line.append(word)
                total = len(line)
                centers[index] = (centers[index] * (total - 1) + center) / total
                heights[index] = max(heights[index], word.height)
                break
        else:
            lines.append([word])
            centers.append(center)
            heights.append(word.height)
    return _sort_lines(lines)


def _line_left(line: list[Word]) -> float:
    return min(w.left for w in line)


def _line_right(line: list[Word]) -> float:
    return max(w.right for w in line)


def _line_top(line: list[Word]) -> float:
    return min(w.top for w in line)


def _line_bottom(line: list[Word]) -> float:
    return max(w.bottom for w in line)


def _line_height(line: list[Word]) -> float:
    return max(1.0, statistics.median([w.height for w in line]))


def _split_columns(
    lines: list[list[Word]], dpi: int, page_width_px: float
) -> list[list[list[Word]]]:
    """Chia cột theo khoảng trắng dọc lớn nhất, đệ quy; trả thứ tự đọc trái→phải.

    Không dùng block/line id của OCR: Paddle gán mỗi dòng một block, Tesseract
    cũng hay tách block theo cột chữ → id không phản ánh bố cục trang.
    """
    if len(lines) < 6 or page_width_px <= 0:
        return [lines]
    # Dòng tiêu đề/footer chạy ngang cả trang không được dùng để tìm vết cắt,
    # nhưng vẫn phải giữ lại và xếp theo vị trí dọc trong cột của nó.
    wide = [ln for ln in lines if _line_right(ln) - _line_left(ln) >= 0.6 * page_width_px]
    narrow = [ln for ln in lines if _line_right(ln) - _line_left(ln) < 0.6 * page_width_px]
    if len(narrow) < 4:
        return [lines]
    intervals = sorted((_line_left(ln), _line_right(ln)) for ln in narrow)
    merged: list[tuple[float, float]] = []
    tolerance = 0.05 * dpi
    for start, end in intervals:
        if merged and start <= merged[-1][1] + tolerance:
            merged[-1] = (merged[-1][0], max(end, merged[-1][1]))
        else:
            merged.append((start, end))
    gaps = [(merged[i + 1][0] - merged[i][1], i) for i in range(len(merged) - 1)]
    if not gaps:
        return [lines]
    gap, index = max(gaps)
    if gap < max(COLUMN_GAP_MIN_IN * dpi, COLUMN_GAP_MIN_FRAC * page_width_px):
        return [lines]
    cut = (merged[index][1] + merged[index + 1][0]) / 2
    left = [ln for ln in lines if (_line_left(ln) + _line_right(ln)) / 2 < cut]
    right = [ln for ln in lines if (_line_left(ln) + _line_right(ln)) / 2 >= cut]
    if len(left) < 2 or len(right) < 2:
        return [lines]
    for ln in wide:
        (left if (_line_left(ln) + _line_right(ln)) / 2 < cut else right).append(ln)
    left.sort(key=_line_top)
    right.sort(key=_line_top)
    return _split_columns(left, dpi, page_width_px) + _split_columns(right, dpi, page_width_px)


def blocks_from_words(words: list[Word], dpi: int = 300, page_width_px: float = 0.0) -> list[Block]:
    rows = _lines_by_coords(words)
    if not rows:
        return []

    columns = [rows]
    if len(rows) >= 6 and page_width_px > 0:
        # Chia cột trên word TRƯỚC khi gom dòng: 2 cột cùng tung độ sẽ bị
        # _lines_by_coords gộp thành 1 dòng, làm mất khoảng trắng dọc.
        wide = [ln for ln in rows if _line_right(ln) - _line_left(ln) >= 0.6 * page_width_px]
        wide_ids = {id(w) for ln in wide for w in ln}
        narrow_words = [w for w in words if id(w) not in wide_ids]
        intervals = sorted((w.left, w.right) for w in narrow_words)
        merged: list[tuple[float, float]] = []
        tolerance = 0.05 * dpi
        for start, end in intervals:
            if merged and start <= merged[-1][1] + tolerance:
                merged[-1] = (merged[-1][0], max(end, merged[-1][1]))
            else:
                merged.append((start, end))
        gaps = [(merged[i + 1][0] - merged[i][1], i) for i in range(len(merged) - 1)]
        if gaps:
            gap, index = max(gaps)
            if gap >= max(COLUMN_GAP_MIN_IN * dpi, COLUMN_GAP_MIN_FRAC * page_width_px):
                cut = (merged[index][1] + merged[index + 1][0]) / 2
                left_words = [w for w in narrow_words if (w.left + w.right) / 2 < cut]
                right_words = [w for w in narrow_words if (w.left + w.right) / 2 >= cut]
                if min(len(left_words), len(right_words)) >= 4:
                    left_lines = _lines_by_coords(left_words)
                    right_lines = _lines_by_coords(right_words)
                    narrow_top = min(_line_top(ln) for ln in rows if ln not in wide)
                    leaders = [ln for ln in wide if _line_top(ln) < narrow_top]
                    for ln in wide:
                        if ln in leaders:
                            continue
                        (left_lines if (_line_left(ln) + _line_right(ln)) / 2 < cut else right_lines).append(ln)
                    left_lines.sort(key=_line_top)
                    right_lines.sort(key=_line_top)
                    columns = (
                        ([leaders] if leaders else [])
                        + _split_columns(left_lines, dpi, page_width_px)
                        + _split_columns(right_lines, dpi, page_width_px)
                    )

    blocks: list[Block] = []
    for column in columns:
        heights = [_line_height(line) for line in column]
        gap = 1.8 * statistics.median(heights)
        current = Block(lines=[column[0]])
        for line in column[1:]:
            if _line_top(line) - _line_bottom(current.lines[-1]) > gap:
                blocks.append(current)
                current = Block(lines=[line])
            else:
                current.lines.append(line)
        blocks.append(current)
    return blocks


def _size_from_height(height_px: float, dpi: int) -> float:
    return max(MIN_FONT_PT, min(MAX_FONT_PT, round(height_px * 0.85 * 72 / dpi, 1)))


def _font_pt(block: Block, dpi: int, base_pt: float | None = None) -> float:
    """Cỡ chữ đo theo chiều rộng của dòng dài nhất, không chỉ theo chiều cao.

    Nhờ đó tiêu đề lớn không bị kẹp ở 16pt như trước.
    """
    widest = max(block.lines, key=lambda line: max(w.right for w in line) - min(w.left for w in line))
    width_px = max(w.right for w in widest) - min(w.left for w in widest)
    height_pt = _size_from_height(block.height_px, dpi)
    if FONT_PATH and Path(FONT_PATH).is_file() and len(widest) > 1:
        try:
            # PaddleOCR trả từng mảnh chữ, nối bằng dấu cách sẽ đo宽度 phình lên.
            # Chèn dấu cách chỉ khi khoảng trống giữa 2 token đủ lớn.
            parts: list[str] = []
            previous = None
            for word in sorted(widest, key=lambda w: w.left):
                if previous is not None:
                    gap = word.left - previous.right
                    parts.append(" " if gap > 0.25 * max(word.height, previous.height) else "")
                parts.append(word.text)
                previous = word
            text = "".join(parts)
            font = ImageFont.truetype(FONT_PATH, max(1, round(height_pt * dpi / 72)))
            measured = font.getlength(text)
            if measured > 0:
                fitted = height_pt * width_px / measured
                floor = max(MIN_FONT_PT, 0.6 * base_pt) if base_pt else MIN_FONT_PT
                height_pt = max(floor, min(MAX_FONT_PT, round(fitted, 1)))
        except OSError:
            pass
    if base_pt and 0.75 * base_pt <= height_pt <= 1.35 * base_pt:
        return base_pt
    return height_pt


def _line_size_pt(line: list[Word], dpi: int, base_pt: float) -> float:
    """Trang text có span thì dùng đúng cỡ chữ; chỉ OCR mới phải đoán."""
    sizes = [w.size_pt for w in line if w.size_pt]
    return statistics.median(sizes) if sizes else _font_pt(Block(lines=[line]), dpi, base_pt)


def _twip(px: float, dpi: int) -> int:
    return max(0, int(px / dpi * 1440))


def set_frame(paragraph, x_px: float, y_px: float, w_px: float, dpi: int) -> None:
    """Neo đoạn văn vào tọa độ tuyệt đối của trang."""
    frame = OxmlElement("w:framePr")
    frame.set(qn("w:w"), str(_twip(w_px, dpi) + 120))
    frame.set(qn("w:hAnchor"), "page")
    frame.set(qn("w:vAnchor"), "page")
    frame.set(qn("w:x"), str(_twip(x_px, dpi)))
    frame.set(qn("w:y"), str(_twip(y_px, dpi)))
    frame.set(qn("w:wrap"), "around")
    paragraph._p.get_or_add_pPr().insert(0, frame)


def _add_line_runs(
    paragraph,
    line: list[Word],
    dpi: int,
    size_pt: float,
    use_tabs: bool = True,
    origin_px: float | None = None,
    leading_space: bool = False,
) -> None:
    """Ghi một dòng; tab stop tính từ gốc frame, không tính từ line_left."""
    line_left = min(w.left for w in line)
    origin = line_left if origin_px is None else origin_px
    bold_count = sum(1 for w in line if w.bold)
    bold = bold_count > len(line) / 2
    suspect = any(w.suspect for w in line)
    explicit = any(w.size_pt is not None for w in line)
    paragraph_format = paragraph.paragraph_format
    paragraph_format.tab_stops.clear_all()

    def new_run(word: Word | None):
        run = paragraph.add_run()
        run.font.name = (word.font if explicit and word and word.font else "Times New Roman")
        run.font.size = Pt(word.size_pt if explicit and word and word.size_pt else size_pt)
        run.bold = word.bold if explicit and word else bold
        run.italic = word.italic if explicit and word else False
        if explicit and word and word.color is not None and 0 <= word.color <= 0xFFFFFF:
            run.font.color.rgb = RGBColor(
                (word.color >> 16) & 255, (word.color >> 8) & 255, word.color & 255
            )
        elif suspect:
            run.font.color.rgb = RGBColor(220, 0, 0)
        return run

    run = None
    for index, word in enumerate(sorted(line, key=lambda w: w.left)):
        if explicit or run is None:
            run = new_run(word if explicit else None)
        if use_tabs:
            # offset > 0 cũng áp cho từ đầu: dòng thụt đầu dòng cần tab để
            # tới đúng vị trí; offset == 0 thì bỏ tab (tab 0 bị Word bỏ qua
            # nên sẽ nhảy sang tab mặc định ~0.5in).
            offset = max(0.0, word.left - origin)
            if offset > 0:
                paragraph_format.tab_stops.add_tab_stop(Inches(offset / dpi))
                run.add_tab()
        elif index:
            run.add_text(" ")
        elif leading_space:
            run.add_text(" ")
        run.add_text(word.text)


def _alignment(line: list[Word], median_left: float, median_right: float) -> int | None:
    left = min(w.left for w in line)
    right = max(w.right for w in line)
    tol = max(40.0, 0.12 * median_right)
    indent_tol = max(60.0, 0.12 * median_right)
    if abs(right - median_right) < tol and left - median_left > indent_tol:
        return WD_ALIGN_PARAGRAPH.RIGHT
    if abs(left - median_left) > tol and abs(right - median_right) > tol:
        return WD_ALIGN_PARAGRAPH.CENTER
    return None


def _setup_section(document, index: int, page_sizes, mode: str) -> None:
    section = document.sections[0] if index == 0 else document.add_section(WD_SECTION.NEW_PAGE)
    if page_sizes:
        section.page_width = Pt(page_sizes[index][0])
        section.page_height = Pt(page_sizes[index][1])
    margin = 0 if mode == "frame" else FLOW_MARGIN_IN
    section.left_margin = Inches(margin)
    section.right_margin = Inches(margin)
    section.top_margin = Inches(margin)
    section.bottom_margin = Inches(margin)


def _floating_picture(document, stream, x_px: float, y_px: float, w_px: float, h_px: float, dpi: int) -> None:
    """Chèn ảnh wp:anchor neo vào trang thay vì wp:inline."""
    shape = document.add_picture(stream)
    # Không đặt kích thước thì python-docx lấy theo DPI của PNG (mặc định 72) →
    # ảnh bị phóng to sai. Ép đúng kích thước pixel-trang → EMU.
    shape.width = Emu(max(1, int(w_px / dpi * 914400)))
    shape.height = Emu(max(1, int(h_px / dpi * 914400)))
    inline = shape._inline
    anchor = OxmlElement("wp:anchor")
    for key, value in (
        ("distT", "0"), ("distB", "0"), ("distL", "0"), ("distR", "0"),
        ("simplePos", "0"), ("relativeHeight", "0"), ("behindDoc", "0"),
        ("locked", "0"), ("layoutInCell", "1"), ("allowOverlap", "1"),
    ):
        anchor.set(key, value)

    simple = OxmlElement("wp:simplePos")
    simple.set("x", "0")
    simple.set("y", "0")

    def position(tag: str, px: float):
        element = OxmlElement(tag)
        element.set("relativeFrom", "page")
        offset = OxmlElement("wp:posOffset")
        offset.text = str(int(px / dpi * 914400))
        element.append(offset)
        return element

    wrap = OxmlElement("wp:wrapNone")
    parts = (
        simple,
        position("wp:positionH", x_px),
        position("wp:positionV", y_px),
        inline.find(qn("wp:extent")),
        inline.find(qn("wp:effectExtent")),
        wrap,
        inline.find(qn("wp:docPr")),
        inline.find(qn("wp:cNvGraphicFramePr")),
        inline.find(qn("a:graphic")),
    )
    for part in parts:
        if part is not None:
            anchor.append(part)
    inline.getparent().replace(inline, anchor)


def add_page_overlays(
    document,
    color_image,
    words: list[Word],
    dpi: int,
    tables: list[TableGrid] | None = None,
) -> None:
    """Chèn ảnh/dấu mộc/ký hiệu; bảng thật đã có viền nên bỏ đường kẻ trùng."""
    array = np.array(color_image.convert("RGB"))
    gray = cv2.cvtColor(array, cv2.COLOR_RGB2GRAY)
    height_px, width_px = gray.shape

    text_mask = np.zeros_like(gray)
    for word in words:
        cv2.rectangle(
            text_mask,
            (int(word.left), int(word.top)),
            (int(word.right), int(word.bottom)),
            255,
            -1,
        )
    # Box PaddleOCR ôm sát thân chữ, dấu tiếng Việt nằm ngoài → dễ bị nhầm là ảnh.
    # Co giãn mask theo chiều cao chữ để phủ cả dấu mà vẫn nhỏ hơn khoảng dòng.
    median_h = statistics.median([w.height for w in words]) if words else 12.0
    kernel = max(5, int(round(0.35 * median_h)))
    text_mask = cv2.dilate(text_mask, np.ones((kernel, kernel), np.uint8))

    red_channel, green_channel, blue_channel = (array[:, :, i].astype(np.int16) for i in range(3))
    red_stamp = (
        (red_channel > 120)
        & (red_channel > green_channel * 1.25)
        & (red_channel > blue_channel * 1.25)
    ).astype(np.uint8) * 255
    foreground = cv2.bitwise_or(cv2.inRange(gray, 0, 210), red_stamp)
    foreground = cv2.subtract(foreground, text_mask)
    foreground = cv2.morphologyEx(foreground, cv2.MORPH_CLOSE, np.ones((3, 3), np.uint8))
    if tables:
        # Đường kẻ bảng đã thành w:tbl: đừng chèn lại dưới dạng ảnh nổi.
        # Dấu mộc đỏ nằm trong ô bảng thì vẫn giữ lại.
        table_mask = np.zeros_like(gray)
        for table in tables:
            pad = 10
            cv2.rectangle(
                table_mask,
                (max(0, int(table.left) - pad), max(0, int(table.top) - pad)),
                (int(table.right) + pad, int(table.bottom) + pad),
                255,
                -1,
            )
        foreground = cv2.subtract(foreground, table_mask)
        foreground = cv2.bitwise_or(foreground, cv2.bitwise_and(red_stamp, table_mask))

    contours, _ = cv2.findContours(foreground, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
    for contour in contours:
        x, y, w, h = cv2.boundingRect(contour)
        if w < 20 or h < 20 or w * h < 800:
            continue
        if w > 0.9 * width_px or h > 0.9 * height_px:
            continue
        crop = array[y : y + h, x : x + w]
        alpha = foreground[y : y + h, x : x + w]
        stream = io.BytesIO()
        Image.fromarray(np.dstack((crop, alpha))).save(stream, format="PNG", optimize=True)
        stream.seek(0)
        _floating_picture(document, stream, x, y, w, h, dpi)

    binary = cv2.threshold(gray, 0, 255, cv2.THRESH_BINARY_INV + cv2.THRESH_OTSU)[1]
    horizontal = cv2.morphologyEx(
        binary, cv2.MORPH_OPEN, cv2.getStructuringElement(cv2.MORPH_RECT, (max(300, width_px // 2), 1))
    )
    vertical = cv2.morphologyEx(
        binary, cv2.MORPH_OPEN, cv2.getStructuringElement(cv2.MORPH_RECT, (1, max(300, height_px // 2)))
    )
    grid = cv2.subtract(cv2.bitwise_or(horizontal, vertical), text_mask)
    grid = cv2.morphologyEx(grid, cv2.MORPH_OPEN, np.ones((3, 3), np.uint8))
    # Bỏ viền trang/quét: nếu không, đường biên được tưởng là bảng và tạo ảnh full-page.
    edge = int(min(height_px, width_px) * 0.03)
    grid[:edge, :] = 0
    grid[-edge:, :] = 0
    grid[:, :edge] = 0
    grid[:, -edge:] = 0
    for table in tables or []:
        # Morphology/dilate làm nét kẻ vượt vài px ra ngoài đường tâm.
        pad = 10
        x0, y0 = int(table.left) - pad, int(table.top) - pad
        x1, y1 = int(table.right) + pad, int(table.bottom) + pad
        grid[max(0, y0) : min(height_px, y1 + 1), max(0, x0) : min(width_px, x1 + 1)] = 0
    if cv2.countNonZero(grid) > 1000:
        stream = io.BytesIO()
        line_image = np.zeros((height_px, width_px, 4), dtype=np.uint8)
        line_image[:, :, 3] = grid
        Image.fromarray(line_image).save(stream, format="PNG", optimize=True)
        stream.seek(0)
        _floating_picture(document, stream, 0, 0, width_px, height_px, dpi)


def _line_segments(
    mask: np.ndarray, horizontal: bool, min_len: float, max_thickness: int
) -> list[tuple[float, float, float]]:
    """Đoạn kẻ đã tách: (vị trí trục vuông góc, bắt đầu, kết thúc) theo px."""
    count, _, stats, _ = cv2.connectedComponentsWithStats(mask, 8)
    segments: list[tuple[float, float, float]] = []
    for index in range(1, count):
        x, y, w, h = (int(value) for value in stats[index][:4])
        if horizontal:
            if w < min_len or h > max_thickness:
                continue
            segments.append((y + h / 2.0, float(x), float(x + w)))
        else:
            if h < min_len or w > max_thickness:
                continue
            segments.append((x + w / 2.0, float(y), float(y + h)))
    return segments


def _cluster_positions(values: list[float], tolerance: float) -> list[float]:
    """Gom các vị trí đường kẻ gần nhau (nét dày 2–3 px) thành một đường."""
    groups: list[list[float]] = []
    for value in sorted(values):
        if groups and value - groups[-1][-1] <= tolerance:
            groups[-1].append(value)
        else:
            groups.append([value])
    return [sum(group) / len(group) for group in groups]


def _line_coverage(
    mask: np.ndarray, vertical: bool, position: float, start: float, end: float,
    tolerance: int = 2,
) -> float:
    """Tỉ lệ chiều dài có nét kẻ dọc/ngang tại vị trí này (0..1)."""
    a, b = max(0, int(round(start))), int(round(end))
    if b - a < 4:
        return 1.0
    pos = int(round(position))
    if vertical:
        strip = mask[a:b, max(0, pos - tolerance) : pos + tolerance + 1]
        return float((strip > 0).any(axis=1).mean()) if strip.size else 0.0
    strip = mask[max(0, pos - tolerance) : pos + tolerance + 1, a:b]
    return float((strip > 0).any(axis=0).mean()) if strip.size else 0.0


def detect_tables(color_image, words: list[Word], dpi: int) -> list[TableGrid]:
    """Dựng bảng từ lưới đường kẻ; ô không có nét chia bên trong thì gộp.

    Nét kẻ trên bản photocopy nhạt hơn chữ nên ngưỡng Otsu thuần làm đứt đường
    ngang (đo trên `Baocao TH.pdf`: chỉ còn 5/9 đường → bảng bị chia sai). Nới
    ngưỡng, tách từng đoạn kẻ, rồi kiểm tra từng đoạn có chạy hết ô hay không:
    thiếu nét chia dọc → gridSpan, thiếu nét chia ngang → vMerge.
    """
    array = np.array(color_image.convert("RGB"))
    gray = cv2.cvtColor(array, cv2.COLOR_RGB2GRAY)
    height_px, width_px = gray.shape
    if min(height_px, width_px) < 100:
        return []

    otsu, _ = cv2.threshold(gray, 0, 255, cv2.THRESH_BINARY_INV + cv2.THRESH_OTSU)
    limit = int(min(235, max(200, otsu + 40)))
    binary = cv2.threshold(gray, limit, 255, cv2.THRESH_BINARY_INV)[1]

    # KHÔNG trừ hộp chữ khỏi ảnh nhị phân: chữ 5pt chạm vào đường kẻ ở gần như
    # mọi ô, khoét hộp chữ làm đường ngang đứt thành đoạn ngắn và mất dấu phân
    # cách hàng (ô tiêu đề bị gộp dọc sai). Nét chữ đơn lẻ không thể thành đoạn
    # kẻ dài ≥ min_len, còn bảng thiếu chiều cao bị loại ở bước sau.
    min_len = max(40, int(min(height_px, width_px) * 0.02))
    horizontal = cv2.morphologyEx(
        binary, cv2.MORPH_OPEN, cv2.getStructuringElement(cv2.MORPH_RECT, (min_len, 1))
    )
    vertical = cv2.morphologyEx(
        binary, cv2.MORPH_OPEN, cv2.getStructuringElement(cv2.MORPH_RECT, (1, min_len))
    )
    # Nối lại chỗ chữ vắt qua nét kẻ (word_mask khoét mất một đoạn ngắn).
    horizontal = cv2.morphologyEx(horizontal, cv2.MORPH_CLOSE, np.ones((1, 9), np.uint8))
    vertical = cv2.morphologyEx(vertical, cv2.MORPH_CLOSE, np.ones((9, 1), np.uint8))

    edge = int(min(height_px, width_px) * 0.03)
    for mask in (horizontal, vertical):
        mask[:edge, :] = 0
        mask[-edge:, :] = 0
        mask[:, :edge] = 0
        mask[:, -edge:] = 0

    cover = cv2.bitwise_or(horizontal, vertical)
    union = cv2.dilate(cover, np.ones((3, 3), np.uint8))
    thickness = max(8, int(dpi / 25))
    segs_h = _line_segments(horizontal, True, min_len, thickness)
    segs_v = _line_segments(vertical, False, min_len, thickness)

    def overlaps(a0: float, a1: float, b0: float, b1: float) -> bool:
        return min(a1, b1) - max(a0, b0) > 5

    count, _, stats, _ = cv2.connectedComponentsWithStats(union, 8)
    tolerance = max(3.0, dpi * 0.012)
    grids: list[TableGrid] = []
    for component in range(1, count):
        x, y, w, h, area = (int(value) for value in stats[component])
        if w < TABLE_MIN_WIDTH_PX or h < TABLE_MIN_HEIGHT_PX:
            continue
        if w > 0.96 * width_px and h > 0.96 * height_px:
            continue
        if area < 0.02 * w * h:
            continue
        x0, y0, x1, y1 = float(x), float(y), float(x + w), float(y + h)
        xs = _cluster_positions(
            [
                pos
                for pos, a, b in segs_v
                if overlaps(a, b, y0, y1)
                and b - a >= 0.15 * h
                and x0 - tolerance <= pos <= x1 + tolerance
            ],
            tolerance,
        )
        ys = _cluster_positions(
            [
                pos
                for pos, a, b in segs_h
                if overlaps(a, b, x0, x1)
                and b - a >= max(40.0, 0.05 * w)
                and y0 - tolerance <= pos <= y1 + tolerance
            ],
            tolerance,
        )
        if len(xs) < 2 or len(ys) < 2:
            continue
        xs, ys = sorted(xs), sorted(ys)
        rows, cols = len(ys) - 1, len(xs) - 1
        if rows < 1 or cols < 1 or rows * cols > 20000:
            continue

        vertical_ok: dict[tuple[int, int], bool] = {}
        horizontal_ok: dict[tuple[int, int, int], bool] = {}

        def v_sep(index: int, row: int) -> bool:
            key = (index, row)
            if key not in vertical_ok:
                vertical_ok[key] = (
                    _line_coverage(cover, True, xs[index], ys[row] + 3, ys[row + 1] - 3) >= 0.55
                )
            return vertical_ok[key]

        def h_sep(index: int, first: int, last: int) -> bool:
            key = (index, first, last)
            if key not in horizontal_ok:
                horizontal_ok[key] = (
                    _line_coverage(
                        cover, False, ys[index], xs[first] + 3, xs[last + 1] - 3
                    ) >= 0.55
                )
            return horizontal_ok[key]

        grid = TableGrid(list(xs), list(ys))
        for row in range(rows):
            for col in range(cols):
                if (row, col) in grid.owner:
                    continue
                last_col = col
                while last_col + 1 < cols and not v_sep(last_col + 1, row):
                    last_col += 1
                last_row = row
                while last_row + 1 < rows and not h_sep(last_row + 1, col, last_col):
                    last_row += 1
                grid.spans[(row, col)] = (last_row - row + 1, last_col - col + 1)
                for covered_row in range(row, last_row + 1):
                    for covered_col in range(col, last_col + 1):
                        grid.owner[(covered_row, covered_col)] = (row, col)
        grids.append(grid)

    # Lưới con lồng trong bảng lớn (ô có kẻ riêng) sẽ bị xuất trùng thành bảng
    # thứ hai giữa trang — bỏ, nội dung đã nằm trong ô của bảng ngoài.
    kept: list[TableGrid] = []
    for grid in grids:
        nested = any(
            other is not grid
            and other.left - 2 <= grid.left
            and grid.right <= other.right + 2
            and other.top - 2 <= grid.top
            and grid.bottom <= other.bottom + 2
            for other in grids
        )
        if not nested:
            kept.append(grid)
    kept.sort(key=lambda grid: grid.top)

    for word in words:
        for grid in kept:
            index = grid.cell_index(word)
            if index is not None:
                grid.cells.setdefault(index, []).append(word)
                break
    return kept


def remove_long_lines(image: Image.Image) -> Image.Image:
    """Xóa nét ngang/dọc dài khỏi ảnh OCR; tọa độ chữ không đổi.

    Tesseract psm 3 bỏ qua toàn bộ trang nếu đường kẻ bảng nối các ô thành
    một khối lớn. Ảnh màu gốc vẫn giữ nét để detect_tables dựng bảng thật.
    """
    gray = np.array(image.convert("L"))
    if min(gray.shape) < 100:
        return image
    height_px, width_px = gray.shape
    binary = cv2.threshold(gray, 0, 255, cv2.THRESH_BINARY_INV + cv2.THRESH_OTSU)[1]
    horizontal = cv2.morphologyEx(
        binary, cv2.MORPH_OPEN,
        cv2.getStructuringElement(cv2.MORPH_RECT, (max(40, min(width_px // 8, 250)), 1)),
    )
    vertical = cv2.morphologyEx(
        binary, cv2.MORPH_OPEN,
        cv2.getStructuringElement(cv2.MORPH_RECT, (1, max(40, min(height_px // 8, 220)))),
    )
    lines = cv2.dilate(cv2.bitwise_or(horizontal, vertical), np.ones((3, 3), np.uint8))
    cleaned = gray.copy()
    cleaned[lines > 0] = 255
    return Image.fromarray(cleaned)



def _tblpr_set(tbl_pr, element, name: str) -> None:
    """Chèn phần tử vào w:tblPr đúng thứ tự schema của Word."""
    for child in list(tbl_pr):
        if child is element:
            return
        if child.tag.split("}")[-1] == name:
            tbl_pr.remove(child)
            break
    target = TBLPR_ORDER.index(name)
    for child in tbl_pr:
        local = child.tag.split("}")[-1]
        if local in TBLPR_ORDER and TBLPR_ORDER.index(local) > target:
            child.addprevious(element)
            return
    tbl_pr.append(element)


def _add_table(document, grid: TableGrid, dpi: int, base_pt: float, mode: str) -> None:
    """Xuất bảng Word thật: viền, độ rộng cột, chiều cao dòng, nội dung ô."""
    row_count, col_count = len(grid.y_lines) - 1, len(grid.x_lines) - 1
    table = document.add_table(rows=row_count, cols=col_count)
    table.autofit = False
    tbl_pr = table._tbl.tblPr
    widths_px = [max(1.0, grid.x_lines[i + 1] - grid.x_lines[i]) for i in range(col_count)]

    if mode == "frame":
        position = OxmlElement("w:tblpPr")
        for key in ("leftFromText", "rightFromText", "topFromText", "bottomFromText"):
            position.set(qn(f"w:{key}"), "0")
        position.set(qn("w:vertAnchor"), "page")
        position.set(qn("w:horzAnchor"), "page")
        position.set(qn("w:tblpX"), str(_twip(grid.left, dpi)))
        position.set(qn("w:tblpY"), str(_twip(grid.top, dpi)))
        _tblpr_set(tbl_pr, position, "tblpPr")

    tbl_width = OxmlElement("w:tblW")
    tbl_width.set(qn("w:w"), str(_twip(sum(widths_px), dpi)))
    tbl_width.set(qn("w:type"), "dxa")
    _tblpr_set(tbl_pr, tbl_width, "tblW")
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    _tblpr_set(tbl_pr, layout, "tblLayout")

    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        item = OxmlElement(f"w:{edge}")
        item.set(qn("w:val"), "single")
        item.set(qn("w:sz"), "4")
        item.set(qn("w:space"), "0")
        item.set(qn("w:color"), "000000")
        borders.append(item)
    _tblpr_set(tbl_pr, borders, "tblBorders")

    grid_cols = table._tbl.find(qn("w:tblGrid"))
    if grid_cols is not None:
        for element, width in zip(grid_cols.findall(qn("w:gridCol")), widths_px):
            element.set(qn("w:w"), str(_twip(width, dpi)))

    for row_index in range(row_count):
        row = table.rows[row_index]
        tr_pr = row._tr.get_or_add_trPr()
        height = OxmlElement("w:trHeight")
        height.set(qn("w:val"), str(_twip(grid.y_lines[row_index + 1] - grid.y_lines[row_index], dpi)))
        height.set(qn("w:hRule"), "atLeast")
        tr_pr.append(height)
        if row_index == 0:
            tr_pr.append(OxmlElement("w:tblHeader"))
        for col_index in range(col_count):
            table.cell(row_index, col_index).width = Inches(widths_px[col_index] / dpi)

    # Ô gộp thật theo lưới: thiếu nét chia dọc → gridSpan, ngang → vMerge.
    for (row_index, col_index), (rowspan, colspan) in sorted(grid.spans.items()):
        if rowspan <= 1 and colspan <= 1:
            continue
        cell = table.cell(row_index, col_index).merge(
            table.cell(row_index + rowspan - 1, col_index + colspan - 1)
        )
        cell.width = Inches(sum(widths_px[col_index : col_index + colspan]) / dpi)

    for row_index in range(row_count):
        for col_index in range(col_count):
            key = grid.owner.get((row_index, col_index), (row_index, col_index))
            if key != (row_index, col_index):
                continue  # ô bị gộp: nội dung đã nằm ở ô góc trên-trái
            cell = table.cell(row_index, col_index)
            lines = _lines_by_coords(grid.cells.get(key, []))
            for line_index, line in enumerate(lines):
                paragraph = cell.paragraphs[0] if line_index == 0 else cell.add_paragraph()
                paragraph.paragraph_format.space_before = Pt(0)
                paragraph.paragraph_format.space_after = Pt(0)
                paragraph.paragraph_format.line_spacing = 1.0
                _add_line_runs(
                    paragraph, line, dpi, _line_size_pt(line, dpi, base_pt), use_tabs=False
                )


def _merge_flow_groups(lines: list[list[Word]], dpi: int) -> list[list[list[Word]]]:
    """Gộp các dòng cách nhau ngắn, cùng lề thành một đoạn có thể reflow."""
    if not lines:
        return []
    groups = [[lines[0]]]
    for line in lines[1:]:
        previous = groups[-1][-1]
        gap = _line_top(line) - _line_bottom(previous)
        height = max(_line_height(line), _line_height(previous))
        left_ok = abs(_line_left(line) - _line_left(previous)) <= FLOW_LEFT_TOL_RATIO * height
        if gap <= FLOW_LINE_GAP_RATIO * height and left_ok:
            groups[-1].append(line)
        else:
            groups.append([line])
    return groups


def _flow_indents(group, dpi: int, median_left: float, median_right: float):
    """Trả (left_in, first_in, alignment): thụt đầu dòng / hanging / căn đều."""
    marker = group[0][0] if group[0] and LIST_MARKER_RE.match(group[0][0].text.strip()) else None
    if len(group) > 1:
        continuation_left = min(_line_left(line) for line in group[1:])
    elif marker and len(group[0]) > 1:
        # "1." nằm chung dòng với chữ → lề tiếp theo là mép chữ sau marker.
        continuation_left = min(w.left for w in group[0][1:])
    else:
        continuation_left = _line_left(group[0])
    left_in = max(0.0, continuation_left / dpi - FLOW_MARGIN_IN)
    first_px = marker.left if marker else _line_left(group[0])
    first_in = (first_px - continuation_left) / dpi
    # Đoạn nhiều dòng chỉ xét căn đều; căn giữa/phải dễ nhận nhầm ở dòng tiếp
    # theo vì median lề bị lệch bởi cột khác.
    alignment = WD_ALIGN_PARAGRAPH.LEFT if len(group) > 1 or marker else _alignment(
        group[0], median_left, median_right
    )
    if len(group) > 1:
        rights = [_line_right(line) for line in group]
        body = rights[:-1]
        height = max(_line_height(line) for line in group)
        if (
            len(body) > 1
            and max(body) - min(body) <= 0.35 * height
            and rights[-1] < min(body) - 0.5 * height
        ):
            alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    return left_in, first_in, alignment


def build_docx(
    pages: list[list[Word]],
    out_path,
    dpi: int,
    page_widths: list[float] | None = None,
    page_sizes: list[tuple[float, float]] | None = None,
    mode: str = "frame",
    page_images: list | None = None,
) -> None:
    mode = "frame" if str(mode).lower() in ("frame", "sát bản gốc") else "flow"
    document = Document()
    if mode == "flow":
        from flow_layout import build_flow_pages

        all_tables = build_flow_pages(
            document, pages, dpi, page_sizes, page_images,
            _setup_section, detect_tables, _add_table, add_page_overlays,
        )
        document.save(str(out_path))
        return all_tables
    all_tables: list[list[TableGrid]] = []
    for page_index, words in enumerate(pages):
        _setup_section(document, page_index, page_sizes, mode)
        page_width_px = float(page_sizes[page_index][0]) * dpi / 72 if page_sizes else 0.0
        image = page_images[page_index] if page_images and page_index < len(page_images) else None
        tables = detect_tables(image, words, dpi) if image is not None else []
        all_tables.append(tables)
        # Chữ nằm trong ô bảng không được xuất thêm dưới dạng frame/đoạn.
        table_word_ids = {
            id(word)
            for grid in tables
            for cell_words in grid.cells.values()
            for word in cell_words
        }
        text_words = [w for w in words if id(w) not in table_word_ids] if tables else words
        blocks = blocks_from_words(text_words, dpi, page_width_px)
        lefts = [b.left for b in blocks if b.lines]
        rights = [b.right for b in blocks if b.lines]
        median_left = statistics.median(lefts) if lefts else 0.0
        median_right = statistics.median(rights) if rights else 0.0
        heights = [w.height for w in text_words]
        base_pt = (
            max(8.0, min(MAX_FONT_PT, _size_from_height(statistics.median(heights), dpi)))
            if heights
            else 10.0
        )

        block_spaces = []
        for block_index, block in enumerate(blocks):
            gap = block.top - blocks[block_index - 1].bottom if block_index else 0
            block_spaces.append(max(0.0, min(12.0, gap / dpi * 72)))
        # Giữ thứ tự đọc theo cột của blocks; chèn bảng trước khối đầu tiên
        # nằm dưới nó trong cùng vùng x. Sort theo tung độ sẽ xen kẽ 2 cột.
        items: list[tuple[int, object]] = []
        inserted = [False] * len(tables)
        for block, space in zip(blocks, block_spaces):
            for index, grid in enumerate(tables):
                if inserted[index] or grid.top > block.top:
                    continue
                if grid.left <= block.right and block.left <= grid.right:
                    items.append((1, grid))
                    inserted[index] = True
            items.append((0, (block, space)))
        for index, grid in enumerate(tables):
            if not inserted[index]:
                items.append((1, grid))

        for kind, payload in items:
            if kind == 1:
                _add_table(document, payload, dpi, base_pt, mode)
                continue
            block, space_after = payload
            if mode == "frame":
                # Mỗi dòng là một paragraph/frame riêng: tab stop là thuộc tính
                # của paragraph, gộp nhiều dòng làm các dòng sau ghi đè tab
                # stop của dòng trước (và cỡ chữ cũng bị ép theo dòng dài nhất).
                for line in block.lines:
                    paragraph = document.add_paragraph()
                    paragraph.paragraph_format.space_before = Pt(0)
                    paragraph.paragraph_format.space_after = Pt(0)
                    paragraph.paragraph_format.line_spacing = 1.0
                    size = Pt(_line_size_pt(line, dpi, base_pt))
                    left = min(w.left for w in line)
                    right = max(w.right for w in line)
                    set_frame(paragraph, left, min(w.top for w in line), right - left, dpi)
                    _add_line_runs(paragraph, line, dpi, size.pt, origin_px=left)
            else:
                for group in _merge_flow_groups(block.lines, dpi):
                    left_in, first_in, alignment = _flow_indents(
                        group, dpi, median_left, median_right
                    )
                    paragraph = document.add_paragraph()
                    paragraph.paragraph_format.left_indent = Inches(left_in)
                    paragraph.paragraph_format.first_line_indent = Inches(first_in)
                    paragraph.paragraph_format.right_indent = Inches(0)
                    paragraph.paragraph_format.space_before = Pt(0)
                    paragraph.paragraph_format.space_after = Pt(space_after)
                    paragraph.paragraph_format.line_spacing = 1.0
                    if alignment is not None:
                        paragraph.alignment = alignment
                    for line_index, line in enumerate(group):
                        size = Pt(_line_size_pt(line, dpi, base_pt))
                        _add_line_runs(
                            paragraph, line, dpi, size.pt,
                            use_tabs=False, leading_space=line_index > 0,
                        )

        if mode == "frame" and image is not None:
            add_page_overlays(document, image, words, dpi, tables)

    document.save(str(out_path))
    return all_tables


def _text_tokens(text: str) -> list[str]:
    return unicodedata.normalize("NFC", str(text)).split()


def verify_docx(
    out_path,
    pages: list[list[Word]],
    page_sizes: list[tuple[float, float]] | None = None,
    tables: list[list[TableGrid]] | None = None,
    page_images: list | None = None,
) -> list[str]:
    """So sánh DOCX với nguồn: số trang, kích thước, từ và bảng. Không cần render."""
    warnings: list[str] = []
    try:
        document = Document(str(out_path))
    except Exception as exc:
        return [f"không mở được DOCX: {exc}"]

    if len(document.sections) != len(pages):
        warnings.append(f"số section {len(document.sections)} != số trang {len(pages)}")
    for index, section in enumerate(document.sections):
        if not page_sizes or index >= len(page_sizes):
            continue
        expected_w, expected_h = page_sizes[index]
        actual_w, actual_h = section.page_width.pt, section.page_height.pt
        if abs(actual_w - expected_w) > 1 or abs(actual_h - expected_h) > 1:
            warnings.append(
                f"trang {index + 1}: {actual_w:.0f}x{actual_h:.0f}pt "
                f"!= {expected_w:.0f}x{expected_h:.0f}pt"
            )

    doc_words: Counter[str] = Counter()
    for paragraph in document.paragraphs:
        doc_words.update(_text_tokens(paragraph.text))
    # Duyệt trực tiếp w:tc: `table.rows[..].cells[..]` trả lại chính ô gốc cho
    # mọi vị trí của ô đã gộp, làm chữ trong ô gộp bị đếm 2–3 lần. Dùng
    # Paragraph để w:tab thành khoảng trắng, không dính "0904059882Fax:Email".
    for table in document.tables:
        for cell in table._tbl.iter(qn("w:tc")):
            for element in cell.iter(qn("w:p")):
                doc_words.update(_text_tokens(Paragraph(element, table).text))

    # Từ trong bảng đã được OCR lại theo từng ô, khác bản OCR cả trang → so sánh
    # với đúng bản đã ghi (từ ngoài vùng bảng + từ trong ô).
    grids = [grid for page_tables in (tables or []) for grid in page_tables]

    if page_images:
        # build_docx bỏ mảnh rác (_clean) và chữ nhận nhầm từ con dấu màu trước
        # khi ghi; so sánh với đúng danh sách đó, kẻo báo "thiếu" những từ đã cố
        # ý bỏ (dấu ":", "@", "Ì" quanh con dấu).
        from flow_layout import _clean, drop_stamp_words

        pages = [
            drop_stamp_words(
                _clean(words), page_images[index] if index < len(page_images) else None
            )
            for index, words in enumerate(pages)
        ]

    def inside_grid(word: Word) -> bool:
        cx, cy = (word.left + word.right) / 2, (word.top + word.bottom) / 2
        return any(
            grid.left - 2 <= cx <= grid.right + 2 and grid.top - 2 <= cy <= grid.bottom + 2
            for grid in grids
        )

    expected_words: Counter[str] = Counter()
    for words in pages:
        for word in words:
            if not grids or not inside_grid(word):
                expected_words.update(_text_tokens(word.text))
    for grid in grids:
        for words in grid.cells.values():
            for word in words:
                expected_words.update(_text_tokens(word.text))
    missing = expected_words - doc_words
    extra = doc_words - expected_words
    if missing:
        sample = ", ".join(f"{text}×{count}" for text, count in missing.most_common(5))
        warnings.append(f"thiếu {sum(missing.values())} từ ({sample})")
    if extra:
        sample = ", ".join(f"{text}×{count}" for text, count in extra.most_common(5))
        warnings.append(f"thừa {sum(extra.values())} từ ({sample})")

    expected_tables = [
        (len(grid.y_lines) - 1, len(grid.x_lines) - 1)
        for page_tables in (tables or [])
        for grid in page_tables
    ]
    actual_tables = [(len(table.rows), len(table.columns)) for table in document.tables]
    # Bảng không viền 2 cột (quốc hiệu, nơi nhận/chữ ký) do flow_layout tự dựng
    # nên chỉ kiểm tra mọi lưới đã nhận đều có bảng Word đúng số hàng/cột.
    missing_tables = Counter(expected_tables) - Counter(actual_tables)
    if missing_tables:
        wanted = sorted(missing_tables.elements())
        warnings.append(f"bảng {actual_tables} != {wanted}")

    # Ô sai định dạng (CCCD 12 số, ngày dd/mm/yyyy, tháng mm/yyyy): chế độ flow
    # không tô đỏ chữ nghi ngờ nên phải báo ra log để người dùng soát lại.
    notes: list[str] = []
    for grid in grids:
        for (row, col), words in sorted(grid.cells.items()):
            text = " ".join(word.text for word in words)
            if any(word.note for word in words):
                notes.append(f"hàng {row + 1} cột {col + 1} “{text}”")
    if notes:
        sample = "; ".join(notes[:6])
        warnings.append(f"{len(notes)} ô sai định dạng cần soát ({sample})")
    return warnings
