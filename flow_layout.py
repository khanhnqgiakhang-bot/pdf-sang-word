"""Dựng DOCX chế độ "Dễ chỉnh sửa" từ danh sách Word có tọa độ.

Khác bản cũ (mỗi dòng OCR = một paragraph), module này tái dựng cấu trúc:
- gom dòng thành đoạn văn thật (thụt đầu dòng, hanging indent cho gạch đầu dòng,
  căn giữa/phải/đều hai bên);
- vùng hai cột (quốc hiệu, nơi nhận / chữ ký) thành bảng không viền;
- tab stop chỉ dùng khi một dòng có khoảng trống lớn giữa các cụm từ;
- cỡ chữ đo theo bề rộng thật bằng font Times, không theo chiều cao box;
- giãn dòng / khoảng cách đoạn suy ra từ tọa độ, lề trang suy ra từ nội dung.
"""
from __future__ import annotations

import re
import statistics
import unicodedata
from dataclasses import dataclass, field, replace
from pathlib import Path

from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Emu, Inches, Pt, RGBColor
from PIL import ImageFont

FAMILIES = {
    "Times New Roman": (
        (r"C:\Windows\Fonts\times.ttf", "/usr/share/fonts/truetype/liberation/LiberationSerif-Regular.ttf",
         "/usr/share/fonts/truetype/msttcorefonts/Times_New_Roman.ttf", "/Library/Fonts/Times New Roman.ttf"),
        (r"C:\Windows\Fonts\timesbd.ttf", "/usr/share/fonts/truetype/liberation/LiberationSerif-Bold.ttf",
         "/usr/share/fonts/truetype/msttcorefonts/Times_New_Roman_Bold.ttf", "/Library/Fonts/Times New Roman Bold.ttf"),
    ),
    "Arial": (
        (r"C:\Windows\Fonts\arial.ttf", "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
         "/usr/share/fonts/truetype/msttcorefonts/Arial.ttf", "/Library/Fonts/Arial.ttf"),
        (r"C:\Windows\Fonts\arialbd.ttf", "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf",
         "/usr/share/fonts/truetype/msttcorefonts/Arial_Bold.ttf", "/Library/Fonts/Arial Bold.ttf"),
    ),
}
CURRENT_FAMILY = "Times New Roman"
MARK_SUSPECT = False  # True: tô đỏ từ có độ tin cậy thấp để người dùng soát lại
MIN_PT, MAX_PT = 6.0, 48.0
DASHES = {"-", "–", "—", "−", "~", "•", "·", "*", "‣", "◦"}
NUM_MARKER = re.compile(r"^(?:\(?\d{1,2}[.)]|[a-zđ][.)]|[ivx]{1,4}[.)])$", re.I)
LABEL_START = re.compile(r"^[A-ZÀ-Ỵ][^\s:]*(?:\s[^\s:]+){0,2}\s?:(?:\s|$)")
HEADING_START = re.compile(r"^(?:Điều|Chương|Mục|Phần)\s+\d+", re.I)


# ---------------------------------------------------------------- hình học
@dataclass
class Ln:
    words: list
    left: float = 0.0
    right: float = 0.0
    top: float = 0.0
    bottom: float = 0.0
    cy: float = 0.0
    h: float = 0.0
    align: str = "left"
    tabby: bool = False

    def __post_init__(self) -> None:
        self.words.sort(key=lambda w: w.left)
        self.refresh()

    def refresh(self) -> None:
        self.left = min(w.left for w in self.words)
        self.right = max(w.right for w in self.words)
        self.top = min(w.top for w in self.words)
        self.bottom = max(w.bottom for w in self.words)
        self.cy = (self.top + self.bottom) / 2
        self.h = statistics.median(w.height for w in self.words)

    @property
    def text(self) -> str:
        return " ".join(w.text for w in self.words)


@dataclass
class Para:
    lines: list[Ln] = field(default_factory=list)
    marker: bool = False
    heading: bool = False

    @property
    def text_left(self) -> float:
        """Lề trái của thân đoạn (bỏ qua dòng đầu nếu có dòng sau)."""
        if len(self.lines) > 1:
            return statistics.median(l.left for l in self.lines[1:])
        first = self.lines[0]
        if self.marker and len(first.words) > 1 and first.words[0].text in DASHES:
            return first.words[1].left
        return first.left


def _clean(words: list, hb: float | None = None) -> list:
    """Bỏ mảnh nhiễu thật sự (vệt, dấu lạc); giữ từ ngắn như "ty;", "-", ":"."""
    hb = hb or (statistics.median(w.height for w in words) if words else 40.0)
    kept = []
    for w in words:
        core = re.sub(r"\W", "", w.text)
        if w.text in DASHES:
            kept.append(w)
        elif not core:
            if w.conf >= 30 and w.height >= 0.3 * hb:
                kept.append(w)
        elif len(core) <= 1 and not core.isdigit() and (w.conf < 10 or w.height < 0.45 * hb):
            continue
        else:
            kept.append(w)
    return kept


def drop_stamp_words(words: list, image) -> list:
    """Bỏ chữ OCR nhận nhầm từ con dấu đỏ (hầu hết pixel của box là đỏ)."""
    import numpy as np

    if image is None:
        return words
    arr = np.array(image.convert("RGB")).astype(np.int16)
    # Mực con dấu/chữ ký có màu (đỏ, xanh, đỏ sẫm); chữ in thường gần như xám.
    red = (arr.max(axis=2) - arr.min(axis=2)) > 50
    kept = []
    for w in words:
        x0, y0, x1, y1 = (max(0, int(v)) for v in (w.left, w.top, w.right, w.bottom))
        crop = red[y0:y1, x0:x1]
        if w.conf < 60 and crop.size and crop.mean() > 0.10:
            continue
        kept.append(w)
    return kept


def estimate_slope(words: list, hb: float) -> float:
    """Độ nghiêng dòng chữ còn sót sau deskew ảnh, bằng profile chiếu ngang.

    Thử các độ dốc nhỏ; độ dốc đúng làm histogram theo y của tâm từ nhọn nhất.
    """
    import numpy as np

    pts = [w for w in words if w.conf >= 50]
    if len(pts) < 20:
        return 0.0
    cx = np.array([(w.left + w.right) / 2 for w in pts])
    cy = np.array([(w.top + w.bottom) / 2 for w in pts])
    weight = np.array([w.right - w.left for w in pts])
    bin_px = max(2.0, hb / 8)
    best, best_score = 0.0, -1.0
    for slope in np.arange(-0.03, 0.0301, 0.0005):
        y = cy - slope * cx
        hist, _ = np.histogram(y, bins=int((y.max() - y.min()) / bin_px) + 1, weights=weight)
        score = float((hist.astype(float) ** 2).sum())
        if score > best_score:
            best, best_score = float(slope), score
    return best if abs(best) >= 0.001 else 0.0


def shear_words(words: list, slope: float) -> list:
    """Bản sao từ với tung độ đã hiệu chỉnh độ nghiêng (ảnh gốc giữ nguyên)."""
    if not slope:
        return words
    out = []
    for w in words:
        dy = slope * (w.left + w.right) / 2
        out.append(replace(w, top=w.top - dy, bottom=w.bottom - dy))
    return out


def make_lines(words: list, hb: float) -> list[Ln]:
    """Gom từ thành dòng theo tâm dọc; dung sai theo chiều cao *trung vị*."""
    groups: list[list] = []
    centers: list[float] = []
    heights: list[list[float]] = []
    for w in sorted(words, key=lambda w: (w.top + w.bottom) / 2):
        c = (w.top + w.bottom) / 2
        best = None
        for i, g in enumerate(groups):
            tol = 0.5 * max(0.8 * hb, min(w.height, statistics.median(heights[i])))
            if abs(c - centers[i]) <= tol:
                best = i
                break
        if best is None:
            groups.append([w])
            centers.append(c)
            heights.append([w.height])
        else:
            groups[best].append(w)
            heights[best].append(w.height)
            centers[best] = (centers[best] * (len(groups[best]) - 1) + c) / len(groups[best])
    lines = [Ln(g) for g in groups]
    lines.sort(key=lambda l: l.cy)
    return lines


def _gaps(line: Ln, min_gap: float) -> list[tuple[float, float]]:
    out = []
    for a, b in zip(line.words, line.words[1:]):
        if b.left - a.right >= min_gap:
            out.append((a.right, b.left))
    return out


def find_bands(lines: list[Ln], hb: float) -> list[tuple[int, int, float]]:
    """Vùng hai cột: dải dọc trống xuyên suốt ≥2 dòng và mỗi bên có ≥2 dòng chữ."""
    bands: list[tuple[int, int, float]] = []
    i = 0
    while i < len(lines):
        chosen = None
        for g0, g1 in sorted(_gaps(lines[i], 1.3 * hb), key=lambda g: g[0] - g[1]):
            j = i
            while j < len(lines) and not any(
                w.left < g1 - 0.15 * (g1 - g0) and w.right > g0 + 0.15 * (g1 - g0)
                for w in lines[j].words
            ):
                j += 1
            gx = (g0 + g1) / 2
            # Mỗi bên cần ≥2 dòng có chữ thật (≥2 từ): gạch đầu dòng "-" cách chữ một
            # khoảng trống không phải là cột.
            left_n = sum(1 for l in lines[i:j] if sum(w.right <= gx for w in l.words) >= 2)
            right_n = sum(1 for l in lines[i:j] if sum(w.left >= gx for w in l.words) >= 2)
            if j - i >= 2 and left_n >= 2 and right_n >= 2:
                chosen = (i, j, gx)
                break
        if chosen:
            bands.append(chosen)
            i = chosen[1]
        else:
            i += 1
    return bands


# ----------------------------------------------------------------- đoạn văn
def _marker(line: Ln) -> bool:
    first = line.words[0].text
    return first in DASHES or bool(NUM_MARKER.match(first))


def _align(line: Ln, rl: float, rr: float, hb: float) -> str:
    width = max(1.0, rr - rl)
    lg, rg = line.left - rl, rr - line.right
    if _marker(line):
        return "left"  # dòng có gạch đầu dòng/số thứ tự không bao giờ là căn giữa
    if lg > 0.08 * width and rg > 0.08 * width and abs(lg - rg) < max(0.04 * width, 1.2 * hb):
        return "center"
    if rg < 0.03 * width and lg > 0.3 * width:
        return "right"
    return "left"


def build_paragraphs(lines: list[Ln], rl: float, rr: float, hb: float) -> list[Para]:
    for ln in lines:
        if ln.words[0].text in DASHES:
            ln.words[0].text = "-"  # OCR hay trả — hoặc – cho cùng một gạch đầu dòng
        ln.align = _align(ln, rl, rr, hb)
        ln.tabby = bool(_gaps(ln, 2.5 * hb))
    diffs = [b.cy - a.cy for a, b in zip(lines, lines[1:]) if 0 < b.cy - a.cy < 2.2 * hb]
    pitch = statistics.median(diffs) if diffs else 1.2 * hb
    right_edge = rr
    paras: list[Para] = []
    for ln in lines:
        mk = _marker(ln)
        heading = bool(HEADING_START.match(ln.text))
        new = not paras
        if paras:
            cur = paras[-1]
            prev = cur.lines[-1]
            if mk or heading or ln.tabby or prev.tabby or ln.align != "left" or prev.align != "left" or LABEL_START.match(ln.text):
                new = True
            elif ln.cy - prev.cy > 1.6 * pitch:
                new = True
            elif abs(ln.left - cur.text_left) > 3.5 * hb:
                new = True  # lệch lề quá xa: khối khác, không phải dòng nối tiếp
            elif rr - prev.right > (ln.words[0].right - ln.words[0].left) + 0.8 * hb:
                # Dòng trước còn đủ chỗ cho từ đầu dòng sau → ngắt dòng chủ ý, không phải
                # xuống dòng tự động của đoạn văn.
                new = True
            elif ln.left > cur.text_left + 0.9 * hb:
                new = True
        if new:
            paras.append(Para([ln], marker=mk, heading=heading))
        else:
            paras[-1].lines.append(ln)
    return paras


# ------------------------------------------------------------------ font/cỡ
_FONT_CACHE: dict = {}


def _font(bold: bool, family: str | None = None):
    family = family or CURRENT_FAMILY
    key = (family, bold)
    if key not in _FONT_CACHE:
        paths = FAMILIES[family][1 if bold else 0]
        _FONT_CACHE[key] = next((p for p in paths if Path(p).is_file()), None)
    return _FONT_CACHE[key]


def _ink_runs(arr):
    import numpy as np

    d = np.diff(np.concatenate([[0], arr.astype(np.int8), [0]]))
    return np.flatnonzero(d == -1) - np.flatnonzero(d == 1)


def choose_family(images: list, pages_words: list[list], hb_list: list[float]) -> str:
    """Có chân (Times) hay không chân (Arial) từ độ dày nét: font có chân có nét dọc dày
    hơn nét ngang (tỉ lệ ngang/dọc ≈1.17), font không chân đều nét (≈0.93).
    Ngưỡng 1.05 hiệu chỉnh trên hai mẫu; không có ảnh thì mặc định Times."""
    import cv2
    import numpy as np

    hr: list[int] = []
    vr: list[int] = []
    for image, words, hb in zip(images, pages_words, hb_list):
        if image is None or not words:
            continue
        gray = np.array(image.convert("L"))
        binary = cv2.threshold(gray, 0, 255, cv2.THRESH_BINARY_INV + cv2.THRESH_OTSU)[1] > 0
        for w in words:
            if w.conf < 80 or len(w.text) < 3 or w.height > 1.6 * hb:
                continue
            crop = binary[max(0, int(w.top)) : int(w.bottom), max(0, int(w.left)) : int(w.right)]
            if crop.size == 0:
                continue
            limit = 0.35 * crop.shape[0]
            for row in crop:
                hr += [x for x in _ink_runs(row) if x < limit]
            for col in crop.T:
                vr += [x for x in _ink_runs(col) if x < limit]
    if len(hr) < 2000 or len(vr) < 2000:
        return "Times New Roman"
    return "Times New Roman" if np.mean(hr) / np.mean(vr) > 1.05 else "Arial"


def _segments(line: Ln) -> list[list]:
    """Tách dòng ở các khoảng trống lớn (tab) để không tính khoảng trống vào bề rộng."""
    segs: list[list] = [[line.words[0]]]
    for a, b in zip(line.words, line.words[1:]):
        if b.left - a.right > 2.5 * line.h or a.text in DASHES:
            segs.append([])
        segs[-1].append(b)
    return segs


def fit_size_pt(para: Para, dpi: int) -> float | None:
    """Cỡ chữ = bề rộng chữ thật / bề rộng đo bằng font Times ở 100pt.

    Từ đậm đo bằng font đậm, từ thường bằng font thường (dòng pha trộn như
    "Ông (bà) **Đinh Thị Quỳnh Dung** được…" nếu đo toàn font thường sẽ ra cỡ quá lớn).
    """
    sizes = [w.size_pt for l in para.lines for w in l.words if w.size_pt]
    if sizes:
        return round(statistics.median(sizes) * 2) / 2
    if len(re.sub(r"\W", "", "".join(w.text for l in para.lines for w in l.words))) < 4:
        return None  # quá ngắn ("1", "31", "Bộ") → đo bề rộng không đáng tin
    regular_path, bold_path = _font(False), _font(True)
    if not regular_path:
        return None
    regular = ImageFont.truetype(regular_path, 100)
    bold_font = ImageFont.truetype(bold_path, 100) if bold_path else regular
    space = regular.getlength(" ")
    estimates = []
    for ln in para.lines:
        if len(ln.words) < 3 and len(para.lines) > 1:
            continue
        width_px = measured = 0.0
        for seg in _segments(ln):
            width_px += seg[-1].right - seg[0].left
            measured += space * (len(seg) - 1)
            for w in seg:
                font = bold_font if w.bold else regular
                measured += font.getlength(unicodedata.normalize("NFC", w.text))
        if measured > 0 and width_px > 0:
            estimates.append(100 * (width_px * 72 / dpi) / measured)
    if not estimates:
        return None
    return min(estimates) if len(para.lines) > 1 else statistics.median(estimates)


def snap_sizes(raw: list[float | None], keep: list[bool] | None = None,
               base: float | None = None) -> list[float]:
    """Gom cỡ gần cỡ thân văn bản về một giá trị; ``keep`` = giữ cỡ riêng (tiêu đề)."""
    keep = keep or [False] * len(raw)
    valid = [round(v * 2) / 2 for v, k in zip(raw, keep) if v and not k] or [
        round(v * 2) / 2 for v in raw if v
    ]
    base = base or (statistics.mode(valid) if valid else 12.0)
    out = []
    for v, k in zip(raw, keep):
        if not v:
            out.append(base)
        elif not k and abs(v - base) <= 0.10 * base:
            out.append(base)
        else:
            out.append(max(MIN_PT, min(MAX_PT, round(v * 2) / 2)))
    return out


def heading_flags(paras: list[Para]) -> list[bool]:
    """Đoạn một dòng toàn chữ đậm (quốc hiệu, tiêu đề) có thể có cỡ riêng."""
    return [
        len(p.lines) == 1 and sum(w.bold for w in p.lines[0].words) > len(p.lines[0].words) / 2
        for p in paras
    ]


# ------------------------------------------------------------------- ghi docx
def _twip(px: float, dpi: int) -> int:
    return max(0, int(round(px / dpi * 1440)))


def _runs(par, words_by_line: list[list], size: float, origin: float, dpi: int,
          hb: float, tabs: bool, hanging_tab: bool) -> None:
    pieces: list[tuple[str, tuple]] = []
    for li, words in enumerate(words_by_line):
        for wi, w in enumerate(words):
            key = (
                w.font or CURRENT_FAMILY,
                bool(w.bold),
                bool(w.italic),
                w.color if w.color else None,
                bool(MARK_SUSPECT and w.suspect),
            )
            sep = ""
            if wi > 0:
                prev = words[wi - 1]
                if tabs and w.left - prev.right > 2.5 * hb:
                    sep = "\t"
                    par.paragraph_format.tab_stops.add_tab_stop(
                        Emu(int(max(0, w.left - origin) / dpi * 914400))
                    )
                else:
                    sep = "\t" if (hanging_tab and wi == 1 and li == 0) else " "
            elif li > 0:
                sep = " "
            if pieces and sep:
                pieces[-1] = (pieces[-1][0] + sep, pieces[-1][1])
            pieces.append((w.text, key))
    merged: list[tuple[str, tuple]] = []
    for text, key in pieces:
        if merged and merged[-1][1] == key:
            merged[-1] = (merged[-1][0] + text, key)
        else:
            merged.append((text, key))
    for text, (font, bold, italic, color, suspect) in merged:
        run = par.add_run()
        run.text = text
        run.font.name = font
        run.font.size = Pt(size)
        run.bold = bold
        run.italic = italic
        if suspect:
            run.font.color.rgb = RGBColor(220, 0, 0)
        elif color:
            run.font.color.rgb = RGBColor((color >> 16) & 255, (color >> 8) & 255, color & 255)


class _Box:
    """Nơi chứa đoạn: tài liệu hoặc ô bảng (ô có sẵn một paragraph rỗng)."""

    def __init__(self, target, is_cell: bool) -> None:
        self.target, self.fresh = target, is_cell

    def add(self):
        if self.fresh:
            self.fresh = False
            return self.target.paragraphs[0]
        return self.target.add_paragraph()


def write_paragraphs(box: _Box, paras: list[Para], rl: float, rr: float, dpi: int,
                     hb: float, sizes: list[float], prev_cy: float | None,
                     prev_pitch_pt: float | None, allow_justify: bool = True):
    pitches = []
    for p in paras:
        d = [b.cy - a.cy for a, b in zip(p.lines, p.lines[1:])]
        if d:
            pitches.append(statistics.median(d))
    body_pitch = statistics.median(pitches) if pitches else None
    dash = [
        p for p in paras
        if p.marker and p.lines[0].words[0].text in DASHES and len(p.lines[0].words) > 1
    ]
    dash_m = statistics.median(p.lines[0].left for p in dash) if dash else None
    dash_t = statistics.median(p.lines[0].words[1].left for p in dash) if dash else None
    for para, size in zip(paras, sizes):
        first, last = para.lines[0], para.lines[-1]
        par = box.add()
        fmt = par.paragraph_format
        pitch_pt = (body_pitch * 72 / dpi) if body_pitch else size * 1.15
        pitch_pt = max(size * 1.0, min(pitch_pt, size * 1.6))
        fmt.line_spacing_rule = WD_LINE_SPACING.AT_LEAST
        fmt.line_spacing = Pt(pitch_pt)
        before = 0.0
        if prev_cy is not None:
            before = (first.cy - prev_cy) * 72 / dpi - (prev_pitch_pt or pitch_pt)
        fmt.space_before = Pt(max(0.0, min(60.0, before)))
        fmt.space_after = Pt(0)

        multi = len(para.lines) > 1
        non_last = para.lines[:-1]
        justified = (
            allow_justify
            and multi
            and first.align == "left"
            and len(non_last) >= 1
            and sum(1 for l in non_last if l.right >= rr - 1.5 * hb) >= 0.7 * len(non_last)
        )
        if first.align == "center":
            par.alignment = WD_ALIGN_PARAGRAPH.CENTER
        elif first.align == "right":
            par.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        elif justified:
            par.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

        hanging = False
        if first.align == "left":
            body_left = para.text_left
            left_in = max(0.0, body_left - rl) / dpi
            first_off = (first.left - body_left) / dpi
            if abs(first_off) * dpi < 0.6 * hb:
                first_off = 0.0
            if left_in * dpi < 0.6 * hb:
                left_in = 0.0
            fmt.left_indent = Inches(left_in)
            if first_off:
                fmt.first_line_indent = Inches(first_off)
            hanging = para.marker and multi and first_off < 0
            if para in dash:
                # mọi gạch đầu dòng cùng một hanging indent → thẳng hàng, sửa dễ
                left_in = max(0.0, dash_t - rl) / dpi
                first_off = (dash_m - dash_t) / dpi
                fmt.left_indent = Inches(left_in)
                fmt.first_line_indent = Inches(first_off)
                hanging = True
            if hanging:
                fmt.tab_stops.add_tab_stop(Inches(left_in))
            if para not in dash and not multi and not first_off and first.left - rl > 0.6 * hb:
                fmt.left_indent = Inches((first.left - rl) / dpi)
        _runs(
            par,
            [l.words for l in para.lines],
            size,
            rl,
            dpi,
            hb,
            tabs=not multi,
            hanging_tab=hanging,
        )
        prev_cy, prev_pitch_pt = last.cy, pitch_pt
    return prev_cy, prev_pitch_pt


def _set_cell_margins_zero(table) -> None:
    tbl_pr = table._tbl.tblPr
    mar = OxmlElement("w:tblCellMar")
    for edge in ("top", "left", "bottom", "right"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:w"), "0")
        el.set(qn("w:type"), "dxa")
        mar.append(el)
    tbl_pr.append(mar)


def add_columns(document, cols: list[list[Ln]], edges: list[float], dpi: int,
                hb: float) -> float:
    """Bảng không viền: mỗi cột là một ô, giữ nguyên chiều rộng cột theo tọa độ."""
    table = document.add_table(rows=1, cols=len(cols))
    table.autofit = False
    table.alignment = WD_TABLE_ALIGNMENT.LEFT
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    table._tbl.tblPr.append(layout)
    _set_cell_margins_zero(table)
    grid_cols = table._tbl.find(qn("w:tblGrid")).findall(qn("w:gridCol"))
    bottoms = []
    for i, lines in enumerate(cols):
        width = edges[i + 1] - edges[i]
        grid_cols[i].set(qn("w:w"), str(_twip(width, dpi)))
        cell = table.cell(0, i)
        cell.width = Inches(width / dpi)
        if not lines:
            continue
        paras = build_paragraphs(lines, edges[i], edges[i + 1], hb)
        sizes = snap_sizes([fit_size_pt(p, dpi) for p in paras], heading_flags(paras))
        write_paragraphs(_Box(cell, True), paras, edges[i], edges[i + 1], dpi, hb,
                         sizes, None, None)
        bottoms.append(max(l.bottom for l in lines))
    return max(bottoms) if bottoms else 0.0


# ------------------------------------------------- bảng suy luận từ căn chỉnh chữ
def find_text_tables(lines: list[Ln], hb: float) -> list[tuple[int, int]]:
    """Dãy ≥3 dòng "dạng bảng" (mỗi dòng có ≥2 khoảng trống lớn), cho phép một dòng
    xen giữa (ô nhiều dòng). Dùng khi đường kẻ quá mờ để dò bằng ảnh."""
    tabular = [len(_gaps(l, 1.2 * hb)) >= 2 for l in lines]
    runs: list[tuple[int, int]] = []
    i = 0
    while i < len(lines):
        if not tabular[i]:
            i += 1
            continue
        j = i
        while True:
            k = j + 1
            if k < len(lines) and tabular[k]:
                j = k
            elif k + 1 < len(lines) and not tabular[k] and tabular[k + 1]:
                j = k + 1
            elif k + 2 < len(lines) and not tabular[k] and not tabular[k + 1] and tabular[k + 2]:
                j = k + 2  # ô nhiều dòng: tối đa hai dòng chữ thường xen giữa
            else:
                break
        if sum(tabular[i : j + 1]) >= 3:
            runs.append((i, j + 1))
        i = j + 1
    return runs


def infer_table(lines: list[Ln], hb: float):
    """Từ các dòng của một bảng → (cạnh cột, ranh giới hàng, từ theo ô). None nếu không ra bảng."""
    import numpy as np

    def usable(w) -> bool:
        core = re.sub(r"\W", "", w.text)
        if not core:
            return False  # ký hiệu (|, -, …)
        if core.isdigit():
            return True  # số (STT, số tiền) giữ dù độ tin cậy thấp
        return w.conf >= 35 and (w.right - w.left) >= 0.25 * hb  # bỏ rác OCR và vệt đường kẻ

    lines = [Ln([w for w in l.words if usable(w)]) for l in lines if any(usable(w) for w in l.words)]
    words = [w for l in lines for w in l.words]
    left = min(w.left for w in words)
    right = max(w.right for w in words)
    # Cạnh cột = khoảng trống đủ rộng ở ≥88% số dòng (chịu được vài từ OCR rác).
    occ = np.zeros(int(right - left) + 2, dtype=int)
    for ln in lines:
        row = np.zeros_like(occ, dtype=bool)
        for w in ln.words:
            row[int(w.left - left) : int(w.right - left) + 1] = True
        occ += row
    limit = 0.2 * len(lines)
    free: list[float] = []
    start = None
    for x, count in enumerate(occ):
        empty = count <= limit
        if empty and start is None:
            start = x
        elif not empty and start is not None:
            if x - start >= 0.6 * hb and start > 0:
                free.append(left + (start + x) / 2)
            start = None
    # Cột chỉ có chữ ở tiêu đề (vd. "Ghi chú") trông như khoảng trống: lấy thêm khoảng
    # trống của dòng tiêu đề nếu nó không cắt ngang chữ của các dòng khác.
    header = lines[0]
    for a, b in zip(header.words, header.words[1:]):
        if b.left - a.right >= 1.2 * hb:
            x = (a.right + b.left) / 2
            if 0 <= int(x - left) < len(occ) and occ[int(x - left)] <= 0.3 * len(lines):
                free.append(x)
    free = sorted(free)
    merged_free: list[float] = []
    for x in free:
        if not merged_free or x - merged_free[-1] > 0.8 * hb:
            merged_free.append(x)
    free = merged_free
    pad = 0.5 * hb
    edges = [left - pad] + free + [right + pad]
    if len(edges) < 4:  # ít hơn 3 cột: không phải bảng
        return None
    # hàng: mỗi nhóm chữ ở cột đầu là một mốc hàng
    first_col = [w for w in words if (w.left + w.right) / 2 < edges[1]]
    numeric = [w for w in first_col if w.text.strip(".:)").isdigit() and len(w.text) <= 3]
    keyed = sorted(numeric, key=lambda w: (w.top + w.bottom) / 2)
    header_top = min((w.top + w.bottom) / 2 for w in first_col) if first_col else 0
    # Cột đầu là số thứ tự: mỗi số là một hàng (+ hàng tiêu đề phía trên); nếu không thì dùng mọi chữ.
    source = keyed if len(keyed) >= 3 else sorted(first_col, key=lambda w: (w.top + w.bottom) / 2)
    anchors: list[float] = [header_top] if len(keyed) >= 3 and (keyed[0].top + keyed[0].bottom) / 2 - header_top > 0.8 * hb else []
    for w in source:
        c = (w.top + w.bottom) / 2
        if not anchors or c - anchors[-1] > 0.8 * hb:
            anchors.append(c)
    if len(anchors) < 2:
        return None
    # Mỗi hàng bảng thường có đúng một dòng "dạng bảng" (nhiều ô cùng dòng): lấy các dòng
    # đó làm mốc hàng; vững hơn việc đọc số thứ tự khi OCR bỏ sót số.
    tab_rows: list[float] = []
    for ln in lines:
        if len(_gaps(ln, 1.2 * hb)) >= 2 and (not tab_rows or ln.cy - tab_rows[-1] > 0.8 * hb):
            tab_rows.append(ln.cy)
    if len(tab_rows) >= 3:
        anchors = tab_rows
    mids = [(a + b) / 2 for a, b in zip(anchors, anchors[1:])]
    top = min(w.top for w in words) - 0.3 * hb
    bottom = max(w.bottom for w in words) + 0.3 * hb
    bounds = [top] + mids + [bottom]
    cells: dict[tuple[int, int], list] = {}
    for w in words:
        cx, cy = (w.left + w.right) / 2, (w.top + w.bottom) / 2
        r = sum(cy >= m for m in mids)
        c = sum(cx >= e for e in edges[1:-1])
        cells.setdefault((r, c), []).append(w)
    return edges, bounds, cells


def refine_cells(image, edges, bounds, cells, slope: float, hb: float):
    """OCR lại từng ô bảng (psm 6) trên ảnh tăng tương phản; thay khi kết quả không kém."""
    try:
        import layout_ocr
        import numpy as np
    except Exception:
        return cells
    lang = getattr(layout_ocr, "OCR_LANG", None)
    if image is None or not lang:
        return cells
    enhanced = layout_ocr.enhance_for_ocr(np.array(image.convert("L")))
    out = dict(cells)
    n_rows, n_cols = len(bounds) - 1, len(edges) - 1
    for r in range(n_rows):
        for c in range(n_cols):
            old = cells.get((r, c), [])
            x0, x1 = int(edges[c]) + 4, int(edges[c + 1]) - 4
            dy = slope * (x0 + x1) / 2
            y0, y1 = int(bounds[r] + dy), int(bounds[r + 1] + dy)
            new = layout_ocr.ocr_crop(enhanced, (x0, y0, x1, y1), lang, psm=6)
            # bỏ rác (độ tin cậy thấp, ký hiệu lẻ) nhưng giữ chữ số
            new = [
                w for w in new
                if w.text.strip(".:)").isdigit() or (w.conf >= 35 and re.search(r"\w", w.text))
            ]
            if not old:
                # ô trống ở bản OCR cả trang: chỉ nhận khi kết quả rất chắc chắn (vd. số STT bị sót)
                if c == 0 and new and all(w.text.strip(".:)").isdigit() for w in new) and len(new) <= 2:
                    out[(r, c)] = new
                    for w in new:
                        w.top -= dy
                        w.bottom -= dy
                continue
            if not new:
                if statistics.mean(w.conf for w in old) < 25:
                    out[(r, c)] = []  # ô chỉ có chữ rác
                continue
            old_len = len(re.sub(r"\W", "", "".join(w.text for w in old)))
            new_len = len(re.sub(r"\W", "", "".join(w.text for w in new)))
            has_digit = any(ch.isdigit() for w in old for ch in w.text)
            if len(old) == 1 and len(new) == 1 and old[0].conf >= 50:
                continue  # một ký tự: không để lượt OCR sau đổi "1" thành "4"
            if new_len < 0.8 * old_len and (has_digit or statistics.mean(w.conf for w in old) >= 40):
                continue  # bản mới làm mất chữ (vd. "350 000" → "000")
            if len(new) <= len(old) and statistics.mean(w.conf for w in new) + 5 < statistics.mean(w.conf for w in old):
                continue
            cell_bold = sum(bool(w.bold) for w in old) > len(old) / 2
            for w in new:
                w.bold = cell_bold
                w.top -= dy
                w.bottom -= dy
            out[(r, c)] = new
    return out


def _header_fill(image, bounds, edges, words, slope: float, dpi: int):
    """Màu nền ô tiêu đề (hex) nếu ảnh có nền xám/màu, ngược lại None."""
    import numpy as np

    if image is None:
        return None
    arr = np.array(image.convert("RGB"))
    cx = (edges[0] + edges[-1]) / 2
    dy = slope * cx
    y0 = max(0, int(bounds[0] + dy)); y1 = min(arr.shape[0], int(bounds[1] + dy))
    x0 = max(0, int(edges[0])); x1 = min(arr.shape[1], int(edges[-1]))
    if y1 - y0 < 10 or x1 - x0 < 10:
        return None
    region = arr[y0:y1, x0:x1].astype(int)
    mask = np.ones(region.shape[:2], dtype=bool)
    for w in words:
        a, b = int(w.left - x0 - 6), int(w.right - x0 + 6)
        c, d = int(w.top + dy - y0 - 6), int(w.bottom + dy - y0 + 6)
        mask[max(0, c):max(0, d), max(0, a):max(0, b)] = False
    px = region[mask]
    gray = px.mean(axis=1)
    px = px[gray > np.percentile(gray, 30)]  # bỏ viền/vệt tối, lấy mặt nền
    if px.size == 0:
        return None
    r, g, b = (int(v) for v in np.median(px, axis=0))
    if (r + g + b) / 3 > 235:
        return None
    return f"{r:02X}{g:02X}{b:02X}"


def add_text_table(document, edges, bounds, cells, dpi: int, hb: float, base: float | None,
                   fill: str | None) -> None:
    n_rows, n_cols = len(bounds) - 1, len(edges) - 1
    table = document.add_table(rows=n_rows, cols=n_cols)
    table.autofit = False
    pr = table._tbl.tblPr
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    pr.append(layout)
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "single"); el.set(qn("w:sz"), "4")
        el.set(qn("w:space"), "0"); el.set(qn("w:color"), "8C8C8C")
        borders.append(el)
    pr.append(borders)
    mar = OxmlElement("w:tblCellMar")
    for edge, w in (("top", 15), ("left", 40), ("bottom", 15), ("right", 40)):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:w"), str(w)); el.set(qn("w:type"), "dxa")
        mar.append(el)
    pr.append(mar)
    grid = table._tbl.find(qn("w:tblGrid")).findall(qn("w:gridCol"))
    pad_px = 40 / 1440 * dpi
    all_paras: list[list[Para]] = []
    raw_sizes: list[float | None] = []
    for r in range(n_rows):
        for c in range(n_cols):
            lines = make_lines(cells.get((r, c), []), hb) if cells.get((r, c)) else []
            paras = build_paragraphs(lines, edges[c] + pad_px, edges[c + 1] - pad_px, hb) if lines else []
            all_paras.append(paras)
            raw_sizes.extend(fit_size_pt(p, dpi) for p in paras)
    flat_paras = [p for ps in all_paras for p in ps]
    flat_sizes = snap_sizes(raw_sizes, heading_flags(flat_paras), base)
    cursor = 0
    for r in range(n_rows):
        row = table.rows[r]
        tr_pr = row._tr.get_or_add_trPr()
        height = OxmlElement("w:trHeight")
        height.set(qn("w:val"), str(_twip(bounds[r + 1] - bounds[r], dpi)))
        height.set(qn("w:hRule"), "atLeast")
        tr_pr.append(height)
        for c in range(n_cols):
            width = edges[c + 1] - edges[c]
            if r == 0:
                grid[c].set(qn("w:w"), str(_twip(width, dpi)))
            cell = table.cell(r, c)
            cell.width = Inches(width / dpi)
            tc_pr = cell._tc.get_or_add_tcPr()
            valign = OxmlElement("w:vAlign"); valign.set(qn("w:val"), "center")
            tc_pr.append(valign)
            if r == 0 and fill:
                shd = OxmlElement("w:shd")
                shd.set(qn("w:val"), "clear"); shd.set(qn("w:color"), "auto"); shd.set(qn("w:fill"), fill)
                tc_pr.append(shd)
            paras = all_paras[r * n_cols + c]
            sizes = flat_sizes[cursor : cursor + len(paras)]
            cursor += len(paras)
            if paras:
                write_paragraphs(_Box(cell, True), paras, edges[c] + pad_px, edges[c + 1] - pad_px,
                                 dpi, hb, sizes, None, None, allow_justify=False)


# ------------------------------------------------------------------ trang
def _shrink_empty_paragraphs(document) -> None:
    """Đoạn rỗng chứa section break / ảnh neo / ô trống không được làm tràn trang."""
    paragraphs = list(document.paragraphs)
    for table in document.tables:
        for row in table.rows:
            for cell in row.cells:
                paragraphs.extend(cell.paragraphs)
    for p in paragraphs:
        if p.text.strip():
            continue
        fmt = p.paragraph_format
        fmt.space_before = Pt(0)
        fmt.space_after = Pt(0)
        fmt.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        fmt.line_spacing = Pt(1)
        ppr = p._p.get_or_add_pPr()
        rpr = ppr.find(qn("w:rPr"))
        if rpr is None:
            rpr = OxmlElement("w:rPr")
            ppr.append(rpr)
        sz = OxmlElement("w:sz")
        sz.set(qn("w:val"), "2")
        rpr.append(sz)


def _prepare_page(index, raw_words, dpi, page_images, detect_tables):
    image = page_images[index] if page_images and index < len(page_images) else None
    words = drop_stamp_words(_clean(raw_words), image)
    tables = detect_tables(image, words, dpi) if image is not None else []
    in_table = {id(w) for g in tables for cw in g.cells.values() for w in cw}
    text_words = [w for w in words if id(w) not in in_table]
    base_words = text_words or words
    hb = statistics.median(w.height for w in base_words) if base_words else 40.0
    if tables and image is not None:
        # OCR lại từng ô: OCR cả trang đọc nét kẻ thành "|"/"I" và cắt chữ ô hẹp.
        import layout_ocr
        layout_ocr.ocr_table_cells(image, tables, dpi, hb)
    slope = estimate_slope(text_words, hb) if text_words else 0.0
    lines = make_lines(shear_words(text_words, slope), hb) if text_words else []
    def stray(i: int, ln: Ln) -> bool:
        """Một từ ≤2 ký tự, tin cậy thấp, nằm xa lề các dòng kề cận → vệt rác (viền khung…)."""
        if len(ln.words) != 1 or i == 0:
            return False
        w = ln.words[0]
        core = re.sub(r"\W", "", w.text)
        if w.text in DASHES or core.isdigit() or len(core) > 2 or w.conf >= 60:
            return False
        return abs(ln.left - lines[i - 1].left) > 5 * hb

    lines = [ln for i, ln in enumerate(lines) if not stray(i, ln)]
    for ln in lines:
        ln.tabby = bool(_gaps(ln, 2.5 * hb))
    return dict(image=image, words=words, tables=tables, hb=hb, slope=slope, lines=lines)


def build_flow_pages(document, pages, dpi, page_sizes, page_images, setup_section,
                     detect_tables, add_table, add_overlays) -> list:
    global CURRENT_FAMILY
    prepared = [_prepare_page(i, w, dpi, page_images, detect_tables) for i, w in enumerate(pages)]
    CURRENT_FAMILY = choose_family(
        [p["image"] for p in prepared], [p["words"] for p in prepared], [p["hb"] for p in prepared]
    )
    all_tables: list = []
    for index, prep in enumerate(prepared):
        setup_section(document, index, page_sizes, "flow")
        section = document.sections[-1]
        image, words, tables = prep["image"], prep["words"], prep["tables"]
        hb, slope, lines = prep["hb"], prep["slope"], prep["lines"]
        page_tables = list(tables)
        if not lines and not tables:
            all_tables.append(page_tables)
            continue

        # bảng suy luận từ chữ (đường kẻ mờ) → loại các dòng đó khỏi luồng văn bản
        text_tables = []
        in_tt: set[int] = set()
        for i0, i1 in find_text_tables(lines, hb):
            inferred = infer_table(lines[i0:i1], hb)
            if inferred:
                text_tables.append((i0, i1, inferred))
                in_tt.update(range(i0, i1))

        # vùng 2 cột trên các đoạn dòng còn lại
        bands = []
        i = 0
        while i < len(lines):
            if i in in_tt:
                i += 1
                continue
            j = i
            while j < len(lines) and j not in in_tt:
                j += 1
            bands += [(a + i, b + i, gx) for a, b, gx in find_bands(lines[i:j], hb)]
            i = j

        width_px = float(page_sizes[index][0]) * dpi / 72 if page_sizes else (
            max((l.right for l in lines), default=2400) + 100
        )
        body = [l for l in lines if len(l.words) >= 4 and l.right and not l.tabby] or lines
        ml = min((l.left for l in lines), default=0.0)
        mr = max((l.right for l in lines), default=width_px)
        rights = sorted(l.right for l in body)
        rr = rights[int(0.95 * (len(rights) - 1))] if rights else mr
        ml = max(0.0, ml - 2)
        mr = max(mr, rr)

        # phần tử theo thứ tự đọc
        elements: list[tuple[float, str, object]] = []
        covered: set[int] = set(in_tt)
        for i0, i1, gx in bands:
            covered.update(range(i0, i1))
            elements.append((lines[i0].top, "cols", (lines[i0:i1], gx)))
        for i, ln in enumerate(lines):
            if i not in covered:
                elements.append((ln.top, "line", ln))
        for grid in tables:
            elements.append((grid.top, "table", grid))
        overlay_tables = list(tables)
        for i0, i1, (edges, bounds, cells) in text_tables:
            elements.append((bounds[0], "ttable", (edges, bounds, cells)))
            box = _GridBox(edges[0], edges[-1], bounds[0], bounds[-1])
            box.x_lines = list(edges)
            overlay_tables.append(box)
            page_tables.append(box)
        elements.sort(key=lambda e: e[0])

        min_margin = 0.3
        first_top = elements[0][0] if elements else 0.0
        section.left_margin = Inches(max(min_margin, ml / dpi))
        section.right_margin = Inches(max(min_margin, (width_px - mr) / dpi))
        section.top_margin = Inches(max(min_margin, first_top / dpi - 0.05))
        section.bottom_margin = Inches(0.3)
        rl_eff = max(min_margin * dpi, ml)
        mr_eff = min(width_px - min_margin * dpi, mr)

        # cỡ chữ thân trang (từ các dòng ngoài bảng) để bảng dùng chung
        flow_lines = [e[2] for e in elements if e[1] == "line"]
        page_base = None
        if flow_lines:
            raws = [fit_size_pt(p, dpi) for p in build_paragraphs(list(flow_lines), rl_eff, rr, hb)]
            ok = [round(v * 2) / 2 for v in raws if v]
            page_base = statistics.mode(ok) if ok else None

        box = _Box(document, False)
        prev_cy: float | None = None
        prev_pitch: float | None = None
        run: list[Ln] = []

        def flush() -> None:
            nonlocal prev_cy, prev_pitch, run
            if not run:
                return
            paras = build_paragraphs(run, rl_eff, rr, hb)
            sizes = snap_sizes([fit_size_pt(p, dpi) for p in paras], heading_flags(paras), page_base)
            prev_cy, prev_pitch = write_paragraphs(
                box, paras, rl_eff, rr, dpi, hb, sizes, prev_cy, prev_pitch
            )
            run = []

        for _, kind, payload in elements:
            if kind == "line":
                run.append(payload)
                continue
            flush()
            if kind == "table":
                add_table(document, payload, dpi, page_base or 12.0, "flow")
                prev_cy, prev_pitch = payload.bottom, None
            elif kind == "ttable":
                edges, bounds, cells = payload
                cells = refine_cells(image, edges, bounds, cells, slope, hb)
                fill = _header_fill(image, bounds, edges, [w for ws in cells.values() for w in ws], slope, dpi)
                add_text_table(document, edges, bounds, cells, dpi, hb, page_base, fill)
                prev_cy, prev_pitch = bounds[-1], None
            else:
                band_lines, gx = payload
                left_lines, right_lines = [], []
                for ln in band_lines:
                    lw = [w for w in ln.words if (w.left + w.right) / 2 < gx]
                    rw = [w for w in ln.words if (w.left + w.right) / 2 >= gx]
                    if lw:
                        left_lines.append(Ln(lw))
                    if rw:
                        right_lines.append(Ln(rw))
                bottom = add_columns(
                    document, [left_lines, right_lines], [rl_eff, gx, mr_eff], dpi, hb
                )
                prev_cy, prev_pitch = bottom, None
        flush()

        if image is not None:
            add_overlays(document, image, words, dpi, overlay_tables)
        all_tables.append(page_tables)
    _shrink_empty_paragraphs(document)
    return all_tables


class _GridBox:
    """Hộp giả TableGrid để add_page_overlays loại vùng bảng khỏi ảnh nổi."""

    def __init__(self, left: float, right: float, top: float, bottom: float) -> None:
        self.left, self.right, self.top, self.bottom = left, right, top, bottom
        self.x_lines, self.y_lines = [left, right], [top, bottom]
