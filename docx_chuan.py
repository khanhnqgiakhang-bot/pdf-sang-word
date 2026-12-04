"""Đổi DOCX neo frame sang DOCX thường: bỏ framePr/tblpPr, spacing chuẩn, ép 14pt.

Dùng:
  & 'C:\\Python315\\python.exe' 'docx_chuan.py' 'giay uy quyen.docx' 'giay uy quyen_chuan.docx'
"""
from __future__ import annotations

import sys
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn
from docx.shared import Inches, Pt

FONT_PT = 14.0
MARGIN_IN = 1.0
SPACE_AFTER_PT = 6.0
LINE_SPACING = 1.15


def _clean_paragraph(paragraph, font_pt: float) -> None:
    p_pr = paragraph._p.pPr
    if p_pr is not None:
        frame = p_pr.find(qn("w:framePr"))
        if frame is not None:
            p_pr.remove(frame)

    fmt = paragraph.paragraph_format
    fmt.space_before = Pt(0)
    fmt.space_after = Pt(SPACE_AFTER_PT)
    fmt.line_spacing = LINE_SPACING
    fmt.left_indent = Inches(0)
    fmt.right_indent = Inches(0)
    fmt.first_line_indent = Inches(0)
    fmt.tab_stops.clear_all()

    for run in paragraph.runs:
        # Tab chỉ có tác dụng căn tọa độ trong frame; bỏ frame thì đổi thành dấu cách.
        if "\t" in run.text:
            run.text = run.text.replace("\t", " ")
        run.font.size = Pt(font_pt)


def make_standard_docx(src_path, out_path, font_pt: float = FONT_PT) -> Path:
    src = Path(src_path)
    out = Path(out_path)
    document = Document(src)

    document.styles["Normal"].font.size = Pt(font_pt)
    for section in document.sections:
        section.top_margin = Inches(MARGIN_IN)
        section.bottom_margin = Inches(MARGIN_IN)
        section.left_margin = Inches(MARGIN_IN)
        section.right_margin = Inches(MARGIN_IN)

    for paragraph in document.paragraphs:
        _clean_paragraph(paragraph, font_pt)

    for table in document.tables:
        tbl_pr = table._tbl.tblPr
        if tbl_pr is not None:
            anchor = tbl_pr.find(qn("w:tblpPr"))
            if anchor is not None:
                tbl_pr.remove(anchor)
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    _clean_paragraph(paragraph, font_pt)

    document.save(out)
    return out


def main() -> None:
    if len(sys.argv) < 2:
        print("Dùng: python docx_chuan.py <file.docx> [file_chuan.docx]")
        return
    src = Path(sys.argv[1])
    out = Path(sys.argv[2]) if len(sys.argv) > 2 else src.with_name(src.stem + "_chuan.docx")
    result = make_standard_docx(src, out)
    print("DA_XUAT", result)


if __name__ == "__main__":
    main()
