# -*- mode: python ; coding: utf-8 -*-
"""Đóng gói app PDF sang Word (chỉ dùng Tesseract)."""
from pathlib import Path

from PyInstaller.utils.hooks import collect_data_files, collect_submodules

ROOT = Path(SPECPATH)
ICON = ROOT / "build" / "app.ico"
VERSION_INFO = ROOT / "build" / "version_info.txt"

datas = collect_data_files("pdf2docx")
hiddenimports = collect_submodules("pdf2docx")
hiddenimports += [
    "cv2",
    "docx",
    "numpy",
    "pymupdf",
    "pytesseract",
    "PIL.ImageFont",
]

a = Analysis(
    [str(ROOT / "pdf_to_word_gui.py")],
    pathex=[str(ROOT)],
    binaries=[],
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    # Không đóng gói Paddle/EasyOCR: bản phát hành cố định Tesseract.
    excludes=["paddleocr", "paddle", "easyocr", "torch", "torchvision", "matplotlib"],
    noarchive=False,
    optimize=0,
)

pyz = PYZ(a.pure, a.zipped_data, optimize=0)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name="PDF_to_Word",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon=str(ICON) if ICON.is_file() else None,
    version=str(VERSION_INFO) if VERSION_INFO.is_file() else None,
)

coll = COLLECT(
    exe,
    a.binaries,
    a.zipfiles,
    a.datas,
    strip=False,
    upx=False,
    upx_exclude=[],
    name="PDF_to_Word",
)
