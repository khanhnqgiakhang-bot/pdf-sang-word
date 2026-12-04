"""Build bộ cài đặt PDF sang Word (PyInstaller + Inno Setup).

Chạy: & 'C:\\Python315\\python.exe' 'C:\\Users\\GKC\\Desktop\\Conver PDF to Word\\build_setup.py'
Kết quả: Installer\\PDF_sang_Word_setup.exe
"""
from __future__ import annotations

import os
import re
import shutil
import subprocess
import sys
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont

ROOT = Path(__file__).resolve().parent
BASE = Path(os.environ.get("LOCALAPPDATA", ROOT)) / "Temp" / "opencode" / "pdf2word_build"
STAGE = BASE / "stage"
WORK = BASE / "work"
DIST = STAGE / "dist"
OUTPUT = ROOT / "Installer"
ICON = ROOT / "build" / "app.ico"

TESSERACT_CANDIDATES = (
    Path(r"C:\Program Files\Tesseract-OCR"),
    Path(r"C:\Program Files (x86)\Tesseract-OCR"),
)
LANG_FILES = ("eng.traineddata", "vie.traineddata", "osd.traineddata")


def read_app_version() -> str:
    """Đọc phiên bản từ version.py (nguồn duy nhất)."""
    text = (ROOT / "version.py").read_text(encoding="utf-8")
    match = re.search(r'APP_VERSION\s*=\s*["\']([^"\']+)["\']', text)
    if match is None:
        raise SystemExit("Không đọc được APP_VERSION trong version.py")
    return match.group(1)


def version_parts(version: str) -> tuple[int, int, int, int]:
    numbers = [int(n) for n in re.findall(r"\d+", version)][:4]
    while len(numbers) < 4:
        numbers.append(0)
    return tuple(numbers)  # type: ignore[return-value]


def sync_versions(version: str) -> None:
    """Đồng bộ version.py sang build/version_info.txt và setup.iss."""
    parts = version_parts(version)
    comma = ", ".join(str(n) for n in parts)
    dotted = ".".join(str(n) for n in parts)

    info_path = ROOT / "build" / "version_info.txt"
    text = info_path.read_text(encoding="utf-8")
    text = re.sub(r"filevers=\(\d+(?:, \d+){3}\)", f"filevers=({comma})", text)
    text = re.sub(r"prodvers=\(\d+(?:, \d+){3}\)", f"prodvers=({comma})", text)
    text = re.sub(r"(StringStruct\('FileVersion', ')[^']*(')", rf"\g<1>{dotted}\g<2>", text)
    text = re.sub(r"(StringStruct\('ProductVersion', ')[^']*(')", rf"\g<1>{dotted}\g<2>", text)
    info_path.write_text(text, encoding="utf-8")

    iss_path = ROOT / "setup.iss"
    text = iss_path.read_text(encoding="utf-8")
    text = re.sub(r'#define AppVersion "[^"]*"', f'#define AppVersion "{version}"', text)
    text = re.sub(
        r"^VersionInfoProductVersion=.*$",
        f"VersionInfoProductVersion={dotted}",
        text,
        flags=re.M,
    )
    text = re.sub(
        r"^VersionInfoVersion=.*$", f"VersionInfoVersion={dotted}", text, flags=re.M
    )
    iss_path.write_text(text, encoding="utf-8")


def make_icon() -> None:
    ICON.parent.mkdir(parents=True, exist_ok=True)
    image = Image.new("RGBA", (256, 256), (0, 0, 0, 0))
    draw = ImageDraw.Draw(image)
    draw.rounded_rectangle((16, 16, 240, 240), radius=32, fill=(27, 94, 32, 255))
    font_path = Path(r"C:\Windows\Fonts\segoeuib.ttf")
    font = ImageFont.truetype(str(font_path), 92) if font_path.is_file() else ImageFont.load_default()
    draw.text((128, 128), "W", font=font, fill=(255, 255, 255, 255), anchor="mm")
    image.save(ICON, format="ICO", sizes=[(256, 256), (128, 128), (64, 64), (48, 48), (32, 32), (16, 16)])


def stage_tesseract() -> None:
    source = next((p for p in TESSERACT_CANDIDATES if (p / "tesseract.exe").is_file()), None)
    if source is None:
        raise SystemExit("Không tìm thấy Tesseract-OCR để đóng gói.")

    # Đặt cạnh file exe để find_tesseract() ưu tiên bản đi kèm installer.
    target = DIST / "PDF_to_Word" / "Tesseract-OCR"
    (target / "tessdata").mkdir(parents=True, exist_ok=True)
    shutil.copy2(source / "tesseract.exe", target / "tesseract.exe")
    for dll in source.glob("*.dll"):
        shutil.copy2(dll, target / dll.name)
    for name in LANG_FILES:
        traineddata = source / "tessdata" / name
        if not traineddata.is_file():
            raise SystemExit(f"Thiếu {traineddata}")
        shutil.copy2(traineddata, target / "tessdata" / name)
    print(f"Đã chuẩn bị Tesseract: {target}")


def build_exe() -> None:
    command = [
        sys.executable,
        "-m",
        "PyInstaller",
        str(ROOT / "pdf_to_word.spec"),
        "--noconfirm",
        "--clean",
        "--distpath",
        str(DIST),
        "--workpath",
        str(WORK),
    ]
    subprocess.run(command, cwd=ROOT, check=True)


def build_installer() -> Path:
    iscc = Path(os.environ.get("LOCALAPPDATA", "")) / "Programs" / "Inno Setup 6" / "ISCC.exe"
    if not iscc.is_file():
        raise SystemExit(f"Không tìm thấy Inno Setup: {iscc}")

    # Inno Setup 6 cần BOM để đọc đúng tiếng Việt trong file .iss.
    script = STAGE / "setup.iss"
    script.write_text((ROOT / "setup.iss").read_text(encoding="utf-8-sig"), encoding="utf-8-sig")
    OUTPUT.mkdir(parents=True, exist_ok=True)
    command = [
        str(iscc),
        f"/DStageDir={STAGE}",
        f"/DOutputDir={OUTPUT}",
        str(script),
    ]
    subprocess.run(command, cwd=ROOT, check=True)
    result = OUTPUT / "PDF_sang_Word_setup.exe"
    if not result.is_file():
        raise SystemExit("Inno Setup không tạo ra file cài đặt.")
    return result


def main() -> None:
    version = read_app_version()
    sync_versions(version)
    print(f"Phiên bản: {version}")

    if STAGE.exists():
        shutil.rmtree(STAGE)
    STAGE.mkdir(parents=True)
    make_icon()
    shutil.copy2(ICON, STAGE / "app.ico")
    build_exe()
    stage_tesseract()
    result = build_installer()
    size_mb = result.stat().st_size / 1024 / 1024
    print(f"XONG: {result} ({size_mb:.1f} MB)")


if __name__ == "__main__":
    main()
