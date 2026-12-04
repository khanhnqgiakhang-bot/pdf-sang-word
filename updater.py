"""Kiểm tra và tải bản cập nhật từ GitHub Releases.

Chỉ dùng thư viện chuẩn (urllib) để bản đóng gói không phát sinh dependency.
Luồng: fetch_latest() đọc release mới nhất → is_newer() so sánh → download().
"""
from __future__ import annotations

import json
import re
import urllib.error
import urllib.request
from dataclasses import dataclass
from pathlib import Path

USER_AGENT = "PDF-Sang-Word-Updater"
API_URL = "https://api.github.com/repos/{owner}/{repo}/releases/latest"
CHUNK_SIZE = 256 * 1024


@dataclass(frozen=True)
class UpdateInfo:
    """Thông tin một bản phát hành có asset cài đặt."""

    version: str
    tag: str
    notes: str
    asset_name: str
    asset_url: str
    asset_size: int


def version_tuple(text: str) -> tuple[int, int, int, int]:
    """Đổi 'v1.2.3' thành (1, 2, 3, 0); thiếu số thì thêm 0."""
    numbers = [int(n) for n in re.findall(r"\d+", text)][:4]
    while len(numbers) < 4:
        numbers.append(0)
    return tuple(numbers)  # type: ignore[return-value]


def is_newer(remote: str, current: str) -> bool:
    """True nếu remote mới hơn current."""
    return version_tuple(remote) > version_tuple(current)


def _open(url: str, timeout: float):
    request = urllib.request.Request(
        url,
        headers={
            "User-Agent": USER_AGENT,
            "Accept": "application/vnd.github+json",
        },
    )
    return urllib.request.urlopen(request, timeout=timeout)


def fetch_latest(owner: str, repo: str, timeout: float = 10.0) -> UpdateInfo | None:
    """Trả về release mới nhất có file .exe, hoặc None nếu chưa có release."""
    url = API_URL.format(owner=owner, repo=repo)
    try:
        with _open(url, timeout) as response:
            data = json.load(response)
    except urllib.error.HTTPError as exc:
        if exc.code == 404:
            return None
        raise

    tag = str(data.get("tag_name") or "").strip()
    if not tag:
        return None

    assets = [a for a in (data.get("assets") or []) if str(a.get("name", "")).lower().endswith(".exe")]
    asset = next((a for a in assets if "setup" in str(a.get("name", "")).lower()), None)
    if asset is None and assets:
        asset = assets[0]
    if asset is None:
        return None

    asset_url = str(asset.get("browser_download_url") or "")
    if not asset_url:
        return None

    return UpdateInfo(
        version=tag.lstrip("vV"),
        tag=tag,
        notes=str(data.get("body") or ""),
        asset_name=str(asset.get("name")),
        asset_url=asset_url,
        asset_size=int(asset.get("size") or 0),
    )


def download(url: str, dest: Path, progress=None, timeout: float = 60.0) -> Path:
    """Tải asset về dest. progress(downloaded, total) được gọi sau mỗi chunk."""
    dest.parent.mkdir(parents=True, exist_ok=True)
    partial = dest.with_suffix(dest.suffix + ".part")
    with _open(url, timeout) as response, open(partial, "wb") as handle:
        total = int(response.headers.get("Content-Length") or 0)
        done = 0
        while True:
            chunk = response.read(CHUNK_SIZE)
            if not chunk:
                break
            handle.write(chunk)
            done += len(chunk)
            if progress is not None:
                progress(done, total)
    partial.replace(dest)
    return dest
