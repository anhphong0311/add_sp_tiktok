"""Updates from the publisher's public GitHub Releases repository."""
import hashlib
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time
from pathlib import Path
from urllib.request import Request, urlopen

VERSION = "1.2.1"
REPOSITORY = "anhphong0311/add_sp_tiktok"
ASSET = "TikTokLIVE.exe"
MAX_SIZE = 200 * 1024 * 1024


def version_tuple(value):
    if not re.fullmatch(r"[0-9]+\.[0-9]+\.[0-9]+", value):
        raise ValueError("Phiên bản phải có dạng x.y.z.")
    return tuple(map(int, value.split(".")))


def latest():
    if not re.fullmatch(r"[a-zA-Z0-9-]+/[a-zA-Z0-9_.-]+", REPOSITORY):
        raise ValueError("Chưa cấu hình kho GitHub.")
    request = Request(
        f"https://api.github.com/repos/{REPOSITORY}/releases/latest",
        headers={"Accept": "application/vnd.github+json", "User-Agent": "TikTokLIVE/" + VERSION},
    )
    with urlopen(request, timeout=8) as response:
        release = json.loads(response.read(2 * 1024 * 1024))
    tag = release["tag_name"]
    if not tag.startswith("v") or release.get("draft") or release.get("prerelease"):
        return None
    if version_tuple(tag[1:]) <= version_tuple(VERSION):
        return None
    asset = next((item for item in release["assets"] if item["name"] == ASSET), None)
    expected = f"https://github.com/{REPOSITORY}/releases/download/{tag}/{ASSET}"
    if not asset or asset["browser_download_url"].lower() != expected.lower():
        raise ValueError("Bản phát hành thiếu file TikTokLIVE.exe.")
    digest = asset.get("digest") or ""
    if not re.fullmatch(r"sha256:[a-f0-9]{64}", digest) or not 0 < asset["size"] <= MAX_SIZE:
        raise ValueError("Thiếu mã kiểm tra hoặc kích thước bản cập nhật không hợp lệ.")
    return tag, expected, asset["size"], digest[7:]


def download(update, directory):
    tag, url, size, digest = update
    checksum = hashlib.sha256()
    with tempfile.NamedTemporaryFile(dir=directory, suffix=".exe", delete=False) as temp:
        path = Path(temp.name)
        try:
            with urlopen(url, timeout=30) as response:
                while block := response.read(1024 * 1024):
                    if temp.tell() + len(block) > size:
                        raise ValueError("File tải về vượt quá kích thước công bố.")
                    temp.write(block)
                    checksum.update(block)
            if temp.tell() != size or checksum.hexdigest() != digest:
                raise ValueError("File tải về không khớp với bản phát hành GitHub.")
        except Exception:
            temp.close()
            path.unlink(missing_ok=True)
            raise
    return path


def schedule_install(downloaded):
    # Windows keeps the running executable locked until the bootloader exits.
    target = Path(sys.executable).resolve()
    helper = downloaded.with_suffix(".installer.exe")
    shutil.copyfile(target, helper)
    subprocess.Popen([str(helper), "--install-update", str(target), str(downloaded)],
                     close_fds=True, env={**os.environ, "PYINSTALLER_RESET_ENVIRONMENT": "1"})


def install(target, downloaded):
    target, downloaded = Path(target), Path(downloaded)
    if target.name.lower() != ASSET.lower() or target.parent != downloaded.parent:
        raise ValueError("Đường dẫn cập nhật không hợp lệ.")
    for _ in range(120):
        try:
            downloaded.replace(target)
            return
        except PermissionError:
            time.sleep(0.5)
    raise PermissionError("Không thể thay file. Hãy đóng ứng dụng và kiểm tra quyền ghi.")
