"""Self-update from GitHub Releases.

The latest release must hold both files build.py makes: Poppico.exe and latest.json.
"""
import hashlib
import json
import os
import re
import subprocess
import sys
import urllib.error
import urllib.request
from pathlib import Path

from version import APP_NAME, VERSION

# Plain download links: api.github.com allows only 60 calls/hour per IP, shared by an office.
RELEASE_URL = "https://github.com/thatwasmiu/autoR/releases/latest/download"


def parse_version(text):
    match = re.fullmatch(r"v?(\d+(?:\.\d+)*)", text.strip())
    if not match:
        raise RuntimeError(f"Số phiên bản không hợp lệ: {text!r}")
    return tuple(int(part) for part in match.group(1).split("."))


def _open(url):
    return urllib.request.urlopen(
        urllib.request.Request(url, headers={"User-Agent": APP_NAME}), timeout=30
    )


def check_for_update():
    """Return {version, url, sha256, size} for a newer release, else None."""
    try:
        with _open(f"{RELEASE_URL}/latest.json") as response:
            latest = json.load(response)
    except urllib.error.HTTPError as e:
        if e.code == 404:
            raise RuntimeError("Chưa có bản phát hành nào trên GitHub") from e
        raise

    if parse_version(latest["version"]) <= parse_version(VERSION):
        return None
    return {**latest, "url": f"{RELEASE_URL}/{APP_NAME}.exe"}


def download(update, target, progress=None):
    digest = hashlib.sha256()
    done = 0
    try:
        with _open(update["url"]) as response, open(target, "wb") as out:
            while chunk := response.read(256 * 1024):
                out.write(chunk)
                digest.update(chunk)
                done += len(chunk)
                if progress:
                    progress(done * 100 // max(update["size"], 1))
        if digest.hexdigest() != update["sha256"].lower():
            raise RuntimeError("File tải về bị lỗi, hãy thử lại")
    except BaseException:
        Path(target).unlink(missing_ok=True)
        raise


def swap(exe, new):
    """Put new in place of exe, keeping exe as .old. Windows allows renaming a running exe."""
    backup = exe.with_name(exe.name + ".old")
    os.replace(exe, backup)
    try:
        os.replace(new, exe)
    except OSError:
        os.replace(backup, exe)
        raise


def install(update, progress=None):
    """Download and swap the running exe. The caller then calls restart() and exits."""
    if not getattr(sys, "frozen", False):
        raise RuntimeError("Chỉ cập nhật được khi chạy từ file exe")
    exe = Path(sys.executable)
    new = exe.with_name(exe.name + ".new")
    download(update, new, progress)
    swap(exe, new)


def restart():
    # Without this, a onefile exe reuses the old process's unpacked temp folder.
    env = {**os.environ, "PYINSTALLER_RESET_ENVIRONMENT": "1"}
    subprocess.Popen([sys.executable], env=env)
