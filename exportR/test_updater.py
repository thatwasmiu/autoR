"""Run: python test_updater.py"""
import hashlib
import tempfile
from pathlib import Path

import updater

assert updater.parse_version("v2.10") > updater.parse_version("2.9")
assert updater.parse_version("v2.1") == updater.parse_version("2.1")

with tempfile.TemporaryDirectory() as tmp:
    tmp = Path(tmp)
    source, exe, new = tmp / "src", tmp / "app.exe", tmp / "app.exe.new"
    source.write_bytes(b"new")
    exe.write_bytes(b"old")
    update = {"url": source.as_uri(), "size": 3, "sha256": "0" * 64}

    try:
        updater.download(update, new)
        raise SystemExit("corrupt download was accepted")
    except RuntimeError:
        assert not new.exists()

    try:
        updater.swap(exe, new)  # new is missing
        raise SystemExit("swap without a new file succeeded")
    except OSError:
        assert exe.read_bytes() == b"old"

    update["sha256"] = hashlib.sha256(b"new").hexdigest()
    updater.download(update, new)
    updater.swap(exe, new)
    assert exe.read_bytes() == b"new"
    assert (tmp / "app.exe.old").read_bytes() == b"old"

print("PASS")
