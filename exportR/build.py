import hashlib
import json
import subprocess
from pathlib import Path

from version import APP_NAME, VERSION

cmd = [
    "pyinstaller",
    "--clean",
    "--onefile",
    "--noconsole",
    "--name", APP_NAME,
    "--add-data", "resources/daily_template.xlsx;resources",
    "--add-data", "resources/logo.ico;resources",
    "--add-data", "resources/template_weekly.xlsx;resources",
    "--add-data", "resources/hs_code.json;resources",
    "--icon=resources/logo.ico",
    "main.py"
]

subprocess.run(cmd, check=True)

# Upload both files to the GitHub release; the update button reads latest.json.
exe = Path("dist") / f"{APP_NAME}.exe"
data = exe.read_bytes()
(exe.parent / "latest.json").write_text(json.dumps({
    "version": VERSION,
    "sha256": hashlib.sha256(data).hexdigest(),
    "size": len(data),
}))
