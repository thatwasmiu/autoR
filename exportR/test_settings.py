"""Run: python test_settings.py"""
import os
import tempfile

tmp = tempfile.TemporaryDirectory()
os.environ["LOCALAPPDATA"] = tmp.name  # must be set before modules.settings is imported

from modules import settings

secret = "p'a\"s\\sệ 密码"
assert settings.get_secret("pw") == ""
settings.set_secret("pw", secret)
text = settings.SETTINGS_FILE.read_text(encoding="utf-8")
assert settings.get_secret("pw") == secret
assert "p'a" not in text and "\\u" not in text, "must not be readable in the file"

# Copied from another PC or damaged: ask again instead of failing
settings.set_setting("pw", settings.get_setting("pw")[:-8] + "AAAAAAAA")
assert settings.get_secret("pw") == ""
settings.set_setting("pw", "not base64!")
assert settings.get_secret("pw") == ""

settings.set_secret("pw", "")
assert "pw" not in settings.load_settings()
print("PASS")
