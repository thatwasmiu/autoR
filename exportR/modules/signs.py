"""Ảnh chữ ký / con dấu người dùng chọn cho mode CTU.

Ảnh chỉ nằm trong %LOCALAPPDATA% của người dùng: repo và bản exe đều công khai, nên
không bao giờ được đóng gói con dấu thật vào đó.
"""
import base64
import hashlib
import io

from PIL import Image, ImageChops

from .settings import APP_DIR

SIGN_DIR = APP_DIR / "signs"
DEFAULT_WIDTH = 7  # cm
MAX_PIXELS = 1200

DEFAULT_SIGNS = [
    {"text": "HQ TELECOM SINGAPORE PTE. LTD", "image": "", "width": DEFAULT_WIDTH},
    {"text": "RQ TECHNOLOGY ELECTRONICS VIET NAM COMPANY LIMITED", "image": "", "width": DEFAULT_WIDTH},
]


def import_image(path):
    """Chép ảnh vào thư mục của app, bỏ nền trắng và viền thừa. Trả về đường dẫn bản chép."""
    try:
        with Image.open(path) as opened:
            picture = opened.convert("RGBA")
    except (OSError, ValueError, Image.DecompressionBombError) as e:
        raise ValueError("Không đọc được ảnh này, hãy chọn file PNG hoặc JPG.") from e
    picture.thumbnail((MAX_PIXELS, MAX_PIXELS))
    paper = Image.new("RGBA", picture.size, "white")
    ink = Image.alpha_composite(paper, picture).convert("RGB")

    # Càng gần trắng càng trong suốt, để không che chữ nằm dưới con dấu
    red, green, blue = ink.split()
    darkest = ImageChops.darker(ImageChops.darker(red, green), blue)
    alpha = darkest.point([0 if v > 235 else min(255, (255 - v) * 3) for v in range(256)])
    box = alpha.getbbox()
    if box is None:
        raise ValueError("Ảnh này trắng hoàn toàn.")
    ink.putalpha(alpha)

    buffer = io.BytesIO()
    ink.crop(box).save(buffer, "PNG")
    SIGN_DIR.mkdir(parents=True, exist_ok=True)
    stored = SIGN_DIR / f"{hashlib.sha256(buffer.getvalue()).hexdigest()[:16]}.png"
    stored.write_bytes(buffer.getvalue())
    return str(stored)


def preview(path, size):
    """Ảnh thu nhỏ dạng base64 cho tk.PhotoImage. None nếu ảnh không còn."""
    try:
        with Image.open(path) as opened:
            small = opened.convert("RGBA")
    except (OSError, ValueError):
        return None
    small.thumbnail(size)
    buffer = io.BytesIO()
    small.save(buffer, "PNG")
    return base64.b64encode(buffer.getvalue())
