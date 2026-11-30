"""Pillow image preparation, background/shape transforms, and format/magic-byte detection."""
from io import BytesIO
import math
import mimetypes

from .lazy import PILImage

EMBED_IMAGE_BORDER_RATIO = 0.05
EMBED_IMAGE_JPEG_QUALITY = 85
EMBED_BG_WHITE = "white"
EMBED_BG_TRANSPARENT = "transparent"
EXTRACT_IMAGE_BORDER_RATIO = 0.05
EXTRACT_BG_ORIGINAL = "original"
EXTRACT_BG_WHITE = "white"
EXTRACT_SHAPE_ORIGINAL = "original"
EXTRACT_SHAPE_SQUARE = "square"

_CONTENT_TYPE_EXT_MAP = {
    "image/jpeg": ".jpg",
    "image/jpg": ".jpg",
    "image/pjpeg": ".jpg",
    "image/png": ".png",
    "image/x-png": ".png",
    "image/webp": ".webp",
    "image/gif": ".gif",
    "image/bmp": ".bmp",
    "image/x-ms-bmp": ".bmp",
    "image/tiff": ".tif",
    "image/x-icon": ".ico",
    "image/vnd.microsoft.icon": ".ico",
    "image/avif": ".avif",
    "image/heic": ".heic",
    "image/heif": ".heif",
    "image/svg+xml": ".svg",
}

_FORMAT_HINT_EXT_MAP = {
    "jpeg": ".jpg",
    "jpg": ".jpg",
    "png": ".png",
    "webp": ".webp",
    "gif": ".gif",
    "bmp": ".bmp",
    "tif": ".tif",
    "tiff": ".tif",
    "ico": ".ico",
    "avif": ".avif",
    "heic": ".heic",
    "heif": ".heif",
}

_NON_IMAGE_CONTENT_TYPES = (
    "text/html",
    "application/xhtml",
    "application/json",
    "text/plain",
    "text/javascript",
    "application/javascript",
)


def _image_has_transparency(img):
    if img.mode in ('RGBA', 'LA'):
        return True
    return img.mode == 'P' and 'transparency' in img.info


def _prepare_embed_image_bytes(pil_img, max_dim=None, bg_mode=EMBED_BG_WHITE):
    """Prepare image bytes with a 5% border; preserve alpha only when source has it."""
    bg_mode = bg_mode if bg_mode in (EMBED_BG_WHITE, EMBED_BG_TRANSPARENT) else EMBED_BG_WHITE
    has_transparency = _image_has_transparency(pil_img)
    preserve_transparency = bg_mode == EMBED_BG_TRANSPARENT and has_transparency
    if max_dim and max_dim > 0:
        content_max_dim = max(1, int(max_dim / (1 + EMBED_IMAGE_BORDER_RATIO * 2)))
        pil_img.thumbnail((content_max_dim, content_max_dim), PILImage.LANCZOS)

    if preserve_transparency:
        content = pil_img.convert('RGBA')
    else:
        if has_transparency:
            rgba = pil_img.convert('RGBA')
            content = PILImage.new('RGB', rgba.size, 'white')
            content.paste(rgba, mask=rgba.getchannel('A'))
        else:
            content = pil_img.convert('RGB')

    border_w = max(1, math.ceil(content.width * EMBED_IMAGE_BORDER_RATIO))
    border_h = max(1, math.ceil(content.height * EMBED_IMAGE_BORDER_RATIO))
    if preserve_transparency:
        canvas = PILImage.new(
            'RGBA',
            (content.width + border_w * 2, content.height + border_h * 2),
            (255, 255, 255, 0)
        )
        canvas.alpha_composite(content, (border_w, border_h))
    else:
        canvas = PILImage.new(
            'RGB',
            (content.width + border_w * 2, content.height + border_h * 2),
            'white'
        )
        canvas.paste(content, (border_w, border_h))

    if max_dim and max_dim > 0 and max(canvas.size) > max_dim:
        canvas.thumbnail((max_dim, max_dim), PILImage.LANCZOS)

    buf = BytesIO()
    if preserve_transparency:
        canvas.save(buf, format='PNG', optimize=True)
    else:
        canvas.save(buf, format='JPEG', quality=EMBED_IMAGE_JPEG_QUALITY, optimize=True)
    buf.seek(0)
    return buf


def _prepare_extract_image_bytes(
    pil_img,
    bg_mode=EXTRACT_BG_ORIGINAL,
    shape=EXTRACT_SHAPE_ORIGINAL,
    add_border=None,
):
    """Prepare extracted images for optional white canvas, square shape, and border."""
    bg_mode = bg_mode if bg_mode in (EXTRACT_BG_ORIGINAL, EXTRACT_BG_WHITE) else EXTRACT_BG_ORIGINAL
    shape = shape if shape in (EXTRACT_SHAPE_ORIGINAL, EXTRACT_SHAPE_SQUARE) else EXTRACT_SHAPE_ORIGINAL
    if add_border is None:
        add_border = bg_mode == EXTRACT_BG_WHITE
    has_transparency = _image_has_transparency(pil_img)
    preserve_transparency = bg_mode == EXTRACT_BG_ORIGINAL and has_transparency

    if preserve_transparency:
        content = pil_img.convert('RGBA')
    else:
        if has_transparency:
            rgba = pil_img.convert('RGBA')
            content = PILImage.new('RGB', rgba.size, 'white')
            content.paste(rgba, mask=rgba.getchannel('A'))
        else:
            content = pil_img.convert('RGB')

    border_w = max(1, math.ceil(content.width * EXTRACT_IMAGE_BORDER_RATIO)) if add_border else 0
    border_h = max(1, math.ceil(content.height * EXTRACT_IMAGE_BORDER_RATIO)) if add_border else 0
    canvas_w = content.width + border_w * 2
    canvas_h = content.height + border_h * 2
    if shape == EXTRACT_SHAPE_SQUARE:
        side = max(canvas_w, canvas_h)
        canvas_w = side
        canvas_h = side

    if preserve_transparency:
        canvas = PILImage.new('RGBA', (canvas_w, canvas_h), (255, 255, 255, 0))
    else:
        canvas = PILImage.new('RGB', (canvas_w, canvas_h), 'white')

    x = (canvas_w - content.width) // 2
    y = (canvas_h - content.height) // 2
    if preserve_transparency and add_border:
        x0 = max(0, x - border_w)
        y0 = max(0, y - border_h)
        x1 = min(canvas_w, x + content.width + border_w)
        y1 = min(canvas_h, y + content.height + border_h)
        canvas.paste((255, 255, 255, 255), (x0, y0, x1, y))
        canvas.paste((255, 255, 255, 255), (x0, y + content.height, x1, y1))
        canvas.paste((255, 255, 255, 255), (x0, y, x, y + content.height))
        canvas.paste((255, 255, 255, 255), (x + content.width, y, x1, y + content.height))

    if preserve_transparency:
        canvas.alpha_composite(content, (x, y))
    else:
        canvas.paste(content, (x, y))

    buf = BytesIO()
    if preserve_transparency:
        canvas.save(buf, format='PNG', optimize=True)
        ext = ".png"
    else:
        canvas.save(buf, format='JPEG', quality=EMBED_IMAGE_JPEG_QUALITY, optimize=True)
        ext = ".jpg"
    buf.seek(0)
    return buf, ext


def _extract_options_require_processing(options):
    if not options:
        return False
    return (
        options.get('bg_mode') == EXTRACT_BG_WHITE
        or options.get('shape') == EXTRACT_SHAPE_SQUARE
        or bool(options.get('add_border'))
    )


def detect_magic_extension(data):
    """Detect image file extension from leading magic bytes, or None."""
    if not data or len(data) < 3:
        return None
    if data[:3] == b"\xff\xd8\xff":
        return ".jpg"
    if data[:8] == b"\x89PNG\r\n\x1a\n":
        return ".png"
    if len(data) >= 12 and data[:4] == b"RIFF" and data[8:12] == b"WEBP":
        return ".webp"
    if data[:6] in (b"GIF87a", b"GIF89a"):
        return ".gif"
    if data[:2] == b"BM":
        return ".bmp"
    if data[:4] in (b"II*\x00", b"MM\x00*"):
        return ".tif"
    if data[:4] == b"\x00\x00\x01\x00":
        return ".ico"
    if len(data) >= 12 and data[4:8] == b"ftyp":
        brand = data[8:12].lower()
        if brand in (b"avif", b"avis"):
            return ".avif"
        if brand in (b"heic", b"heix", b"hevc", b"mif1", b"msf1"):
            return ".heic"
    head = data[:256].lstrip().lower()
    if head.startswith(b"<svg") or (head.startswith(b"<?xml") and b"<svg" in head):
        return ".svg"
    return None


def is_likely_non_image_payload(data, content_type=None):
    """Return True when HTTP 200 payload is clearly an HTML/JSON/text error page."""
    if detect_magic_extension(data) is not None:
        return False
    mime = (content_type or "").split(";", 1)[0].strip().lower()
    if any(mime.startswith(prefix) for prefix in _NON_IMAGE_CONTENT_TYPES):
        return True
    head = (data or b"")[:256].lstrip().lower()
    if head.startswith((b"<!doctype html", b"<html", b"<head", b"<body")):
        return True
    if head.startswith(b"<?xml") and b"<svg" not in head:
        return True
    if head.startswith(b"{") and not mime.startswith("image/"):
        return True
    return False


def detect_image_extension(data=None, content_type=None, format_hint=None, default=".jpg"):
    """Determine the safest image file extension using magic bytes -> hint -> MIME."""
    magic = detect_magic_extension(data) if data else None
    if magic:
        return magic

    if format_hint:
        hint_ext = _FORMAT_HINT_EXT_MAP.get(str(format_hint).strip().lower())
        if hint_ext:
            return hint_ext

    if content_type:
        mime = str(content_type).split(";", 1)[0].strip().lower()
        if mime in _CONTENT_TYPE_EXT_MAP:
            return _CONTENT_TYPE_EXT_MAP[mime]
        if mime.startswith("image/"):
            guessed = mimetypes.guess_extension(mime)
            if guessed == ".jpe":
                return ".jpg"
            if guessed:
                return guessed

    return default
