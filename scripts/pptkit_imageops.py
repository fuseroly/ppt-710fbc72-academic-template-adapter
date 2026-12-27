"""Pure-stdlib PNG crop/trim and embedded draft-media export.

No Pillow is required for non-interlaced 8/16-bit PNG page renders.  Pillow is
used only as an optional fallback for other raster formats or exotic PNGs.
"""
from __future__ import annotations

import binascii
import os
import re
import struct
import zlib
from typing import Any, Dict, List, Optional, Tuple

from pptkit_core import (
    Package,
    ensure_dir,
    image_info,
    sha256_bytes,
    sha256_file,
    utc_now,
    write_json,
)


class ImageDecodeError(ValueError):
    pass


def _chunk(kind: bytes, data: bytes) -> bytes:
    return struct.pack(">I", len(data)) + kind + data + struct.pack(">I", binascii.crc32(kind + data) & 0xFFFFFFFF)


def encode_png_rgb(width: int, height: int, rgb: bytes) -> bytes:
    """Encode tightly packed RGB8 pixels as a valid PNG."""
    if width <= 0 or height <= 0 or len(rgb) != width * height * 3:
        raise ValueError("Invalid RGB buffer dimensions")
    raw = bytearray()
    stride = width * 3
    for y in range(height):
        raw.append(0)  # None filter
        raw.extend(rgb[y * stride:(y + 1) * stride])
    return (b"\x89PNG\r\n\x1a\n" +
            _chunk(b"IHDR", struct.pack(">IIBBBBB", width, height, 8, 2, 0, 0, 0)) +
            _chunk(b"IDAT", zlib.compress(bytes(raw), 6)) + _chunk(b"IEND", b""))


def _paeth(a: int, b: int, c: int) -> int:
    p = a + b - c
    pa = abs(p - a)
    pb = abs(p - b)
    pc = abs(p - c)
    if pa <= pb and pa <= pc:
        return a
    if pb <= pc:
        return b
    return c


def decode_png_rgb(data: bytes) -> Tuple[int, int, bytes]:
    """Decode common non-interlaced PNGs to RGB8 using only the stdlib."""
    if not data.startswith(b"\x89PNG\r\n\x1a\n"):
        raise ImageDecodeError("Not a PNG")
    pos = 8
    width = height = bit_depth = color_type = interlace = None
    palette: Optional[bytes] = None
    trns: Optional[bytes] = None
    idat = bytearray()
    while pos + 12 <= len(data):
        n = struct.unpack(">I", data[pos:pos + 4])[0]
        kind = data[pos + 4:pos + 8]
        body = data[pos + 8:pos + 8 + n]
        if len(body) != n:
            raise ImageDecodeError("Truncated PNG chunk")
        if kind == b"IHDR":
            if n != 13:
                raise ImageDecodeError("Bad IHDR")
            width, height, bit_depth, color_type, compression, filter_method, interlace = struct.unpack(">IIBBBBB", body)
            if compression != 0 or filter_method != 0 or interlace != 0:
                raise ImageDecodeError("Unsupported PNG compression/filter/interlace mode")
        elif kind == b"PLTE":
            palette = body
        elif kind == b"tRNS":
            trns = body
        elif kind == b"IDAT":
            idat.extend(body)
        elif kind == b"IEND":
            break
        pos += 12 + n
    if not width or not height or bit_depth is None or color_type is None:
        raise ImageDecodeError("Incomplete PNG header")
    if color_type not in (0, 2, 3, 4, 6):
        raise ImageDecodeError("Unsupported PNG color type %s" % color_type)
    if bit_depth not in (8, 16):
        raise ImageDecodeError("Only 8/16-bit PNG is decoded by the stdlib path")
    if color_type == 3 and not palette:
        raise ImageDecodeError("Palette PNG without PLTE")
    channels = {0: 1, 2: 3, 3: 1, 4: 2, 6: 4}[color_type]
    sample_bytes = bit_depth // 8
    bpp = channels * sample_bytes
    row_bytes = width * bpp
    try:
        raw = zlib.decompress(bytes(idat))
    except Exception as exc:
        raise ImageDecodeError("PNG zlib error: %s" % exc)
    expected = height * (row_bytes + 1)
    if len(raw) < expected:
        raise ImageDecodeError("PNG pixel data truncated")
    prev = bytearray(row_bytes)
    rows: List[bytearray] = []
    offset = 0
    for _ in range(height):
        ftype = raw[offset]
        cur = bytearray(raw[offset + 1:offset + 1 + row_bytes])
        offset += row_bytes + 1
        if ftype == 0:
            pass
        elif ftype == 1:
            for i in range(bpp, row_bytes):
                cur[i] = (cur[i] + cur[i - bpp]) & 0xFF
        elif ftype == 2:
            for i in range(row_bytes):
                cur[i] = (cur[i] + prev[i]) & 0xFF
        elif ftype == 3:
            for i in range(row_bytes):
                a = cur[i - bpp] if i >= bpp else 0
                cur[i] = (cur[i] + ((a + prev[i]) >> 1)) & 0xFF
        elif ftype == 4:
            for i in range(row_bytes):
                a = cur[i - bpp] if i >= bpp else 0
                b = prev[i]
                c = prev[i - bpp] if i >= bpp else 0
                cur[i] = (cur[i] + _paeth(a, b, c)) & 0xFF
        else:
            raise ImageDecodeError("Unknown PNG row filter %s" % ftype)
        rows.append(cur)
        prev = cur
    rgb = bytearray(width * height * 3)
    out = 0
    # For 16-bit samples the high byte is sufficient for slide preview crops.
    step = sample_bytes
    if color_type == 2:
        for row in rows:
            for x in range(width):
                if step == 2:
                    i = x * 6
                    rgb[out:out + 3] = bytes((row[i], row[i + 2], row[i + 4]))
                else:
                    i = x * 3
                    rgb[out:out + 3] = row[i:i + 3]
                out += 3
    elif color_type == 6:
        for row in rows:
            for x in range(width):
                if step == 2:
                    i = x * 8
                    r, g, b, a = row[i], row[i + 2], row[i + 4], row[i + 6]
                else:
                    i = x * 4
                    r, g, b, a = row[i], row[i + 1], row[i + 2], row[i + 3]
                if a == 255:
                    rgb[out] = r; rgb[out + 1] = g; rgb[out + 2] = b
                else:
                    inv = 255 - a
                    rgb[out] = (r * a + 255 * inv + 127) // 255
                    rgb[out + 1] = (g * a + 255 * inv + 127) // 255
                    rgb[out + 2] = (b * a + 255 * inv + 127) // 255
                out += 3
    elif color_type == 0:
        for row in rows:
            for x in range(width):
                v = row[x * step]
                rgb[out] = v; rgb[out + 1] = v; rgb[out + 2] = v
                out += 3
    elif color_type == 4:
        for row in rows:
            for x in range(width):
                if step == 2:
                    i = x * 4
                    v, a = row[i], row[i + 2]
                else:
                    i = x * 2
                    v, a = row[i], row[i + 1]
                if a != 255:
                    v = (v * a + 255 * (255 - a) + 127) // 255
                rgb[out] = v; rgb[out + 1] = v; rgb[out + 2] = v
                out += 3
    elif color_type == 3:
        assert palette is not None
        ncolors = len(palette) // 3
        alpha = list(trns or b"")
        for row in rows:
            for x in range(width):
                idx = row[x * step]
                if idx >= ncolors:
                    raise ImageDecodeError("PNG palette index out of range")
                r, g, b = palette[idx * 3:idx * 3 + 3]
                a = alpha[idx] if idx < len(alpha) else 255
                if a != 255:
                    inv = 255 - a
                    r = (r * a + 255 * inv + 127) // 255
                    g = (g * a + 255 * inv + 127) // 255
                    b = (b * a + 255 * inv + 127) // 255
                rgb[out] = r; rgb[out + 1] = g; rgb[out + 2] = b
                out += 3
    return width, height, bytes(rgb)


def _load_rgb(path: str) -> Tuple[int, int, bytes, str]:
    with open(path, "rb") as fh:
        data = fh.read()
    if data.startswith(b"\x89PNG\r\n\x1a\n"):
        try:
            w, h, rgb = decode_png_rgb(data)
            return w, h, rgb, "stdlib-png"
        except Exception as exc:
            try:
                from PIL import Image
                im = Image.open(path).convert("RGB")
                return im.width, im.height, im.tobytes(), "Pillow-fallback"
            except Exception:
                raise ImageDecodeError(str(exc))
    try:
        from PIL import Image
    except Exception as exc:
        raise ImageDecodeError("Only PNG can be cropped without Pillow: %s" % exc)
    im = Image.open(path).convert("RGB")
    return im.width, im.height, im.tobytes(), "Pillow"


def crop_image(input_path: str, output_path: str, box: Optional[Tuple[float, float, float, float]] = None,
               normalized: bool = True, trim_white: Optional[int] = None, pad: int = 0) -> Dict[str, Any]:
    """Crop a raster image; write RGB PNG and return auditable geometry."""
    w, h, rgb, decoder = _load_rgb(input_path)
    if box is None:
        x0, y0, x1, y1 = 0.0, 0.0, float(w), float(h)
    elif normalized:
        x0, y0, x1, y1 = box[0] * w, box[1] * h, box[2] * w, box[3] * h
        x0 = max(0.0, min(float(w - 1), x0))
        y0 = max(0.0, min(float(h - 1), y0))
        x1 = max(x0 + 1.0, min(float(w), x1))
        y1 = max(y0 + 1.0, min(float(h), y1))
    else:
        x0, y0, x1, y1 = box
    ix0, iy0 = int(round(x0)), int(round(y0))
    ix1, iy1 = int(round(x1)), int(round(y1))
    ix0 = max(0, min(w - 1, ix0)); ix1 = max(ix0 + 1, min(w, ix1))
    iy0 = max(0, min(h - 1, iy0)); iy1 = max(iy0 + 1, min(h, iy1))
    def pixel(x: int, y: int) -> Tuple[int, int, int]:
        i = (y * w + x) * 3
        return rgb[i], rgb[i + 1], rgb[i + 2]
    tx0, ty0, tx1, ty1 = ix0, iy0, ix1, iy1
    trimmed = False
    if trim_white is not None:
        threshold = max(0, min(255, int(trim_white)))
        minx, miny, maxx, maxy = ix1, iy1, ix0 - 1, iy0 - 1
        for y in range(iy0, iy1):
            base = y * w * 3
            for x in range(ix0, ix1):
                i = base + x * 3
                if rgb[i] <= threshold or rgb[i + 1] <= threshold or rgb[i + 2] <= threshold:
                    if x < minx: minx = x
                    if x > maxx: maxx = x
                    if y < miny: miny = y
                    if y > maxy: maxy = y
        if maxx >= minx and maxy >= miny:
            tx0, ty0, tx1, ty1 = minx, miny, maxx + 1, maxy + 1
            trimmed = True
    if pad:
        tx0 = max(ix0, tx0 - pad); ty0 = max(iy0, ty0 - pad)
        tx1 = min(ix1, tx1 + pad); ty1 = min(iy1, ty1 + pad)
    out_w, out_h = tx1 - tx0, ty1 - ty0
    out = bytearray(out_w * out_h * 3)
    oi = 0
    for y in range(ty0, ty1):
        src = (y * w + tx0) * 3
        out[oi:oi + out_w * 3] = rgb[src:src + out_w * 3]
        oi += out_w * 3
    png = encode_png_rgb(out_w, out_h, bytes(out))
    ensure_dir(os.path.dirname(os.path.abspath(output_path)))
    with open(output_path, "wb") as fh:
        fh.write(png)
    return {
        "schema": "pptkit.image-crop.v1", "generated_at_utc": utc_now(),
        "input": os.path.basename(input_path), "input_sha256": sha256_file(input_path),
        "input_size_px": [w, h], "decoder": decoder,
        "requested_box_normalized": list(box) if box is not None and normalized else None,
        "requested_box_pixels": [round(x0, 3), round(y0, 3), round(x1, 3), round(y1, 3)],
        "crop_box_pixels": [tx0, ty0, tx1, ty1], "trim_white_threshold": trim_white, "trimmed": trimmed, "pad_px": int(pad),
        "output": os.path.basename(output_path), "output_size_px": [out_w, out_h],
        "output_sha256": sha256_bytes(png), "output_bytes": len(png),
    }


def extract_media(pptx_path: str, out_dir: str) -> Dict[str, Any]:
    """Export embedded raster media from a draft/template with slide provenance."""
    from pptkit_audit import audit_pptx
    pptx_path = os.path.abspath(pptx_path)
    out_dir = ensure_dir(out_dir)
    pkg = Package(pptx_path)
    audit = audit_pptx(pptx_path, include_fonts=False)
    usage: Dict[str, List[Dict[str, Any]]] = {}
    for slide in audit.get("slides") or []:
        for pic in slide.get("pictures") or []:
            part = pic.get("image_part")
            if part:
                usage.setdefault(part, []).append({
                    "slide": slide.get("number"), "layout": slide.get("layout_name"),
                    "shape_id": pic.get("id"), "shape_name": pic.get("name"),
                    "description": pic.get("description"), "crop": pic.get("crop"),
                })
    assets: List[Dict[str, Any]] = []
    n = 0
    for part in pkg.names():
        if not part.startswith("ppt/media/") or part.endswith("/"):
            continue
        data = pkg.get(part)
        info = image_info(data)
        orig_ext = os.path.splitext(part)[1].lower()
        ext = ("." + info["ext"]) if info else orig_ext
        n += 1
        stem = os.path.splitext(os.path.basename(part))[0]
        safe = re.sub(r"[^A-Za-z0-9._-]+", "_", stem) or ("media_%03d" % n)
        dest = os.path.join(out_dir, "draft_media_%03d_%s%s" % (n, safe, ext))
        with open(dest, "wb") as fh:
            fh.write(data)
        assets.append({
            "file": os.path.basename(dest), "path": dest, "source_part": part,
            "bytes": len(data), "sha256": sha256_bytes(data),
            "mime": info.get("mime") if info else "application/octet-stream",
            "width": info.get("width") if info else None, "height": info.get("height") if info else None,
            "raster_supported": bool(info), "used_by": usage.get(part, []),
        })
    result = {
        "schema": "pptkit.assets.v1", "generated_at_utc": utc_now(), "source_pptx": os.path.basename(pptx_path),
        "source_sha256": sha256_file(pptx_path), "out_dir": out_dir, "assets": assets,
        "notes": [
            "Bytes are exported unchanged from the input PPTX package; original draft styling is not applied.",
            "A figure reused in the new deck must still be checked against the actual paper/source and cited with figure_ref; draft images may be stale or wrong.",
            "Vector-only media (SVG/EMF/WMF) is saved for inspection but should be rendered/converted to PNG/JPEG before embedding."
        ],
    }
    write_json(os.path.join(out_dir, "assets_index.json"), result)
    return result
