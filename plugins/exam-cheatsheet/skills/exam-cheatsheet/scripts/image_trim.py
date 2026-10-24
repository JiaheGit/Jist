#!/usr/bin/env python3
"""
image_trim.py — Zero-dependency blank-margin trimming for screenshots (PNG; JPEG via macOS `sips`).

find_content_box() reads a PNG, takes the background colour from the corners (white, a solid UI colour,
or full transparency) and returns the box that holds everything else. crop_png() writes that box as a new
PNG. numpy is used for speed when it happens to be installed; otherwise everything is pure Python.
"""

import shutil
import struct
import subprocess
import tempfile
import zlib
from pathlib import Path

try:  # optional speed-up only, never required
    import numpy as _np
except ImportError:  # pragma: no cover
    _np = None

_SIG = b"\x89PNG\r\n\x1a\n"
_CHANNELS = {0: 1, 2: 3, 3: 1, 4: 2, 6: 4}


class TrimError(ValueError):
    pass


def _chunks(data: bytes):
    pos = 8
    while pos + 8 <= len(data):
        length, ctype = struct.unpack(">I4s", data[pos:pos + 8])
        yield ctype, data[pos + 8:pos + 8 + length]
        pos += 12 + length


def _unfilter(raw: bytes, height: int, stride: int, bpp: int) -> list:
    rows, prev = [], bytearray(stride)
    pos = 0
    for _ in range(height):
        ftype = raw[pos]
        line = bytearray(raw[pos + 1:pos + 1 + stride])
        pos += 1 + stride
        if ftype == 1:
            for i in range(bpp, stride):
                line[i] = (line[i] + line[i - bpp]) & 0xFF
        elif ftype == 2:
            if _np is not None:
                line = bytearray((_np.frombuffer(bytes(line), _np.uint8) + _np.frombuffer(bytes(prev), _np.uint8)).tobytes())
            else:
                for i in range(stride):
                    line[i] = (line[i] + prev[i]) & 0xFF
        elif ftype == 3:
            for i in range(stride):
                left = line[i - bpp] if i >= bpp else 0
                line[i] = (line[i] + ((left + prev[i]) >> 1)) & 0xFF
        elif ftype == 4:
            for i in range(stride):
                a = line[i - bpp] if i >= bpp else 0
                b = prev[i]
                c = prev[i - bpp] if i >= bpp else 0
                p = a + b - c
                pa, pb, pc = abs(p - a), abs(p - b), abs(p - c)
                line[i] = (line[i] + (a if pa <= pb and pa <= pc else (b if pb <= pc else c))) & 0xFF
        elif ftype != 0:
            raise TrimError(f"bad PNG filter {ftype}")
        rows.append(bytes(line))
        prev = line
    return rows


def read_png(path: Path) -> dict:
    """Decode a non-interlaced PNG into 8-bit-per-sample rows (low bit depths are unpacked)."""
    data = Path(path).read_bytes()
    if data[:8] != _SIG:
        raise TrimError("not a PNG")
    idat, extra = [], []
    ihdr = None
    for ctype, body in _chunks(data):
        if ctype == b"IHDR":
            ihdr = struct.unpack(">IIBBBBB", body)
        elif ctype == b"IDAT":
            idat.append(body)
        elif ctype in (b"PLTE", b"tRNS"):
            extra.append((ctype, body))
        elif ctype == b"IEND":
            break
    if ihdr is None:
        raise TrimError("missing IHDR")
    width, height, depth, ctype_, _, _, interlace = ihdr
    if interlace:
        raise TrimError("interlaced PNG not supported")
    if ctype_ not in _CHANNELS:
        raise TrimError(f"unknown PNG colour type {ctype_}")
    ch = _CHANNELS[ctype_]
    bits = depth * ch
    stride = (width * bits + 7) // 8
    bpp = max(1, bits // 8)
    rows = _unfilter(zlib.decompress(b"".join(idat)), height, stride, bpp)
    if depth < 8:
        # Unpack 1/2/4-bit samples (palette indices or grey) to one byte each
        per_byte, mask = 8 // depth, (1 << depth) - 1
        scale = 1 if ctype_ == 3 else 255 // mask
        unpacked = []
        for r in rows:
            vals = bytearray()
            for byte in r:
                for k in range(per_byte - 1, -1, -1):
                    vals.append(((byte >> (k * depth)) & mask) * scale)
            unpacked.append(bytes(vals[:width]))
        rows = unpacked
        depth = 8
        if ctype_ == 0:
            extra = []  # a grey tRNS value refers to the old bit depth
    return {"width": width, "height": height, "depth": depth, "color_type": ctype_,
            "pixel_bytes": ch * depth // 8, "rows": rows, "extra": extra}


def _background(img: dict) -> bytes:
    pb, rows, w, h = img["pixel_bytes"], img["rows"], img["width"], img["height"]
    corners = [rows[0][:pb], rows[0][(w - 1) * pb:w * pb], rows[h - 1][:pb], rows[h - 1][(w - 1) * pb:w * pb]]
    return max(set(corners), key=corners.count)


def _is_blank_pixel(px: bytes, bg: bytes, tol: int, alpha_index) -> bool:
    if alpha_index is not None and px[alpha_index] == 0:
        return True
    return all(abs(a - b) <= tol for a, b in zip(px, bg))


def find_content_box(img: dict, tolerance: int = 10) -> tuple:
    """(left, top, right, bottom) of non-background content, right/bottom exclusive. None if all blank."""
    w, h, pb, rows = img["width"], img["height"], img["pixel_bytes"], img["rows"]
    bg = _background(img)
    alpha_index = {4: 1, 6: 3}.get(img["color_type"]) if img["depth"] == 8 else None
    if img["color_type"] == 3:
        tolerance = 0  # palette indices are not colours
    bg_row = bg * w

    def row_blank(r):
        if r == bg_row:
            return True
        return all(_is_blank_pixel(r[i:i + pb], bg, tolerance, alpha_index) for i in range(0, w * pb, pb))

    top = 0
    while top < h and row_blank(rows[top]):
        top += 1
    if top == h:
        return None
    bottom = h
    while bottom > top and row_blank(rows[bottom - 1]):
        bottom -= 1
    left, right = w, 0
    for r in rows[top:bottom]:
        if r == bg_row:
            continue
        x = 0
        while x < left and _is_blank_pixel(r[x * pb:(x + 1) * pb], bg, tolerance, alpha_index):
            x += 1
        left = min(left, x)
        x = w
        while x > right and _is_blank_pixel(r[(x - 1) * pb:x * pb], bg, tolerance, alpha_index):
            x -= 1
        right = max(right, x)
    return left, top, right, bottom


def write_png(path: Path, img: dict, box: tuple):
    left, top, right, bottom = box
    pb = img["pixel_bytes"]
    raw = b"".join(b"\x00" + r[left * pb:right * pb] for r in img["rows"][top:bottom])

    def chunk(tag, body):
        return struct.pack(">I", len(body)) + tag + body + struct.pack(">I", zlib.crc32(tag + body) & 0xFFFFFFFF)
    out = _SIG + chunk(b"IHDR", struct.pack(">IIBBBBB", right - left, bottom - top, img["depth"], img["color_type"], 0, 0, 0))
    for ctype, body in img["extra"]:
        out += chunk(ctype, body)
    out += chunk(b"IDAT", zlib.compress(raw, 9)) + chunk(b"IEND", b"")
    Path(path).write_bytes(out)


def jpeg_to_png(src: Path, dst: Path) -> bool:
    """Convert with macOS `sips` (no Word, no window). Returns False where sips is unavailable."""
    if not shutil.which("sips"):
        return False
    proc = subprocess.run(["sips", "-s", "format", "png", str(src), "--out", str(dst)], capture_output=True)
    return proc.returncode == 0 and Path(dst).exists()


def plan_trim(path: Path, tolerance: int = 10, pad_px: int = None, min_saving: float = 0.05) -> dict:
    """Measure how much blank margin an image has. Returns a plan dict; nothing is written."""
    path = Path(path)
    src, tmp_dir = path, None
    head = path.read_bytes()[:8]
    if head[:2] == b"\xff\xd8":
        tmp_dir = Path(tempfile.mkdtemp(prefix="cheatsheet_trim_"))
        src = tmp_dir / (path.stem + ".png")
        if not jpeg_to_png(path, src):
            return {"image": str(path), "trim": False, "reason": "JPEG needs macOS `sips` to convert"}
    elif head != _SIG:
        return {"image": str(path), "trim": False, "reason": "only PNG / JPEG are trimmed"}
    try:
        img = read_png(src)
    except (TrimError, zlib.error, struct.error) as exc:
        return {"image": str(path), "trim": False, "reason": f"cannot read: {exc}"}
    box = find_content_box(img, tolerance)
    w, h = img["width"], img["height"]
    if box is None:
        return {"image": str(path), "trim": False, "reason": "one solid colour, nothing to trim"}
    pad = pad_px if pad_px is not None else max(3, int(round(0.02 * min(w, h))))
    left, top, right, bottom = box
    box = (max(0, left - pad), max(0, top - pad), min(w, right + pad), min(h, bottom + pad))
    new_w, new_h = box[2] - box[0], box[3] - box[1]
    saving = 1.0 - (new_w * new_h) / float(w * h)
    plan = {"image": str(path), "original_px": [w, h], "trimmed_px": [new_w, new_h], "box": list(box),
            "area_saved_pct": round(100 * saving, 1), "trim": saving >= min_saving,
            "_img": img, "_tmp": tmp_dir, "converted_from_jpeg": tmp_dir is not None}
    if not plan["trim"]:
        plan["reason"] = f"less than {int(min_saving * 100)}% blank margin"
    return plan
