#!/usr/bin/env python3
"""
image_text.py — Find and measure the text inside a picture, so the sheet can size the picture to stay readable.

Zero-dependency (numpy only speeds up the pixel mask when it happens to be installed). Steps:
1. Ink mask: pixels that differ clearly from the background colour (taken from the corners, as in image_trim).
2. Long straight lines (axes, grid lines, table borders, underlines, fraction bars) are removed, so the text
   between them can be separated from the drawing.
3. Recursive XY-cut: split the picture at blank rows, then each band at blank column gaps, until nothing
   splits. A band whose pieces are all small glyph-like blobs is a text line; its height is the ink height
   of that text (top of the tallest letter to the bottom of the lowest one).
4. Text heights are grouped, and text bands above / below the drawing (title, caption, notes) are reported
   as separable pieces.

Each row of the mask is a Python int holding one byte (0 or 1) per pixel, so whole rows can be ANDed, ORed
and shifted at C speed.
"""

import shutil
from pathlib import Path

import image_trim

INK_THRESHOLD = 64          # per-channel difference from the background that counts as ink (absorbs anti-aliasing)
# Measured line ink height / font size (calibrated on rendered Arial, Times, Georgia and Songti, 12-36 px):
# prose and formulas 0.92-1.02 em after this factor, CJK 0.97-1.0; a line of only digits or capitals reads
# 0.70-0.80, i.e. its size is under-estimated and the picture is made a little larger than needed (safe).
INK_HEIGHT_PER_EM = 0.95
MIN_TEXT_PX = 5             # smaller blobs are noise or dots, not readable text
MAX_NODES = 40000           # guard against pathological images
FILLED_PX = 8               # ink holding an 8 x 8 square is a filled area (bar, block), never a "line"


def load_image(path: Path):
    """Return (img, tmp_dir) for a PNG or JPEG (JPEG via macOS `sips`); img is image_trim's decoded dict."""
    path = Path(path)
    head = path.read_bytes()[:8]
    tmp_dir = None
    src = path
    if head[:2] == b"\xff\xd8":
        import tempfile
        tmp_dir = Path(tempfile.mkdtemp(prefix="cheatsheet_imgtext_"))
        src = tmp_dir / (path.stem + ".png")
        if not image_trim.jpeg_to_png(path, src):
            shutil.rmtree(tmp_dir, ignore_errors=True)
            raise image_trim.TrimError("JPEG needs macOS `sips` to convert")
    elif head != image_trim._SIG:
        raise image_trim.TrimError("only PNG / JPEG can be measured")
    return image_trim.read_png(src), tmp_dir


def ink_mask(img: dict, threshold: int = None) -> list:
    """One int per row; each pixel is a byte, 1 = ink. Fully transparent pixels are never ink."""
    threshold = INK_THRESHOLD if threshold is None else threshold
    w, h, pb, rows = img["width"], img["height"], img["pixel_bytes"], img["rows"]
    bg = image_trim._background(img)
    alpha_index = {4: 1, 6: 3}.get(img["color_type"]) if img["depth"] == 8 else None
    palette = img["color_type"] == 3
    if img["depth"] != 8:
        raise image_trim.TrimError("16-bit PNG not supported")
    out = []
    if image_trim._np is not None:
        np = image_trim._np
        arr = np.frombuffer(b"".join(rows), np.uint8).reshape(h, w, pb).astype(np.int16)
        if palette:
            ink = arr[:, :, 0] != bg[0]
        else:
            ink = (np.abs(arr - np.frombuffer(bg, np.uint8).astype(np.int16)) > threshold).any(axis=2)
        if alpha_index is not None:
            ink &= arr[:, :, alpha_index] > 0
        ink_u8 = ink.astype(np.uint8)
        for y in range(h):
            out.append(int.from_bytes(ink_u8[y].tobytes(), "big"))
        return out
    for r in rows:
        if r == bg * w:
            out.append(0)
            continue
        line = bytearray(w)
        for x in range(w):
            px = r[x * pb:(x + 1) * pb]
            if alpha_index is not None and px[alpha_index] == 0:
                continue
            if palette:
                line[x] = px[0] != bg[0]
            else:
                line[x] = any(abs(a - b) > threshold for a, b in zip(px, bg))
        out.append(int.from_bytes(bytes(line), "big"))
    return out


def _full(w: int) -> int:
    return int.from_bytes(b"\x01" * w, "big") if w > 0 else 0


def _window(values: list, length: int, combine, shift) -> list:
    """values[i] combined with its next (length-1) neighbours, by doubling (log2(length) passes)."""
    acc, span = list(values), 1
    while span * 2 <= length:
        acc = [combine(a, shift(acc, i, span)) for i, a in enumerate(acc)]
        span *= 2
    if span < length:
        rest = length - span
        acc = [combine(a, shift(acc, i, rest)) for i, a in enumerate(acc)]
    return acc


def _open_h(rows: list, length: int, full: int) -> list:
    """Pixels that belong to a horizontal ink run of at least `length` (opening with a 1 x length line)."""
    def one(r):
        if r == 0:
            return 0
        ero = _window([r], length, lambda a, b: a & b, lambda acc, i, k: (acc[i] << (8 * k)) & full)[0]
        if ero == 0:
            return 0
        return _window([ero], length, lambda a, b: a | b, lambda acc, i, k: acc[i] >> (8 * k))[0]
    return [one(r) for r in rows]


def _open_v(rows: list, length: int) -> list:
    """Pixels that belong to a vertical ink run of at least `length`."""
    if len(rows) < length:
        return [0] * len(rows)
    ero = _window(rows, length, lambda a, b: a & b, lambda acc, i, k: acc[i + k] if i + k < len(acc) else 0)
    if not any(ero):
        return [0] * len(rows)
    return _window(ero, length, lambda a, b: a | b, lambda acc, i, k: acc[i - k] if i - k >= 0 else 0)


def remove_long_lines(mask: list, w: int, h: int) -> tuple:
    """Remove thin horizontal and vertical straight lines longer than a text stroke (axes, grid lines, table
    borders, underlines, fraction bars; blurred scans make them up to ~7 px thick). Filled areas (bars,
    blocks: anything holding an 8 x 8 square of ink) are kept, since they are drawing, not lines.
    Returns (clean_mask, removed_pixel_count, has_horizontal_lines, has_vertical_lines)."""
    full = _full(w)
    len_h = max(25, int(round(0.06 * w)))
    len_v = max(25, int(round(0.06 * h)))
    h_lines = _open_h(mask, len_h, full) if w >= len_h else [0] * h
    v_lines = _open_v(mask, len_v)
    if not any(h_lines) and not any(v_lines):
        return list(mask), 0, False, False
    filled = _open_h(_open_v(mask, FILLED_PX), FILLED_PX, full)
    lines = [(a | b) & ~f & full for a, b, f in zip(h_lines, v_lines, filled)]
    has_h = any(a & ~f for a, f in zip(h_lines, filled))
    has_v = any(b & ~f for b, f in zip(v_lines, filled))
    removed = sum(bin(x & m).count("1") for x, m in zip(lines, mask))
    if not removed:
        return list(mask), 0, has_h, has_v
    return [m & ~ln & full for m, ln in zip(mask, lines)], removed, has_h, has_v


class _Cutter:
    def __init__(self, mask: list, w: int, h: int):
        self.mask, self.w, self.h = mask, w, h
        self.max_text_h = max_text_height(h)
        self.nodes = 0

    def seg(self, y: int, x0: int, x1: int) -> int:
        return (self.mask[y] >> (8 * (self.w - x1))) & ((1 << (8 * (x1 - x0))) - 1)

    def cut(self, x0, y0, x1, y1, depth=0):
        """Return a node dict or None (blank region)."""
        self.nodes += 1
        if self.nodes > MAX_NODES or x1 <= x0 or y1 <= y0:
            return None
        segs = [self.seg(y, x0, x1) for y in range(y0, y1)]
        filled = [i for i, s in enumerate(segs) if s]
        if not filled:
            return None
        # Bands of consecutive ink rows
        bands, start, prev = [], filled[0], filled[0]
        for i in filled[1:]:
            if i != prev + 1:
                bands.append((start, prev + 1))
                start = i
            prev = i
        bands.append((start, prev + 1))
        if len(bands) > 1:
            kids = [k for k in (self.cut(x0, y0 + a, x1, y0 + b, depth + 1) for a, b in bands) if k]
            return self._group(kids)

        by0, by1 = y0 + bands[0][0], y0 + bands[0][1]
        acc = 0
        row_ink = [bin(s).count("1") for s in segs[bands[0][0]:bands[0][1]]]
        ink = sum(row_ink)
        for s in segs[bands[0][0]:bands[0][1]]:
            acc |= s
        cols = acc.to_bytes(x1 - x0, "big")
        lx = next(i for i, c in enumerate(cols) if c)
        rx = len(cols) - next(i for i, c in enumerate(reversed(cols)) if c)
        bh = by1 - by0
        gap = max(2, min(8, int(round(0.3 * bh))))
        pieces, run_start, blank = [], lx, 0
        for i in range(lx, rx):
            if cols[i]:
                if blank >= gap:
                    pieces.append((run_start, i - blank))
                    run_start = i
                blank = 0
            else:
                blank += 1
        pieces.append((run_start, rx))
        box = [x0 + lx, by0, x0 + rx, by1]
        if len(pieces) == 1:
            return {"kind": "atom", "box": box, "ink": ink, "row_ink": row_ink}
        kids = [k for k in (self.cut(x0 + a, by0, x0 + b, by1, depth + 1) for a, b in pieces) if k]
        if kids and MIN_TEXT_PX <= bh <= self.max_text_h:
            # A text-height band is one line: its words (and the dots of i/j) are its atoms, so a word without
            # tall letters does not count as smaller text. _is_text still checks that it looks like glyphs.
            return {"kind": "line", "box": box, "ink": ink, "row_ink": row_ink,
                    "atoms": [a for k in kids for a in _atoms(k)], "kids": kids}
        return self._group(kids)

    @staticmethod
    def _group(kids):
        if not kids:
            return None
        if len(kids) == 1:
            return kids[0]
        box = [min(k["box"][0] for k in kids), min(k["box"][1] for k in kids),
               max(k["box"][2] for k in kids), max(k["box"][3] for k in kids)]
        return {"kind": "group", "box": box, "ink": sum(k["ink"] for k in kids), "children": kids}


def max_text_height(img_h: int) -> float:
    # A formula strip can be one line of text nearly as tall as the picture
    return min(160, max(24, 0.45 * img_h))


def line_height(node: dict) -> int:
    """Ink height of a text line from its row profile: first to last row holding at least 4% of the densest
    row's ink. Ascenders and descenders of a long line still reach 4%; a stray dot or the thin tips of a
    bracket above or below the letters do not, so they do not stretch the line."""
    rows = node.get("row_ink")
    if not rows:
        return node["box"][3] - node["box"][1]
    floor = 0.04 * max(rows)
    keep = [i for i, c in enumerate(rows) if c >= floor]
    return keep[-1] - keep[0] + 1


def _atoms(node: dict) -> list:
    if node["kind"] == "atom":
        return [node]
    if node["kind"] == "line":
        return node["atoms"]
    return [a for k in node["children"] for a in _atoms(k)]


def _is_text(node: dict, img_h: int) -> bool:
    x0, y0, x1, y1 = node["box"]
    h = line_height(node)
    if h < MIN_TEXT_PX or h > max_text_height(img_h):
        return False
    atoms = node.get("atoms") or [node]
    area = sum((a["box"][2] - a["box"][0]) * (a["box"][3] - a["box"][1]) for a in atoms)
    density = node["ink"] / float(max(1, area))
    if not 0.06 <= density <= 0.7:
        return False
    if len(atoms) == 1 and (x1 - x0) < 0.25 * h:
        return False  # a thin vertical stroke, not a glyph
    return True


def _mark(node: dict, img_h: int, lines: list, graphics: list) -> bool:
    """Collect text lines and graphic blobs; return True if the whole node is text."""
    if node["kind"] in ("atom", "line"):
        if _is_text(node, img_h):
            lines.append(node)
            return True
        if node["kind"] == "line":
            # Not one text line after all (e.g. a small chart with its labels): judge its pieces one by one
            return all([_mark(k, img_h, lines, graphics) for k in node["kids"]])
        graphics.append(node)
        return False
    flags = [_mark(k, img_h, lines, graphics) for k in node["children"]]
    return all(flags)


def group_sizes(heights: list) -> list:
    """Cluster line heights: a new group starts when a height is >18% above the group's smallest."""
    groups = []
    for hgt in sorted(heights):
        if groups and hgt <= groups[-1]["min"] * 1.18:
            groups[-1]["items"].append(hgt)
        else:
            groups.append({"min": hgt, "items": [hgt]})
    out = []
    for g in groups:
        items = g["items"]
        out.append({"height_px": items[len(items) // 2], "min_px": items[0], "max_px": items[-1], "count": len(items)})
    return out


def analyze(path: Path, text_px: float = None) -> dict:
    """Measure the text in a picture. text_px (the ink height in pixels of the smallest text the student must
    read, judged by looking) overrides the automatic choice."""
    img, tmp_dir = load_image(path)
    try:
        w, h = img["width"], img["height"]
        raw = ink_mask(img)
    finally:
        if tmp_dir:
            shutil.rmtree(tmp_dir, ignore_errors=True)
    total_ink = sum(bin(r).count("1") for r in raw)
    result = {"width_px": w, "height_px": h}
    if total_ink == 0:
        result.update({"text_lines": 0, "kind_guess": "blank", "basis_text_px": None})
        return result
    clean, removed, has_h, has_v = remove_long_lines(raw, w, h)
    cutter = _Cutter(clean, w, h)
    root = cutter.cut(0, 0, w, h)
    lines, graphics = [], []
    if root:
        _mark(root, h, lines, graphics)
    coverage = total_ink / float(w * h)
    text_ink = sum(n["ink"] for n in lines)
    graphic_ink = sum(n["ink"] for n in graphics)
    big_graphic = [g for g in graphics
                   if (g["box"][2] - g["box"][0]) * (g["box"][3] - g["box"][1]) > 0.05 * w * h]
    # Shares of the ink left after straight lines were removed: a bordered table is still "all text"
    text_share = text_ink / float(max(1, total_ink - removed))
    line_share = removed / float(total_ink)
    if coverage > 0.35 and text_share < 0.5:
        kind = "photo"  # most pixels differ from the corners: a photo or a filled picture, not a screenshot of text
    elif not lines:
        kind = "graphic"
    elif text_share >= 0.8 and not big_graphic:
        # Lines in both directions = grid (table / boxes); horizontal only = fraction bars, underlines
        kind = "table_or_boxed_text" if (has_h and has_v and line_share >= 0.05) else "text_only"
    else:
        kind = "graphic_with_text"

    heights = [line_height(n) for n in lines]
    sizes = group_sizes(heights)
    for s in sizes:
        s["examples"] = [n["box"] for n in lines if s["min_px"] <= line_height(n) <= s["max_px"]][:4]
    # Smallest text that matters: the smallest size group with >= 2 lines that holds >= 15% of the lines (or
    # >= 3 lines), so a lone slide number, footer or subscript does not decide the size. Otherwise the most
    # common size. The agent checks this by looking at the picture and overrides it with text_px.
    basis, basis_source = None, "auto"
    for s in sizes:
        if s["count"] >= 2 and (s["count"] >= 3 or s["count"] >= 0.15 * len(heights)):
            basis = s["height_px"]
            break
    low_confidence = []
    if basis is None and sizes:
        basis = sizes[len(sizes) // 2]["height_px"]
        low_confidence.append("no text size repeats; took the middle size")
    if lines and len(lines) < 4 and kind != "text_only":
        low_confidence.append("few text lines found in a drawing")
    if kind == "table_or_boxed_text":
        low_confidence.append("text inside boxes or a grid is often merged with the borders")
    if len(sizes) >= 4:
        low_confidence.append("many different text sizes")
    if kind == "photo" and len(lines) < 3:
        basis = None  # specks in a photo, not text (a coloured table with real text keeps its lines)
    if text_px:
        basis, basis_source = float(text_px), "agent_override"
    ignored_small = [s for s in sizes if basis and s["max_px"] < basis]

    result.update({
        "text_lines": len(lines),
        "kind_guess": kind,
        "text_ink_share": round(text_share, 2),
        "ink_coverage": round(coverage, 2),
        "straight_line_share": round(line_share, 2),
        "text_sizes": sizes,
        "basis_text_px": basis,
        "basis_source": basis_source,
        "confidence": "high" if not low_confidence or basis_source == "agent_override" else "low",
        "low_confidence_reasons": [] if basis_source == "agent_override" else low_confidence,
        "smaller_text_ignored": [{"height_px": s["height_px"], "count": s["count"], "examples": s["examples"]}
                                 for s in ignored_small],
        "separable_text": separable_bands(root, h, w) if root and kind == "graphic_with_text" else [],
    })
    return result


def _is_prose(line: dict) -> bool:
    """Words of running text sit close together; axis tick labels are short pieces far apart."""
    h = line_height(line)
    xs = sorted((a["box"][0], a["box"][2]) for a in line.get("atoms") or [line])
    return all(xs[i + 1][0] - xs[i][1] <= 3 * h for i in range(len(xs) - 1))


def separable_bands(root: dict, img_h: int, img_w: int) -> list:
    """Text-only bands above or below the drawing (title, caption, notes, source), with crop boxes that split
    the picture at the middle of the blank gap. Empty when the picture is all text or all drawing."""
    if root["kind"] != "group":
        return []
    bands = []
    for k in root["children"]:
        lines, graphics = [], []
        # Only running text separates: tick labels (short pieces far apart) belong to the chart's axis
        bands.append((k, _mark(k, img_h, lines, graphics) and all(_is_prose(ln) for ln in lines)))
    if all(t for _, t in bands) or not any(t for _, t in bands):
        return []
    # Children of the top-level cut are stacked vertically only if they do not overlap in y
    ys = sorted((k["box"][1], k["box"][3]) for k, _ in bands)
    if any(ys[i][1] > ys[i + 1][0] for i in range(len(ys) - 1)):
        return []
    bands.sort(key=lambda b: b[0]["box"][1])
    out = []
    first_graphic = next(i for i, (_, t) in enumerate(bands) if not t)
    last_graphic = max(i for i, (_, t) in enumerate(bands) if not t)

    def apart(text_band, gap):
        # A title or caption is set off by at least ~one line of space; a label hugging the drawing is not
        ls, gs = [], []
        _mark(text_band, img_h, ls, gs)
        return ls and gap >= 0.8 * min(line_height(n) for n in ls)

    if first_graphic > 0 and not apart(bands[first_graphic - 1][0],
                                       bands[first_graphic][0]["box"][1] - bands[first_graphic - 1][0]["box"][3]):
        first_graphic = 0
    if last_graphic < len(bands) - 1 and not apart(bands[last_graphic + 1][0],
                                                   bands[last_graphic + 1][0]["box"][1] - bands[last_graphic][0]["box"][3]):
        last_graphic = len(bands) - 1
    if first_graphic > 0:
        cut_y = (bands[first_graphic - 1][0]["box"][3] + bands[first_graphic][0]["box"][1]) // 2
        out.append({"where": "top", "box": [0, 0, img_w, cut_y], "text_lines": first_graphic})
    if last_graphic < len(bands) - 1:
        cut_y = (bands[last_graphic][0]["box"][3] + bands[last_graphic + 1][0]["box"][1]) // 2
        out.append({"where": "bottom", "box": [0, cut_y, img_w, img_h], "text_lines": len(bands) - 1 - last_graphic})
    if out:
        top = out[0]["box"][3] if out[0]["where"] == "top" else 0
        bottom = out[-1]["box"][1] if out[-1]["where"] == "bottom" else img_h
        out.append({"where": "graphic", "box": [0, top, img_w, bottom]})
    return out


def printed_text_pt(width_pt: float, width_px: int, basis_px: float) -> float:
    """Printed font size of text whose ink height is basis_px when the picture prints width_pt wide."""
    return (basis_px / INK_HEIGHT_PER_EM) * width_pt / float(width_px)


def readable_width_pt(floor_pt: float, width_px: int, basis_px: float) -> float:
    """Narrowest printed width at which that text reaches floor_pt."""
    return floor_pt * width_px * INK_HEIGHT_PER_EM / float(basis_px)


def crop_to_png(src: Path, box: tuple, dst: Path):
    """Write the box (left, top, right, bottom) of a PNG/JPEG as a new PNG."""
    img, tmp_dir = load_image(src)
    try:
        image_trim.write_png(dst, img, tuple(box))
    finally:
        if tmp_dir:
            shutil.rmtree(tmp_dir, ignore_errors=True)
