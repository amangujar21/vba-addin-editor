"""Rounded shapes with smooth edges, made in memory as small images.

Tk draws only square boxes and jagged ovals. ttk can stretch an image over a
widget instead (corners kept, middle tiled), so each button, field, selected
row and scroll thumb needs one image of about 30 pixels. They are computed
here once, in about a millisecond each at most: no image files, no Pillow.

Images are named, not held as ``tk.PhotoImage`` objects: a PhotoImage deletes
its Tcl image when it is garbage collected, possibly on a worker thread. A
theme switch gives the same names new pixels, and every widget follows.
"""

from __future__ import annotations

import math
import struct
import tkinter as tk
import zlib
from functools import lru_cache

# The part between the corners that ttk repeats to fill a wider box, px. Large, because
# every repeat is a draw: with a 12 px tile, scrolling took twice as long.
MIDDLE_WIDE, MIDDLE_HIGH = 240, 40

Rgb = tuple[int, int, int]
Segment = tuple[float, float, float, float]


def rgb(color: str) -> Rgb:
    return int(color[1:3], 16), int(color[3:5], 16), int(color[5:7], 16)


def _mix(under: Rgb, over: Rgb, amount: float) -> Rgb:
    return (
        round(under[0] + (over[0] - under[0]) * amount),
        round(under[1] + (over[1] - under[1]) * amount),
        round(under[2] + (over[2] - under[2]) * amount),
    )


def _png(width: int, height: int, rows: list[bytes], *, alpha: bool = False) -> bytes:
    def chunk(kind: bytes, data: bytes) -> bytes:
        return struct.pack(">I", len(data)) + kind + data + struct.pack(">I", zlib.crc32(kind + data))

    header = struct.pack(">IIBBBBB", width, height, 8, 6 if alpha else 2, 0, 0, 0)
    body = zlib.compress(b"".join(b"\0" + row for row in rows), 1)
    return b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", header) + chunk(b"IDAT", body) + chunk(b"IEND", b"")


@lru_cache(maxsize=16)
def _corner(radius: int) -> tuple[tuple[tuple[float, float], ...], ...]:
    """(shape, inside the 1 px outline) coverage of each pixel of a top-left corner."""

    def cover(x: int, y: int, reach: float) -> float:
        distance = math.hypot(radius - x - 0.5, radius - y - 0.5)
        return min(max(reach - distance + 0.5, 0.0), 1.0)

    return tuple(
        tuple((cover(x, y, radius), min(cover(x, y, radius - 1), 1.0 if x and y else 0.0)) for x in range(radius))
        for y in range(radius)
    )


@lru_cache(maxsize=512)
def rounded_box(
    width: int, height: int, radius: int, fill: str, ground: str, border: str = "", inset: int = 0
) -> bytes:
    """A PNG of a rounded box of ``fill`` on ``ground``, outlined with ``border`` if given."""
    back, inner = rgb(ground), rgb(fill)
    line = rgb(border) if border else inner
    w, h = width - 2 * inset, height - 2 * inset
    radius = max(min(radius, w // 2, h // 2), 1)
    side = bytes(back) * inset
    rows = [bytes(back) * width] * inset
    corners: list[bytes] = []
    for y, coverage in enumerate(_corner(radius)):
        left = [_mix(_mix(back, line, shape), inner, inside) for shape, inside in coverage]
        middle = bytes(line if y == 0 else inner) * (w - 2 * radius)
        corners.append(
            side + b"".join(map(bytes, left)) + middle + b"".join(map(bytes, reversed(left))) + side
        )
    straight = side + bytes(line) + bytes(inner) * (w - 2) + bytes(line) + side
    rows += corners + [straight] * (h - 2 * radius) + corners[::-1]
    rows += [bytes(back) * width] * inset
    return _png(width, height, rows)


@lru_cache(maxsize=32)
def cap(radius: int, height: int, fill: str, ground: str, side: str) -> bytes:
    """The rounded left or right end of a row, ``radius`` wide."""
    back, inner = rgb(ground), rgb(fill)
    rows = []
    for coverage in _corner(radius):
        row = [bytes(_mix(back, inner, shape)) for shape, _inside in coverage]
        rows.append(b"".join(row if side == "left" else reversed(row)))
    straight = [bytes(inner) * radius] * (height - 2 * radius)
    return _png(radius, height, rows + straight + rows[::-1])


@lru_cache(maxsize=128)
def glyph(
    size: int, segments: tuple[Segment, ...], color: str, stroke: float,
    fill: str = "", border: str = "", radius: float = 0.0, gap: int = 0,
) -> bytes:
    """Strokes with round ends on a transparent ground, optionally over a small rounded box.

    ``segments`` are (x0, y0, x1, y1) in fractions of ``size``. ``gap`` leaves
    that many clear pixels to the right, for a list that sets its text there.
    """
    ink = rgb(color)
    lines = [tuple(v * size for v in s) for s in segments]
    rows = []
    half = size / 2
    for py in range(size):
        row = bytearray()
        for px in range(size):
            x, y = px + 0.5, py + 0.5
            tint, alpha = ink, 0.0
            if fill:
                corner = radius * size
                dx = max(abs(x - half) - (half - corner), 0.0)
                dy = max(abs(y - half) - (half - corner), 0.0)
                edge = max(abs(x - half), abs(y - half)) - half if not (dx and dy) else math.hypot(dx, dy) - corner
                alpha = min(max(0.5 - edge, 0.0), 1.0)
                within = min(max(-0.5 - edge, 0.0), 1.0)
                tint = _mix(rgb(border or fill), rgb(fill), within)
            nearest = min((_distance(x, y, *line) for line in lines), default=size * 2.0)
            over = min(max(stroke / 2 + 0.5 - nearest, 0.0), 1.0)
            if over:
                total = over + alpha * (1 - over)
                tint = _mix(tint, ink, over / total)
                alpha = total
            row += bytes((*tint, round(alpha * 255)))
        rows.append(bytes(row) + bytes(4 * gap))
    return _png(size + gap, size, rows, alpha=True)


def _distance(x: float, y: float, x0: float, y0: float, x1: float, y1: float) -> float:
    dx, dy = x1 - x0, y1 - y0
    length = dx * dx + dy * dy
    along = min(max(((x - x0) * dx + (y - y0) * dy) / length, 0.0), 1.0) if length else 0.0
    return math.hypot(x - x0 - along * dx, y - y0 - along * dy)


@lru_cache(maxsize=8)
def blank(size: int) -> bytes:
    return _png(size, size, [bytes(4 * size)] * size, alpha=True)


def put(widget: tk.Misc, name: str, data: bytes) -> str:
    """Make (or repaint) the Tcl image ``name``; returns the name."""
    try:
        widget.tk.call(name, "configure", "-data", data)
    except tk.TclError:  # the first time
        widget.tk.call("image", "create", "photo", name, "-data", data)
    return name


CHEVRON_DOWN: tuple[Segment, ...] = ((0.25, 0.39, 0.5, 0.64), (0.5, 0.64, 0.75, 0.39))
CHEVRON_RIGHT: tuple[Segment, ...] = ((0.39, 0.25, 0.64, 0.5), (0.64, 0.5, 0.39, 0.75))
TICK: tuple[Segment, ...] = ((0.27, 0.52, 0.43, 0.68), (0.43, 0.68, 0.74, 0.34))
