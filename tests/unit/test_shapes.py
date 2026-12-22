"""The PNGs behind rounded buttons, fields and icons, decoded back to pixels."""

from __future__ import annotations

import io

import pytest
from PIL import Image

from vba_addin_editor.ui import shapes

FILL, GROUND, LINE = (32, 64, 96), (240, 240, 240), (200, 0, 0)


def _hex(color) -> str:
    return "#" + bytes(color).hex()


def _open(data: bytes) -> Image.Image:
    return Image.open(io.BytesIO(data)).convert("RGBA")


def test_rounded_box_has_round_corners_and_a_full_outline():
    image = _open(shapes.rounded_box(40, 24, 6, _hex(FILL), _hex(GROUND), _hex(LINE)))
    assert image.size == (40, 24)
    for corner in ((0, 0), (39, 0), (0, 23), (39, 23)):
        assert image.getpixel(corner)[:3] == GROUND
    for edge in ((20, 0), (20, 23), (0, 12), (39, 12)):
        assert image.getpixel(edge)[:3] == LINE
    assert image.getpixel((20, 12))[:3] == FILL


def test_glyph_is_clear_outside_its_strokes_and_in_the_gap():
    image = _open(shapes.glyph(16, ((0.0, 0.5, 1.0, 0.5),), _hex(LINE), 3, gap=5))
    assert image.size == (21, 16)
    assert image.getpixel((8, 8)) == (*LINE, 255)
    assert image.getpixel((8, 1))[3] == 0 and image.getpixel((18, 8))[3] == 0


@pytest.mark.parametrize("side", ["left", "right"])
def test_row_caps_mirror_each_other(side):
    image = _open(shapes.cap(6, 30, _hex(FILL), _hex(GROUND), side))
    outer, inner = (0, 5) if side == "left" else (5, 0)
    assert image.size == (6, 30)
    assert image.getpixel((outer, 0))[:3] == image.getpixel((outer, 29))[:3] == GROUND
    assert image.getpixel((outer, 15))[:3] == image.getpixel((inner, 15))[:3] == FILL
