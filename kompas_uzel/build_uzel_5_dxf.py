#!/usr/bin/env python3
"""Rebuild construction node 5 as a KOMPAS-ready DXF.

The source sheet has no scale. Geometry follows the written sizes, in real
millimetres, then is scaled to paper millimetres at 1:10. Dimension text keeps
the real values. Sizes marked * are reference sizes, as on the source.
"""

from __future__ import annotations

import math
from pathlib import Path

import ezdxf
from ezdxf import units
from ezdxf.enums import TextEntityAlignment

BASE = Path(__file__).resolve().parent
OUT = BASE / "uzel_5_M1-10.dxf"
OUT_1251 = BASE / "uzel_5_M1-10_cp1251.dxf"

SCALE = 10.0

# Origin: outer wall face, bottom of the cornice board. Y grows upward.
WALL = 510.0
BOARD_T = 70.0
BOARD_L = -500.0
AXIS = 310.0  # 200 mm from the inner face
FACE_150 = 360.0  # 150 mm from the inner face
FASCIA_TOP = BOARD_T + 150.0
FASCIA_R = -300.0
INNER_TOP = BOARD_T + 250.0
BEAM_TOP = BOARD_T - 220.0
BEAM_BOT = BEAM_TOP - 180.0
BEAM_R = 990.0
WALL_BREAK = BEAM_BOT - 40.0

PITCH = math.radians(30.0)
COVER = 8.0
SHEETS = 12.0
BOARDS = 30.0
RAFTER = 180.0
STACK = COVER + SHEETS + BOARDS  # above the rafter, perpendicular to the roof

ROOF_X0 = -620.0
# Place the roof so the rafter underside clears the fascia, then rises at 30 degrees.
_RAFTER_BOTTOM_AT_FASCIA = FASCIA_TOP + 8.0
_ROOF_AT_FASCIA = _RAFTER_BOTTOM_AT_FASCIA + (STACK + RAFTER) * math.cos(PITCH)
ROOF_Y0 = _ROOF_AT_FASCIA - (FASCIA_R - ROOF_X0) * math.tan(PITCH)
RAFTER_X1 = 1020.0
TAIL_X = 80.0  # where the curved rafter tail becomes the straight rafter


def p(mm_paper: float) -> float:
    return mm_paper * SCALE


TH = p(2.5)
TD = p(2.2)


def roof_y(x: float) -> float:
    return ROOF_Y0 + (x - ROOF_X0) * math.tan(PITCH)


def offset_down(x: float, dist: float) -> tuple[float, float]:
    """Point on a roof-parallel line, dist millimetres below the roof top."""
    return (x + math.sin(PITCH) * dist, roof_y(x) - math.cos(PITCH) * dist)


def at_x(x: float, dist: float) -> tuple[float, float]:
    """Point at horizontal coordinate x, dist millimetres below the roof top."""
    xr = x - math.sin(PITCH) * dist
    return (x, roof_y(xr) - math.cos(PITCH) * dist)


def add_layers(doc) -> None:
    specs = [
        ("Контур", 50),
        ("Тонкие", 18),
        ("Оси", 18),
        ("Размеры", 18),
        ("Текст", 18),
        ("Выноски", 18),
        ("Обрыв", 18),
    ]
    for name, lw in specs:
        layer = doc.layers.add(name, color=7)
        layer.dxf.lineweight = lw


def line(msp, a, b, layer="Контур", linetype=None):
    attribs = {"layer": layer}
    if linetype:
        attribs["linetype"] = linetype
    msp.add_line(a, b, dxfattribs=attribs)


def poly(msp, pts, layer="Контур", close=False, linetype=None):
    attribs = {"layer": layer}
    if linetype:
        attribs["linetype"] = linetype
    msp.add_lwpolyline(pts, close=close, dxfattribs=attribs)


def text(msp, s, xy, h=TH, align="LEFT", rotation=0, layer="Текст"):
    mapping = {
        "LEFT": TextEntityAlignment.LEFT,
        "CENTER": TextEntityAlignment.CENTER,
        "RIGHT": TextEntityAlignment.RIGHT,
        "MIDDLE_CENTER": TextEntityAlignment.MIDDLE_CENTER,
        "MIDDLE_LEFT": TextEntityAlignment.MIDDLE_LEFT,
        "MIDDLE_RIGHT": TextEntityAlignment.MIDDLE_RIGHT,
        "BOTTOM_CENTER": TextEntityAlignment.BOTTOM_CENTER,
        "BOTTOM_LEFT": TextEntityAlignment.BOTTOM_LEFT,
        "BOTTOM_RIGHT": TextEntityAlignment.BOTTOM_RIGHT,
        "TOP_CENTER": TextEntityAlignment.TOP_CENTER,
        "TOP_LEFT": TextEntityAlignment.TOP_LEFT,
    }
    entity = msp.add_text(
        s,
        height=h,
        rotation=rotation,
        dxfattribs={"layer": layer, "style": "GOST"},
    )
    entity.set_placement(xy, align=mapping[align])
    return entity


def tick(msp, x, y):
    s = p(1.2)
    line(msp, (x - s, y - s), (x + s, y + s), "Размеры")


def dim_h(msp, x1, x2, y, label, ext1=None, ext2=None, text_above=True):
    if x2 < x1:
        x1, x2 = x2, x1
        ext1, ext2 = ext2, ext1
    if ext1 is not None:
        line(msp, (x1, ext1), (x1, y + math.copysign(p(1.5), y - ext1)), "Размеры")
    if ext2 is not None:
        line(msp, (x2, ext2), (x2, y + math.copysign(p(1.5), y - ext2)), "Размеры")
    line(msp, (x1, y), (x2, y), "Размеры")
    tick(msp, x1, y)
    tick(msp, x2, y)
    mid = (x1 + x2) / 2.0
    gap = p(0.7)
    if text_above:
        text(msp, label, (mid, y + gap), TD, align="BOTTOM_CENTER", layer="Размеры")
    else:
        text(msp, label, (mid, y - gap), TD, align="TOP_CENTER", layer="Размеры")


def dim_v(msp, y1, y2, x, label, side="left", ext1=None, ext2=None):
    if y2 < y1:
        y1, y2 = y2, y1
        ext1, ext2 = ext2, ext1
    if ext1 is not None:
        line(msp, (ext1, y1), (x + math.copysign(p(1.5), x - ext1), y1), "Размеры")
    if ext2 is not None:
        line(msp, (ext2, y2), (x + math.copysign(p(1.5), x - ext2), y2), "Размеры")
    line(msp, (x, y1), (x, y2), "Размеры")
    tick(msp, x, y1)
    tick(msp, x, y2)
    mid = (y1 + y2) / 2.0
    gap = p(0.8)
    if side == "left":
        text(msp, label, (x - gap, mid), TD, align="MIDDLE_CENTER", rotation=90, layer="Размеры")
    else:
        text(msp, label, (x + gap, mid), TD, align="MIDDLE_CENTER", rotation=90, layer="Размеры")


def dim_aligned(msp, a, b, label, offset):
    dx, dy = b[0] - a[0], b[1] - a[1]
    length = math.hypot(dx, dy) or 1.0
    nx, ny = -dy / length, dx / length
    a2 = (a[0] + nx * offset, a[1] + ny * offset)
    b2 = (b[0] + nx * offset, b[1] + ny * offset)
    line(msp, a, a2, "Размеры")
    line(msp, b, b2, "Размеры")
    line(msp, a2, b2, "Размеры")
    tick(msp, a2[0], a2[1])
    tick(msp, b2[0], b2[1])
    ang = math.degrees(math.atan2(dy, dx))
    if ang > 90 or ang < -90:
        ang += 180
    mid = ((a2[0] + b2[0]) / 2.0, (a2[1] + b2[1]) / 2.0)
    text(
        msp,
        label,
        (mid[0] + nx * p(0.8), mid[1] + ny * p(0.8)),
        TD,
        align="MIDDLE_CENTER",
        rotation=ang,
        layer="Размеры",
    )


def leader(msp, target, elbow, label, side="right"):
    line(msp, target, elbow, "Выноски")
    shelf = p(8.0)
    end_x = elbow[0] + shelf if side == "right" else elbow[0] - shelf
    line(msp, elbow, (end_x, elbow[1]), "Выноски")
    tx = end_x + p(0.6) if side == "right" else end_x - p(0.6)
    align = "MIDDLE_LEFT" if side == "right" else "MIDDLE_RIGHT"
    text(msp, label, (tx, elbow[1]), TH, align=align, layer="Выноски")


def break_h(msp, x1, x2, y):
    mid = (x1 + x2) / 2.0
    amp = p(1.6)
    line(msp, (x1, y), (mid - p(3.0), y), "Обрыв")
    poly(
        msp,
        [
            (mid - p(3.0), y),
            (mid - p(1.5), y + amp),
            (mid, y - amp),
            (mid + p(1.5), y + amp),
            (mid + p(3.0), y),
        ],
        "Обрыв",
    )
    line(msp, (mid + p(3.0), y), (x2, y), "Обрыв")


def break_v(msp, x, y1, y2):
    mid = (y1 + y2) / 2.0
    amp = p(1.6)
    line(msp, (x, y1), (x, mid - p(3.0)), "Обрыв")
    poly(
        msp,
        [
            (x, mid - p(3.0)),
            (x + amp, mid - p(1.5)),
            (x - amp, mid),
            (x + amp, mid + p(1.5)),
            (x, mid + p(3.0)),
        ],
        "Обрыв",
    )
    line(msp, (x, mid + p(3.0)), (x, y2), "Обрыв")


def wavy_h(msp, x1, x2, y):
    pts = []
    steps = 22
    for i in range(steps + 1):
        x = x1 + (x2 - x1) * i / steps
        pts.append((x, y + math.sin(i * 0.85) * p(1.2)))
    poly(msp, pts, "Обрыв")


def arc_poly(msp, cx, cy, r, a0, a1, layer="Контур", n=18):
    pts = []
    for i in range(n + 1):
        a = math.radians(a0 + (a1 - a0) * i / n)
        pts.append((cx + r * math.cos(a), cy + r * math.sin(a)))
    poly(msp, pts, layer)


def build():
    doc = ezdxf.new("R2010", setup=True)
    doc.units = units.MM
    doc.header["$INSUNITS"] = 4
    if "GOST" not in doc.styles:
        doc.styles.add("GOST", font="LiberationSans.ttf")
    add_layers(doc)
    msp = doc.modelspace()

    # Wall 1.
    line(msp, (0.0, BOARD_T), (0.0, WALL_BREAK))
    line(msp, (WALL, BOARD_T), (WALL, BEAM_TOP))
    line(msp, (WALL, BEAM_BOT), (WALL, WALL_BREAK))
    break_h(msp, 0.0, WALL, WALL_BREAK)
    line(msp, (0.0, BOARD_T), (WALL, BOARD_T))

    # Cornice board 4 and fascia.
    poly(msp, [(BOARD_L, 0.0), (WALL, 0.0), (WALL, BOARD_T), (BOARD_L, BOARD_T)], close=True)
    poly(
        msp,
        [(BOARD_L, BOARD_T), (FASCIA_R, BOARD_T), (FASCIA_R, FASCIA_TOP), (BOARD_L, FASCIA_TOP)],
        close=True,
    )

    # Beam 2 and inner wall 3.
    line(msp, (WALL, BEAM_TOP), (BEAM_R, BEAM_TOP))
    line(msp, (WALL, BEAM_BOT), (BEAM_R, BEAM_BOT))
    break_v(msp, BEAM_R, BEAM_BOT, INNER_TOP)
    line(msp, (WALL, BEAM_TOP), (WALL, INNER_TOP))
    wavy_h(msp, WALL, BEAM_R, INNER_TOP)
    break_v(msp, BEAM_R, INNER_TOP, INNER_TOP + 180.0)

    # Anchor line and bolt axis.
    line(msp, (FACE_150, BOARD_T), (FACE_150, WALL_BREAK), "Тонкие", "DASHED")
    line(msp, (AXIS, WALL_BREAK - p(2.0)), (AXIS, BOARD_T + 190.0), "Оси", "CENTER")

    # Block 5 and bolt 6.
    block_l, block_r = 286.0, 392.0
    block_top = BOARD_T + 140.0
    poly(
        msp,
        [(block_l, BOARD_T), (block_r, BOARD_T), (block_r, block_top), (block_l, block_top)],
        close=True,
    )
    bolt_w = 14.0
    line(msp, (AXIS - bolt_w / 2.0, BOARD_T), (AXIS - bolt_w / 2.0, block_top + 36.0), "Тонкие")
    line(msp, (AXIS + bolt_w / 2.0, BOARD_T), (AXIS + bolt_w / 2.0, block_top + 36.0), "Тонкие")
    line(msp, (AXIS - 16.0, block_top + 6.0), (AXIS + 16.0, block_top + 6.0), "Тонкие")
    line(msp, (AXIS - 12.0, block_top + 16.0), (AXIS + 12.0, block_top + 16.0), "Тонкие")
    line(msp, (AXIS - 12.0, block_top + 6.0), (AXIS - 12.0, block_top + 16.0), "Тонкие")
    line(msp, (AXIS + 12.0, block_top + 6.0), (AXIS + 12.0, block_top + 16.0), "Тонкие")
    line(msp, (AXIS - 8.0, block_top + 16.0), (AXIS - 8.0, block_top + 28.0), "Тонкие")
    line(msp, (AXIS + 8.0, block_top + 16.0), (AXIS + 8.0, block_top + 28.0), "Тонкие")
    line(msp, (AXIS - 8.0, block_top + 28.0), (AXIS + 8.0, block_top + 28.0), "Тонкие")

    # Roof layers, parallel to the 30 degree pitch.
    layer_d = [0.0, COVER, COVER + SHEETS, STACK, STACK + RAFTER]
    x_left = ROOF_X0
    for i, dist in enumerate(layer_d):
        a = offset_down(x_left, dist)
        b = offset_down(RAFTER_X1, dist)
        line(msp, a, b, "Контур" if i in (0, 4) else "Тонкие")

    # Close the covering at the right end. The left end is closed by the gutter.
    line(msp, offset_down(RAFTER_X1, 0.0), offset_down(RAFTER_X1, STACK + RAFTER), "Контур")

    # Straight rafter from the tail joint to the right end.
    rafter_top_l = offset_down(TAIL_X, STACK)
    rafter_bot_l = offset_down(TAIL_X, STACK + RAFTER)
    rafter_top_r = offset_down(RAFTER_X1, STACK)
    rafter_bot_r = offset_down(RAFTER_X1, STACK + RAFTER)
    line(msp, rafter_bot_l, rafter_bot_r)
    line(msp, rafter_top_r, rafter_bot_r)
    line(msp, rafter_top_l, rafter_bot_l)

    # Curved rafter tail: notch on the fascia, then a belly down toward the board.
    notch_x = FASCIA_R + 24.0
    notch_y = FASCIA_TOP - 28.0
    line(msp, (FASCIA_R, FASCIA_TOP), (notch_x, FASCIA_TOP))
    line(msp, (notch_x, FASCIA_TOP), (notch_x, notch_y))
    tail = []
    for i in range(21):
        t = i / 20.0
        x = notch_x + (rafter_bot_l[0] - notch_x) * t
        y_end = rafter_bot_l[1]
        sag = 70.0 * math.sin(math.pi * t)
        y = notch_y + (y_end - notch_y) * t - sag
        tail.append((x, y))
    poly(msp, tail, "Контур")
    # Top of the tail follows the underside of the boards, from the eave to the joint.
    line(msp, offset_down(ROOF_X0 + 36.0, STACK), rafter_top_l, "Контур")
    line(msp, offset_down(ROOF_X0 + 36.0, STACK), (notch_x, notch_y), "Тонкие")

    # Gutter 7 at the eave.
    tip = offset_down(ROOF_X0, 0.0)
    hook = []
    for i in range(15):
        a = math.radians(30 + 220 * i / 14.0)
        hook.append((tip[0] - 6.0 + 24.0 * math.cos(a), tip[1] - 22.0 + 24.0 * math.sin(a)))
    poly(msp, [tip, (tip[0] - 16.0, tip[1] - 8.0)] + hook, "Контур")
    line(msp, (BOARD_L, FASCIA_TOP), (tip[0] + 6.0, tip[1] - 16.0), "Тонкие")

    # Hidden line of the rafter tail, as on the sheet.
    line(msp, (-180.0, BOARD_T + 40.0), (TAIL_X + 80.0, rafter_bot_l[1] - 10.0), "Тонкие", "DASHED")

    # Support block 10 under the rafter, against the inner face.
    under = at_x(WALL, STACK + RAFTER)
    support_l = 400.0
    support_b = under[1] - 150.0
    # Top follows the rafter underside. The inner wall face continues up to the rafter.
    top_l = at_x(support_l, STACK + RAFTER)
    line(msp, (WALL, INNER_TOP), (WALL, under[1]))
    poly(
        msp,
        [
            (support_l, support_b),
            (WALL, support_b),
            (WALL, under[1]),
            top_l,
        ],
        close=True,
    )

    # Flashing 11 down the inner face, seal 12 at the board.
    flash = []
    y = under[1] - 8.0
    while y > BOARD_T + 4.0:
        flash.append((WALL + 10.0, y))
        flash.append((WALL + 2.0, y - 7.0))
        y -= 14.0
    poly(msp, flash, "Тонкие")
    poly(msp, [(WALL, BOARD_T), (WALL + 28.0, BOARD_T), (WALL, BOARD_T + 16.0)], close=True, layer="Тонкие")

    # Snow guard 9: tube, rounded top, brace at 40 degrees to the roof.
    guard_x = 150.0
    guard_base = roof_y(guard_x)
    guard_top = guard_base + 960.0
    tube = 16.0
    line(msp, (guard_x, guard_base), (guard_x, guard_top))
    line(msp, (guard_x + tube, guard_base), (guard_x + tube, guard_top - 10.0))
    arc_poly(msp, guard_x + tube / 2.0, guard_top, tube / 2.0, 0, 180, "Контур", 12)
    brace_run = 300.0
    brace_x = guard_x + brace_run
    brace_y = roof_y(brace_x)
    line(msp, (guard_x + tube, guard_top - 6.0), (brace_x, brace_y))
    line(msp, (guard_x + tube + 12.0, guard_top - 18.0), (brace_x - 8.0, brace_y + 8.0))

    # Rafter bolts and their centre lines.
    bolt_xs = (700.0, 790.0, 940.0)
    for x in bolt_xs:
        for dist in (STACK + 50.0, STACK + 130.0):
            cx, cy = at_x(x, dist)
            msp.add_circle((cx, cy), 7.0, dxfattribs={"layer": "Тонкие"})
    line(
        msp,
        at_x(640.0, STACK + 90.0),
        at_x(1000.0, STACK + 90.0),
        "Оси",
        "CENTER",
    )

    # Dimensions.
    dim_h(msp, BOARD_L, 0.0, -p(10.0), "500", ext1=0.0, ext2=0.0)
    dim_h(msp, 0.0, WALL, WALL_BREAK - p(16.0), "510", ext1=WALL_BREAK, ext2=WALL_BREAK)
    dim_h(msp, FACE_150, WALL, WALL_BREAK - p(8.0), "150", ext1=WALL_BREAK, ext2=WALL_BREAK)
    dim_h(msp, AXIS, WALL, BOARD_T - 28.0, "200", ext1=BOARD_T, ext2=BOARD_T, text_above=False)
    dim_v(msp, 0.0, BOARD_T, BOARD_L - p(7.0), "70", ext1=BOARD_L, ext2=BOARD_L)
    dim_v(msp, BOARD_T, block_top, block_l - p(6.0), "140*", ext1=block_l, ext2=block_l)
    dim_v(msp, BOARD_T, INNER_TOP, BEAM_R + p(12.0), "250", side="right", ext1=BEAM_R, ext2=BEAM_R)
    dim_v(msp, BEAM_TOP, BOARD_T, BEAM_R + p(12.0), "220", side="right", ext1=BEAM_R, ext2=WALL)

    dim_v(msp, BOARD_T, FASCIA_TOP, BOARD_L - p(8.0), "150", ext1=BOARD_L, ext2=BOARD_L)
    eave_roof = roof_y(BOARD_L)
    dim_v(msp, BOARD_T, eave_roof, BOARD_L - p(18.0), "350", ext1=BOARD_L, ext2=ROOF_X0)
    dim_v(msp, BOARD_T, eave_roof + 150.0, BOARD_L - p(28.0), "150*", ext1=BOARD_L, ext2=guard_x)
    guard_mid = guard_base + 480.0
    dim_v(msp, guard_base, guard_mid, BOARD_L - p(28.0), "480*", ext1=guard_x, ext2=guard_x)
    dim_v(msp, guard_mid, guard_top, BOARD_L - p(28.0), "480*", ext1=guard_x, ext2=guard_x)

    dim_h(msp, guard_x, brace_x, guard_base + 280.0, "300*", ext1=guard_base, ext2=brace_y)
    dim_h(msp, guard_x - 150.0, guard_x, guard_base + 36.0, "150*", ext1=guard_base, ext2=guard_base)

    # 100* and 90* along the roof at the eave.
    dim_aligned(msp, at_x(-430.0, 0.0), at_x(-330.0, 0.0), "100*", p(8.0))
    dim_aligned(msp, at_x(-330.0, 0.0), at_x(-240.0, 0.0), "90*", p(8.0))

    # Layer thicknesses and rafter stations at the right end.
    dim_aligned(msp, at_x(RAFTER_X1, 0.0), at_x(RAFTER_X1, COVER + SHEETS), "40*", p(10.0))
    dim_aligned(msp, at_x(RAFTER_X1, COVER + SHEETS), at_x(RAFTER_X1, STACK), "30*", p(10.0))
    dim_aligned(msp, at_x(700.0, STACK + RAFTER), at_x(790.0, STACK + RAFTER), "90*", -p(8.0))
    dim_aligned(msp, at_x(790.0, STACK + RAFTER), at_x(940.0, STACK + RAFTER), "150*", -p(8.0))
    dim_aligned(msp, at_x(940.0, STACK + RAFTER), at_x(RAFTER_X1, STACK + RAFTER), "50*", -p(8.0))

    text(msp, "30°", (760.0, roof_y(760.0) + p(4.0)), TD, align="BOTTOM_LEFT", rotation=30, layer="Размеры")
    text(msp, "40°", (guard_x + 40.0, guard_base + 48.0), TD, align="BOTTOM_LEFT", layer="Размеры")
    text(msp, "20°", at_x(860.0, STACK + 70.0), TD, align="TOP_LEFT", layer="Размеры")
    text(msp, "150°", (FASCIA_R + 36.0, FASCIA_TOP + 8.0), TD, align="BOTTOM_LEFT", layer="Размеры")

    # Leaders.
    leader(msp, (180.0, -180.0), (-40.0, -230.0), "1", side="left")
    leader(msp, (760.0, (BEAM_TOP + BEAM_BOT) / 2.0), (860.0, BEAM_BOT - 36.0), "2")
    leader(msp, (760.0, 40.0), (900.0, 10.0), "3")
    leader(msp, (40.0, 35.0), (-40.0, -36.0), "4", side="left")
    leader(msp, (block_r, block_top - 40.0), (block_r + 46.0, block_top - 16.0), "5")
    leader(msp, (AXIS, block_top + 24.0), (AXIS + 64.0, block_top + 56.0), "6")
    leader(msp, (BOARD_L + 30.0, FASCIA_TOP + 50.0), (BOARD_L + 110.0, FASCIA_TOP + 110.0), "7")
    leader(msp, at_x(900.0, STACK + 90.0), (1140.0, at_x(900.0, STACK + 90.0)[1] - 80.0), "8")
    leader(msp, (guard_x, guard_top - 120.0), (guard_x - 80.0, guard_top - 40.0), "9", side="left")
    leader(msp, (450.0, support_b + 40.0), (300.0, support_b - 10.0), "10", side="left")
    leader(msp, (WALL + 12.0, 200.0), (WALL + 70.0, 180.0), "11")
    leader(msp, (WALL + 16.0, BOARD_T + 8.0), (WALL + 70.0, BOARD_T - 28.0), "12")

    # Layer list.
    notes = [
        "Слой рулонного кровельного",
        "материала",
        "Асбофанерные листы",
        "Доски 30",
        "Стропила 180х50",
    ]
    nx0 = 1420.0
    ny0 = roof_y(RAFTER_X1) + 200.0
    for i, note in enumerate(notes):
        yy = ny0 - i * p(7.0)
        text(msp, note, (nx0, yy), TH, align="BOTTOM_LEFT")
        line(msp, (nx0, yy - p(1.2)), (nx0 + p(62.0), yy - p(1.2)), "Тонкие")
    line(msp, (nx0, ny0 - 4 * p(7.0) - p(2.0)), at_x(900.0, 2.0), "Выноски")

    mark_x, mark_y = 40.0, guard_top + p(8.0)
    msp.add_circle((mark_x, mark_y), p(6.0), dxfattribs={"layer": "Текст"})
    text(msp, "5", (mark_x, mark_y), p(5.0), align="MIDDLE_CENTER")
    text(msp, "М 1:10", (mark_x, mark_y + p(10.0)), p(3.5), align="BOTTOM_CENTER")
    text(msp, "* Размеры для справок", (BOARD_L, WALL_BREAK - p(26.0)), TD, align="LEFT")

    return doc


def scale_to_sheet(doc) -> None:
    from ezdxf.math import Matrix44

    factor = 1.0 / SCALE
    matrix = Matrix44.scale(factor, factor, factor)
    for entity in doc.modelspace():
        entity.transform(matrix)
    doc.header["$LTSCALE"] = 0.4
    doc.header["$LIMMIN"] = (0.0, 0.0)
    doc.header["$LIMMAX"] = (420.0, 297.0)
    doc.set_modelspace_vport(height=220, center=(50, 70))


def main() -> None:
    doc = build()
    scale_to_sheet(doc)
    doc.saveas(OUT)
    doc.saveas(OUT_1251, encoding="cp1251")
    print(f"saved {OUT}")
    print(f"saved {OUT_1251}")


if __name__ == "__main__":
    main()
