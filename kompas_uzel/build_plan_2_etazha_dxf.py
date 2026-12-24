#!/usr/bin/env python3
"""Rebuild the 2nd-floor plan as a KOMPAS-ready DXF.

Geometry is built in real millimetres, then scaled to paper millimetres at 1:100
so labels stay proportional when the view scale changes. Dimension text keeps
the real millimetre values.
"""

from __future__ import annotations

from pathlib import Path

import ezdxf
from ezdxf import units
from ezdxf.enums import TextEntityAlignment

BASE = Path(__file__).resolve().parent
OUT = BASE / "plan_2_etazha_M1-100.dxf"
OUT_1251 = BASE / "plan_2_etazha_M1-100_cp1251.dxf"

SCALE = 100.0

# Outer faces. Axis sits 310 mm from the outer face and 200 mm from the inner face.
W = 15620.0
H = 12620.0
WALL = 510.0
INNER_L = 510.0
INNER_R = 15110.0
INNER_B = 510.0
INNER_T = 12110.0

AX1, AX2 = 310.0, 15310.0
AY = {"A": 310.0, "B": 4810.0, "V": 6310.0, "G": 7810.0, "D": 12310.0}

# Room chain from the left inner face: 4240 | 120 | 3940 | 120 | 1820 | 120 | 4240.
P1 = (4750.0, 4870.0)
P2 = (8810.0, 8930.0)
P3 = (10750.0, 10870.0)

# Clear depths: 2740 room, 120 partition, then the hall down to the centre wall.
UP_PART = (9250.0, 9370.0)
LO_PART = (3250.0, 3370.0)

# Centre walls. Axis V lies in the 380 mm gap; each face is 190 mm from the axis.
UP_WALL = (6500.0, 6620.0)
LO_WALL = (6000.0, 6120.0)

# Stair walls 380 mm, centred on axes G and B. Clear width 2620.
ST_UP = (7620.0, 8000.0)
ST_LO = (4620.0, 5000.0)
# Left stair pier 250 mm. Clear length 5610 to the right inner face.
ST_L = (9250.0, 9500.0)

QUARTER = 70.0


def p(mm_paper: float) -> float:
    return mm_paper * SCALE


TH = p(2.5)
TD = p(2.0)
TA = p(3.5)


def add_layers(doc) -> None:
    specs = [
        ("Стены", 50),
        ("Проемы", 25),
        ("Окна", 18),
        ("Двери", 18),
        ("Оси", 18),
        ("Размеры", 18),
        ("Текст", 18),
        ("Марки", 18),
        ("Тонкие", 13),
    ]
    for name, lw in specs:
        layer = doc.layers.add(name, color=7)
        layer.dxf.lineweight = lw


def line(msp, a, b, layer="Стены"):
    msp.add_line(a, b, dxfattribs={"layer": layer})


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
        "TOP_CENTER": TextEntityAlignment.TOP_CENTER,
    }
    e = msp.add_text(
        s,
        height=h,
        rotation=rotation,
        dxfattribs={"layer": layer, "style": "GOST"},
    )
    e.set_placement(xy, align=mapping[align])
    return e


def tick(msp, x, y):
    s = p(1.2)
    line(msp, (x - s, y - s), (x + s, y + s), "Размеры")


def dim_h(msp, x1, x2, y, label, text_above=True, lift=0.0, shift=0.0):
    if x2 < x1:
        x1, x2 = x2, x1
    line(msp, (x1, y), (x2, y), "Размеры")
    tick(msp, x1, y)
    tick(msp, x2, y)
    gap = p(0.6)
    mid = (x1 + x2) / 2.0 + shift
    span_paper = (x2 - x1) / SCALE
    # Short spans keep horizontal text, as on the source sheet.
    if span_paper < len(label) * 1.7 + 0.8:
        h = p(1.5) if span_paper < 2.2 else p(1.7)
        text(
            msp,
            label,
            (mid, y + p(1.8 + lift)),
            h,
            align="BOTTOM_CENTER",
            layer="Размеры",
        )
        return
    if text_above:
        text(msp, label, (mid, y + gap), TD, align="BOTTOM_CENTER", layer="Размеры")
    else:
        text(msp, label, (mid, y - gap), TD, align="TOP_CENTER", layer="Размеры")


def dim_v(msp, y1, y2, x, label, side="left"):
    if y2 < y1:
        y1, y2 = y2, y1
    line(msp, (x, y1), (x, y2), "Размеры")
    tick(msp, x, y1)
    tick(msp, x, y2)
    gap = p(0.8)
    span_paper = (y2 - y1) / SCALE
    h = p(1.5) if span_paper < len(label) * 1.15 else TD
    shift = p(2.4) if span_paper < len(label) * 1.15 else 0.0
    if side == "left":
        text(
            msp,
            label,
            (x - gap - shift, (y1 + y2) / 2.0),
            h,
            align="BOTTOM_CENTER",
            rotation=90,
            layer="Размеры",
        )
    else:
        text(
            msp,
            label,
            (x + gap + shift, (y1 + y2) / 2.0),
            h,
            align="BOTTOM_CENTER",
            rotation=90,
            layer="Размеры",
        )


def chain_h(msp, xs, y, labels):
    short_i = 0
    for i, label in enumerate(labels):
        span_paper = abs(xs[i + 1] - xs[i]) / SCALE
        lift = 0.0
        shift = 0.0
        if span_paper < len(label) * 1.7 + 0.8:
            lift = 1.6 if short_i % 2 else 0.0
            # 120 mm partitions: park the number in the room beside the wall.
            shift = p(2.2)
            short_i += 1
        dim_h(msp, xs[i], xs[i + 1], y, label, lift=lift, shift=shift)


def chain_v(msp, ys, x, labels, side="left"):
    for i, label in enumerate(labels):
        dim_v(msp, ys[i], ys[i + 1], x, label, side=side)


def axis_bubble(msp, x, y, label):
    r = p(4.0)
    msp.add_circle((x, y), r, dxfattribs={"layer": "Оси"})
    text(msp, label, (x, y), TA, align="MIDDLE_CENTER", layer="Оси")


def mark(msp, x, y, label):
    r = p(3.2)
    msp.add_circle((x, y), r, dxfattribs={"layer": "Марки"})
    text(msp, label, (x, y), p(3.0), align="MIDDLE_CENTER", layer="Марки")


def segments(a, b, holes):
    cuts = sorted((max(a, lo), min(b, hi)) for lo, hi in holes if hi > a and lo < b)
    out = []
    cur = a
    for lo, hi in cuts:
        if lo > cur:
            out.append((cur, lo))
        cur = max(cur, hi)
    if cur < b:
        out.append((cur, b))
    return out


def hwall(msp, x0, x1, y0, y1, holes):
    for a, b in segments(x0, x1, holes):
        line(msp, (a, y0), (b, y0))
        line(msp, (a, y1), (b, y1))
    solid = segments(x0, x1, holes)
    if solid and solid[0][0] == x0:
        line(msp, (x0, y0), (x0, y1))
    if solid and solid[-1][1] == x1:
        line(msp, (x1, y0), (x1, y1))
    for lo, hi in holes:
        if hi <= x0 or lo >= x1:
            continue
        line(msp, (lo, y0), (lo, y1), "Проемы")
        line(msp, (hi, y0), (hi, y1), "Проемы")


def vwall(msp, x0, x1, y0, y1, holes):
    for a, b in segments(y0, y1, holes):
        line(msp, (x0, a), (x0, b))
        line(msp, (x1, a), (x1, b))
    solid = segments(y0, y1, holes)
    if solid and solid[0][0] == y0:
        line(msp, (x0, y0), (x1, y0))
    if solid and solid[-1][1] == y1:
        line(msp, (x0, y1), (x1, y1))
    for lo, hi in holes:
        if hi <= y0 or lo >= y1:
            continue
        line(msp, (x0, lo), (x1, lo), "Проемы")
        line(msp, (x0, hi), (x1, hi), "Проемы")


def window_h(msp, x0, x1, y_out, y_in, outward):
    qo0, qo1 = x0 + QUARTER, x1 - QUARTER
    if outward < 0:
        ys = [y_out + 140.0, y_out + 230.0, y_out + 320.0]
        qy = y_out + 120.0
    else:
        ys = [y_out - 140.0, y_out - 230.0, y_out - 320.0]
        qy = y_out - 120.0
    for y in ys:
        line(msp, (qo0, y), (qo1, y), "Окна")
    line(msp, (x0, y_in), (x0, qy), "Окна")
    line(msp, (x0, qy), (qo0, qy), "Окна")
    line(msp, (qo0, qy), (qo0, y_out), "Окна")
    line(msp, (x1, y_in), (x1, qy), "Окна")
    line(msp, (x1, qy), (qo1, qy), "Окна")
    line(msp, (qo1, qy), (qo1, y_out), "Окна")


def window_v(msp, y0, y1, x_out, x_in, outward):
    qo0, qo1 = y0 + QUARTER, y1 - QUARTER
    if outward < 0:
        xs = [x_out + 140.0, x_out + 230.0, x_out + 320.0]
        qx = x_out + 120.0
    else:
        xs = [x_out - 140.0, x_out - 230.0, x_out - 320.0]
        qx = x_out - 120.0
    for x in xs:
        line(msp, (x, qo0), (x, qo1), "Окна")
    line(msp, (x_in, y0), (qx, y0), "Окна")
    line(msp, (qx, y0), (qx, qo0), "Окна")
    line(msp, (qx, qo0), (x_out, qo0), "Окна")
    line(msp, (x_in, y1), (qx, y1), "Окна")
    line(msp, (qx, y1), (qx, qo1), "Окна")
    line(msp, (qx, qo1), (x_out, qo1), "Окна")


def section_mark(msp, x, y):
    """Cutting-plane mark: bar, arrow pointing up, number 1 beside the stem."""
    half = p(6.0)
    rise = p(10.0)
    line(msp, (x - half, y + rise), (x + half, y + rise), "Марки")
    line(msp, (x, y), (x, y + rise), "Марки")
    line(msp, (x, y + rise), (x - p(1.3), y + rise - p(2.4)), "Марки")
    line(msp, (x, y + rise), (x + p(1.3), y + rise - p(2.4)), "Марки")
    text(msp, "1", (x + p(2.2), y + p(1.0)), p(3.5), align="MIDDLE_LEFT", layer="Марки")


def thick_bar(msp, x0, x1, y):
    msp.add_lwpolyline(
        [(x0, y), (x1, y)],
        dxfattribs={"layer": "Марки", "const_width": p(0.7)},
    )


def build():
    doc = ezdxf.new("R2010", setup=True)
    doc.units = units.MM
    doc.header["$INSUNITS"] = units.MM
    doc.header["$MEASUREMENT"] = 1
    if "GOST" not in doc.styles:
        doc.styles.add("GOST", font="LiberationSans.ttf")
    else:
        doc.styles.get("GOST").dxf.font = "LiberationSans.ttf"
    add_layers(doc)
    msp = doc.modelspace()

    top_wins = [(1760.0, 3350.0), (6010.0, 7640.0), (9150.0, 10480.0), (12270.0, 13860.0)]
    bot_wins = [(1820.0, 3420.0), (6010.0, 7640.0), (9260.0, 10550.0), (12300.0, 13900.0)]
    left_wins = [(2520.0, 4120.0), (8500.0, 10100.0)]
    right_wins = [(1790.0, 3360.0), (9270.0, 10630.0)]

    # Doors. Type 3 is 910, type 4 is 710, type 2 is 910.
    door3_up = (7710.0, 8620.0)
    door4_up = (9480.0, 10190.0)
    door3_lo = (7710.0, 8620.0)
    door4_lo = (9480.0, 10190.0)
    door_left_up = (6700.0, 7530.0)
    door_left_lo = (4890.0, 5720.0)
    door_right_up = (8000.0, 8910.0)
    door_right_lo = (3710.0, 4620.0)
    door2_up = (9680.0, 10590.0)
    door2_lo = (9680.0, 10590.0)

    hwall(msp, 0.0, W, 0.0, WALL, bot_wins)
    hwall(msp, 0.0, W, INNER_T, H, top_wins)
    vwall(msp, 0.0, WALL, 0.0, H, left_wins)
    vwall(msp, INNER_R, W, 0.0, H, right_wins)

    for x0, x1 in bot_wins:
        window_h(msp, x0, x1, 0.0, WALL, outward=-1)
    for x0, x1 in top_wins:
        window_h(msp, x0, x1, H, INNER_T, outward=1)
    for y0, y1 in left_wins:
        window_v(msp, y0, y1, 0.0, WALL, outward=-1)
    for y0, y1 in right_wins:
        window_v(msp, y0, y1, W, INNER_R, outward=1)

    # Centre walls between the apartments, from the left inner face to the stair pier.
    hwall(msp, INNER_L, ST_L[0], UP_WALL[0], UP_WALL[1], [])
    hwall(msp, INNER_L, ST_L[0], LO_WALL[0], LO_WALL[1], [])

    # Upper apartment partitions.
    vwall(msp, P1[0], P1[1], door_left_up[1], INNER_T, [])
    vwall(msp, P1[0], P1[1], UP_WALL[1], door_left_up[0], [])
    vwall(msp, P2[0], P2[1], UP_PART[1], INNER_T, [])
    vwall(msp, P3[0], P3[1], door_right_up[1], INNER_T, [])
    hwall(msp, P1[1], P3[0], UP_PART[0], UP_PART[1], [door3_up, door4_up])

    # Lower apartment partitions.
    vwall(msp, P1[0], P1[1], INNER_B, door_left_lo[0], [])
    vwall(msp, P1[0], P1[1], door_left_lo[1], LO_WALL[0], [])
    vwall(msp, P2[0], P2[1], INNER_B, LO_PART[0], [])
    vwall(msp, P3[0], P3[1], INNER_B, door_right_lo[0], [])
    hwall(msp, P1[1], P3[0], LO_PART[0], LO_PART[1], [door3_lo, door4_lo])

    # Stair enclosure. Left pier is 250 mm and widens by 120 mm at both landings.
    step = 120.0
    pier_l = ST_L[0] - step
    hwall(msp, ST_L[1], INNER_R, ST_UP[0], ST_UP[1], [door2_up])
    hwall(msp, ST_L[1], INNER_R, ST_LO[0], ST_LO[1], [door2_lo])
    # Upper landing head.
    line(msp, (pier_l, ST_UP[0]), (ST_L[1], ST_UP[0]))
    line(msp, (pier_l, ST_UP[1]), (ST_L[1], ST_UP[1]))
    line(msp, (pier_l, ST_UP[0]), (pier_l, ST_UP[1]))
    line(msp, (ST_L[1], ST_UP[0]), (ST_L[1], ST_UP[1]))
    line(msp, (ST_L[0], ST_UP[0]), (ST_L[0], ST_UP[0] - 180.0))
    # Shaft pier.
    vwall(msp, ST_L[0], ST_L[1], ST_LO[1] + 420.0, ST_UP[0] - 180.0, [])
    # Lower landing head, stepped toward the corridor.
    line(msp, (pier_l, ST_LO[1] + 420.0), (ST_L[0], ST_LO[1] + 420.0))
    line(msp, (pier_l, ST_LO[1] + 420.0), (pier_l, ST_LO[0]))
    line(msp, (pier_l, ST_LO[0]), (ST_L[1], ST_LO[0]))
    line(msp, (ST_L[1], ST_LO[0]), (ST_L[1], ST_LO[1] + 420.0))
    line(msp, (ST_L[0], ST_LO[1] + 420.0), (ST_L[1], ST_LO[1] + 420.0))
    line(msp, (ST_L[0], ST_LO[1]), (ST_L[0], ST_LO[1] + 420.0))

    mark(msp, P1[0] - 900.0, (door_left_up[0] + door_left_up[1]) / 2.0, "3")
    mark(msp, (door3_up[0] + door3_up[1]) / 2.0, (UP_PART[0] + UP_PART[1]) / 2.0, "3")
    mark(msp, (door4_up[0] + door4_up[1]) / 2.0, (UP_PART[0] + UP_PART[1]) / 2.0, "4")
    mark(msp, P3[1] + 780.0, (door_right_up[0] + door_right_up[1]) / 2.0, "3")
    mark(msp, (door2_up[0] + door2_up[1]) / 2.0, (ST_UP[0] + ST_UP[1]) / 2.0, "2")

    mark(msp, P1[0] - 900.0, (door_left_lo[0] + door_left_lo[1]) / 2.0, "3")
    mark(msp, (door3_lo[0] + door3_lo[1]) / 2.0, (LO_PART[0] + LO_PART[1]) / 2.0, "3")
    mark(msp, (door4_lo[0] + door4_lo[1]) / 2.0, (LO_PART[0] + LO_PART[1]) / 2.0, "4")
    mark(msp, P3[1] + 780.0, (door_right_lo[0] + door_right_lo[1]) / 2.0, "3")
    mark(msp, (door2_lo[0] + door2_lo[1]) / 2.0, (ST_LO[0] + ST_LO[1]) / 2.0, "2")
    mark(msp, 14640.0, AY["V"], "1")

    text(msp, "ЭП", (5600.0, 11640.0), p(3.5), align="MIDDLE_CENTER")
    text(msp, "М", (7600.0, 11640.0), p(3.5), align="MIDDLE_CENTER")
    text(msp, "У", (9300.0, 11640.0), p(3.5), align="MIDDLE_CENTER")
    text(msp, "Р", (10340.0, 11640.0), p(3.5), align="MIDDLE_CENTER")
    text(msp, "В", (9780.0, 10140.0), p(3.5), align="MIDDLE_CENTER")

    text(msp, "ЭП", (5600.0, 1480.0), p(3.5), align="MIDDLE_CENTER")
    text(msp, "М", (7600.0, 1480.0), p(3.5), align="MIDDLE_CENTER")
    text(msp, "У", (9300.0, 1100.0), p(3.5), align="MIDDLE_CENTER")
    text(msp, "Р", (10340.0, 1100.0), p(3.5), align="MIDDLE_CENTER")
    text(msp, "В", (9780.0, 2480.0), p(3.5), align="MIDDLE_CENTER")

    text(msp, "ОК-2", (2555.0, H + p(4.0)), p(3.0), align="BOTTOM_CENTER", layer="Марки")
    text(msp, "ОК-2", (6825.0, H + p(4.0)), p(3.0), align="BOTTOM_CENTER", layer="Марки")
    text(msp, "ОК-1", (9815.0, H + p(4.0)), p(3.0), align="BOTTOM_CENTER", layer="Марки")
    text(msp, "ОК-2", (13065.0, H + p(4.0)), p(3.0), align="BOTTOM_CENTER", layer="Марки")
    text(msp, "ОК-2", (2620.0, -p(6.0)), p(3.0), align="TOP_CENTER", layer="Марки")
    text(msp, "ОК-2", (6825.0, -p(6.0)), p(3.0), align="TOP_CENTER", layer="Марки")
    text(msp, "ОК-1", (9905.0, -p(6.0)), p(3.0), align="TOP_CENTER", layer="Марки")
    text(msp, "ОК-2", (13100.0, -p(6.0)), p(3.0), align="TOP_CENTER", layer="Марки")
    text(msp, "ОК-2", (-p(8.0), 9300.0), p(3.0), align="MIDDLE_CENTER", rotation=90, layer="Марки")
    text(msp, "ОК-2", (-p(8.0), 3320.0), p(3.0), align="MIDDLE_CENTER", rotation=90, layer="Марки")
    text(msp, "ОК-2", (W + p(8.0), 9950.0), p(3.0), align="MIDDLE_CENTER", rotation=90, layer="Марки")
    text(msp, "ОК-2", (W + p(8.0), 2575.0), p(3.0), align="MIDDLE_CENTER", rotation=90, layer="Марки")

    thick_bar(msp, 3100.0, 4150.0, 7000.0)
    thick_bar(msp, 13900.0, 14780.0, 8470.0)
    thick_bar(msp, 3520.0, 4480.0, 870.0)
    thick_bar(msp, 14000.0, 14800.0, 870.0)

    # Stair flight mark drawn on the source.
    thick_bar(msp, 10520.0, 11150.0, 6130.0)
    msp.add_lwpolyline(
        [(10520.0, 5500.0), (10520.0, 6130.0)],
        dxfattribs={"layer": "Марки", "const_width": p(0.7)},
    )

    ext = p(12.0)
    for x, label in ((AX1, "1"), (AX2, "2")):
        msp.add_line(
            (x, -ext),
            (x, H + ext),
            dxfattribs={"layer": "Оси", "linetype": "CENTER", "ltscale": p(12.0)},
        )
        axis_bubble(msp, x, -p(36.0), label)
    for name, y in AY.items():
        label = {"A": "А", "B": "Б", "V": "В", "G": "Г", "D": "Д"}[name]
        msp.add_line(
            (-ext, y),
            (W + ext, y),
            dxfattribs={"layer": "Оси", "linetype": "CENTER", "ltscale": p(12.0)},
        )
        axis_bubble(msp, -p(42.0), y, label)

    # Dimension chains, values as written on the source.
    chain_h(
        msp,
        [0.0, WALL, P1[0], P1[1], P2[0], P2[1], P3[0], P3[1], INNER_R, W],
        10940.0,
        ["510", "4240", "120", "3940", "120", "1820", "120", "4240", "510"],
    )
    chain_v(
        msp,
        [UP_WALL[0], UP_PART[0], UP_PART[1], INNER_T],
        4520.0,
        ["2750", "120", "2740"],
        side="left",
    )
    dim_v(msp, AY["V"], UP_WALL[0], 6400.0, "190", side="right")
    chain_v(
        msp,
        [INNER_B, LO_PART[0], LO_PART[1], LO_WALL[1]],
        4520.0,
        ["2740", "120", "2750"],
        side="left",
    )
    dim_v(msp, LO_WALL[1], AY["V"], 6400.0, "190", side="right")

    chain_v(msp, [AY["A"], AY["B"], AY["V"], AY["G"], AY["D"]], -p(18.0), ["4500", "1500", "1500", "4500"])
    dim_v(msp, AY["A"], AY["D"], -p(30.0), "12000")
    dim_h(msp, AX1, AX2, -p(16.0), "15000")
    # 310 mm from the outer face to axis A, label under the wall as on the source.
    line(msp, (AX1, 0.0), (AX1, AY["A"]), "Размеры")
    tick(msp, AX1, 0.0)
    tick(msp, AX1, AY["A"])
    text(msp, "310", (AX1 + p(2.4), -p(9.5)), p(1.7), align="MIDDLE_CENTER", rotation=90, layer="Размеры")

    dim_v(msp, ST_LO[1], ST_UP[0], 12480.0, "2620", side="left")
    dim_v(msp, ST_UP[0], ST_UP[1], 13640.0, "380", side="left")
    dim_v(msp, ST_LO[0], ST_LO[1], 13640.0, "380", side="left")
    chain_h(msp, [ST_L[0], ST_L[1], INNER_R], 5450.0, ["250", "5610"])
    dim_h(msp, INNER_R, AX2, 5450.0, "200", shift=-p(3.2))
    dim_h(msp, AX2, W, 5450.0, "310", shift=p(4.2))

    section_mark(msp, -p(52.0), AY["B"] - p(18.0))
    section_mark(msp, W + p(22.0), AY["V"] - p(8.0))

    text(msp, "План 2-го этажа", (W / 2.0, H + p(16.0)), p(5.0), align="BOTTOM_CENTER")

    return doc


def scale_to_sheet(doc) -> None:
    from ezdxf.math import Matrix44

    factor = 1.0 / SCALE
    matrix = Matrix44.scale(factor, factor, factor)
    for entity in doc.modelspace():
        entity.transform(matrix)
    doc.header["$LTSCALE"] = 1.0
    doc.header["$LIMMIN"] = (0.0, 0.0)
    doc.header["$LIMMAX"] = (420.0, 297.0)
    doc.set_modelspace_vport(height=220, center=(78, 60))


def main() -> None:
    doc = build()
    scale_to_sheet(doc)
    doc.saveas(OUT)
    doc.saveas(OUT_1251, encoding="cp1251")
    print(f"saved {OUT}")
    print(f"saved {OUT_1251}")


if __name__ == "__main__":
    main()
