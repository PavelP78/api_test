#!/usr/bin/env python3
"""Build the ribbed support from the front and top views.

Ribs run down onto the base plate. The long ribs end at the lower boss,
and the cross ribs run to the plate edges, as on the drawing.
"""

from pathlib import Path

import cadquery as cq

OUT_DIR = Path(__file__).resolve().parent

PLATE_L = 120.0
PLATE_W = 65.0
PLATE_T = 12.0
CORNER_R = 10.0

BOSS_L = 80.0
BOSS_W = 50.0
BOSS_T = 12.0

CAVITY_L = 66.0
CAVITY_W = 36.0

TUBE_D = 30.0
HOLE_D = 20.0
TOTAL_H = 90.0

RIB_T = 12.0
RIB_X = BOSS_L / 2.0
RIB_Y = PLATE_W / 2.0

MOUNT_D = 12.0
MOUNT_PITCH_X = 100.0
MOUNT_PITCH_Y = 45.0

PLATE_Z = BOSS_T
TUBE_Z = BOSS_T + PLATE_T


def rib_along_x(sign: float) -> cq.Workplane:
    profile = [
        (TUBE_D / 2.0 - 0.4, TUBE_Z),
        (RIB_X, TUBE_Z),
        (TUBE_D / 2.0 - 0.4, TOTAL_H),
    ]
    solid = (
        cq.Workplane("XZ")
        .polyline(profile)
        .close()
        .extrude(RIB_T / 2.0, both=True)
    )
    if sign < 0:
        solid = solid.rotate((0, 0, 0), (0, 0, 1), 180)
    return solid


def rib_along_y(sign: float) -> cq.Workplane:
    profile = [
        (TUBE_D / 2.0 - 0.4, TUBE_Z),
        (RIB_Y, TUBE_Z),
        (TUBE_D / 2.0 - 0.4, TOTAL_H),
    ]
    solid = (
        cq.Workplane("YZ")
        .polyline(profile)
        .close()
        .extrude(RIB_T / 2.0, both=True)
    )
    if sign < 0:
        solid = solid.rotate((0, 0, 0), (0, 0, 1), 180)
    return solid


def build() -> cq.Workplane:
    boss = cq.Workplane("XY").box(BOSS_L, BOSS_W, BOSS_T, centered=(True, True, False))

    plate = (
        cq.Workplane("XY")
        .workplane(offset=PLATE_Z)
        .box(PLATE_L, PLATE_W, PLATE_T, centered=(True, True, False))
    )
    plate = plate.edges("|Z").fillet(CORNER_R)

    tube = (
        cq.Workplane("XY")
        .workplane(offset=TUBE_Z)
        .circle(TUBE_D / 2.0)
        .extrude(TOTAL_H - TUBE_Z)
    )

    part = boss.union(plate).union(tube)
    for maker, sign in (
        (rib_along_x, 1),
        (rib_along_x, -1),
        (rib_along_y, 1),
        (rib_along_y, -1),
    ):
        part = part.union(maker(sign))

    cavity = cq.Workplane("XY").rect(CAVITY_L, CAVITY_W).extrude(BOSS_T + 0.2)
    part = part.cut(cavity)

    hole = (
        cq.Workplane("XY")
        .workplane(offset=BOSS_T - 0.2)
        .circle(HOLE_D / 2.0)
        .extrude(TOTAL_H - BOSS_T + 0.4)
    )
    part = part.cut(hole)

    mounts = [
        (MOUNT_PITCH_X / 2.0, MOUNT_PITCH_Y / 2.0),
        (MOUNT_PITCH_X / 2.0, -MOUNT_PITCH_Y / 2.0),
        (-MOUNT_PITCH_X / 2.0, MOUNT_PITCH_Y / 2.0),
        (-MOUNT_PITCH_X / 2.0, -MOUNT_PITCH_Y / 2.0),
    ]
    drills = (
        cq.Workplane("XY")
        .workplane(offset=PLATE_Z - 0.1)
        .pushPoints(mounts)
        .circle(MOUNT_D / 2.0)
        .extrude(PLATE_T + 0.2)
    )
    part = part.cut(drills)
    return part


def main() -> None:
    part = build()
    solid = part.val()
    bb = solid.BoundingBox()
    print(
        "bbox",
        round(bb.xlen, 3),
        round(bb.ylen, 3),
        round(bb.zlen, 3),
        "volume",
        round(solid.Volume(), 1),
        "valid",
        solid.isValid(),
    )
    step = OUT_DIR / "opora_s_rebrami.step"
    stl = OUT_DIR / "opora_s_rebrami.stl"
    cq.exporters.export(part, str(step))
    cq.exporters.export(part, str(stl))
    print("saved", step)
    print("saved", stl)


if __name__ == "__main__":
    main()
