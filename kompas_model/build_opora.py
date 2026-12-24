#!/usr/bin/env python3
"""Build the support part from the two orthographic views.

Written dimensions are used. The screenshot itself is not to vertical scale.
"""

from pathlib import Path

import cadquery as cq

OUT_DIR = Path(__file__).resolve().parent

# Plate
PLATE = 100.0
PLATE_H = 30.0
CORNER_R = 10.0

# Upper body
COL_D = 40.0
FLANGE_D = 60.0
FLANGE_H = 20.0
TOTAL_H = 80.0
COL_TOP = TOTAL_H - FLANGE_H  # 60

# Recesses and holes
RING_OUTER = 80.0
RING_DEPTH = 15.0
BORE_D = 40.0
BORE_DEPTH = 15.0
HOLE_D = 25.0
POCKET = 30.0
POCKET_DEPTH = 15.0

MOUNT_D = 6.0
CBORE_D = 16.0
CBORE_DEPTH = 10.0
MOUNT_PITCH = 80.0

RIB_T = 12.0
RIB_OUTER = 50.0


def build() -> cq.Workplane:
    base = cq.Workplane("XY").box(PLATE, PLATE, PLATE_H, centered=(True, True, False))
    base = base.edges("|Z").fillet(CORNER_R)

    # Annular recess on the plate: outer circle phi80, inner edge under the flange phi60.
    ring = (
        cq.Workplane("XY")
        .workplane(offset=PLATE_H - RING_DEPTH)
        .circle(RING_OUTER / 2.0)
        .circle(FLANGE_D / 2.0)
        .extrude(RING_DEPTH + 0.2)
    )
    base = base.cut(ring)

    # Central bore phi40, depth 15, and the phi25 hole down to the same floor.
    bore = (
        cq.Workplane("XY")
        .workplane(offset=PLATE_H - BORE_DEPTH)
        .circle(BORE_D / 2.0)
        .extrude(BORE_DEPTH + 0.2)
    )
    base = base.cut(bore)

    column = (
        cq.Workplane("XY")
        .workplane(offset=PLATE_H)
        .circle(COL_D / 2.0)
        .extrude(COL_TOP - PLATE_H)
    )
    flange = (
        cq.Workplane("XY")
        .workplane(offset=COL_TOP)
        .circle(FLANGE_D / 2.0)
        .extrude(FLANGE_H)
    )

    # Rib profile follows the front view: top of the flange out to the plate edge.
    rib_profile = [
        (COL_D / 2.0 - 0.4, PLATE_H),
        (RIB_OUTER, PLATE_H),
        (FLANGE_D / 2.0, TOTAL_H),
        (COL_D / 2.0 - 0.4, TOTAL_H),
    ]
    rib_x = (
        cq.Workplane("XZ")
        .polyline(rib_profile)
        .close()
        .extrude(RIB_T / 2.0, both=True)
    )
    rib_y = rib_x.rotate((0, 0, 0), (0, 0, 1), 90)
    rib_x_neg = rib_x.rotate((0, 0, 0), (0, 0, 1), 180)
    rib_y_neg = rib_x.rotate((0, 0, 0), (0, 0, 1), 270)

    part = base.union(column).union(flange)
    for rib in (rib_x, rib_y, rib_x_neg, rib_y_neg):
        part = part.union(rib)

    pocket = (
        cq.Workplane("XY")
        .workplane(offset=TOTAL_H - POCKET_DEPTH)
        .rect(POCKET, POCKET)
        .extrude(POCKET_DEPTH + 0.2)
    )
    part = part.cut(pocket)

    through = (
        cq.Workplane("XY")
        .workplane(offset=PLATE_H - BORE_DEPTH)
        .circle(HOLE_D / 2.0)
        .extrude(TOTAL_H - (PLATE_H - BORE_DEPTH) + 0.2)
    )
    part = part.cut(through)

    mounts = [
        (MOUNT_PITCH / 2.0, MOUNT_PITCH / 2.0),
        (MOUNT_PITCH / 2.0, -MOUNT_PITCH / 2.0),
        (-MOUNT_PITCH / 2.0, MOUNT_PITCH / 2.0),
        (-MOUNT_PITCH / 2.0, -MOUNT_PITCH / 2.0),
    ]
    part = (
        part.faces("<Z")
        .workplane()
        .pushPoints(mounts)
        .cboreHole(MOUNT_D, CBORE_D, CBORE_DEPTH)
    )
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
    )
    step = OUT_DIR / "opora_po_vidam.step"
    stl = OUT_DIR / "opora_po_vidam.stl"
    cq.exporters.export(part, str(step))
    cq.exporters.export(part, str(stl))
    print("saved", step)
    print("saved", stl)


if __name__ == "__main__":
    main()
