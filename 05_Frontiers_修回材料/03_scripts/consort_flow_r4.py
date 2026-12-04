#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""CONSORT three-arm person-level participant flow diagram (Reviewer 4 revision).

Follows unique participants cleanly from enrollment to analysis:
  - 80 unique participants assessed/randomized (control 29, active 22, sham 29)
  - 3 discontinued early before week 4 (0 control, 1 active, 2 sham; early hospital discharge)
  - 77 assessed at week 4 and analyzed (control 29, active 21, sham 27; 1 record per participant)

Database deduplication (85 initial spreadsheet rows / 82 week-4 rows -> 5 duplicate active-arm
rows removed and 1 misfiled sham record placed in sham) is reported separately in the Figure 1
legend, Methods, and Supplementary Table S1 so the main CONSORT diagram remains uncluttered.
"""

from __future__ import annotations

import json
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
from matplotlib import font_manager as fm
import matplotlib.pyplot as plt
from matplotlib.patches import FancyArrowPatch, Rectangle

ROOT = Path(__file__).resolve().parents[1]
RESULTS_JSON = ROOT / "05_results" / "recomputed_results_r4.json"
OUT_DIR = ROOT / "02_figures"

INK = "#000000"

# Use Arial/Helvetica (sans-serif) with Type 42 vector fonts
for candidate in [
    "/System/Library/Fonts/Supplemental/Arial.ttf",
    "/System/Library/Fonts/Supplemental/Arial Bold.ttf",
    "/System/Library/Fonts/Supplemental/Arial Italic.ttf",
    "/System/Library/Fonts/Supplemental/Arial Bold Italic.ttf",
]:
    p = Path(candidate)
    if p.exists():
        fm.fontManager.addfont(str(p))

matplotlib.rcParams.update(
    {
        "font.family": "sans-serif",
        "font.sans-serif": ["Arial", "Helvetica", "DejaVu Sans"],
        "font.size": 9,
        "pdf.fonttype": 42,
        "ps.fonttype": 42,
        "axes.unicode_minus": False,
    }
)


def box(ax, cx, cy, w, h, text, *, fontsize=8.4, weight="normal"):
    ax.add_patch(
        Rectangle(
            (cx - w / 2, cy - h / 2),
            w,
            h,
            linewidth=1.1,
            edgecolor=INK,
            facecolor="white",
            zorder=2,
        )
    )
    ax.text(
        cx,
        cy,
        text,
        ha="center",
        va="center",
        fontsize=fontsize,
        color=INK,
        fontweight=weight,
        linespacing=1.35,
        zorder=3,
    )
    return {
        "cx": cx,
        "cy": cy,
        "w": w,
        "h": h,
        "top": cy + h / 2,
        "bottom": cy - h / 2,
        "left": cx - w / 2,
        "right": cx + w / 2,
    }


def arrow(ax, x1, y1, x2, y2, *, lw=1.1):
    ax.add_patch(
        FancyArrowPatch(
            (x1, y1),
            (x2, y2),
            arrowstyle="-|>",
            mutation_scale=10,
            linewidth=lw,
            color=INK,
            shrinkA=0,
            shrinkB=0,
            joinstyle="miter",
            zorder=1,
        )
    )


def build_figure(flow: dict) -> plt.Figure:
    alloc = flow["unique_allocated"]
    disc = flow["discontinued_early_no_week4"]
    ana = flow["week4_completers_analyzed"]

    assert flow["unique_randomized"] == sum(alloc.values()) == 80
    assert disc["total"] == sum(disc[k] for k in ("control", "active", "sham")) == 3
    assert ana["total"] == sum(ana[k] for k in ("control", "active", "sham")) == 77
    for k in ("control", "active", "sham"):
        assert alloc[k] - disc[k] == ana[k]

    fig, ax = plt.subplots(figsize=(8.4, 6.6), dpi=600)
    ax.set_xlim(-1.1, 10.6)
    ax.set_ylim(5.4, 13.1)
    ax.set_aspect("equal")
    ax.axis("off")

    xs = (2.10, 5.05, 8.00)  # control / active / sham
    aw = 2.70
    cw = 3.75
    mcx = xs[1]

    # Enrollment
    assessed = box(
        ax,
        mcx,
        12.45,
        cw,
        0.74,
        f"Assessed for eligibility\n(n={flow['unique_randomized']} unique participants)*",
        fontsize=9.0,
    )
    excluded = box(
        ax,
        9.15,
        12.45,
        2.55,
        0.74,
        "Excluded before\nrandomization (n=0)",
        fontsize=8.3,
    )
    arrow(ax, assessed["right"], 12.45, excluded["left"], 12.45)

    randomized = box(
        ax,
        mcx,
        11.20,
        cw,
        0.64,
        f"Randomized (n={flow['unique_randomized']} unique participants)",
        fontsize=9.0,
        weight="bold",
    )
    arrow(ax, mcx, assessed["bottom"], mcx, randomized["top"])

    # Allocation
    rail_y = 10.55
    arrow(ax, mcx, randomized["bottom"], mcx, rail_y)
    ax.plot([xs[0], xs[2]], [rail_y, rail_y], color=INK, lw=1.1, solid_capstyle="butt", zorder=1)

    alloc_texts = [
        f"Allocated to routine\ncare (control) (n={alloc['control']})\nReceived allocated care\n(n={alloc['control']})",
        f"Allocated to active\nHD-tDCS (n={alloc['active']})\nReceived allocated\nintervention (n={alloc['active']})",
        f"Allocated to sham\nHD-tDCS (n={alloc['sham']})\nReceived allocated\nintervention (n={alloc['sham']})",
    ]
    alloc_top = rail_y - 0.32
    alloc_h = 1.48
    alloc_boxes = []
    for x, t in zip(xs, alloc_texts):
        arrow(ax, x, rail_y, x, alloc_top)
        alloc_boxes.append(box(ax, x, alloc_top - alloc_h / 2, aw, alloc_h, t, fontsize=8.2))

    # Follow-up
    follow_texts = [
        "Discontinued early (n=0)\nNo week-4 cognitive\nassessment (n=0)",
        f"Discontinued early (n={disc['active']}; early\nhospital discharge before 14\nsessions; no week-4 assessment)",
        f"Discontinued early (n={disc['sham']}; early\nhospital discharge before 14\nsessions; no week-4 assessment)",
    ]
    follow_top = alloc_top - alloc_h - 0.38
    follow_h = 1.24
    follow_boxes = []
    for x, ab, t in zip(xs, alloc_boxes, follow_texts):
        arrow(ax, x, ab["bottom"], x, follow_top)
        follow_boxes.append(box(ax, x, follow_top - follow_h / 2, aw, follow_h, t, fontsize=7.9))

    # Analysis
    ana_top = follow_top - follow_h - 0.38
    ana_h = 0.88
    ana_boxes = []
    for x, fb, k in zip(xs, follow_boxes, ("control", "active", "sham")):
        arrow(ax, x, fb["bottom"], x, ana_top)
        ana_boxes.append(
            box(
                ax,
                x,
                ana_top - ana_h / 2,
                aw,
                ana_h,
                f"Assessed at week 4 and\nanalyzed (n={ana[k]})\n(1 record per participant)",
                fontsize=8.3,
                weight="bold",
            )
        )

    # Left stage labels
    stages = {
        "Enrollment": (assessed["cy"] + randomized["cy"]) / 2,
        "Allocation": alloc_boxes[0]["cy"],
        "Follow-up": follow_boxes[0]["cy"],
        "Analysis": ana_boxes[0]["cy"],
    }
    for label, sy in stages.items():
        ax.text(-0.98, sy, label, ha="left", va="center", fontsize=9.6, fontweight="bold", color=INK)

    fig.subplots_adjust(left=0.01, right=0.99, top=0.99, bottom=0.01)
    return fig


def main() -> None:
    data = json.loads(RESULTS_JSON.read_text(encoding="utf-8"))
    flow = data["r4_sample_flow_person_level"]
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    fig = build_figure(flow)
    png = OUT_DIR / "Figure1_CONSORT_flowchart.png"
    pdf = OUT_DIR / "Figure1_CONSORT_flowchart.pdf"
    fig.savefig(png, dpi=600, facecolor="white", bbox_inches="tight", pad_inches=0.08)
    fig.savefig(pdf, facecolor="white", bbox_inches="tight", pad_inches=0.08)
    plt.close(fig)

    from PIL import Image
    with Image.open(png) as im:
        w, h = im.size
    print(f"Wrote {png} ({w}x{h}px)")
    print(f"Wrote {pdf}")


if __name__ == "__main__":
    main()
