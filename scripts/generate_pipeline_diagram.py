"""Generate a pipeline diagram PNG showing the 5 stages of the CHARGE data pipeline."""

import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
from matplotlib.patches import FancyBboxPatch
import numpy as np

fig, ax = plt.subplots(1, 1, figsize=(16, 10))
ax.set_xlim(0, 16)
ax.set_ylim(0, 10)
ax.axis("off")
fig.patch.set_facecolor("white")

# Colors
BLUE = "#2B5EA7"
LIGHT_BLUE = "#D6E4F0"
GREEN = "#4A8C3F"
LIGHT_GREEN = "#D9EDCF"
YELLOW_BG = "#FFF9C4"
YELLOW_BORDER = "#F9A825"
ORANGE_BG = "#FFE0B2"
ORANGE_BORDER = "#E65100"
GRAY = "#F5F5F5"
GRAY_BORDER = "#9E9E9E"
DARK = "#333333"
WHITE = "white"

def draw_box(x, y, w, h, label, sublabel=None, facecolor=LIGHT_BLUE, edgecolor=BLUE, fontsize=11, bold=True):
    box = FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0.15",
                         facecolor=facecolor, edgecolor=edgecolor, linewidth=2)
    ax.add_patch(box)
    weight = "bold" if bold else "normal"
    if sublabel:
        ax.text(x + w/2, y + h/2 + 0.15, label, ha="center", va="center",
                fontsize=fontsize, fontweight=weight, color=DARK)
        ax.text(x + w/2, y + h/2 - 0.2, sublabel, ha="center", va="center",
                fontsize=8, fontweight="normal", color="#666666", style="italic")
    else:
        ax.text(x + w/2, y + h/2, label, ha="center", va="center",
                fontsize=fontsize, fontweight=weight, color=DARK)

def draw_arrow(x1, y1, x2, y2, color=BLUE):
    ax.annotate("", xy=(x2, y2), xytext=(x1, y1),
                arrowprops=dict(arrowstyle="-|>", color=color, lw=2))

def draw_file(x, y, w, h, label, facecolor=GRAY, edgecolor=GRAY_BORDER):
    # File icon shape
    fold = 0.3
    verts = [
        (x, y), (x + w - fold, y), (x + w, y + fold), (x + w, y + h),
        (x, y + h), (x, y)
    ]
    from matplotlib.patches import Polygon
    poly = Polygon(verts, facecolor=facecolor, edgecolor=edgecolor, linewidth=1.5)
    ax.add_patch(poly)
    # Fold triangle
    fold_verts = [(x + w - fold, y), (x + w - fold, y + fold), (x + w, y + fold)]
    fold_poly = Polygon(fold_verts, facecolor=edgecolor, edgecolor=edgecolor, linewidth=1, alpha=0.3)
    ax.add_patch(fold_poly)
    ax.text(x + w/2, y + h/2, label, ha="center", va="center",
            fontsize=7.5, fontweight="normal", color=DARK, wrap=True)

# ── Title ──
ax.text(8, 9.6, "CHARGE Data Pipeline", ha="center", va="center",
        fontsize=18, fontweight="bold", color=BLUE)
ax.text(8, 9.2, "Client Fleet Data → CHARGE Model Input", ha="center", va="center",
        fontsize=11, color="#666666")

# ── Stage positions (left to right) ──
stage_y = 6.2
stage_h = 1.4
stage_w = 2.5
gap = 0.55

stages = [
    ("Stage 1", "Parse Client Data", "parse_client_data.py", LIGHT_BLUE, BLUE),
    ("Stage 2", "Generate\nEV Mapping", "manage_ev_mapping.py\ngenerate", LIGHT_BLUE, BLUE),
    ("Stage 3", "Analyst Review\n& Fill EVs", "(manual step)", LIGHT_GREEN, GREEN),
    ("Stage 4", "Apply\nEV Mapping", "manage_ev_mapping.py\napply", LIGHT_BLUE, BLUE),
    ("Stage 5", "Final CHARGE\nInput Ready", "(output validated)", LIGHT_GREEN, GREEN),
]

xs = []
for i, (num, label, script, fc, ec) in enumerate(stages):
    x = 0.5 + i * (stage_w + gap)
    xs.append(x)
    # Stage box
    box = FancyBboxPatch((x, stage_y), stage_w, stage_h, boxstyle="round,pad=0.15",
                         facecolor=fc, edgecolor=ec, linewidth=2.5)
    ax.add_patch(box)
    # Stage number
    ax.text(x + stage_w/2, stage_y + stage_h - 0.25, num, ha="center", va="center",
            fontsize=9, fontweight="bold", color=ec)
    # Label
    ax.text(x + stage_w/2, stage_y + stage_h/2 - 0.05, label, ha="center", va="center",
            fontsize=10, fontweight="bold", color=DARK)
    # Script
    ax.text(x + stage_w/2, stage_y + 0.2, script, ha="center", va="center",
            fontsize=7, fontweight="normal", color="#888888", style="italic")

# Arrows between stages
for i in range(len(xs) - 1):
    draw_arrow(xs[i] + stage_w, stage_y + stage_h/2, xs[i+1], stage_y + stage_h/2, color=BLUE)

# ── Input files (top) ──
file_y = 8.2
file_h = 0.7

draw_file(0.3, file_y, 2.6, file_h, "Client Data (.xlsx)\nfrom_client/", facecolor="#E3F2FD", edgecolor="#1565C0")
draw_arrow(1.6, file_y, xs[0] + stage_w/2, stage_y + stage_h, color="#1565C0")

draw_file(3.3, file_y, 2.3, file_h, "EV Library (.xlsx)\ninternal/", facecolor="#E3F2FD", edgecolor="#1565C0")
draw_arrow(4.45, file_y, xs[0] + stage_w/2 + 0.3, stage_y + stage_h, color="#1565C0")

draw_file(6.3, file_y, 2.3, file_h, "City Config (.yaml)\nconfig/", facecolor="#E8F5E9", edgecolor="#2E7D32")
draw_arrow(7.45, file_y, xs[0] + stage_w/2 + 0.5, stage_y + stage_h, color="#2E7D32")

draw_file(9.2, file_y, 2.6, file_h, "CHARGE Template (.xlsx)\nto_client/", facecolor="#E3F2FD", edgecolor="#1565C0")
draw_arrow(10.5, file_y, xs[0] + stage_w + 0.3, stage_y + stage_h, color="#1565C0")

# ── Intermediate files (bottom row) ──
mid_y = 4.0
mid_h = 0.8

# CHARGE input (after stage 1)
draw_file(xs[0] + 0.2, mid_y, 2.3, mid_h, "CHARGE_input_*.xlsx\n(yellow flags)", facecolor=YELLOW_BG, edgecolor=YELLOW_BORDER)
draw_arrow(xs[0] + stage_w/2, stage_y, xs[0] + 1.3, mid_y + mid_h, color=YELLOW_BORDER)
# Arrow from this file to stage 2
draw_arrow(xs[0] + 2.3, mid_y + mid_h/2, xs[1] + stage_w/2, stage_y, color=GRAY_BORDER)

# EV mapping (after stage 2)
draw_file(xs[1] + 0.2, mid_y, 2.3, mid_h, "ev_mapping_*.xlsx\n(yellow = to fill)", facecolor=YELLOW_BG, edgecolor=YELLOW_BORDER)
draw_arrow(xs[1] + stage_w/2, stage_y, xs[1] + 1.3, mid_y + mid_h, color=YELLOW_BORDER)
# Arrow to stage 3
draw_arrow(xs[1] + 2.3, mid_y + mid_h/2, xs[2] + stage_w/2, stage_y, color=GRAY_BORDER)

# Filled mapping (after stage 3)
draw_file(xs[2] + 0.2, mid_y, 2.3, mid_h, "ev_mapping_*.xlsx\n(analyst-filled)", facecolor=LIGHT_GREEN, edgecolor=GREEN)
draw_arrow(xs[2] + stage_w/2, stage_y, xs[2] + 1.3, mid_y + mid_h, color=GREEN)
# Arrow to stage 4
draw_arrow(xs[2] + 2.3, mid_y + mid_h/2, xs[3] + stage_w/2, stage_y, color=GRAY_BORDER)

# Updated CHARGE input (after stage 4)
draw_file(xs[3] + 0.2, mid_y, 2.3, mid_h, "CHARGE_input_*.xlsx\n(orange assumptions)", facecolor=ORANGE_BG, edgecolor=ORANGE_BORDER)
draw_arrow(xs[3] + stage_w/2, stage_y, xs[3] + 1.3, mid_y + mid_h, color=ORANGE_BORDER)
# Arrow to stage 5
draw_arrow(xs[3] + 2.3, mid_y + mid_h/2, xs[4] + stage_w/2, stage_y, color=GRAY_BORDER)

# Final output (after stage 5)
draw_file(xs[4] + 0.2, mid_y, 2.3, mid_h, "CHARGE_input_*.xlsx\n(validated & ready)", facecolor=LIGHT_GREEN, edgecolor=GREEN)
draw_arrow(xs[4] + stage_w/2, stage_y, xs[4] + 1.3, mid_y + mid_h, color=GREEN)

# ── Legend ──
legend_y = 1.8
legend_x = 1.0
ax.text(legend_x, legend_y + 1.2, "Legend", fontsize=11, fontweight="bold", color=DARK)

# Yellow
box_y = FancyBboxPatch((legend_x, legend_y + 0.5), 0.5, 0.4, boxstyle="round,pad=0.05",
                        facecolor=YELLOW_BG, edgecolor=YELLOW_BORDER, linewidth=2)
ax.add_patch(box_y)
ax.text(legend_x + 0.7, legend_y + 0.7, "Needs manual review (yellow highlight in Excel)",
        fontsize=9, va="center", color=DARK)

# Orange
box_o = FancyBboxPatch((legend_x, legend_y), 0.5, 0.4, boxstyle="round,pad=0.05",
                        facecolor=ORANGE_BG, edgecolor=ORANGE_BORDER, linewidth=2)
ax.add_patch(box_o)
ax.text(legend_x + 0.7, legend_y + 0.2, "Assumption filled by pipeline (orange highlight in Excel)",
        fontsize=9, va="center", color=DARK)

# Blue = automated
box_b = FancyBboxPatch((legend_x + 8, legend_y + 0.5), 0.5, 0.4, boxstyle="round,pad=0.05",
                        facecolor=LIGHT_BLUE, edgecolor=BLUE, linewidth=2)
ax.add_patch(box_b)
ax.text(legend_x + 8.7, legend_y + 0.7, "Automated step (script)",
        fontsize=9, va="center", color=DARK)

# Green = manual/complete
box_g = FancyBboxPatch((legend_x + 8, legend_y), 0.5, 0.4, boxstyle="round,pad=0.05",
                        facecolor=LIGHT_GREEN, edgecolor=GREEN, linewidth=2)
ax.add_patch(box_g)
ax.text(legend_x + 8.7, legend_y + 0.2, "Manual step / validated output",
        fontsize=9, va="center", color=DARK)

plt.tight_layout()
plt.savefig("output/assets/pipeline_diagram.png", dpi=200, bbox_inches="tight",
            facecolor="white", edgecolor="none")
print("Saved: output/assets/pipeline_diagram.png")
