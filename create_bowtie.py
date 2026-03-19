#!/usr/bin/env python3
"""
Classic Bowtie Method Analysis – Dropped Object / Lifting Operations
Outputs: bowtie_analysis.jpg  +  bowtie_analysis.pptx
"""

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
from matplotlib.patches import FancyBboxPatch, Circle
import numpy as np
from pptx import Presentation
from pptx.util import Inches

# ─── Canvas ───────────────────────────────────────────────────────────────────
FW, FH = 22.0, 13.2          # figure width / height in inches (≈ 16:9.6)
DPI = 150

fig, ax = plt.subplots(figsize=(FW, FH), dpi=DPI)
ax.set_xlim(0, FW)
ax.set_ylim(0, FH)
ax.axis("off")
fig.patch.set_facecolor("#F4F6FA")
ax.set_facecolor("#F4F6FA")

# ─── Palette ──────────────────────────────────────────────────────────────────
C_THREAT_BG  = "#1B3C8C"
C_THREAT_TXT = "#FFFFFF"
C_CONSQ_BG   = "#BB1111"
C_CONSQ_TXT  = "#FFFFFF"
C_BARR_BG    = "#FFFFFF"
C_BARR_TXT   = "#111111"
C_BARR_BDR   = "#333333"
C_LINE       = "#222222"
C_GATE       = "#111111"
C_EVT_RING   = "#CC3300"
C_EVT_CORE   = "#FF5500"
C_HAZ_YLW    = "#FFD000"
C_HAZ_BLK    = "#111111"
C_BG_L       = "#E6EBF8"   # left panel tint
C_BG_R       = "#F8E8E6"   # right panel tint

RISK = {
    "C": "#CC0000",   # Catastrophic
    "M": "#FF7700",   # Major
    "S": "#DDBB00",   # Significant
    "L": "#007700",   # Low
    "B": "#0055CC",   # Benchmark
}

# ─── Layout ───────────────────────────────────────────────────────────────────
LEGEND_H   = 1.45           # height reserved at bottom for legend strip
Y_FLOOR    = LEGEND_H + 0.25  # lowest y for diagram elements
Y_CEIL     = FH - 0.55      # highest y (below title row)

CX         = FW / 2         # top-event x centre
CY         = (Y_FLOOR + Y_CEIL) / 2  # top-event y centre

R_OUTER    = 1.12           # outer ring radius
R_INNER    = 0.90           # core circle radius

THREAT_X   = 0.18           # threat box left edge
THREAT_W   = 2.40           # threat box width
THREAT_H   = 0.80

CONSQ_W    = 2.55           # consequence box width
CONSQ_X    = FW - 0.18 - CONSQ_W
CONSQ_H    = 0.85

BARR_W     = 2.10           # barrier box width
BARR_H     = 0.54

GATE_SZ    = 0.15           # gate hourglass half-size

# ─── Data ────────────────────────────────────────────────────────────────────
threats = [
    ("Structural\nfailure of crane",
     ["Pre-lift inspection\n& crane certification"]),
    ("Load too heavy\n(overloading)",
     ["Overload protection\ndevice (auto cut-off)",
      "Verify SWL manifest\nbefore lift"]),
    ("Incorrect loading\n/ rigging",
     ["Lift stability assessment\nby appointed person"]),
    ("Adverse weather\n(strong winds)",
     ["Real-time weather monitor\n— stop lift if exceeded"]),
    ("Snagging of\ngear / load",
     ["Use lifting plan\n(route & clearance)",
      "Banksman for blind lifts\n& CCTV coverage"]),
    ("Operator error /\noverextension",
     ["Verify operator competency\n& crane licence",
      "CCTV monitoring\nof lift zone"]),
]

# (label, [(risk_code, colour), …], [recovery barriers])
consequences = [
    ("Personnel struck\nby object",
     [("C", RISK["C"]), ("C", RISK["C"]), ("B", RISK["B"])],
     ["PA warnings to\nall personnel",
      "Enforce exclusion zone\naround lift area"]),
    ("Object lost\nat sea",
     [("C", RISK["C"]), ("M", RISK["M"]), ("L", RISK["L"])],
     ["Lifting plan with\nenvironmental controls"]),
    ("Object impacts\nground / deck",
     [("C", RISK["C"]), ("M", RISK["M"]), ("S", RISK["S"])],
     ["Exclusion zone\n+ emergency response"]),
    ("Object strikes\nlive equipment",
     [("C", RISK["C"]), ("M", RISK["M"]), ("L", RISK["L"])],
     ["Isolate vulnerable\nequipment before lift",
      "Emergency shutdown\nprocedure"]),
]

# ─── Helpers ──────────────────────────────────────────────────────────────────

def rounded_box(ax, x, y, w, h, text, bg, fg, bdr,
                fs=8.0, bold=False, zo=4, rad=0.12, lw=1.4):
    ax.add_patch(FancyBboxPatch(
        (x, y), w, h,
        boxstyle=f"round,pad=0,rounding_size={rad}",
        linewidth=lw, edgecolor=bdr, facecolor=bg, zorder=zo
    ))
    ax.text(x + w / 2, y + h / 2, text,
            ha="center", va="center", fontsize=fs,
            color=fg, fontweight="bold" if bold else "normal",
            multialignment="center", linespacing=1.3, zorder=zo + 1)


def draw_gate(ax, cx, cy, sz=GATE_SZ, zo=6):
    """Hourglass / bowtie gate symbol = two filled triangles."""
    for sign in (+1, -1):
        ax.add_patch(plt.Polygon(
            [[cx - sz, cy + sign * sz * 1.25],
             [cx + sz, cy + sign * sz * 1.25],
             [cx,      cy]],
            closed=True, facecolor=C_GATE, edgecolor=C_GATE,
            zorder=zo, linewidth=0
        ))


def line_point(x1, y1, x2, y2, t):
    """Point at parametric fraction t along line (x1,y1)→(x2,y2)."""
    return x1 + t * (x2 - x1), y1 + t * (y2 - y1)


def draw_line(ax, x1, y1, x2, y2, lw=1.6, zo=2):
    ax.plot([x1, x2], [y1, y2], color=C_LINE, lw=lw,
            zorder=zo, solid_capstyle="round")


def risk_squares(ax, cx, y_bottom, ratings, sq=0.22, gap=0.07):
    total = len(ratings) * sq + (len(ratings) - 1) * gap
    sx = cx - total / 2
    for code, color in ratings:
        ax.add_patch(FancyBboxPatch(
            (sx, y_bottom - sq - 0.05), sq, sq,
            boxstyle="square,pad=0",
            linewidth=0.8, edgecolor="white", facecolor=color, zorder=6
        ))
        ax.text(sx + sq / 2, y_bottom - sq / 2 - 0.05, code,
                ha="center", va="center", fontsize=5.5,
                color="white", fontweight="bold", zorder=7)
        sx += sq + gap


# ─── Y positions ─────────────────────────────────────────────────────────────
def ys(n, lo, hi):
    return list(np.linspace(lo, hi, n)) if n > 1 else [(lo + hi) / 2]


threat_ys = ys(len(threats),      Y_FLOOR + 0.5, Y_CEIL - 0.3)
consq_ys  = ys(len(consequences), Y_FLOOR + 1.0, Y_CEIL - 0.8)

# ─── Background panels ───────────────────────────────────────────────────────
mid = CX
ax.add_patch(FancyBboxPatch(
    (0.05, LEGEND_H + 0.05), mid - 0.1, FH - LEGEND_H - 0.1,
    boxstyle="round,pad=0,rounding_size=0.2",
    linewidth=0, facecolor=C_BG_L, alpha=0.55, zorder=0
))
ax.add_patch(FancyBboxPatch(
    (mid + 0.05, LEGEND_H + 0.05), FW - mid - 0.1, FH - LEGEND_H - 0.1,
    boxstyle="round,pad=0,rounding_size=0.2",
    linewidth=0, facecolor=C_BG_R, alpha=0.55, zorder=0
))

# ─── Column headers ───────────────────────────────────────────────────────────
hdr_y = Y_CEIL + 0.22
ax.text(THREAT_X + THREAT_W / 2, hdr_y, "THREATS",
        ha="center", va="center", fontsize=11,
        color="#1B3C8C", fontweight="bold")
ax.text(CX, hdr_y, "TOP EVENT",
        ha="center", va="center", fontsize=11,
        color="#AA2200", fontweight="bold")
ax.text(CONSQ_X + CONSQ_W / 2, hdr_y, "CONSEQUENCES",
        ha="center", va="center", fontsize=11,
        color="#BB1111", fontweight="bold")
ax.text(THREAT_X + THREAT_W + (CX - R_OUTER - THREAT_X - THREAT_W) / 2,
        hdr_y, "PREVENTION BARRIERS",
        ha="center", va="center", fontsize=9.5,
        color="#333366", fontweight="bold", alpha=0.8)
ax.text(CX + R_OUTER + (CONSQ_X - CX - R_OUTER) / 2,
        hdr_y, "RECOVERY BARRIERS",
        ha="center", va="center", fontsize=9.5,
        color="#661111", fontweight="bold", alpha=0.8)

# ─── Hazard ID box ───────────────────────────────────────────────────────────
haz_w, haz_h = 2.8, 0.82
ax.add_patch(FancyBboxPatch(
    (CX - haz_w / 2, Y_CEIL + 0.55), haz_w, haz_h,
    boxstyle="round,pad=0,rounding_size=0.10",
    linewidth=2.5, edgecolor=C_HAZ_BLK, facecolor=C_HAZ_YLW, zorder=3
))
ax.text(CX, Y_CEIL + 0.55 + haz_h * 0.64,
        "WBT-H.03  Lifting Operations",
        ha="center", va="center", fontsize=8.8,
        color=C_HAZ_BLK, fontweight="bold", zorder=4)
ax.text(CX, Y_CEIL + 0.55 + haz_h * 0.26,
        "Hazard: Dropped Object",
        ha="center", va="center", fontsize=8.0,
        color=C_HAZ_BLK, zorder=4)

# ─── Top Event circle ────────────────────────────────────────────────────────
ax.add_patch(Circle((CX, CY), R_OUTER,
                    facecolor=C_EVT_RING, edgecolor=C_HAZ_BLK,
                    linewidth=2, zorder=4))
ax.add_patch(Circle((CX, CY), R_INNER,
                    facecolor=C_EVT_CORE, edgecolor="none", zorder=5))
ax.text(CX, CY + 0.30, "TOP EVENT", ha="center", va="center",
        fontsize=9.5, color="white", fontweight="bold", zorder=6)
ax.text(CX, CY - 0.18, "Dropped", ha="center", va="center",
        fontsize=8.5, color="white", zorder=6)
ax.text(CX, CY - 0.52, "Object", ha="center", va="center",
        fontsize=8.5, color="white", zorder=6)

# ─── THREAT side ─────────────────────────────────────────────────────────────
x_t_right  = THREAT_X + THREAT_W
x_c_left   = CX - R_OUTER

for ti, (label, barriers) in enumerate(threats):
    ty = threat_ys[ti]
    rounded_box(ax, THREAT_X, ty - THREAT_H / 2, THREAT_W, THREAT_H,
                label, C_THREAT_BG, C_THREAT_TXT, "#0D2060",
                fs=8.0, bold=True)

    draw_line(ax, x_t_right, ty, x_c_left, CY)

    nb = len(barriers)
    fracs = np.linspace(0.28, 0.68, nb) if nb > 1 else [0.48]

    for frac, blabel in zip(fracs, barriers):
        # Barrier centre exactly on the line
        bx, by = line_point(x_t_right, ty, x_c_left, CY, frac)
        # Gates on the line, just inside each barrier edge
        g1x, g1y = line_point(x_t_right, ty, x_c_left, CY, frac - 0.07)
        g2x, g2y = line_point(x_t_right, ty, x_c_left, CY, frac + 0.07)

        draw_gate(ax, g1x, g1y)
        draw_gate(ax, g2x, g2y)
        rounded_box(ax, bx - BARR_W / 2, by - BARR_H / 2,
                    BARR_W, BARR_H, blabel,
                    C_BARR_BG, C_BARR_TXT, C_BARR_BDR,
                    fs=7.2, zo=5, rad=0.08, lw=1.2)

# ─── CONSEQUENCE side ─────────────────────────────────────────────────────────
x_c_right = CX + R_OUTER
x_cq_left = CONSQ_X

for ci, (label, ratings, barriers) in enumerate(consequences):
    cy_pos = consq_ys[ci]
    rounded_box(ax, CONSQ_X, cy_pos - CONSQ_H / 2, CONSQ_W, CONSQ_H,
                label, C_CONSQ_BG, C_CONSQ_TXT, "#880000",
                fs=8.0, bold=True)
    risk_squares(ax, CONSQ_X + CONSQ_W / 2, cy_pos - CONSQ_H / 2, ratings)

    draw_line(ax, x_c_right, CY, x_cq_left, cy_pos)

    nb = len(barriers)
    fracs = np.linspace(0.28, 0.68, nb) if nb > 1 else [0.48]

    for frac, blabel in zip(fracs, barriers):
        bx, by = line_point(x_c_right, CY, x_cq_left, cy_pos, frac)
        g1x, g1y = line_point(x_c_right, CY, x_cq_left, cy_pos, frac - 0.07)
        g2x, g2y = line_point(x_c_right, CY, x_cq_left, cy_pos, frac + 0.07)

        draw_gate(ax, g1x, g1y)
        draw_gate(ax, g2x, g2y)
        rounded_box(ax, bx - BARR_W / 2, by - BARR_H / 2,
                    BARR_W, BARR_H, blabel,
                    C_BARR_BG, C_BARR_TXT, C_BARR_BDR,
                    fs=7.2, zo=5, rad=0.08, lw=1.2)

# ─── Legend strip (bottom) ────────────────────────────────────────────────────
ax.axhline(y=LEGEND_H, xmin=0.01, xmax=0.99, color="#AAAAAA", lw=0.9)
ax.add_patch(FancyBboxPatch(
    (0.05, 0.05), FW - 0.10, LEGEND_H - 0.08,
    boxstyle="round,pad=0,rounding_size=0.15",
    linewidth=0, facecolor="#EAEAEA", alpha=0.8, zorder=0
))

# Symbol legend
sym_items = [
    (C_THREAT_BG,  "Threat / Cause"),
    (C_BARR_BG,    "Prevention / Recovery Barrier"),
    (C_EVT_CORE,   "Top Event"),
    (C_CONSQ_BG,   "Consequence"),
]
LEG_X0 = 0.55
LEG_Y  = LEGEND_H * 0.70
sq_w, sq_h = 0.38, 0.25
col_gap = 3.55

ax.text(LEG_X0, LEG_Y + 0.42, "LEGEND", fontsize=8.5, fontweight="bold",
        color="#333333", va="bottom", ha="left")
for i, (col, lbl) in enumerate(sym_items):
    lx = LEG_X0 + i * col_gap
    ax.add_patch(FancyBboxPatch(
        (lx, LEG_Y), sq_w, sq_h,
        boxstyle="round,pad=0,rounding_size=0.04",
        linewidth=1, edgecolor="#444444", facecolor=col, zorder=8
    ))
    ax.text(lx + sq_w + 0.15, LEG_Y + sq_h / 2, lbl,
            fontsize=7.8, color="#333333", va="center", ha="left", zorder=8)

# Gate symbol in legend
gate_lx = LEG_X0 + 4 * col_gap
gate_ly = LEG_Y + sq_h / 2
draw_gate(ax, gate_lx + 0.18, gate_ly, sz=0.11)
ax.text(gate_lx + 0.44, gate_ly, "Barrier Gate (control point)",
        fontsize=7.8, color="#333333", va="center", ha="left", zorder=8)

# Risk rating row
risk_x0 = LEG_X0
risk_y  = LEGEND_H * 0.22
ax.text(risk_x0, risk_y + 0.32, "Risk Rating squares  (left = Inherent risk → right = Residual risk):",
        fontsize=7.5, color="#555555", va="bottom")
rleg = [("C", RISK["C"], "Catastrophic"), ("M", RISK["M"], "Major"),
        ("S", RISK["S"], "Significant"),  ("L", RISK["L"], "Low"),
        ("B", RISK["B"], "Benchmark")]
for i, (code, col, desc) in enumerate(rleg):
    rx = risk_x0 + i * 2.20
    sq = 0.24
    ax.add_patch(FancyBboxPatch(
        (rx, risk_y), sq, sq,
        boxstyle="square,pad=0", linewidth=0.8,
        edgecolor="#555555", facecolor=col, zorder=8
    ))
    ax.text(rx + sq / 2, risk_y + sq / 2, code,
            ha="center", va="center", fontsize=6, color="white",
            fontweight="bold", zorder=9)
    ax.text(rx + sq / 2, risk_y - 0.12, desc,
            ha="center", va="top", fontsize=6.2, color="#444444", zorder=8)

# Footer
ax.text(FW - 0.25, 0.20,
        "Bowtie Analysis  |  WBT-H.03 Lifting Operations  |  T+T HSW Team  |  March 2026",
        ha="right", va="center", fontsize=7.5, color="#888888")

# ─── Output ───────────────────────────────────────────────────────────────────
JPG_PATH  = "/home/user/Claudio/bowtie_analysis.jpg"
PPTX_PATH = "/home/user/Claudio/bowtie_analysis.pptx"

plt.tight_layout(pad=0.1)
fig.savefig(JPG_PATH, dpi=DPI, bbox_inches="tight",
            facecolor=fig.get_facecolor(), format="jpeg")
print(f"Saved: {JPG_PATH}")

prs = Presentation()
prs.slide_width  = Inches(FW)
prs.slide_height = Inches(FH)
slide = prs.slides.add_slide(prs.slide_layouts[6])
slide.shapes.add_picture(JPG_PATH, Inches(0), Inches(0),
                         width=Inches(FW), height=Inches(FH))
prs.save(PPTX_PATH)
print(f"Saved: {PPTX_PATH}")
