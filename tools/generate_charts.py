#!/usr/bin/env python3
"""
generate_charts.py  –  RF Ticket Charts — Orange employee style
================================================================
13 charts total:

  ── Unchanged (5) ────────────────────────────────────────────────────────────
  critique_par_presta.png    — Critical: grouped bar+lollipop (weeks × providers)
  nc_par_presta.png          — Non-Critical: same
  critique_agrege.png        — Critical aggregated (3 providers summed)
  nc_agrege.png              — Non-Critical aggregated
  tmc_radio.png              — TMC Radio: Critical + NonCritical side-by-side

  ── TMC Radio split — zoom-in (2 new) ────────────────────────────────────────
  tmc_radio_critique.png     — TMC Radio Critical only
  tmc_radio_nc.png           — TMC Radio Non-Critical only

  ── Per-team weekly bar — Version A standard scale (3 redesigned) ─────────────
  BTScom_weekly_bar.png      — orange backlog, grey BG, dotted grid
  Nomatis_weekly_bar.png
  Circet_weekly_bar.png

  ── Per-team weekly bar — Version B zoom / A/B test (3 new) ──────────────────
  BTScom_weekly_zoom.png     — same colours, Y-axis scaled to IN/OUT so movement
  Nomatis_weekly_zoom.png      is clearly visible; backlog bar clipped + labeled
  Circet_weekly_zoom.png
"""

import argparse
import json
import os

import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
from matplotlib.lines import Line2D
import matplotlib.patheffects as path_effects
import numpy as np
import openpyxl
from openpyxl.drawing.image import Image as XLImage

# ── Palette A: light / lollipop charts (unchanged) ────────────────────────────
BG      = '#FFFFFF'
PANEL   = '#FAFAFA'
GRID    = '#E8E8E8'
TEXT    = '#1A1A1A'
SUBTEXT = '#666666'

PRESTA_COLORS = {
    'BTScom':  '#D94F4F',
    'Circet':  '#6B5FCF',
    'Nomatis': '#29A69A',
}
IN_C       = '#15803D'   # Dark Emerald Green — high contrast on white & blue
OUT_C      = '#C0392B'
AGG_C      = '#2980B9'
TMC_CRIT_C = '#C0392B'
TMC_NC_C   = '#2980B9'

# ── Palette B: per-team weekly charts — Official "Avancement TTs SD" style ──────
# Backlog  : Orange/Rust
# New (IN) : Muted Grey-Blue/Purple
# Cleared  : Light Blue (extends below y=0)
TEAM_BG      = '#FFFFFF'   # White background
TEAM_ORANGE  = '#FF8000'   # Vivid Orange — Backlog
TEAM_NEW     = '#8496B0'   # Muted Grey-Blue/Purple — New (IN)
TEAM_CLEARED = '#305CDE'   # Royal Blue — Cleared (OUT)

PRESTA = ['BTScom', 'Nomatis', 'Circet']


# ── Axis helpers ───────────────────────────────────────────────────────────────

def _light_ax(ax):
    """Light white background, no Y-axis (values on bars)."""
    ax.set_facecolor(PANEL)
    ax.tick_params(colors=TEXT, labelsize=11, length=0)
    for sp in ('left', 'right', 'top'):
        ax.spines[sp].set_visible(False)
    ax.spines['bottom'].set_color(GRID)
    ax.yaxis.grid(True, color=GRID, linewidth=0.5, zorder=0)
    ax.set_axisbelow(True)
    ax.yaxis.set_visible(False)


def _team_ax(ax):
    """Official Orange style: white background, no Y-axis, no gridlines, no spines."""
    ax.set_facecolor(TEAM_BG)
    ax.tick_params(colors='#1A1A1A', labelsize=12, length=0)
    for sp in ('left', 'right', 'top', 'bottom'):
        ax.spines[sp].set_visible(False)
    ax.yaxis.set_visible(False)


def save(fig, outdir, name):
    os.makedirs(outdir, exist_ok=True)
    path = os.path.join(outdir, name)
    fig.savefig(path, dpi=150, bbox_inches='tight', facecolor=fig.get_facecolor())
    plt.close(fig)
    print(f'  ✓ {name}')
    return path


# ── Data loading ───────────────────────────────────────────────────────────────

def load(json_path):
    raw   = json.load(open(json_path, encoding='utf-8'))
    weeks = [d['week'] for d in raw]
    all_p = PRESTA + ['TMC-Radio']
    bl = {p: {'Critical': [], 'NonCritical': [], 'Total': []} for p in all_p}
    inn = {p: {'Critical': [], 'NonCritical': [], 'Total': []} for p in all_p}
    out = {p: {'Critical': [], 'NonCritical': [], 'Total': []} for p in all_p}
    for d in raw:
        for p in all_p:
            for cat in ('Critical', 'NonCritical'):
                k = f'{p}_{cat}'
                bl [p][cat].append(d.get(f'{k}_backlog', 0))
                inn[p][cat].append(d.get(f'{k}_in',      0))
                out[p][cat].append(d.get(f'{k}_out',     0))
            bl [p]['Total'].append(bl [p]['Critical'][-1] + bl [p]['NonCritical'][-1])
            inn[p]['Total'].append(inn[p]['Critical'][-1] + inn[p]['NonCritical'][-1])
            out[p]['Total'].append(out[p]['Critical'][-1] + out[p]['NonCritical'][-1])
    return weeks, bl, inn, out


# ══════════════════════════════════════════════════════════════════════════════
#  SECTION 1 — Unchanged charts (lollipop style, white background)
# ══════════════════════════════════════════════════════════════════════════════

def chart_lollipop_par_presta(weeks, bl, inn, out, outdir, criticality='Critical'):
    """
    Weeks on X-axis; BTScom / Circet / Nomatis as sub-groups within each week.
    Bars = backlog (semi-transparent). Pins from y=0 = IN (up) / OUT (down).
    Pins drawn on top of bars so they appear inside them.
    """
    n_w   = len(weeks)
    plist = ['BTScom', 'Circet', 'Nomatis']
    bar_w   = 0.20
    grp_gap = 0.35
    slot_w  = len(plist) * bar_w + grp_gap
    p_offsets    = np.array([-bar_w, 0.0, bar_w])
    week_centers = np.arange(n_w) * slot_w
    all_bk  = [bl[p][criticality][wi] for p in plist for wi in range(n_w)]
    y_max   = max(all_bk) if all_bk else 100
    lbl_off = max(y_max * 0.018, 4)
    fig_w = max(12, slot_w * n_w * 2.8)
    fig, ax = plt.subplots(figsize=(fig_w, 7))
    fig.patch.set_facecolor(BG)
    _light_ax(ax)
    legend_handles = []
    for pi, presta in enumerate(plist):
        c    = PRESTA_COLORS[presta]
        xpos = week_centers + p_offsets[pi]
        bk = np.array([bl[presta][criticality][wi]  for wi in range(n_w)])
        iv = np.array([inn[presta][criticality][wi] for wi in range(n_w)])
        ov = np.array([out[presta][criticality][wi] for wi in range(n_w)])
        ax.bar(xpos, bk, width=bar_w * 0.88, color=c, alpha=0.38, zorder=3)
        for xi, bval, ival, oval in zip(xpos, bk, iv, ov):
            if bval > 0:
                ax.text(xi, bval + lbl_off, str(bval),
                        ha='center', va='bottom', color=c, fontsize=8, fontweight='bold')
            if ival > 0:
                ax.vlines(xi, 0, ival, color=c, linewidth=2.5, zorder=5)
                ax.plot(xi, ival, 'o', color=c, markersize=9, zorder=6,
                        markeredgecolor='white', markeredgewidth=1.2)
                ax.text(xi, ival + lbl_off, str(ival),
                        ha='center', va='bottom', color=c, fontsize=8, fontweight='bold')
            else:
                ax.plot(xi, 0, 'o', color=c, markersize=4, zorder=4, alpha=0.4)
            if oval > 0:
                ax.vlines(xi, -oval, 0, color=c, linewidth=2.5, zorder=5)
                ax.plot(xi, -oval, 'o', color=c, markersize=9, zorder=6,
                        markeredgecolor='white', markeredgewidth=1.2)
                ax.text(xi, -oval - lbl_off, f'-{oval}',
                        ha='center', va='top', color=c, fontsize=8, fontweight='bold')
        legend_handles.append(mpatches.Patch(color=c, alpha=0.7, label=presta))
    ax.axhline(0, color='#999999', linewidth=1.0, zorder=2)
    ax.set_xticks(week_centers)
    ax.set_xticklabels(weeks, color=TEXT, fontsize=12, fontweight='bold')
    legend_handles.append(
        Line2D([0], [0], marker='o', color='#555555',
               markerfacecolor='#555555', markersize=8, linewidth=2,
               label='IN ↑ / OUT ↓  (tige)'))
    ax.legend(handles=legend_handles, loc='upper left', frameon=True,
              facecolor=BG, edgecolor=GRID, fontsize=9)
    crit_fr = 'Critique' if criticality == 'Critical' else 'Non Critique'
    ax.set_xlabel('IN ↑  ·  OUT ↓  ·  Backlog par prestataire',
                  color=SUBTEXT, fontsize=10, labelpad=10)
    ax.set_title(f'TT {crit_fr} par Prestataire',
                 color=TEXT, fontsize=14, fontweight='bold', pad=14)
    fig.tight_layout()
    fname = ('critique_par_presta.png' if criticality == 'Critical'
             else 'nc_par_presta.png')
    return save(fig, outdir, fname)


def chart_lollipop_agrege(weeks, bl, inn, out, outdir, criticality='Critical'):
    """Aggregated across all 3 providers. Single blue bar + green/red lollipop pins."""
    n  = len(weeks)
    x  = np.arange(n, dtype=float)
    bk = np.array([sum(bl[p][criticality][wi]  for p in PRESTA) for wi in range(n)])
    iv = np.array([sum(inn[p][criticality][wi] for p in PRESTA) for wi in range(n)])
    ov = np.array([sum(out[p][criticality][wi] for p in PRESTA) for wi in range(n)])
    lbl_off = max(bk.max() * 0.02, 5) if bk.any() else 5
    fig_w = max(9, 2.0 * n)
    fig, ax = plt.subplots(figsize=(fig_w, 7))
    fig.patch.set_facecolor(BG)
    _light_ax(ax)
    ax.bar(x, bk, width=0.55, color=AGG_C, alpha=0.82, zorder=3)
    for xi, bval, ival, oval in zip(x, bk, iv, ov):
        if bval > 0:
            ax.text(xi, bval + lbl_off, str(bval),
                    ha='center', va='bottom', color=AGG_C, fontsize=11, fontweight='bold')
        if ival > 0:
            ax.vlines(xi, 0, ival, color=IN_C, linewidth=3.0, zorder=5)
            ax.plot(xi, ival, 'o', color=IN_C, markersize=13, zorder=6,
                    markeredgecolor='white', markeredgewidth=1.5)
            txt = ax.text(xi, ival + lbl_off, str(ival),
                          ha='center', va='bottom', color=IN_C, fontsize=11, fontweight='bold')
            txt.set_path_effects([path_effects.withStroke(linewidth=3, foreground='white')])
        if oval > 0:
            ax.vlines(xi, -oval, 0, color=OUT_C, linewidth=3.0, zorder=5)
            ax.plot(xi, -oval, 'o', color=OUT_C, markersize=13, zorder=6,
                    markeredgecolor='white', markeredgewidth=1.5)
            ax.text(xi, -oval - lbl_off, f'-{oval}',
                    ha='center', va='top', color=OUT_C, fontsize=10, fontweight='bold')
    ax.axhline(0, color='#999999', linewidth=1.0, zorder=2)
    ax.set_xticks(x)
    ax.set_xticklabels(weeks, color=TEXT, fontsize=12, fontweight='bold')
    handles = [
        mpatches.Patch(color=AGG_C, alpha=0.82, label='Backlog'),
        Line2D([0], [0], marker='o', color=IN_C, markerfacecolor=IN_C,
               markersize=10, linewidth=2.5, label='IN ↑'),
        Line2D([0], [0], marker='o', color=OUT_C, markerfacecolor=OUT_C,
               markersize=10, linewidth=2.5, label='OUT ↓'),
    ]
    ax.legend(handles=handles, loc='upper left', frameon=True,
              facecolor=BG, edgecolor=GRID, fontsize=9)
    crit_fr = 'Critique' if criticality == 'Critical' else 'Non Critique'
    ax.set_xlabel('IN ↑  ·  OUT ↓  ·  Backlog (barres)',
                  color=SUBTEXT, fontsize=10, labelpad=10)
    ax.set_title(f'TT {crit_fr} — Ensemble des 3 Prestataires',
                 color=TEXT, fontsize=14, fontweight='bold', pad=14)
    fig.tight_layout()
    fname = ('critique_agrege.png' if criticality == 'Critical' else 'nc_agrege.png')
    return save(fig, outdir, fname)


def chart_tmc_radio(weeks, bl, outdir):
    """Critical (red, left) + NonCritical (blue, right) side-by-side lollipops."""
    n    = len(weeks)
    x    = np.arange(n, dtype=float)
    crit = np.array(bl['TMC-Radio']['Critical'])
    nc   = np.array(bl['TMC-Radio']['NonCritical'])
    y_top   = max(float(crit.max()), float(nc.max())) * 1.30 + 1
    lbl_off = max(y_top * 0.04, 0.3)
    fig_w = max(8, 1.8 * n)
    fig, ax = plt.subplots(figsize=(fig_w, 5))
    fig.patch.set_facecolor(BG)
    _light_ax(ax)
    ax.set_ylim(-0.5, y_top)
    STEM_OFF = 0.14
    for xi, cv, nv in zip(x, crit, nc):
        xl, xr = xi - STEM_OFF, xi + STEM_OFF
        for xpos, val, color in [(xl, cv, TMC_CRIT_C), (xr, nv, TMC_NC_C)]:
            top = max(float(val), 0.0)
            ax.vlines(xpos, 0, max(top, 0.01), color=color, linewidth=2.5, zorder=4)
            ax.plot(xpos, top, 'o', color=color, markersize=10, zorder=5,
                    markeredgecolor='white', markeredgewidth=1.0)
            ax.text(xpos, top + lbl_off, str(int(val)),
                    ha='center', va='bottom', color=color, fontsize=9, fontweight='bold')
    ax.axhline(0, color='#AAAAAA', linewidth=0.8, zorder=2)
    ax.set_xticks(x)
    ax.set_xticklabels(weeks, color=TEXT, fontsize=12, fontweight='bold')
    handles = [
        Line2D([0], [0], marker='o', color=TMC_CRIT_C, markerfacecolor=TMC_CRIT_C,
               markersize=9, linewidth=2, label='TT Critique'),
        Line2D([0], [0], marker='o', color=TMC_NC_C, markerfacecolor=TMC_NC_C,
               markersize=9, linewidth=2, label='TT Non Critique'),
    ]
    ax.legend(handles=handles, loc='upper right', frameon=True,
              facecolor=BG, edgecolor=GRID, fontsize=10)
    ax.set_xlabel(f'Tiges côte à côte par Week — {" — ".join(weeks)}',
                  color=SUBTEXT, fontsize=10, labelpad=10)
    ax.set_title('TMC Radio — TT Critique & Non Critique',
                 color=TEXT, fontsize=14, fontweight='bold', pad=14)
    fig.tight_layout()
    return save(fig, outdir, 'tmc_radio.png')


# ══════════════════════════════════════════════════════════════════════════════
#  SECTION 2 — TMC Radio split (2 new zoom-in charts)
# ══════════════════════════════════════════════════════════════════════════════

def chart_tmc_radio_split(weeks, bl, outdir, criticality='Critical'):
    """
    Single-series TMC Radio lollipop — zoom-in version of chart_tmc_radio.
    One chart for Critical, one for NonCritical.
    """
    n    = len(weeks)
    x    = np.arange(n, dtype=float)
    vals = np.array(bl['TMC-Radio'][criticality])
    color  = TMC_CRIT_C if criticality == 'Critical' else TMC_NC_C
    fr_lbl = 'Critique' if criticality == 'Critical' else 'Non Critique'
    y_top   = max(float(vals.max()), 1.0) * 1.35 + 1
    lbl_off = max(y_top * 0.05, 0.3)
    fig_w = max(8, 1.8 * n)
    fig, ax = plt.subplots(figsize=(fig_w, 5))
    fig.patch.set_facecolor(BG)
    _light_ax(ax)
    ax.set_ylim(-0.5, y_top)
    for xi, v in zip(x, vals):
        top = max(float(v), 0.0)
        ax.vlines(xi, 0, max(top, 0.01), color=color, linewidth=2.5, zorder=4)
        ax.plot(xi, top, 'o', color=color, markersize=11, zorder=5,
                markeredgecolor='white', markeredgewidth=1.0)
        ax.text(xi, top + lbl_off, str(int(v)),
                ha='center', va='bottom', color=color, fontsize=11, fontweight='bold')
    ax.axhline(0, color='#AAAAAA', linewidth=0.8, zorder=2)
    ax.set_xticks(x)
    ax.set_xticklabels(weeks, color=TEXT, fontsize=12, fontweight='bold')
    handle = Line2D([0], [0], marker='o', color=color, markerfacecolor=color,
                    markersize=9, linewidth=2, label=f'TT {fr_lbl}')
    ax.legend(handles=[handle], loc='upper right', frameon=True,
              facecolor=BG, edgecolor=GRID, fontsize=10)
    ax.set_xlabel(f'TMC Radio — TT {fr_lbl}  —  {" — ".join(weeks)}',
                  color=SUBTEXT, fontsize=10, labelpad=10)
    ax.set_title(f'TMC Radio — TT {fr_lbl}',
                 color=TEXT, fontsize=14, fontweight='bold', pad=14)
    fig.tight_layout()
    fname = ('tmc_radio_critique.png' if criticality == 'Critical'
             else 'tmc_radio_nc.png')
    return save(fig, outdir, fname)


# ══════════════════════════════════════════════════════════════════════════════
#  SECTION 3 — Per-team weekly bar  (Official "Avancement TTs SD" style)
# ══════════════════════════════════════════════════════════════════════════════

def chart_team_weekly(presta, weeks, bl, inn, out, outdir):
    """
    Official Orange diverging stacked column chart — "Avancement TTs SD {presta}".

    Layout:
      • Backlog  : Orange/Rust column from y=0 upward.  Label centered inside.
      • New (IN) : Muted Grey-Blue column stacked on top of Backlog.
                   Label positioned above the total stack.
      • Cleared  : Light Blue column from y=0 downward (negative values).
                   Label centered inside the downward column (or '0' below
                   the baseline when OUT=0).

    Axes:
      • Y-axis completely hidden; single black baseline drawn at y=0.
      • No gridlines.

    Legend: centered horizontally BELOW the x-axis tick labels.
      Cleared (light blue) | Backlog (orange) | New (grey-blue)
    """
    n  = len(weeks)
    x  = np.arange(n)
    bk = np.array(bl[presta]['Total'],  dtype=float)
    iv = np.array(inn[presta]['Total'], dtype=float)
    ov = np.array(out[presta]['Total'], dtype=float)

    fig_w = max(9, 1.8 * n)
    fig, ax = plt.subplots(figsize=(fig_w, 6))
    fig.patch.set_facecolor(TEAM_BG)
    _team_ax(ax)

    W = 0.55   # bar width

    # ── Draw bars ─────────────────────────────────────────────────────────────
    # 1. Backlog: upward from 0
    ax.bar(x, bk, width=W, color=TEAM_ORANGE, zorder=3)
    # 2. New (IN): stacked on top of Backlog
    ax.bar(x, iv, bottom=bk, width=W, color=TEAM_NEW, zorder=4)
    # 3. Cleared (OUT): downward from 0 (negative)
    ax.bar(x, -ov, width=W, color=TEAM_CLEARED, zorder=3)

    # ── Baseline at y=0 ───────────────────────────────────────────────────────
    ax.axhline(0, color='#000000', linewidth=1.2, zorder=5)

    # ── Y-range ───────────────────────────────────────────────────────────────
    pos_max = float((bk + iv).max()) if (bk + iv).any() else 10.0
    neg_max = float(ov.max())        if ov.any()        else 5.0
    y_top   = pos_max * 1.28
    y_bot   = -max(neg_max * 1.6, pos_max * 0.18, 40.0)
    ax.set_ylim(y_bot, y_top)

    lbl_pad_top = pos_max * 0.025
    lbl_pad_bot = abs(y_bot) * 0.04

    # ── Data labels ───────────────────────────────────────────────────────────
    for xi, b, i, o in zip(x, bk, iv, ov):
        # Backlog: centered inside orange column
        if b > 0:
            ax.text(xi, b / 2, str(int(b)),
                    ha='center', va='center',
                    color='white', fontsize=10, fontweight='bold', zorder=6)

        # New: above the top of the full stack
        stack_top = b + i
        ax.text(xi, stack_top + lbl_pad_top, str(int(i)),
                ha='center', va='bottom',
                color='#1A1A1A', fontsize=10, fontweight='bold', zorder=6)

        # Cleared: centered inside the downward column, or '0' below baseline
        if o > 0:
            ax.text(xi, -o / 2, str(int(o)),
                    ha='center', va='center',
                    color='white', fontsize=10, fontweight='bold', zorder=6)
        else:
            ax.text(xi, -lbl_pad_bot, '0',
                    ha='center', va='top',
                    color=TEAM_CLEARED, fontsize=10, fontweight='bold', zorder=6)

    # ── X-axis ────────────────────────────────────────────────────────────────
    ax.set_xlim(-0.6, n - 0.4)
    ax.set_xticks(x)
    ax.set_xticklabels(weeks, color='#1A1A1A', fontsize=12, fontweight='bold')

    # ── Legend: below x-axis labels ───────────────────────────────────────────
    handles = [
        mpatches.Patch(color=TEAM_CLEARED, label='Cleared'),
        mpatches.Patch(color=TEAM_ORANGE,  label='Backlog'),
        mpatches.Patch(color=TEAM_NEW,     label='New'),
    ]
    ax.legend(handles=handles, loc='upper center',
              bbox_to_anchor=(0.5, -0.12),
              ncol=3, frameon=False, fontsize=11,
              handlelength=1.4, handleheight=1.0,
              columnspacing=1.5)

    # ── Title ─────────────────────────────────────────────────────────────────
    ax.set_title(f'Avancement TTs SD {presta}',
                 color='#1A1A1A', fontsize=14, fontweight='bold', pad=14)

    fig.subplots_adjust(top=0.90, bottom=0.20, left=0.04, right=0.96)
    return save(fig, outdir, f'{presta}_weekly_bar.png')





# ══════════════════════════════════════════════════════════════════════════════
#  SECTION 4 — Excel dashboard
# ══════════════════════════════════════════════════════════════════════════════

def build_excel(paths, outdir):
    """Embed all chart PNGs into a single Excel dashboard workbook."""
    from openpyxl.styles import Font, Alignment
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'Dashboard'
    ws.sheet_view.showGridLines = False

    ws['A1'] = '📊  RF Ticket Analytics — Orange Maroc SD'
    ws['A1'].font      = Font(name='Calibri', size=18, bold=True, color='F97316')
    ws['A1'].alignment = Alignment(horizontal='center')
    ws.merge_cells('A1:R1')
    ws.row_dimensions[1].height = 36

    # 2-column layout — A and J, 30 rows per chart
    positions = []
    row = 3
    for i in range(len(paths)):
        col = 'A' if i % 2 == 0 else 'J'
        positions.append(f'{col}{row}')
        if i % 2 == 1:
            row += 30

    for path, pos in zip(paths, positions):
        try:
            img = XLImage(path)
            img.width  = int(img.width  * 0.65)
            img.height = int(img.height * 0.65)
            ws.add_image(img, pos)
        except Exception as e:
            print(f'  ⚠ Could not embed {os.path.basename(path)}: {e}')

    out_path = os.path.join(outdir, 'RF_Analytics_Report.xlsx')
    wb.save(out_path)
    print(f'\n  ✓ Excel dashboard: {out_path}')


# ══════════════════════════════════════════════════════════════════════════════
#  SECTION 5 — Main
# ══════════════════════════════════════════════════════════════════════════════

def main():
    ap = argparse.ArgumentParser(
        description='Generate RF Ticket charts (Orange employee style)')
    ap.add_argument('--json',   required=True,
                    help='Path to debug_tickets.json')
    ap.add_argument('--outdir', default='output_charts',
                    help='Output directory for PNGs and Excel report')
    args = ap.parse_args()
    os.makedirs(args.outdir, exist_ok=True)

    weeks, bl, inn, out = load(args.json)
    print(f'Weeks: {weeks}\n\nGenerating charts …')

    paths = []

    # ── Section 1: lollipop charts (unchanged) ─────────────────────────────
    paths.append(chart_lollipop_par_presta(weeks, bl, inn, out, args.outdir, 'Critical'))
    paths.append(chart_lollipop_par_presta(weeks, bl, inn, out, args.outdir, 'NonCritical'))
    paths.append(chart_lollipop_agrege(weeks, bl, inn, out, args.outdir, 'Critical'))
    paths.append(chart_lollipop_agrege(weeks, bl, inn, out, args.outdir, 'NonCritical'))
    paths.append(chart_tmc_radio(weeks, bl, args.outdir))

    # ── Section 2: TMC Radio split ────────────────────────────────────────
    paths.append(chart_tmc_radio_split(weeks, bl, args.outdir, 'Critical'))
    paths.append(chart_tmc_radio_split(weeks, bl, args.outdir, 'NonCritical'))

    # ── Section 3: per-team weekly bar ────────────────────────────────────
    for p in PRESTA:
        paths.append(chart_team_weekly(p, weeks, bl, inn, out, args.outdir))

    print('\nBuilding Excel dashboard …')
    build_excel(paths, args.outdir)
    print(f'\nDone → {os.path.abspath(args.outdir)}/')
    print(f'Total charts: {len(paths)}')


if __name__ == '__main__':
    main()
