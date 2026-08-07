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
IN_C       = '#27AE60'
OUT_C      = '#C0392B'
AGG_C      = '#2980B9'
TMC_CRIT_C = '#C0392B'
TMC_NC_C   = '#2980B9'

# ── Palette B: per-team weekly charts (single colour template) ─────────────────
# Exact Excel Office-theme colour names → hex
#   White, Background 1, 50%   → #D9D9D9  (50 % tint of white = light-medium grey)
#   Olive Green, Accent 3      → #70AD47  (Office default Accent 3)
#   Blue, Accent 1             → #4472C4  (Office default Accent 1)
TEAM_BG     = '#D9D9D9'   # White, Background 1, 50 %
TEAM_PANEL  = '#D9D9D9'   # same — seamless grey canvas
TEAM_GRID   = '#A0A0A0'   # slightly darker grey for dotted guide lines
TEAM_ORANGE = '#F97316'   # orange backlog (unchanged)
TEAM_IN     = '#70AD47'   # Olive Green, Accent 3
TEAM_OUT    = '#4472C4'   # Blue, Accent 1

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
    """Grey background, dotted horizontal gridlines, no Y-axis."""
    ax.set_facecolor(TEAM_PANEL)
    ax.tick_params(colors='#1A1A1A', labelsize=12, length=0)
    for sp in ('left', 'right', 'top'):
        ax.spines[sp].set_visible(False)
    ax.spines['bottom'].set_color(TEAM_GRID)
    ax.yaxis.grid(True, color=TEAM_GRID, linewidth=0.7,
                  linestyle=':', zorder=0)
    ax.set_axisbelow(True)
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
            ax.text(xi, ival + lbl_off, str(ival),
                    ha='center', va='bottom', color=IN_C, fontsize=10, fontweight='bold')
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
    ax.set_title(f'TMC Radio — TT {fr_lbl}  (zoom)',
                 color=TEXT, fontsize=14, fontweight='bold', pad=14)
    fig.tight_layout()
    fname = ('tmc_radio_critique.png' if criticality == 'Critical'
             else 'tmc_radio_nc.png')
    return save(fig, outdir, fname)


# ══════════════════════════════════════════════════════════════════════════════
#  SECTION 3 — Per-team weekly bar  (orange / grey / dotted)
# ══════════════════════════════════════════════════════════════════════════════

def _draw_team_weekly(ax, fig, x, bk, iv, ov, title, weeks, version='A'):
    """
    Shared drawing logic for Version A and Version B per-team charts.

    Version A — standard scale: backlog bar + IN stacked on top + OUT below.
    Version B — zoom scale: Y-axis focused on IN/OUT magnitude; backlog bar
                clipped and labeled; IN and OUT bars start from zero so they
                fill the visible range.
    """
    W = 0.52
    n = len(weeks)
    ax.set_xlim(-0.6, n - 0.4)

    if version == 'A':
        # ── Version A: natural Y scale ─────────────────────────────────────
        ax.bar(x, bk,            color=TEAM_ORANGE, alpha=0.80, width=W, zorder=3)
        ax.bar(x, iv, bottom=bk, color=TEAM_IN,     alpha=0.92, width=W, zorder=4)
        ax.bar(x, -ov,           color=TEAM_OUT,    alpha=0.92, width=W, zorder=4)
        ax.axhline(0, color='#666666', linewidth=1.0, zorder=3)

        # Allocate generous headroom at top and enough negative room at bottom
        # so OUT bars and OUT labels are ALWAYS clearly visible even when small.
        pos_max = float((bk + iv).max()) if (bk + iv).any() else 10.0
        neg_max = float(ov.max()) if ov.any() else 5.0

        y_top = pos_max * 1.22
        y_bot = -max(neg_max * 2.2, pos_max * 0.22, 60.0)
        ax.set_ylim(y_bot, y_top)

        lbl_pad_pos = pos_max * 0.02
        lbl_pad_neg = abs(y_bot) * 0.06

        for xi, b, i, o in zip(x, bk, iv, ov):
            # Backlog: inside bar
            if b > 0:
                ax.text(xi, b / 2, str(b),
                        ha='center', va='center',
                        color='white', fontsize=10, fontweight='bold')

            # IN label: above IN bar
            if i > 0:
                ax.text(xi, b + i + lbl_pad_pos, f'+{i}',
                        ha='center', va='bottom',
                        color=TEAM_IN, fontsize=10, fontweight='bold')

            # OUT label: ALWAYS visible below zero / OUT bar
            out_lbl = f'-{o}' if o > 0 else '0'
            out_y = -o - lbl_pad_neg if o > 0 else -lbl_pad_neg
            ax.text(xi, out_y, out_lbl,
                    ha='center', va='top',
                    color=TEAM_OUT, fontsize=10, fontweight='bold')

        handles = [
            mpatches.Patch(color=TEAM_ORANGE, alpha=0.80, label='Backlog'),
            mpatches.Patch(color=TEAM_IN,     alpha=0.92, label='IN ▲'),
            mpatches.Patch(color=TEAM_OUT,    alpha=0.92, label='OUT ▼'),
        ]

    else:
        # ── Version B: zoom — IN/OUT focused ──────────────────────────────
        max_iv = max(float(iv.max()), 1.0)
        max_ov = max(float(ov.max()), 1.0)
        zoom_top = max_iv * 4.5
        zoom_bot = -max(max_ov * 3.5, max_iv * 1.5, 30.0)
        ax.set_ylim(zoom_bot, zoom_top)

        # Backlog: bar drawn to ylim (clipped) — communicates presence, value labeled
        ax.bar(x, np.minimum(bk, zoom_top),
               color=TEAM_ORANGE, alpha=0.30, width=W, zorder=2)

        # IN: bar from 0 upward (not stacked — makes IN visible at this scale)
        ax.bar(x,  iv,  color=TEAM_IN,  alpha=0.92, width=W * 0.55, zorder=4)
        # OUT: bar from 0 downward
        ax.bar(x, -ov,  color=TEAM_OUT, alpha=0.92, width=W * 0.55, zorder=4)
        ax.axhline(0, color='#666666', linewidth=1.0, zorder=3)

        lbl_pad_top = zoom_top * 0.05
        lbl_pad_bot = abs(zoom_bot) * 0.08

        for xi, b, i, o in zip(x, bk, iv, ov):
            # Backlog: labeled at top of clipped bar
            ax.text(xi, zoom_top - lbl_pad_top * 0.5, f'BL {b}',
                    ha='center', va='top',
                    color=TEAM_ORANGE, fontsize=9, fontweight='bold',
                    bbox=dict(boxstyle='round,pad=0.2', facecolor=TEAM_PANEL,
                              edgecolor=TEAM_ORANGE, linewidth=1.0, alpha=0.85))

            # IN label above IN bar
            if i > 0:
                ax.text(xi, i + lbl_pad_top * 0.5, f'+{i}',
                        ha='center', va='bottom',
                        color=TEAM_IN, fontsize=11, fontweight='bold')

            # OUT label below OUT bar (always shown)
            out_lbl = f'-{o}' if o > 0 else '0'
            out_y = -o - lbl_pad_bot if o > 0 else -lbl_pad_bot
            ax.text(xi, out_y, out_lbl,
                    ha='center', va='top',
                    color=TEAM_OUT, fontsize=11, fontweight='bold')

        handles = [
            mpatches.Patch(color=TEAM_ORANGE, alpha=0.50,
                           label='Backlog (valeur étiquetée)'),
            mpatches.Patch(color=TEAM_IN,     alpha=0.92, label='IN ▲'),
            mpatches.Patch(color=TEAM_OUT,    alpha=0.92, label='OUT ▼'),
        ]

    # ── Common: x labels, legend, title ───────────────────────────────────────
    ax.set_xticks(x)
    ax.set_xticklabels(weeks, color='#1A1A1A', fontsize=12, fontweight='bold')

    # Legend positioned horizontally centered above plot area to avoid ANY bar collision
    ax.legend(handles=handles, loc='lower center', bbox_to_anchor=(0.5, 1.02),
              ncol=3, frameon=True, facecolor=TEAM_BG, edgecolor=TEAM_GRID, fontsize=10)
    ax.set_title(title, color='#1A1A1A', fontsize=13, fontweight='bold', pad=32)


def chart_team_weekly(presta, weeks, bl, inn, out, outdir):
    """
    Version A — Standard scale.
    Orange backlog bar, green IN stacked on top, red OUT below zero.
    Grey background, dotted horizontal gridlines.
    """
    n  = len(weeks)
    x  = np.arange(n)
    bk = np.array(bl[presta]['Total'])
    iv = np.array(inn[presta]['Total'])
    ov = np.array(out[presta]['Total'])

    fig_w = max(9, 1.8 * n)
    fig, ax = plt.subplots(figsize=(fig_w, 6))
    fig.patch.set_facecolor(TEAM_BG)
    _team_ax(ax)

    _draw_team_weekly(ax, fig, x, bk, iv, ov,
                      title=f'{presta}  —  Backlog hebdomadaire  ·  IN ▲ / OUT ▼  [Version A]',
                      weeks=weeks, version='A')

    fig.subplots_adjust(top=0.82, bottom=0.15, left=0.05, right=0.95)
    return save(fig, outdir, f'{presta}_weekly_bar.png')


def chart_team_weekly_zoom(presta, weeks, bl, inn, out, outdir):
    """
    Version B — Zoom / A/B test.
    Y-axis scaled to IN/OUT values so movement is clearly visible.
    Backlog bar shown clipped (faded) with the real value labeled.
    Same orange/grey colour template as Version A.
    """
    n  = len(weeks)
    x  = np.arange(n)
    bk = np.array(bl[presta]['Total'])
    iv = np.array(inn[presta]['Total'])
    ov = np.array(out[presta]['Total'])

    fig_w = max(9, 1.8 * n)
    fig, ax = plt.subplots(figsize=(fig_w, 6))
    fig.patch.set_facecolor(TEAM_BG)
    _team_ax(ax)

    _draw_team_weekly(ax, fig, x, bk, iv, ov,
                      title=f'{presta}  —  Mouvement IN ▲ / OUT ▼  (Backlog en référence)  [Version B]',
                      weeks=weeks, version='B')

    fig.subplots_adjust(top=0.82, bottom=0.15, left=0.05, right=0.95)
    return save(fig, outdir, f'{presta}_weekly_zoom.png')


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

    # ── Section 2: TMC Radio split (2 new) ────────────────────────────────
    paths.append(chart_tmc_radio_split(weeks, bl, args.outdir, 'Critical'))
    paths.append(chart_tmc_radio_split(weeks, bl, args.outdir, 'NonCritical'))

    # ── Section 3A: per-team standard scale (Version A) ───────────────────
    for p in PRESTA:
        paths.append(chart_team_weekly(p, weeks, bl, inn, out, args.outdir))

    # ── Section 3B: per-team zoom / A/B test (Version B) ──────────────────
    for p in PRESTA:
        paths.append(chart_team_weekly_zoom(p, weeks, bl, inn, out, args.outdir))

    print('\nBuilding Excel dashboard …')
    build_excel(paths, args.outdir)
    print(f'\nDone → {os.path.abspath(args.outdir)}/')
    print(f'Total charts: {len(paths)}')


if __name__ == '__main__':
    main()
