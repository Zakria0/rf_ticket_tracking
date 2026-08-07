#!/usr/bin/env python3
"""
generate_charts.py  –  RF Ticket Charts — Orange employee style
================================================================
Produces 8 light-background charts that match the visual style the Orange
employees already use in their weekly Excel reports:

  {presta}_weekly_bar.png      (×3) — per-team: backlog bar + IN stacked on
                                        top + OUT below zero, no Y-axis
  critique_par_presta.png           — Critical: grouped bar+lollipop
                                        (weeks on X, providers as sub-groups)
  nc_par_presta.png                 — Non-Critical: same style
  critique_agrege.png               — Critical aggregated (3 providers summed)
  nc_agrege.png                     — Non-Critical aggregated
  tmc_radio.png                     — TMC Radio: side-by-side lollipop stems

Usage
-----
  python3 tools/generate_charts.py --json debug_tickets.json --outdir output_charts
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

# ── Colour palette (light / Excel-style background) ───────────────────────────
BG      = '#FFFFFF'
PANEL   = '#FAFAFA'
GRID    = '#E8E8E8'
TEXT    = '#1A1A1A'
SUBTEXT = '#666666'

PRESTA_COLORS = {
    'BTScom':  '#D94F4F',   # warm red
    'Circet':  '#6B5FCF',   # soft purple
    'Nomatis': '#29A69A',   # teal
}
IN_C       = '#27AE60'   # green  (aggregated / per-team IN)
OUT_C      = '#C0392B'   # red    (aggregated / per-team OUT)
AGG_C      = '#2980B9'   # blue   (aggregated backlog bar)
TMC_CRIT_C = '#C0392B'   # red
TMC_NC_C   = '#2980B9'   # blue

PRESTA = ['BTScom', 'Nomatis', 'Circet']


# ── Axis / figure helpers ──────────────────────────────────────────────────────

def _light_ax(ax):
    """Apply clean light-background styling; hide Y-axis (labels go on bars)."""
    ax.set_facecolor(PANEL)
    ax.tick_params(colors=TEXT, labelsize=11, length=0)
    for sp in ('left', 'right', 'top'):
        ax.spines[sp].set_visible(False)
    ax.spines['bottom'].set_color(GRID)
    ax.yaxis.grid(True, color=GRID, linewidth=0.5, zorder=0)
    ax.set_axisbelow(True)
    ax.yaxis.set_visible(False)


def save(fig, outdir, name):
    os.makedirs(outdir, exist_ok=True)
    path = os.path.join(outdir, name)
    fig.savefig(path, dpi=150, bbox_inches='tight', facecolor=BG)
    plt.close(fig)
    print(f'  ✓ {name}')
    return path


# ── Data loading ───────────────────────────────────────────────────────────────

def load(json_path):
    """
    Parse debug_tickets.json → (weeks, bl, inn, out).

    Each of bl/inn/out is a dict  {provider: {cat: [values per week]}}.
    Providers: BTScom, Nomatis, Circet, TMC-Radio.
    Categories: Critical, NonCritical, Total.
    """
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


# ── Charts 1-3: Per-team weekly bar ───────────────────────────────────────────

def chart_team_weekly(presta, weeks, bl, inn, out, outdir):
    """
    One chart per prestataire.
    Bar    = total backlog (provider colour, semi-transparent).
    IN ▲   = separate bar stacked on top of backlog (green).
    OUT ▼  = bar below zero (red).
    Y-axis hidden; values labelled directly on every bar segment.
    """
    c  = PRESTA_COLORS[presta]
    n  = len(weeks)
    x  = np.arange(n)
    bk = np.array(bl[presta]['Total'])
    iv = np.array(inn[presta]['Total'])
    ov = np.array(out[presta]['Total'])

    fig_w = max(9, 1.8 * n)
    fig, ax = plt.subplots(figsize=(fig_w, 6))
    fig.patch.set_facecolor(BG)
    _light_ax(ax)

    W = 0.55
    ax.bar(x,   bk,              color=c,     alpha=0.72, width=W, zorder=3)   # backlog
    ax.bar(x,   iv, bottom=bk,   color=IN_C,  alpha=0.90, width=W, zorder=4)   # IN on top
    ax.bar(x,  -ov,              color=OUT_C, alpha=0.90, width=W, zorder=4)   # OUT below 0
    ax.axhline(0, color='#AAAAAA', linewidth=0.8, zorder=2)

    lbl_pad = max(bk.max() * 0.02, 5) if bk.any() else 5

    for xi, b, i, o in zip(x, bk, iv, ov):
        # Backlog: centred inside bar
        if b > 0:
            ax.text(xi, b / 2, str(b),
                    ha='center', va='center',
                    color='white', fontsize=10, fontweight='bold')
        # IN: above the IN segment
        if i > 0:
            ax.text(xi, b + i + lbl_pad, f'+{i}',
                    ha='center', va='bottom',
                    color=IN_C, fontsize=10, fontweight='bold')
        # OUT: centred inside OUT bar
        if o > 0:
            ax.text(xi, -o / 2, f'-{o}',
                    ha='center', va='center',
                    color='white', fontsize=10, fontweight='bold')

    ax.set_xticks(x)
    ax.set_xticklabels(weeks, color=TEXT, fontsize=12)

    handles = [
        mpatches.Patch(color=c,     alpha=0.72, label='Backlog'),
        mpatches.Patch(color=IN_C,  alpha=0.90, label='IN ▲'),
        mpatches.Patch(color=OUT_C, alpha=0.90, label='OUT ▼'),
    ]
    ax.legend(handles=handles, loc='upper right', frameon=True,
              facecolor=BG, edgecolor=GRID, fontsize=9)
    ax.set_title(f'{presta}  —  Backlog hebdomadaire  ·  IN ▲ / OUT ▼',
                 color=TEXT, fontsize=13, fontweight='bold', pad=14)

    fig.tight_layout()
    return save(fig, outdir, f'{presta}_weekly_bar.png')


# ── Charts 4-5: Grouped bar + lollipop (Critical / NonCritical) ───────────────

def chart_lollipop_par_presta(weeks, bl, inn, out, outdir, criticality='Critical'):
    """
    Weeks on X-axis; BTScom / Circet / Nomatis as sub-groups within each week.
    Bars  = backlog (semi-transparent, provider colour).
    Pins  = IN (upward from y=0) and OUT (downward from y=0), provider colour.
    Pins are drawn on top of the bars so they appear inside them.
    """
    n_w   = len(weeks)
    plist = ['BTScom', 'Circet', 'Nomatis']

    bar_w   = 0.20
    grp_gap = 0.35              # gap between week clusters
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

        # Backlog bar (semi-transparent so pins are visible through it)
        ax.bar(xpos, bk, width=bar_w * 0.88, color=c, alpha=0.38, zorder=3)

        for xi, bval, ival, oval in zip(xpos, bk, iv, ov):
            # Backlog label above bar
            if bval > 0:
                ax.text(xi, bval + lbl_off, str(bval),
                        ha='center', va='bottom',
                        color=c, fontsize=8, fontweight='bold')

            # IN lollipop — upward from y=0 (inside/on top of bar)
            if ival > 0:
                ax.vlines(xi, 0, ival, color=c, linewidth=2.5, zorder=5)
                ax.plot(xi, ival, 'o', color=c, markersize=9, zorder=6,
                        markeredgecolor='white', markeredgewidth=1.2)
                ax.text(xi, ival + lbl_off, str(ival),
                        ha='center', va='bottom',
                        color=c, fontsize=8, fontweight='bold')
            else:
                # Small dot at baseline so zero values are visible
                ax.plot(xi, 0, 'o', color=c, markersize=4, zorder=4, alpha=0.4)

            # OUT lollipop — downward from y=0
            if oval > 0:
                ax.vlines(xi, -oval, 0, color=c, linewidth=2.5, zorder=5)
                ax.plot(xi, -oval, 'o', color=c, markersize=9, zorder=6,
                        markeredgecolor='white', markeredgewidth=1.2)
                ax.text(xi, -oval - lbl_off, f'-{oval}',
                        ha='center', va='top',
                        color=c, fontsize=8, fontweight='bold')

        legend_handles.append(mpatches.Patch(color=c, alpha=0.7, label=presta))

    ax.axhline(0, color='#999999', linewidth=1.0, zorder=2)

    # Week labels centred on each cluster
    ax.set_xticks(week_centers)
    ax.set_xticklabels(weeks, color=TEXT, fontsize=12, fontweight='bold')

    legend_handles.append(
        Line2D([0], [0], marker='o', color='#555555',
               markerfacecolor='#555555', markersize=8, linewidth=2,
               label='IN ↑ / OUT ↓  (tige)')
    )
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


# ── Charts 6-7: Aggregated lollipop+bar ───────────────────────────────────────

def chart_lollipop_agrege(weeks, bl, inn, out, outdir, criticality='Critical'):
    """
    Single wide bar per week = sum of all 3 providers.
    Green lollipop up = total IN.  Red lollipop down = total OUT.
    """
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
        # Backlog label above bar
        if bval > 0:
            ax.text(xi, bval + lbl_off, str(bval),
                    ha='center', va='bottom',
                    color=AGG_C, fontsize=11, fontweight='bold')

        # IN pin (green, upward from 0)
        if ival > 0:
            ax.vlines(xi, 0, ival, color=IN_C, linewidth=3.0, zorder=5)
            ax.plot(xi, ival, 'o', color=IN_C, markersize=13, zorder=6,
                    markeredgecolor='white', markeredgewidth=1.5)
            ax.text(xi, ival + lbl_off, str(ival),
                    ha='center', va='bottom',
                    color=IN_C, fontsize=10, fontweight='bold')

        # OUT pin (red, downward from 0)
        if oval > 0:
            ax.vlines(xi, -oval, 0, color=OUT_C, linewidth=3.0, zorder=5)
            ax.plot(xi, -oval, 'o', color=OUT_C, markersize=13, zorder=6,
                    markeredgecolor='white', markeredgewidth=1.5)
            ax.text(xi, -oval - lbl_off, f'-{oval}',
                    ha='center', va='top',
                    color=OUT_C, fontsize=10, fontweight='bold')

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
    fname = ('critique_agrege.png' if criticality == 'Critical'
             else 'nc_agrege.png')
    return save(fig, outdir, fname)


# ── Chart 8: TMC Radio side-by-side lollipops ─────────────────────────────────

def chart_tmc_radio(weeks, bl, outdir):
    """
    Two lollipop stems per week, side by side.
    Left (red)  = TT Critique.
    Right (blue) = TT Non Critique.
    Zero values: dot rests on baseline.
    """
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

    STEM_OFF = 0.14   # horizontal offset between the two stems

    for xi, cv, nv in zip(x, crit, nc):
        xl = xi - STEM_OFF   # Critical stem (left)
        xr = xi + STEM_OFF   # NonCritical stem (right)

        # ── Critical (red) ────────────────────────────────────────────────────
        stem_top_c = max(float(cv), 0.0)
        ax.vlines(xl, 0, max(stem_top_c, 0.01),
                  color=TMC_CRIT_C, linewidth=2.5, zorder=4)
        ax.plot(xl, stem_top_c, 'o', color=TMC_CRIT_C, markersize=10, zorder=5,
                markeredgecolor='white', markeredgewidth=1.0)
        ax.text(xl, stem_top_c + lbl_off, str(int(cv)),
                ha='center', va='bottom',
                color=TMC_CRIT_C, fontsize=9, fontweight='bold')

        # ── Non-Critical (blue) ───────────────────────────────────────────────
        stem_top_n = max(float(nv), 0.0)
        ax.vlines(xr, 0, max(stem_top_n, 0.01),
                  color=TMC_NC_C, linewidth=2.5, zorder=4)
        ax.plot(xr, stem_top_n, 'o', color=TMC_NC_C, markersize=10, zorder=5,
                markeredgecolor='white', markeredgewidth=1.0)
        ax.text(xr, stem_top_n + lbl_off, str(int(nv)),
                ha='center', va='bottom',
                color=TMC_NC_C, fontsize=9, fontweight='bold')

    ax.axhline(0, color='#AAAAAA', linewidth=0.8, zorder=2)

    ax.set_xticks(x)
    ax.set_xticklabels(weeks, color=TEXT, fontsize=12, fontweight='bold')

    handles = [
        Line2D([0], [0], marker='o', color=TMC_CRIT_C,
               markerfacecolor=TMC_CRIT_C, markersize=9, linewidth=2,
               label='TT Critique'),
        Line2D([0], [0], marker='o', color=TMC_NC_C,
               markerfacecolor=TMC_NC_C, markersize=9, linewidth=2,
               label='TT Non Critique'),
    ]
    ax.legend(handles=handles, loc='upper right', frameon=True,
              facecolor=BG, edgecolor=GRID, fontsize=10)

    week_range = ' — '.join(weeks)
    ax.set_xlabel(f'Tiges côte à côte par Week — {week_range}',
                  color=SUBTEXT, fontsize=10, labelpad=10)
    ax.set_title('TMC Radio — TT Critique & Non Critique',
                 color=TEXT, fontsize=14, fontweight='bold', pad=14)

    fig.tight_layout()
    return save(fig, outdir, 'tmc_radio.png')


# ── Excel report ──────────────────────────────────────────────────────────────

def build_excel(paths, outdir):
    """Embed all chart PNGs into a single Excel dashboard workbook."""
    from openpyxl.styles import Font, Alignment
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'Dashboard'
    ws.sheet_view.showGridLines = False

    ws['A1'] = '📊  RF Ticket Analytics — Orange Maroc SD'
    ws['A1'].font      = Font(name='Calibri', size=18, bold=True, color='2980B9')
    ws['A1'].alignment = Alignment(horizontal='center')
    ws.merge_cells('A1:R1')
    ws.row_dimensions[1].height = 36

    # 2-column layout: cols A and J, rows spaced ~30 rows each
    col_a_positions = [f'A{3 + 30*i}' for i in range(8)]
    col_j_positions = [f'J{3 + 30*i}' for i in range(8)]
    positions = []
    for a, j in zip(col_a_positions, col_j_positions):
        positions += [a, j]

    for path, pos in zip(paths, positions):
        try:
            img = XLImage(path)
            # Scale to ~65 % to fit neatly
            img.width  = int(img.width  * 0.65)
            img.height = int(img.height * 0.65)
            ws.add_image(img, pos)
        except Exception as e:
            print(f'  ⚠ Could not embed {os.path.basename(path)}: {e}')

    out_path = os.path.join(outdir, 'RF_Analytics_Report.xlsx')
    wb.save(out_path)
    print(f'\n  ✓ Excel dashboard: {out_path}')


# ── Main ──────────────────────────────────────────────────────────────────────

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

    # Charts 1-3: per-team weekly bar
    for p in PRESTA:
        paths.append(chart_team_weekly(p, weeks, bl, inn, out, args.outdir))

    # Charts 4-5: grouped lollipop+bar (Critical / NonCritical)
    paths.append(chart_lollipop_par_presta(weeks, bl, inn, out, args.outdir, 'Critical'))
    paths.append(chart_lollipop_par_presta(weeks, bl, inn, out, args.outdir, 'NonCritical'))

    # Charts 6-7: aggregated lollipop+bar
    paths.append(chart_lollipop_agrege(weeks, bl, inn, out, args.outdir, 'Critical'))
    paths.append(chart_lollipop_agrege(weeks, bl, inn, out, args.outdir, 'NonCritical'))

    # Chart 8: TMC Radio
    paths.append(chart_tmc_radio(weeks, bl, args.outdir))

    print('\nBuilding Excel dashboard …')
    build_excel(paths, args.outdir)
    print(f'\nDone → {os.path.abspath(args.outdir)}/')


if __name__ == '__main__':
    main()
