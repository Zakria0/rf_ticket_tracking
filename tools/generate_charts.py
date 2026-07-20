#!/usr/bin/env python3
"""
generate_charts.py  –  Premium RF Ticket Analytics
===================================================
Produces individual, well-scaled charts per prestataire + overview dashboards.

Usage
-----
python3 tools/generate_charts.py --json debug_tickets.json --outdir output_charts
"""

import argparse, json, os
import numpy as np
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
from matplotlib.ticker import MaxNLocator
import openpyxl
from openpyxl.drawing.image import Image as XLImage

# ── Premium Palette ────────────────────────────────────────────────────────────
BG        = '#12121F'   # near-black with purple warmth
PANEL     = '#1C1C30'
GRID      = '#2A2A42'
TEXT      = '#EEF0F8'
SUBTEXT   = '#9999BB'

TEAM_C = {
    'BTScom':    '#FF6B6B',   # warm coral
    'Nomatis':   '#4ECDC4',   # teal
    'Circet':    '#FFD166',   # golden amber
    'TMC-Radio': '#C77DFF',   # soft violet
}
CRIT_C = '#FF4757'    # vivid red
NC_C   = '#2ED573'    # vivid green
IN_C   = '#26de81'    # fresh mint
OUT_C  = '#FC5C65'    # salmon

PRESTA = ['BTScom', 'Nomatis', 'Circet']


# ── Styling helpers ────────────────────────────────────────────────────────────

def base_fig(w=13, h=5.5):
    fig = plt.figure(figsize=(w, h), facecolor=BG)
    return fig

def style_ax(ax, presta=None):
    ax.set_facecolor(PANEL)
    ax.tick_params(colors=TEXT, labelsize=9, length=0)
    ax.xaxis.label.set_color(SUBTEXT)
    ax.yaxis.label.set_color(SUBTEXT)
    for sp in ax.spines.values():
        sp.set_color(GRID)
    ax.yaxis.grid(True, color=GRID, linewidth=0.6, linestyle='--', alpha=0.8)
    ax.set_axisbelow(True)
    ax.yaxis.set_major_locator(MaxNLocator(integer=True, nbins=6))

def title_block(fig, main, sub=''):
    fig.text(0.5, 0.97, main, ha='center', va='top',
             color=TEXT, fontsize=14, fontweight='bold')
    if sub:
        fig.text(0.5, 0.91, sub, ha='center', va='top',
                 color=SUBTEXT, fontsize=9)

def bar_labels(ax, bars, color=TEXT, fmt='{v}', offset=4):
    for b in bars:
        h = b.get_height()
        if h > 0:
            ax.text(b.get_x() + b.get_width()/2, h + offset,
                    fmt.format(v=int(h)), ha='center', va='bottom',
                    color=color, fontsize=8, fontweight='bold')

def save(fig, outdir, name):
    path = os.path.join(outdir, name)
    fig.savefig(path, dpi=140, bbox_inches='tight', facecolor=BG)
    plt.close(fig)
    print(f'  ✓ {name}')
    return path


# ── Data loading ───────────────────────────────────────────────────────────────

def load(json_path):
    raw   = json.load(open(json_path))
    weeks = [d['week'] for d in raw]
    all_p = PRESTA + ['TMC-Radio']
    bl, inn, out = ({p: {'Critical':[], 'NonCritical':[], 'Total':[]} for p in all_p}
                    for _ in range(3))
    for d in raw:
        for p in all_p:
            for cat in ['Critical', 'NonCritical']:
                k = f'{p}_{cat}'
                bl [p][cat].append(d.get(f'{k}_backlog', 0))
                inn[p][cat].append(d.get(f'{k}_in',      0))
                out[p][cat].append(d.get(f'{k}_out',     0))
            bl [p]['Total'].append(bl [p]['Critical'][-1] + bl [p]['NonCritical'][-1])
            inn[p]['Total'].append(inn[p]['Critical'][-1] + inn[p]['NonCritical'][-1])
            out[p]['Total'].append(out[p]['Critical'][-1] + out[p]['NonCritical'][-1])
    return weeks, bl, inn, out


# ── Chart A: Per-presta Backlog Evolution ──────────────────────────────────────

def chart_backlog_per_presta(presta, weeks, bl, outdir):
    c  = TEAM_C[presta]
    x  = np.arange(len(weeks))
    cr = np.array(bl[presta]['Critical'])
    nc = np.array(bl[presta]['NonCritical'])
    tot= np.array(bl[presta]['Total'])

    fig = base_fig(11, 5)
    ax  = fig.add_axes([0.08, 0.14, 0.88, 0.70])
    style_ax(ax, presta)

    ax.fill_between(x, 0, nc,      color=NC_C,   alpha=0.18)
    ax.fill_between(x, nc, nc+cr,  color=CRIT_C, alpha=0.18)
    ax.stackplot(x, nc, cr, colors=[NC_C, CRIT_C], alpha=0.4)
    ax.plot(x, tot,  color=c,      lw=2.5, marker='o', ms=7, label='Total',        zorder=5)
    ax.plot(x, cr,   color=CRIT_C, lw=2,   marker='D', ms=6, label='Critical',     zorder=5, ls='--')
    ax.plot(x, nc,   color=NC_C,   lw=2,   marker='s', ms=6, label='Non-Critical', zorder=5, ls='--')

    for xi, v in zip(x, tot):
        ax.annotate(str(v), (xi, v), xytext=(0, 9), textcoords='offset points',
                    color=c, fontsize=9, ha='center', fontweight='bold')

    ax.set_xticks(x); ax.set_xticklabels(weeks, color=TEXT)
    ax.legend(facecolor=BG, edgecolor=GRID, labelcolor=TEXT, fontsize=9,
              loc='upper left', framealpha=0.7)

    title_block(fig, f'{presta} — Backlog Evolution by Week',
                'Stacked area: green = Non-Critical  |  red = Critical')
    fig.text(0.08, 0.04, '← Weeks →', color=SUBTEXT, fontsize=8)

    # Accent bar at top
    fig.add_axes([0, 0.97, 1, 0.03]).set_visible(False)
    fig.patches.append(mpatches.FancyBboxPatch(
        (0, 0.97), 1, 0.03, transform=fig.transFigure,
        color=c, alpha=0.85, zorder=10))

    return save(fig, outdir, f'A_{presta}_backlog_evolution.png')


# ── Chart B: Per-presta Waterfall ─────────────────────────────────────────────

def chart_waterfall_per_presta(presta, weeks, bl, inn, out, outdir):
    c   = TEAM_C[presta]
    x   = np.arange(len(weeks))
    bk  = np.array(bl [presta]['Total'])
    iv  = np.array(inn[presta]['Total'])
    ov  = np.array(out[presta]['Total'])

    fig = base_fig(11, 5.5)
    ax  = fig.add_axes([0.08, 0.14, 0.88, 0.68])
    style_ax(ax, presta)

    # Backlog bar
    ax.bar(x, bk, color=c, alpha=0.75, label='Backlog', width=0.5, zorder=3)
    # IN stacked on top of backlog
    ax.bar(x, iv, bottom=bk, color=IN_C,  alpha=0.9, label='IN  ▲', width=0.5, zorder=4)
    # OUT below zero
    ax.bar(x, -ov, color=OUT_C, alpha=0.9, label='OUT ▼', width=0.5, zorder=4)

    ax.axhline(0, color=TEXT, lw=0.8, alpha=0.5)

    for xi, b, i, o in zip(x, bk, iv, ov):
        if b:  ax.text(xi, b/2,       str(b),  ha='center', va='center', color='#12121F', fontsize=8, fontweight='bold')
        if i:  ax.text(xi, b+i/2,    f'+{i}', ha='center', va='center', color='#12121F', fontsize=8, fontweight='bold')
        if o:  ax.text(xi, -o/2,     f'-{o}', ha='center', va='center', color=TEXT,      fontsize=8, fontweight='bold')

    ax.set_xticks(x); ax.set_xticklabels(weeks, color=TEXT)
    ax.legend(facecolor=BG, edgecolor=GRID, labelcolor=TEXT, fontsize=9, loc='upper right', framealpha=0.7)

    title_block(fig, f'{presta} — Backlog with IN ▲ / OUT ▼ per Week',
                'Backlog bar  |  Green = new tickets IN stacked above  |  Red = tickets OUT below zero')
    fig.patches.append(mpatches.FancyBboxPatch(
        (0, 0.97), 1, 0.03, transform=fig.transFigure,
        color=c, alpha=0.85, zorder=10))

    return save(fig, outdir, f'B_{presta}_waterfall.png')


# ── Chart C: Per-presta Critical Split ────────────────────────────────────────

def chart_crit_split_per_presta(presta, weeks, bl, outdir):
    c   = TEAM_C[presta]
    x   = np.arange(len(weeks))
    cr  = np.array(bl[presta]['Critical'],    dtype=float)
    nc  = np.array(bl[presta]['NonCritical'], dtype=float)
    tot = np.where(cr+nc == 0, 1, cr+nc)
    cr_pct = cr / tot * 100
    nc_pct = nc / tot * 100

    fig = base_fig(11, 5)
    ax  = fig.add_axes([0.08, 0.14, 0.88, 0.70])
    style_ax(ax, presta)

    ax.bar(x, cr_pct, color=CRIT_C, alpha=0.88, label='Critical',     width=0.55)
    ax.bar(x, nc_pct, color=NC_C,   alpha=0.88, label='Non-Critical', width=0.55, bottom=cr_pct)

    ax.set_ylim(0, 105)
    for xi, cp, np_ in zip(x, cr_pct, nc_pct):
        ax.text(xi, cp/2,     f'{cp:.1f}%', ha='center', va='center', color='white', fontsize=9, fontweight='bold')
        ax.text(xi, cp+np_/2, f'{np_:.1f}%', ha='center', va='center', color='white', fontsize=9, fontweight='bold')

    ax.set_xticks(x); ax.set_xticklabels(weeks, color=TEXT)
    ax.set_ylabel('% of Backlog', color=SUBTEXT)
    ax.legend(facecolor=BG, edgecolor=GRID, labelcolor=TEXT, fontsize=9, framealpha=0.7)

    title_block(fig, f'{presta} — Critical vs Non-Critical Share per Week',
                'Percentage breakdown of open backlog per snapshot week')
    fig.patches.append(mpatches.FancyBboxPatch(
        (0, 0.97), 1, 0.03, transform=fig.transFigure,
        color=c, alpha=0.85, zorder=10))

    return save(fig, outdir, f'C_{presta}_critical_split.png')


# ── Chart D: All-teams Backlog Comparison ─────────────────────────────────────

def chart_comparison(weeks, bl, outdir):
    x  = np.arange(len(weeks))
    w  = 0.25

    fig = base_fig(13, 5.5)
    ax  = fig.add_axes([0.07, 0.14, 0.90, 0.70])
    style_ax(ax)

    for i, presta in enumerate(PRESTA):
        offset = (i - 1) * w
        vals = np.array(bl[presta]['Total'])
        bars = ax.bar(x + offset, vals, width=w, color=TEAM_C[presta],
                      alpha=0.88, label=presta, zorder=3)
        for b, v in zip(bars, vals):
            ax.text(b.get_x()+b.get_width()/2, b.get_height()+4,
                    str(v), ha='center', va='bottom',
                    color=TEAM_C[presta], fontsize=8, fontweight='bold')

    ax.set_xticks(x); ax.set_xticklabels(weeks, color=TEXT)
    ax.legend(facecolor=BG, edgecolor=GRID, labelcolor=TEXT, fontsize=10, framealpha=0.7)
    ax.set_ylabel('Total Open Tickets', color=SUBTEXT)

    title_block(fig, 'All Prestataires — Backlog Comparison by Week',
                'Side-by-side total open tickets per team')

    return save(fig, outdir, 'D_all_teams_comparison.png')


# ── Chart E: Resolution Rate ──────────────────────────────────────────────────

def chart_resolution(weeks, inn, out, outdir):
    x = np.arange(len(weeks))
    w = 0.25

    fig = base_fig(13, 5.5)
    ax  = fig.add_axes([0.07, 0.14, 0.90, 0.70])
    style_ax(ax)

    for i, presta in enumerate(PRESTA):
        offset = (i - 1) * w
        rates  = []
        for wi in range(len(weeks)):
            iv = inn[presta]['Total'][wi]
            ov = out[presta]['Total'][wi]
            rates.append(round(ov/iv, 2) if iv > 0 else 0.0)
        bars = ax.bar(x + offset, rates, width=w, color=TEAM_C[presta],
                      alpha=0.88, label=presta, zorder=3)
        for b, r in zip(bars, rates):
            if r:
                ax.text(b.get_x()+b.get_width()/2, b.get_height()+0.015,
                        f'{r:.2f}', ha='center', va='bottom',
                        color=TEAM_C[presta], fontsize=8, fontweight='bold')

    ax.axhline(1.0, color='#FFD166', lw=1.8, ls='--', zorder=5,
               label='Break-even (1.0)')
    ax.set_xticks(x); ax.set_xticklabels(weeks, color=TEXT)
    ax.set_ylabel('OUT / IN ratio', color=SUBTEXT)
    ax.legend(facecolor=BG, edgecolor=GRID, labelcolor=TEXT, fontsize=9, framealpha=0.7)

    title_block(fig, 'Resolution Rate — OUT ÷ IN per Team per Week',
                'A ratio > 1.0 (gold line) means more tickets closed than opened — healthy trend')

    return save(fig, outdir, 'E_resolution_rate.png')


# ── Chart F: Heatmap ──────────────────────────────────────────────────────────

def chart_heatmap(weeks, bl, outdir):
    col_labels = weeks[1:]
    data = []
    for p in PRESTA:
        tot    = bl[p]['Total']
        deltas = [tot[i] - tot[i-1] for i in range(1, len(tot))]
        data.append(deltas)
    data = np.array(data, dtype=float)
    vmax = max(abs(data).max(), 1)

    fig = base_fig(11, 3.8)
    ax  = fig.add_axes([0.10, 0.18, 0.82, 0.60])
    ax.set_facecolor(PANEL)

    im = ax.imshow(data, cmap='RdYlGn_r', aspect='auto', vmin=-vmax, vmax=vmax)

    ax.set_xticks(range(len(col_labels))); ax.set_xticklabels(col_labels, color=TEXT, fontsize=10)
    ax.set_yticks(range(len(PRESTA)));     ax.set_yticklabels(PRESTA,     color=TEXT, fontsize=10)
    ax.tick_params(length=0)
    for sp in ax.spines.values(): sp.set_color(GRID)

    for i in range(len(PRESTA)):
        for j in range(len(col_labels)):
            v = int(data[i, j])
            ax.text(j, i, f'{v:+d}', ha='center', va='center',
                    color='white', fontsize=13, fontweight='bold')

    cbar = fig.colorbar(im, ax=ax, pad=0.02, shrink=0.85)
    cbar.ax.yaxis.set_tick_params(color=SUBTEXT)
    plt.setp(cbar.ax.yaxis.get_ticklabels(), color=SUBTEXT, fontsize=8)
    cbar.set_label('Δ Backlog', color=SUBTEXT, fontsize=9)
    cbar.outline.set_edgecolor(GRID)

    title_block(fig, 'Week-over-Week Backlog Change Heatmap',
                'Red = backlog growing  |  Green = backlog shrinking')

    return save(fig, outdir, 'F_heatmap.png')


# ── Excel report ──────────────────────────────────────────────────────────────

def build_excel(paths, outdir):
    from openpyxl.styles import Font, Alignment, PatternFill
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'Dashboard'
    ws.sheet_view.showGridLines = False

    ws['A1'] = '📊  RF Alarm Ticket Analytics Dashboard'
    ws['A1'].font      = Font(name='Calibri', size=20, bold=True, color='4ECDC4')
    ws['A1'].alignment = Alignment(horizontal='center')
    ws.merge_cells('A1:P1')
    ws.row_dimensions[1].height = 38

    # Layout: 2 columns, images stacked
    positions = ['A3','J3', 'A32','J32', 'A61','J61', 'A90','J90', 'A119','J119', 'A148']
    for path, pos in zip(paths, positions):
        img = XLImage(path)
        img.width  = int(img.width  * 0.68)
        img.height = int(img.height * 0.68)
        ws.add_image(img, pos)

    out = os.path.join(outdir, 'RF_Analytics_Report.xlsx')
    wb.save(out)
    print(f'\n  ✓ Excel: {out}')


# ── Main ──────────────────────────────────────────────────────────────────────

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--json',   required=True)
    ap.add_argument('--outdir', default='output_charts')
    args = ap.parse_args()
    os.makedirs(args.outdir, exist_ok=True)

    weeks, bl, inn, out = load(args.json)
    print(f'Weeks: {weeks}\n\nGenerating charts …')

    paths = []
    for p in PRESTA:
        paths.append(chart_backlog_per_presta(p, weeks, bl, args.outdir))
        paths.append(chart_waterfall_per_presta(p, weeks, bl, inn, out, args.outdir))
        paths.append(chart_crit_split_per_presta(p, weeks, bl, args.outdir))

    paths.append(chart_comparison(weeks, bl, args.outdir))
    paths.append(chart_resolution(weeks, inn, out, args.outdir))
    paths.append(chart_heatmap(weeks, bl, args.outdir))

    print('\nBuilding Excel report …')
    build_excel(paths, args.outdir)
    print(f'\nDone → {os.path.abspath(args.outdir)}/')


if __name__ == '__main__':
    main()
