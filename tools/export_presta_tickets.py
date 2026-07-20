#!/usr/bin/env python3
"""
export_presta_tickets.py
========================
For each external prestataire (BTScom, Nomatis, Circet), output one Excel file
containing one sheet per week with these columns:

    N° Ticket | Code Site | Créé le - Date | Dernier EDS | Action en Cours
    | Critique | VIP | Plan d'été

Critique / VIP / Plan d'été are always "Oui" or "Non".

Usage
-----
python3 tools/export_presta_tickets.py \\
  --data   "Traitement des TTs SD/Data SD_Plan d'été.xlsx" \\
  --keywords "Traitement des TTs SD/Alarm_Keywords_Matching.xlsx" \\
  --input  "Traitement des TTs SD/TT en cours Orange maroc SD 08_06_2026.xlsx" \\
           "Traitement des TTs SD/TT en cours Orange maroc SD 15_06_2026.xlsx" \\
           ... \\
  --outdir output_presta/
"""

import argparse
import os
import sys
import datetime

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------------------
# Import shared helpers from process_tickets
# ---------------------------------------------------------------------------
sys.path.insert(0, os.path.dirname(__file__))
from process_tickets import (
    load_reference, load_keywords, AlarmClassifier,
    _parse_eds, _norm,
    EDS_TO_PRESTA, TARGET_EDS,
)

# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------
PRESTA_LIST   = ['BTScom', 'Nomatis', 'Circet']
EDS_TO_INT    = {str(k): k for k in TARGET_EDS}   # '504119' -> 504119
TMC_EDS       = 504022


def normalize_site_code(site: str) -> str:
    """
    Strip one leading zero from a 4-digit numeric suffix.
    Examples: ASI0071 → ASI071, FNI0007 → FNI007, AGA1004 → AGA1004 (unchanged)
    Mirrors the Site_traité column computed by the analyst in Feuil3.
    """
    import re as _re
    m = _re.match(r'^([A-Za-z]+)(0)(\d{3})$', site.strip())
    if m:
        return m.group(1) + m.group(3)
    return site.strip()

COLUMNS = [
    'N° Ticket',
    'Code Site',
    'Créé le - Date',
    'Dernier EDS',
    'Action en Cours',
    'Critique',
    'VIP',
    "Plan d'été",
]

# Colour palette per presta
PRESTA_COLORS = {
    'BTScom':  'FF4472C4',   # blue
    'Nomatis': 'FFED7D31',   # orange
    'Circet':  'FF70AD47',   # green
}

# ---------------------------------------------------------------------------
# Step 1: Load VIP and Plan d'été lookup from Data SD
# ---------------------------------------------------------------------------

def load_site_info(data_path: str) -> dict:
    """
    Returns dict: site_code (upper) -> {'vip': 'Oui'|'Non', 'plan': 'Oui'|'Non'}

    Data SD layout (0-indexed):
        col 6 = SITE code
        col 4 = VIP   ('VIP' means VIP, else not)
        col 7 = Plan d'été ('Oui' means yes, else not)
    """
    wb = openpyxl.load_workbook(data_path, read_only=True, data_only=True)
    ws = wb['Data']
    site_info = {}
    for i, row in enumerate(ws.iter_rows(values_only=True)):
        if i == 0:
            continue
        site = str(row[6]).strip() if row[6] else None
        if not site or site == 'None':
            continue
        vip  = 'Oui' if str(row[4]).strip() == 'VIP' else 'Non'
        plan = 'Oui' if str(row[7]).strip() == 'Oui' else 'Non'
        site_info[site.upper()] = {'vip': vip, 'plan': plan}
    wb.close()
    print(f"Site info loaded: {len(site_info)} sites.")
    return site_info


# ---------------------------------------------------------------------------
# Step 2: Extract ticket rows from a weekly file
# ---------------------------------------------------------------------------

def _bool_oui(val) -> str:
    """Convert various truthy values to 'Oui' / 'Non'."""
    if val is None:
        return 'Non'
    s = str(val).strip()
    return 'Oui' if s in ('Oui', 'VIP', 'oui', 'OUI') else 'Non'


def _safe_date(val):
    """Return a Python date/datetime from an Excel cell value, or None."""
    if val is None:
        return None
    if isinstance(val, (datetime.datetime, datetime.date)):
        return val
    if isinstance(val, float):
        # Excel serial date
        try:
            return datetime.datetime(1899, 12, 30) + datetime.timedelta(days=val)
        except Exception:
            return None
    if isinstance(val, str):
        for fmt in ('%Y-%m-%d %H:%M:%S', '%Y-%m-%d', '%d/%m/%Y'):
            try:
                return datetime.datetime.strptime(val.strip(), fmt)
            except ValueError:
                continue
    return None


def extract_tickets_feuil3(wb, classifier, site_info: dict) -> list[dict]:
    """
    W23: Feuil3 (pre-computed Critique / VIP / Plan).
    Date is sourced from Rapport 3 in the same workbook (joined by ticket ID).

    Feuil3 layout (0-indexed):
        0 = N° ticket
        1 = EDS active (int)
        2 = Presta
        3 = alarme  (Action en cours)
        4 = site    (Code Site)
        6 = VIP     ('VIP' or '#N/A')
        7 = Critique ('Oui' or '#N/A')
        8 = Plan d'été ('Oui' or '#N/A')

    Rapport 3 layout (0-indexed):
        0 = N° ticket
        5 = Crée le - Date
    """
    if 'Feuil3' not in wb.sheetnames:
        return []

    # Build date lookup from Rapport 3
    date_by_tid = {}
    if 'Rapport 3' in wb.sheetnames:
        ws_r3 = wb['Rapport 3']
        for i, row in enumerate(ws_r3.iter_rows(values_only=True)):
            if i == 0:
                continue
            tid = str(row[0]).strip() if row[0] else ''
            if tid and tid not in date_by_tid:
                date_by_tid[tid] = _safe_date(row[5])

    ws = wb['Feuil3']
    seen = set()
    tickets = []

    for i, row in enumerate(ws.iter_rows(values_only=True)):
        if i == 0:
            continue
        tid = str(row[0]).strip() if row[0] else ''
        if not tid or tid in seen:
            continue
        eds_id = _parse_eds(row[1])
        if eds_id not in TARGET_EDS or eds_id == TMC_EDS:
            continue
        seen.add(tid)

        presta = EDS_TO_PRESTA[eds_id]
        site   = normalize_site_code(str(row[4]).strip() if row[4] else '')
        action = str(row[3]).strip() if row[3] else ''
        crit   = _bool_oui(row[7])
        vip    = _bool_oui(row[6])
        plan   = _bool_oui(row[8])
        date   = date_by_tid.get(tid)

        tickets.append({
            'presta':  presta,
            'tid':     tid,
            'site':    site,
            'date':    date,
            'eds':     eds_id,
            'action':  action,
            'crit':    crit,
            'vip':     vip,
            'plan':    plan,
        })

    return tickets


def extract_tickets_rapport3(wb, classifier, site_info: dict) -> list[dict]:
    """
    W24+ Rapport 3: dynamically locates header row and column positions.

    Old layout (W24-W27): blank=row0, header on row0, ticket=col0, site=col1,
                          date=col5, EDS=col7, action=col9.
    New layout (W28+):    blank=row0, header on row1 (shifted by 1 col),
                          ticket=col1, site=col2, date=col6, EDS=col8, action=col10.
    """
    if 'Rapport 3' not in wb.sheetnames:
        return []

    ws = wb['Rapport 3']
    seen = set()
    tickets = []
    import re as _re

    # ── Find header row and column indices ────────────────────────────────────
    header_row_idx = None
    tid_col = site_col = date_col = eds_col = act_col = None

    for ri, row in enumerate(ws.iter_rows(values_only=True)):
        if ri > 10:
            break
        for ci, cell in enumerate(row):
            cell_str = str(cell).strip().lower() if cell is not None else ''
            if 'n° ticket' in cell_str or 'n ticket' in cell_str:
                header_row_idx = ri
                tid_col = ci
                break
        if header_row_idx is not None:
            for ci, cell in enumerate(row):
                cell_str = str(cell).strip().lower() if cell is not None else ''
                if 'impact ressource' in cell_str or ('identifiant 1' in cell_str and site_col is None):
                    site_col = ci
                elif 'crée le' in cell_str or 'cree le' in cell_str:
                    date_col = ci
                elif 'dernier eds actif' in cell_str:
                    eds_col = ci
                elif 'action en cours' in cell_str:
                    act_col = ci
            break

    # Fallback to old known layout
    if header_row_idx is None:
        header_row_idx, tid_col, site_col, date_col, eds_col, act_col = 0, 0, 1, 5, 7, 9

    if site_col is None: site_col = tid_col + 1
    if date_col is None: date_col = tid_col + 5
    if eds_col  is None: eds_col  = tid_col + 7
    if act_col  is None: act_col  = tid_col + 9

    # ── Process data rows ─────────────────────────────────────────────────────
    for i, row in enumerate(ws.iter_rows(values_only=True)):
        if i <= header_row_idx:
            continue
        if tid_col >= len(row):
            continue
        tid = str(row[tid_col]).strip() if row[tid_col] is not None else ''
        if not tid or tid in seen:
            continue

        eds_val = row[eds_col] if eds_col < len(row) else None
        eds_id = _parse_eds(eds_val)
        if eds_id not in TARGET_EDS or eds_id == TMC_EDS:
            continue
        seen.add(tid)

        presta = EDS_TO_PRESTA[eds_id]

        site_raw = str(row[site_col]).strip() if site_col < len(row) and row[site_col] is not None else ''
        site = normalize_site_code(
            _re.sub(r'_BTS_\d+$', '', site_raw, flags=_re.IGNORECASE).strip()
        )
        date   = _safe_date(row[date_col]) if date_col < len(row) else None
        action = str(row[act_col]).strip() if act_col < len(row) and row[act_col] is not None else ''

        crit = 'Oui' if classifier.classify_presta(action) == 'Critical' else 'Non'

        info = site_info.get(site.upper(), {})
        vip  = info.get('vip',  'Non')
        plan = info.get('plan', 'Non')

        tickets.append({
            'presta':  presta,
            'tid':     tid,
            'site':    site,
            'date':    date,
            'eds':     eds_id,
            'action':  action,
            'crit':    crit,
            'vip':     vip,
            'plan':    plan,
        })

    return tickets


def extract_tickets(filepath: str, classifier, site_info: dict) -> tuple[str, list[dict]]:
    """
    Returns (week_label, list_of_ticket_dicts).
    Chooses the best available sheet automatically.
    """
    wb = openpyxl.load_workbook(filepath, read_only=True, data_only=True)

    # Determine week label from filename
    fname = os.path.basename(filepath)
    week_label = fname  # fallback

    # Check for Feuil3 with usable data (W23 pattern)
    use_feuil3 = False
    if 'Feuil3' in wb.sheetnames:
        for i, row in enumerate(wb['Feuil3'].iter_rows(values_only=True)):
            if i == 0:
                continue
            eds = _parse_eds(row[1]) if len(row) > 1 else None
            if eds in TARGET_EDS:
                val = str(row[7]).strip() if len(row) > 7 and row[7] is not None else ''
                if val == 'Oui':
                    use_feuil3 = True
                    break

    if use_feuil3:
        tickets = extract_tickets_feuil3(wb, classifier, site_info)
        source = 'Feuil3'
    elif 'Rapport 3' in wb.sheetnames:
        tickets = extract_tickets_rapport3(wb, classifier, site_info)
        source = 'Rapport 3'
    else:
        tickets = []
        source  = 'none'

    wb.close()
    print(f"  {fname}: {source} → {len(tickets)} Presta tickets")
    return tickets


# ---------------------------------------------------------------------------
# Step 3: Write styled Excel output
# ---------------------------------------------------------------------------

def _make_header_style(color_hex: str):
    """Return Font, Fill, Alignment for the header row."""
    font  = Font(bold=True, color='FFFFFFFF', size=11)
    fill  = PatternFill('solid', fgColor=color_hex[2:])   # strip leading 'FF'
    align = Alignment(horizontal='center', vertical='center', wrap_text=True)
    return font, fill, align


def _thin_border():
    side = Side(style='thin', color='FF000000')
    return Border(left=side, right=side, top=side, bottom=side)


def write_presta_excel(
    presta: str,
    weeks_tickets: list[tuple[str, list[dict]]],
    outdir: str,
):
    """
    Creates one workbook per presta with one sheet per week.

    weeks_tickets: list of (week_label, [ticket_dicts filtered to this presta])
    """
    color = PRESTA_COLORS[presta]
    hdr_font, hdr_fill, hdr_align = _make_header_style(color)
    thin = _thin_border()
    data_align = Alignment(vertical='center', wrap_text=False)
    date_fmt = 'DD/MM/YYYY'

    wb_out = openpyxl.Workbook()
    wb_out.remove(wb_out.active)   # remove default sheet

    for week_label, tickets in weeks_tickets:
        ws = wb_out.create_sheet(title=week_label)

        # --- Header row ---
        ws.row_dimensions[1].height = 30
        for col_idx, col_name in enumerate(COLUMNS, start=1):
            cell = ws.cell(row=1, column=col_idx, value=col_name)
            cell.font  = hdr_font
            cell.fill  = hdr_fill
            cell.alignment = hdr_align
            cell.border = thin

        # --- Data rows ---
        for row_idx, t in enumerate(tickets, start=2):
            ws.row_dimensions[row_idx].height = 18
            values = [
                t['tid'],
                t['site'],
                t['date'],
                t['eds'],
                t['action'],
                t['crit'],
                t['vip'],
                t['plan'],
            ]
            for col_idx, val in enumerate(values, start=1):
                cell = ws.cell(row=row_idx, column=col_idx, value=val)
                cell.border = thin
                cell.alignment = data_align
                # Date formatting
                if col_idx == 3 and isinstance(val, (datetime.datetime, datetime.date)):
                    cell.number_format = date_fmt
                # Colour Oui/Non cells
                if col_idx in (6, 7, 8) and val == 'Oui':
                    cell.fill = PatternFill('solid', fgColor='C6EFCE')  # light green
                    cell.font = Font(color='276221')

        # --- Column widths ---
        col_widths = [16, 12, 16, 12, 45, 10, 8, 10]
        for i, width in enumerate(col_widths, start=1):
            ws.column_dimensions[get_column_letter(i)].width = width

        # Freeze header
        ws.freeze_panes = 'A2'
        # Auto-filter
        ws.auto_filter.ref = f"A1:{get_column_letter(len(COLUMNS))}1"

    out_path = os.path.join(outdir, f"TT_{presta}.xlsx")
    wb_out.save(out_path)
    print(f"  ✓ Saved: {out_path}")
    return out_path


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main():
    ap = argparse.ArgumentParser(description='Export per-presta ticket Excel files.')
    ap.add_argument('--data',     required=True, help='Data SD Excel path')
    ap.add_argument('--keywords', required=True, help='Alarm keywords Excel path')
    ap.add_argument('--input',    required=True, nargs='+', help='Weekly snapshot files (in order)')
    ap.add_argument('--outdir',   default='output_presta', help='Output directory')
    args = ap.parse_args()

    os.makedirs(args.outdir, exist_ok=True)

    # Load classifier
    presta_crit, tmc_crit, tmc_nc = load_reference(args.data)
    keywords = load_keywords(args.keywords)
    classifier = AlarmClassifier(presta_crit, tmc_crit, tmc_nc, keywords)

    # Load site info
    site_info = load_site_info(args.data)

    # Determine week labels from filenames (DD_MM_YYYY → "WXX DD/MM")
    def week_label(path: str, idx: int) -> str:
        fname = os.path.basename(path)
        import re
        m = re.search(r'(\d{2})_(\d{2})_(\d{4})', fname)
        if m:
            dd, mm, yyyy = m.groups()
            return f"W{23 + idx} {dd}-{mm}"
        return f"W{23 + idx}"

    print("\n=== Extracting tickets from weekly files ===")
    all_weeks: list[tuple[str, list[dict]]] = []
    for idx, filepath in enumerate(args.input):
        label = week_label(filepath, idx)
        tickets = extract_tickets(filepath, classifier, site_info)
        all_weeks.append((label, tickets))

    print("\n=== Writing per-presta Excel files ===")
    for presta in PRESTA_LIST:
        weeks_for_presta = [
            (lbl, [t for t in tickets if t['presta'] == presta])
            for lbl, tickets in all_weeks
        ]
        total = sum(len(t) for _, t in weeks_for_presta)
        print(f"\n  {presta}: {total} total ticket-rows across {len(weeks_for_presta)} weeks")
        write_presta_excel(presta, weeks_for_presta, args.outdir)

    print(f"\nDone. Files written to: {os.path.abspath(args.outdir)}/")


if __name__ == '__main__':
    main()
