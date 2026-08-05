#!/usr/bin/env python3
"""
RF Ticket Tracking — Weekly Backlog Processor
Usage:
    python3 process_tickets.py \\
        --data   "path/to/Data SD_Plan d'été.xlsx" \\
        --keywords "path/to/Alarm_Keywords_Matching.xlsx" \\
        --input  "TT en cours Orange maroc SD 08_06_2026.xlsx" \\
                 "TT en cours Orange maroc SD 15_06_2026.xlsx" ... \\
        --output output.xlsx

Rules:
  - Data source: "Rapport 3" sheet in each TT en cours file.
      col A = N° ticket
      col H = Dernier EDS actif (numeric EDS ID)
      col J = Action en cours  (alarm name string)
  - Dedup: per (ticket_id, EDS_id) pair — same ticket may appear for multiple EDS,
            but only one row per ticket per target EDS is kept (first wins).
  - Classification for Presta (BTScom/Nomatis/Circet):
      Critical    = alarm name EXACTLY matches one in the Presta critical alarm list
                    (VLOOKUP-style: normalized whitespace + case-insensitive)
      NonCritical = everything else (alarm not in list)
  - Classification for TMC-Radio (EDS 504022):
      Critical    = exact/substring/keyword match against TMC critical alarm list
      NonCritical = exact/substring/keyword match against TMC non-critical alarm list
      Ignored     = no match (not counted)
  - Backlog formula: Backlog[N] = count of tickets in week N's snapshot
                     IN[N]  = tickets in N not in N-1
                     OUT[N] = tickets in N-1 not in N
                     (Backlog[N] = Backlog[N-1] + IN[N] - OUT[N] always holds)
"""

import argparse
import glob
import os
import re
import sys

try:
    import openpyxl
except ImportError:
    print("ERROR: openpyxl is required. Run: pip install openpyxl", file=sys.stderr)
    sys.exit(1)


# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------

EDS_TO_PRESTA = {
    504119: 'BTScom',
    504142: 'Nomatis',
    504127: 'Circet',
    504022: 'TMC-Radio',
}
TARGET_EDS = set(EDS_TO_PRESTA.keys())
PRESTA_TEAMS = {'BTScom', 'Nomatis', 'Circet'}


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def _norm(s: str) -> str:
    """Normalize string for comparison: strip, collapse spaces, uppercase."""
    return re.sub(r'\s+', ' ', s.strip()).upper()


def _parse_eds(val) -> int | None:
    """Convert a cell value to an integer EDS ID, or None."""
    if isinstance(val, float):
        return int(val)
    if isinstance(val, int):
        return val
    if isinstance(val, str):
        try:
            return int(val.strip())
        except ValueError:
            return None
    return None


# ---------------------------------------------------------------------------
# Step 1: Load reference data
# ---------------------------------------------------------------------------

def load_reference(data_path: str):
    """
    Read Data SD_Plan d'été.xlsx, sheet 'Data':
      col J (idx 9)  = Presta alarm name
      col K (idx 10) = 'Oui' if critical
      col Q (idx 16) = TMC alarm name
      col R (idx 17) = 'Critique' / 'Non critique'
      col M (idx 12) = EDS ID  (redundant; we use the hardcoded map)
      col N (idx 13) = Provider name

    Returns:
        presta_crit_exact: set of normalized alarm names (Presta critical)
        tmc_crit_exact:    set of normalized alarm names (TMC critical)
        tmc_nc_exact:      set of normalized alarm names (TMC non-critical)
    """
    presta_crit_exact = set()
    tmc_crit_exact = set()
    tmc_nc_exact = set()

    wb = openpyxl.load_workbook(data_path, read_only=True, data_only=True)
    ws = wb['Data']
    for i, row in enumerate(ws.iter_rows(values_only=True)):
        if i == 0:
            continue  # header row
        j_name = row[9]   # Presta alarm name
        k_crit = row[10]  # 'Oui' = critical
        q_name = row[16]  # TMC alarm name
        r_crit = row[17]  # 'Critique' / 'Non critique' / 'Non Critique'

        if j_name:
            name_n = _norm(str(j_name))
            if k_crit and str(k_crit).strip().lower() == 'oui':
                presta_crit_exact.add(name_n)

        if q_name:
            name_n = _norm(str(q_name))
            rc = str(r_crit).strip().lower() if r_crit else ''
            if 'critique' in rc and 'non' not in rc:
                tmc_crit_exact.add(name_n)
            else:
                tmc_nc_exact.add(name_n)

    wb.close()
    print(f"Reference loaded: {len(presta_crit_exact)} Presta critical alarms, "
          f"{len(tmc_crit_exact)} TMC critical, {len(tmc_nc_exact)} TMC non-critical.")
    return presta_crit_exact, tmc_crit_exact, tmc_nc_exact


# ---------------------------------------------------------------------------
# Step 2: Load keyword overrides
# ---------------------------------------------------------------------------

def load_keywords(keywords_path: str) -> dict:
    """
    Read Alarm_Keywords_Matching.xlsx, sheet 'Alarm Keywords':
      col B (idx 1) = canonical alarm name
      col E-I (idx 4-8) = keywords

    Returns: dict mapping normalized alarm name -> list of normalized keywords.
    Only used for TMC-Radio fuzzy matching.
    """
    keywords_by_alarm = {}
    wb = openpyxl.load_workbook(keywords_path, read_only=True, data_only=True)
    ws = wb['Alarm Keywords']
    for i, row in enumerate(ws.iter_rows(values_only=True)):
        if i == 0:
            continue
        alarm_name = row[1]
        if alarm_name:
            kws = [_norm(str(k)) for k in row[4:9] if k is not None]
            keywords_by_alarm[_norm(str(alarm_name))] = kws
    wb.close()
    print(f"Keywords loaded: {len(keywords_by_alarm)} alarm entries.")
    return keywords_by_alarm


# ---------------------------------------------------------------------------
# Step 3: Alarm classifier
# ---------------------------------------------------------------------------

class AlarmClassifier:
    """
    Classify alarm strings as Critical, NonCritical, or None (ignore).

    Presta strategy (exact match only — mirrors Excel VLOOKUP):
        Critical    = normalized alarm in presta_crit_exact set
        NonCritical = anything else (alarm not in list)

    TMC strategy (exact → substring → keyword, in that order):
        Critical    = match against tmc_crit_exact
        NonCritical = match against tmc_nc_exact
        None/Ignore = no match
    """

    def __init__(self, presta_crit_exact, tmc_crit_exact, tmc_nc_exact, keywords_by_alarm):
        self.presta_crit = presta_crit_exact
        self.tmc_crit = tmc_crit_exact
        self.tmc_nc = tmc_nc_exact
        self.keywords = keywords_by_alarm

    def classify_presta(self, alarm_str: str) -> str:
        """Returns 'Critical' or 'NonCritical'.

        Strategy (mirrors Feuil3 VLOOKUP + keyword fallback):
          1. Exact match against canonical critical alarm name list.
          2. Canonical alarm name is a substring of the input alarm string
             (handles multi-alarm concatenations like
             "ALD MAINTENANCE LINK FAILURE + RF Unit Maintenance").
          3. Keyword match from Alarm_Keywords_Matching.xlsx
             (handles abbreviated shorthand like "VSWR", "VSWR-------TDD").
        """
        if not alarm_str:
            return 'NonCritical'
        alarm_n = _norm(alarm_str)
        # 1. Exact match
        if alarm_n in self.presta_crit:
            return 'Critical'
        # 2. Substring: canonical name contained in the input string
        for a in sorted(self.presta_crit, key=len, reverse=True):
            if a in alarm_n:
                return 'Critical'
        # 3. Safe keyword match — only use keywords that are specific enough
        #    to not cause false positives. Broad keywords like 'ALD', 'LINK FAILURE',
        #    'FER' match too many unrelated alarm names and are excluded.
        SAFE_KEYWORDS = {
            'VSWR', 'RF UNIT VSWR', 'VSWR THRESHOLD',
            'RTWP/RSSI', 'RSSI UNBALANCED', 'RTWP UNBALANCED',
            'INTERFERENCE NOISE POWER', 'RX CHANNEL INTERFERENCE',
            'RSSI TOO LOW', 'RTWP TOO LOW',
        }
        for a in self.presta_crit:
            for kw in self.keywords.get(a, []):
                if kw and kw in SAFE_KEYWORDS and kw in alarm_n:
                    return 'Critical'
        return 'NonCritical'



    def classify_tmc(self, alarm_str: str) -> str | None:
        """Returns 'Critical', 'NonCritical', or None (ignore).

        Strategy (exact → substring → safe-keyword):
          None/Ignore is returned when no match is found, meaning the ticket
          is excluded from TMC tracking entirely (not a tracked alarm type).
        """
        if not alarm_str:
            return None
        alarm_n = _norm(alarm_str)

        # 1. Exact match
        if alarm_n in self.tmc_crit:
            return 'Critical'
        if alarm_n in self.tmc_nc:
            return 'NonCritical'

        # 2. Substring: canonical name must be contained in the input alarm string
        for a in sorted(self.tmc_crit, key=len, reverse=True):
            if a in alarm_n:
                return 'Critical'
        for a in sorted(self.tmc_nc, key=len, reverse=True):
            if a in alarm_n:
                return 'NonCritical'

        # 3. Safe keyword match — only very specific keywords to avoid false positives.
        #    Broad keywords like 'INTERFACE FAULT', 'LICENSED LIMIT', 'S1' etc. are
        #    excluded because they match unrelated alarms (gNodeB X2, Data Config, etc.).
        TMC_SAFE_KEYWORDS_CRIT = {
            'CARRIER CONFIGURATION', 'LICENSE DATA LOSS', 'LICENSE ON TRIAL',
            'NO LICENSE RUNNING', 'USER PLANE FAULT', 'USER PLANE FAILURE',
            'AUTOMATIC CERTIFICATE UPDATE FAILED', 'CERT UPDATE FAILURE',
            'SYSTEM DYNAMIC TRAFFIC EXCEEDING', 'TRAFFIC EXCEEDING LICENSED LIMIT',
        }
        TMC_SAFE_KEYWORDS_NC = {
            'BOARD CONFIGURATION INCONSISTENT', 'RESOURCE GROUP CONFIGURATION',
            'BOARD TYPE AND CONFIGURATION MISMATCH', 'CERTIFICATE INVALID',
            'CONFIGURATION FAILURE', 'EXTERNAL CLOCK REFERENCE',
            'LOGICAL OBJECT BINDING ERROR', 'REMOTE MAINTENANCE LINK',
            'SYSTEM CLOCK FAILURE', 'IP CLOCK LINK FAILURE',
        }
        for kw in TMC_SAFE_KEYWORDS_CRIT:
            if kw in alarm_n:
                return 'Critical'
        for kw in TMC_SAFE_KEYWORDS_NC:
            if kw in alarm_n:
                return 'NonCritical'

        return None  # Ignore — not a tracked TMC alarm type


# ---------------------------------------------------------------------------
# Step 4: Load one week's tickets
#
# Source sheet priority (resolved at runtime):
#   1. Feuil3   — pre-computed Critique (Oui/‌#N/A). Present in W23.
#   2. Rapport 3 — main ticket export. Used for W24-W27.
#   3. Rapport 2 — secondary export (fallback).
#   4. Feuil1   — raw sheet fallback.
#
# Classification:
#   Feuil3  : uses pre-computed Critique column directly.
#   Others  : AlarmClassifier applied to alarm/action name.
# ---------------------------------------------------------------------------


def _load_from_feuil1(wb: 'openpyxl.Workbook', classifier: 'AlarmClassifier') -> dict:
    """
    Load tickets from the 'Feuil1' sheet.

    Layout (0-indexed columns):
        0 = ticket ID
        1 = EDS active  (integer like 504119)
        3 = alarm name

    Returns ticket_map: ticket_id -> {'presta': str, 'criticality': str}
    """
    if 'Feuil1' not in wb.sheetnames:
        return {}

    ws = wb['Feuil1']
    seen = set()
    ticket_map = {}

    for i, row in enumerate(ws.iter_rows(values_only=True)):
        if i == 0:
            continue  # skip header
        tid = str(row[0]).strip() if row[0] else ''
        if not tid or tid in seen:
            continue

        eds_id = _parse_eds(row[1])
        if eds_id not in TARGET_EDS:
            continue

        seen.add(tid)
        presta = EDS_TO_PRESTA[eds_id]
        alarm  = str(row[3]).strip() if row[3] else ''

        if presta == 'TMC-Radio':
            crit = classifier.classify_tmc(alarm)
            if crit is None:
                continue  # unrecognised TMC alarm → skip
        else:
            crit = classifier.classify_presta(alarm)

        ticket_map[tid] = {'presta': presta, 'criticality': crit}

    return ticket_map


def _load_from_feuil3(wb: 'openpyxl.Workbook', classifier: 'AlarmClassifier') -> dict:
    """
    Load tickets from the 'Feuil3' sheet (W23 ground-truth, pre-computed Critique).

    For Presta tickets: uses the pre-computed Critique column directly
    (Oui=Critical, #N/A=NonCritical).

    For TMC-Radio: Feuil3 never contains TMC rows, so we supplement from
    Feuil1 (same layout: col 0=ticket, col 1=EDS, col 3=alarm).

    Returns ticket_map: ticket_id -> {'presta': str, 'criticality': str}
    """
    if 'Feuil3' not in wb.sheetnames:
        return {}

    ws = wb['Feuil3']
    seen = set()
    ticket_map = {}

    # --- Presta tickets from Feuil3 (pre-computed Critique) ---
    for i, row in enumerate(ws.iter_rows(values_only=True)):
        if i == 0:
            continue
        tid = str(row[0]).strip() if row[0] else ''
        if not tid or tid in seen:
            continue
        eds_id = _parse_eds(row[1])
        if eds_id not in TARGET_EDS:
            continue
        seen.add(tid)
        presta = EDS_TO_PRESTA[eds_id]
        if presta == 'TMC-Radio':
            # Feuil3 has no TMC rows — handled separately below
            continue
        crit_raw = str(row[7]).strip() if row[7] is not None else ''
        crit = 'Critical' if crit_raw == 'Oui' else 'NonCritical'
        ticket_map[tid] = {'presta': presta, 'criticality': crit}

    # --- TMC-Radio tickets from Feuil1 (same column layout; AlarmClassifier) ---
    if 'Feuil1' in wb.sheetnames:
        ws1 = wb['Feuil1']
        for i, row in enumerate(ws1.iter_rows(values_only=True)):
            if i == 0:
                continue
            tid = str(row[0]).strip() if row[0] else ''
            if not tid or tid in seen:
                continue
            eds_id = _parse_eds(row[1])
            if eds_id != 504022:   # 504022 = TMC-Radio
                continue
            seen.add(tid)
            alarm = str(row[3]).strip() if row[3] else ''
            crit = classifier.classify_tmc(alarm)
            if crit is None:
                continue
            ticket_map[tid] = {'presta': 'TMC-Radio', 'criticality': crit}

    return ticket_map


def _find_cols(ws, col_names: list) -> tuple:
    """
    Scan first 10 rows of a worksheet to locate the header row and map column names to indices.
    Matches are case-insensitive and check if name is in cell value.
    """
    for ri, row in enumerate(ws.iter_rows(values_only=True)):
        if ri > 10:
            break
        row_str = [str(cell).lower().strip() if cell is not None else '' for cell in row]
        if any('n° ticket' in cell or 'n ticket' in cell or 'ticket id' in cell or 'étiquettes de lignes' in cell for cell in row_str):
            col_map = {}
            for name in col_names:
                name_lower = name.lower()
                found_idx = None
                for ci, cell_val in enumerate(row_str):
                    if name_lower in cell_val:
                        found_idx = ci
                        break
                if found_idx is None:
                    # Fallback matching
                    if name == 'Action en cours':
                        for alt in ['alarme', 'action', 'description']:
                            for ci, cell_val in enumerate(row_str):
                                if alt in cell_val:
                                    found_idx = ci
                                    break
                            if found_idx is not None:
                                break
                    elif name == 'Dernier EDS actif':
                        for alt in ['eds active', 'dernier eds', 'eds']:
                            for ci, cell_val in enumerate(row_str):
                                if alt in cell_val:
                                    found_idx = ci
                                    break
                            if found_idx is not None:
                                break
                    elif name == 'Impact ressource.Identifiant 1 ressource':
                        for alt in ['site', 'ressource', 'code site', 'identifiant 1']:
                            for ci, cell_val in enumerate(row_str):
                                if alt in cell_val:
                                    found_idx = ci
                                    break
                            if found_idx is not None:
                                break
                    elif name == 'Crée le - Date':
                        for alt in ['crée', 'cree', 'date']:
                            for ci, cell_val in enumerate(row_str):
                                if alt in cell_val:
                                    found_idx = ci
                                    break
                            if found_idx is not None:
                                break
                col_map[name] = found_idx
            return ri, col_map
    raise ValueError("Header not found")


def _load_from_rapport3(wb: 'openpyxl.Workbook', classifier: 'AlarmClassifier') -> dict:
    """
    Load tickets from the 'Rapport 3' sheet.

    Dynamically locates the header row and column positions so it handles
    both the old layout (W24-W27: ticket=col0, EDS=col7, action=col9) and
    the new layout (W28+: blank row 0 pushes everything right by 1).
    """
    if 'Rapport 3' not in wb.sheetnames:
        return {}

    ws = wb['Rapport 3']
    seen = set()
    ticket_map = {}

    # ── Locate header row by scanning up to row 10 for a cell matching 'N° ticket' ──
    header_row_idx = None
    tid_col = eds_col = act_col = None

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
            # Now map other needed columns from the same header row
            for ci, cell in enumerate(row):
                cell_str = str(cell).strip().lower() if cell is not None else ''
                if 'dernier eds actif' in cell_str or ('dernier eds' in cell_str and 'actif' in cell_str):
                    eds_col = ci
                elif 'action en cours' in cell_str:
                    act_col = ci
            break

    # Fallback to old known layout if header detection failed
    if header_row_idx is None:
        header_row_idx, tid_col, eds_col, act_col = 0, 0, 7, 9

    # Provide safe fallbacks for any individual column not found
    if eds_col is None:
        eds_col = tid_col + 7  # relative offset from old layout
    if act_col is None:
        act_col = tid_col + 9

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
        if eds_id not in TARGET_EDS:
            continue

        seen.add(tid)
        presta = EDS_TO_PRESTA[eds_id]
        alarm = str(row[act_col]).strip() if act_col < len(row) and row[act_col] is not None else ''

        if presta == 'TMC-Radio':
            crit = classifier.classify_tmc(alarm)
            if crit is None:
                continue
        else:
            crit = classifier.classify_presta(alarm)

        ticket_map[tid] = {'presta': presta, 'criticality': crit}

    return ticket_map


def _load_from_rapport2(wb: 'openpyxl.Workbook', classifier: 'AlarmClassifier') -> dict:
    """
    Load tickets from the 'Rapport 2' sheet.

    Layout (0-indexed columns; actual data starts at row index 2):
        Row 1 = header row
        Col 10 = N° ticket
        Col  4 = Dernier EDS actif  (integer string like '504119')
        Col 15 = Action en cours     (alarm/action name — used for classification)

    Returns ticket_map: ticket_id -> {'presta': str, 'criticality': str}
    """
    if 'Rapport 2' not in wb.sheetnames:
        return {}

    ws = wb['Rapport 2']
    seen = set()
    ticket_map = {}

    for i, row in enumerate(ws.iter_rows(values_only=True)):
        if i < 2:
            continue
        tid = str(row[10]).strip() if row[10] else ''
        if not tid or tid in seen:
            continue

        eds_id = _parse_eds(row[4])
        if eds_id not in TARGET_EDS:
            continue

        seen.add(tid)
        presta = EDS_TO_PRESTA[eds_id]
        action = str(row[15]).strip() if row[15] else ''

        if presta == 'TMC-Radio':
            crit = classifier.classify_tmc(action)
            if crit is None:
                continue
        else:
            crit = classifier.classify_presta(action)

        ticket_map[tid] = {'presta': presta, 'criticality': crit}

    return ticket_map




def load_week_tickets(filepath: str, classifier: AlarmClassifier) -> dict:
    """
    Load tickets for one weekly snapshot file.

    Source sheet priority:
      1. Feuil3 with valid pre-computed Critique — present in W23.
         Valid = has at least one target-EDS row with Critique='Oui'.
      2. Rapport 3 + AlarmClassifier — main extract for W24-W27.
      3. Rapport 2 + AlarmClassifier — fallback if Rapport 3 absent.
      4. Feuil1 + AlarmClassifier — last resort.

    Returns:
        dict: ticket_id -> {'presta': str, 'criticality': 'Critical'|'NonCritical'}
    """
    wb = openpyxl.load_workbook(filepath, read_only=True, data_only=True)
    fname = os.path.basename(filepath)

    # Try Feuil3 only if it has real pre-computed Critique data
    use_feuil3 = False
    if 'Feuil3' in wb.sheetnames:
        ws_f3 = wb['Feuil3']
        for i, row in enumerate(ws_f3.iter_rows(values_only=True)):
            if i == 0:
                continue
            eds_id = _parse_eds(row[1]) if len(row) > 1 else None
            if eds_id in TARGET_EDS:
                crit_raw = str(row[7]).strip() if len(row) > 7 and row[7] is not None else ''
                if crit_raw == 'Oui':
                    use_feuil3 = True
                    break

    if use_feuil3:
        print(f"  {fname}: Using Feuil3 (pre-computed Critique)")
        ticket_map = _load_from_feuil3(wb, classifier)
    elif 'Rapport 3' in wb.sheetnames:
        print(f"  {fname}: Using Rapport 3 + classifier")
        ticket_map = _load_from_rapport3(wb, classifier)
    elif 'Rapport 2' in wb.sheetnames:
        print(f"  {fname}: Using Rapport 2 + classifier")
        ticket_map = _load_from_rapport2(wb, classifier)
    elif 'Feuil1' in wb.sheetnames:
        print(f"  {fname}: Using Feuil1 + classifier")
        ticket_map = _load_from_feuil1(wb, classifier)
    else:
        print(f"  WARNING: No usable sheet found in {fname}", file=sys.stderr)
        wb.close()
        return {}

    wb.close()
    by_p = {}
    for info in ticket_map.values():
        k = (info['presta'], info['criticality'])
        by_p[k] = by_p.get(k, 0) + 1
    print(f"    → {len(ticket_map)} tickets: {by_p}")
    return ticket_map



# ---------------------------------------------------------------------------
# Step 5: Extract week number from filename
# ---------------------------------------------------------------------------

def extract_date_from_filename(filepath: str):
    """
    Extract (year, month, day) from filenames like 'TT en cours ... DD_MM_YYYY.xlsx'.
    Returns a datetime.date, or None if not found.
    """
    import datetime
    name = os.path.basename(filepath)
    m = re.search(r'(\d{2})_(\d{2})_(\d{4})', name)
    if not m:
        return None
    day, month, year = int(m.group(1)), int(m.group(2)), int(m.group(3))
    try:
        return datetime.date(year, month, day)
    except ValueError:
        return None


def extract_week(filepath: str) -> str:
    """
    Extract Orange-internal week label from filename like 'TT en cours ... DD_MM_YYYY.xlsx'.
    Returns e.g. 'W23'.

    Orange internal week = ISO week - 1.
    Edge case: if the date falls in ISO week 1 (e.g. Jan 1-3 of a new year),
    iso_week - 1 = 0 which is invalid.  In that case we return the last week
    of the previous year (W52 or W53 depending on the year).
    """
    import datetime as _dt
    d = extract_date_from_filename(filepath)
    if d is None:
        return 'W??'
    iso_year, iso_week, _ = d.isocalendar()
    if iso_week == 1:
        # Dec 28 is always in the last ISO week of its year
        last_week = _dt.date(iso_year - 1, 12, 28).isocalendar()[1]
        return f"W{last_week}"
    return f"W{iso_week - 1}"


# ---------------------------------------------------------------------------
# Step 6: Compute stats
# ---------------------------------------------------------------------------

def compute_stats(weeks_data: list) -> list:
    """
    weeks_data: list of (week_label, ticket_map) sorted by week.
    Returns list of dicts, one per week, with IN/OUT/Backlog per provider+criticality.

    Backlog formula (correct):
        Backlog[N] = Backlog[N-1] + IN[N-1] - OUT[N]

    Where:
        IN[N]  = tickets present in week N but NOT in week N-1  (newly opened)
        OUT[N] = tickets present in week N-1 but NOT in week N  (resolved/transferred)

    First week: Backlog = raw snapshot count, IN = OUT = 0.
    """
    providers = list(EDS_TO_PRESTA.values())
    crits = ['Critical', 'NonCritical']
    results = []

    prev_sets = None  # {(presta, crit): set of ticket_ids}

    for week_label, ticket_map in weeks_data:
        # Build sets for this week
        cur_sets = {}
        for pc in [(p, c) for p in providers for c in crits]:
            cur_sets[pc] = set()
        for tid, info in ticket_map.items():
            p = info['presta']
            c = info['criticality']
            cur_sets[(p, c)].add(tid)

        week_stats = {'week': week_label}
        for pc in [(p, c) for p in providers for c in crits]:
            cur = cur_sets[pc]
            key = f"{pc[0]}_{pc[1]}"

            if prev_sets is None:
                # First week: raw snapshot; IN/OUT both 0
                in_tickets = set()
                out_tickets = set()
                IN      = 0
                OUT     = 0
                backlog = len(cur)
            else:
                prev    = prev_sets[pc]
                in_tickets = cur - prev
                out_tickets = prev - cur
                IN      = len(in_tickets)   # new tickets this week vs last
                OUT     = len(out_tickets)   # resolved/left this week vs last

                # Backlog[N] = Backlog[N-1] + IN[N-1] - OUT[N]
                prev_backlog = results[-1][f"{key}_backlog"]
                prev_in      = results[-1][f"{key}_in"]
                backlog      = prev_backlog + prev_in - OUT

            week_stats[f"{key}_backlog"] = backlog
            week_stats[f"{key}_in"]      = IN
            week_stats[f"{key}_out"]     = OUT
            week_stats[f"{key}_in_tickets"] = list(in_tickets)
            week_stats[f"{key}_out_tickets"] = list(out_tickets)

        results.append(week_stats)
        prev_sets = cur_sets

    return results


# ---------------------------------------------------------------------------
# Step 7: Write output Excel
# ---------------------------------------------------------------------------

def write_output(results: list, output_path: str):
    """
    Write results to Excel in the exact layout of Update_Status_30_06_2026.xlsx.

    Sheet 'Final' layout (columns):
      Col A      = row labels (Out / Backlog / IN)
      Col B..F   = week data  (5 weeks → B..F)
      Col G      = empty separator
      Col H      = right-side table title
      Col I..M   = right-side week data

    Sheet 'status par Presta' layout:
      Rows 1-4:  BTScom  (same left/right split)
      Row 5:     empty
      Rows 6-9:  Circet
      Row 10:    empty
      Rows 11-14: Nomatis
    """
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    wb = openpyxl.Workbook()

    # --- Color palette (matching Orange Maroc brand) ---
    ORANGE    = "FF7900"
    DARK_GRAY = "404040"
    WHITE     = "FFFFFF"
    BLUE_NUM  = "1F3864"   # dark blue for numbers
    RED_NC    = "C00000"   # red for NC header

    n_weeks = len(results)
    week_labels = [r['week'] for r in results]

    # Right-side table starts after: 1 (label col) + n_weeks (data) + 1 (gap) + 1 (right label)
    RIGHT_COL = 1 + n_weeks + 2          # first data col of right table = RIGHT_COL + 1
    RIGHT_LABEL_COL = 1 + n_weeks + 1 + 1  # = n_weeks + 3

    def _styled(ws, row, col, value=None, bold=False, bg=None, fg="000000",
                halign="center", wrap=False, italic=False):
        c = ws.cell(row=row, column=col)
        if value is not None:
            c.value = value
        font_kw = dict(bold=bold, italic=italic, color=fg)
        c.font = Font(**font_kw)
        if bg:
            c.fill = PatternFill("solid", fgColor=bg)
        c.alignment = Alignment(horizontal=halign, vertical="center", wrap_text=wrap)
        return c

    def write_block(ws, start_row, start_col, title, key_prefix, bg_title, fg_title,
                    bg_row_out=None, bg_row_bl="DEEAF1", bg_row_in=None):
        """Write 4-row block: header row + Out + Backlog + IN."""
        # Header: title in col start_col, week labels next
        c = _styled(ws, start_row, start_col, title, bold=True,
                    bg=bg_title, fg=fg_title, halign="center")
        ws.row_dimensions[start_row].height = 20
        for wi, wlbl in enumerate(week_labels):
            _styled(ws, start_row, start_col + 1 + wi, wlbl, bold=True,
                    bg=DARK_GRAY, fg=WHITE, halign="center")

        # OUT row
        _styled(ws, start_row+1, start_col, "Out", bold=True,
                bg=bg_row_out, fg="000000", halign="left")
        for wi, r in enumerate(results):
            v = -r.get(f"{key_prefix}_out", 0)
            _styled(ws, start_row+1, start_col+1+wi, v if v != 0 else None,
                    bg=bg_row_out, fg="FF0000" if v < 0 else "000000", halign="center")

        # Backlog row
        _styled(ws, start_row+2, start_col, "Backlog", bold=True,
                bg=bg_row_bl, fg="000000", halign="left")
        for wi, r in enumerate(results):
            v = r.get(f"{key_prefix}_backlog", 0)
            _styled(ws, start_row+2, start_col+1+wi, v or None,
                    bold=True, bg=bg_row_bl, fg=BLUE_NUM, halign="center")

        # IN row
        _styled(ws, start_row+3, start_col, "IN", bold=True,
                bg=bg_row_in, fg="000000", halign="left")
        for wi, r in enumerate(results):
            v = r.get(f"{key_prefix}_in", 0)
            _styled(ws, start_row+3, start_col+1+wi, v if v != 0 else None,
                    bg=bg_row_in, fg="008000" if v > 0 else "000000", halign="center")

    # Third block starts after: label + n_weeks + gap + label + n_weeks + gap + label
    THIRD_LABEL_COL = RIGHT_LABEL_COL + 1 + n_weeks + 1  # gap of 1 between right and third

    def set_col_widths(ws, include_third=False):
        ws.column_dimensions[get_column_letter(1)].width = 26
        for wi in range(n_weeks):
            ws.column_dimensions[get_column_letter(2 + wi)].width = 7
        ws.column_dimensions[get_column_letter(RIGHT_LABEL_COL - 1)].width = 3   # gap
        ws.column_dimensions[get_column_letter(RIGHT_LABEL_COL)].width = 28
        for wi in range(n_weeks):
            ws.column_dimensions[get_column_letter(RIGHT_LABEL_COL + 1 + wi)].width = 7
        if include_third:
            ws.column_dimensions[get_column_letter(THIRD_LABEL_COL - 1)].width = 3  # gap
            ws.column_dimensions[get_column_letter(THIRD_LABEL_COL)].width = 26
            for wi in range(n_weeks):
                ws.column_dimensions[get_column_letter(THIRD_LABEL_COL + 1 + wi)].width = 7

    # Precompute combined Presta totals (Critical + NonCritical) and per-presta combined
    PRESTA_NAMES = ['BTScom', 'Nomatis', 'Circet']
    for r in results:
        for cl in ['Critical', 'NonCritical']:
            r[f"Presta_{cl}_backlog"] = sum(r.get(f"{p}_{cl}_backlog", 0) for p in PRESTA_NAMES)
            r[f"Presta_{cl}_in"]      = sum(r.get(f"{p}_{cl}_in",      0) for p in PRESTA_NAMES)
            r[f"Presta_{cl}_out"]     = sum(r.get(f"{p}_{cl}_out",     0) for p in PRESTA_NAMES)
        # Per-presta combined (Critical + NonCritical)
        for p in PRESTA_NAMES:
            for metric in ['backlog', 'in', 'out']:
                r[f"{p}_Total_{metric}"] = (
                    r.get(f"{p}_Critical_{metric}",    0) +
                    r.get(f"{p}_NonCritical_{metric}", 0)
                )
        # All-Presta combined
        for metric in ['backlog', 'in', 'out']:
            r[f"Presta_Total_{metric}"] = sum(r.get(f"{p}_Total_{metric}", 0) for p in PRESTA_NAMES)
        # TMC-Radio combined
        for metric in ['backlog', 'in', 'out']:
            r[f"TMC-Radio_Total_{metric}"] = (
                r.get(f"TMC-Radio_Critical_{metric}",    0) +
                r.get(f"TMC-Radio_NonCritical_{metric}", 0)
            )

    # ---- Sheet: Final ----
    ws_final = wb.active
    ws_final.title = "Final"

    write_block(ws_final, 1, 1,
                "TT Critique TMC Radio", "TMC-Radio_Critical",
                ORANGE, WHITE)
    write_block(ws_final, 1, RIGHT_LABEL_COL,
                "TT Non Critique TMC Radio", "TMC-Radio_NonCritical",
                DARK_GRAY, WHITE)

    write_block(ws_final, 8, 1,
                "TT Critique Presta", "Presta_Critical",
                ORANGE, WHITE)
    write_block(ws_final, 8, RIGHT_LABEL_COL,
                "TT Non Critique Presta", "Presta_NonCritical",
                DARK_GRAY, WHITE)
    write_block(ws_final, 8, THIRD_LABEL_COL,
                "TT Total Presta (C + NC)", "Presta_Total",
                "1F7A4C", WHITE)   # deep green = combined

    # TMC-Radio combined (row 1 side, third column)
    write_block(ws_final, 1, THIRD_LABEL_COL,
                "TT Total TMC Radio (C + NC)", "TMC-Radio_Total",
                "1F4E79", WHITE)   # deep blue = combined

    set_col_widths(ws_final, include_third=True)

    # ---- Sheet: status par Presta ----
    ws_presta = wb.create_sheet("status par Presta")

    TEAL = "1F7A4C"   # combined total header colour
    blocks = [
        (1,  "BTScom",  "TT Critique BTSCOM",       "TT Non critique pour BTSCOM",  "TT Total BTSCOM (C + NC)"),
        (6,  "Circet",  "TT Critique pour Circet",  "TT Non critique pour Circet",  "TT Total Circet (C + NC)"),
        (11, "Nomatis", "TT Critique pour Nomatis", "TT Non critique pour Nomatis", "TT Total Nomatis (C + NC)"),
    ]
    for start_row, presta, title_crit, title_nc, title_total in blocks:
        write_block(ws_presta, start_row, 1,
                    title_crit, f"{presta}_Critical",
                    ORANGE, WHITE)
        write_block(ws_presta, start_row, RIGHT_LABEL_COL,
                    title_nc, f"{presta}_NonCritical",
                    RED_NC, WHITE)
        write_block(ws_presta, start_row, THIRD_LABEL_COL,
                    title_total, f"{presta}_Total",
                    TEAL, WHITE)   # third block = combined

    set_col_widths(ws_presta, include_third=True)

    wb.save(output_path)
    print(f"\nOutput written to: {output_path}")


# ---------------------------------------------------------------------------
# Step 8: Compare against reference (optional)
# ---------------------------------------------------------------------------

def print_comparison(results: list, reference_path: str):
    """
    Load the reference Excel and print a side-by-side backlog diff table.
    """
    try:
        wb_ref = openpyxl.load_workbook(reference_path, read_only=True, data_only=True)
    except Exception as e:
        print(f"  Could not load reference: {e}", file=sys.stderr)
        return

    ws = wb_ref['status par Presta']
    all_rows = list(ws.iter_rows(values_only=True))
    wb_ref.close()

    week_labels = [r['week'] for r in results]
    n_weeks = len(week_labels)

    # Find which column the week labels start in (left side)
    # Row 1 looks like: [title, W23, W24, W25, W26, W27, None, None, title2, W23, ...]
    hdr = all_rows[0]
    left_start = None
    right_start = None
    for ci, v in enumerate(hdr):
        if v == week_labels[0] and left_start is None:
            left_start = ci
        elif v == week_labels[0] and left_start is not None:
            right_start = ci
            break

    if left_start is None:
        print("  Could not parse reference header row.", file=sys.stderr)
        return

    # Build lookup: (presta, crit_label) -> backlog list
    # Blocks are at rows: BTScom=0..3, Circet=5..8, Nomatis=10..13 (0-indexed in all_rows)
    block_starts_presta = [(0, 'BTScom'), (5, 'Circet'), (10, 'Nomatis')]

    ref_data = {}
    for base, presta in block_starts_presta:
        # Find Backlog row within the 4-row block
        for side_col, cl in [(left_start, 'Critical'), (right_start, 'NonCritical')]:
            if side_col is None:
                continue
            # Scan base+1 .. base+3 for the row with label 'Backlog'
            for ri in range(base, min(base+4, len(all_rows))):
                row = all_rows[ri]
                if row[0] == 'Backlog':
                    ref_data[(presta, cl)] = [v or 0 for v in row[side_col:side_col+n_weeks]]
                    break

    print("\n=== Comparison vs Reference (Backlog) ===")
    print(f"{'Provider':<14} {'Category':<10} ", end='')
    for wl in week_labels:
        print(f"  {wl:>8}", end='')
    print()
    print("─" * (14 + 10 + 2 + n_weeks * 10))

    for presta in ['BTScom', 'Circet', 'Nomatis']:
        for cl in ['Critical', 'NonCritical']:
            key = f"{presta}_{cl}"
            ref_bl = ref_data.get((presta, cl), [0] * n_weeks)
            our_bl = [r.get(f"{key}_backlog", 0) for r in results]
            print(f"{presta:<14} {cl:<10} ", end='')
            for our, ref_v in zip(our_bl, ref_bl):
                diff = our - ref_v
                if diff == 0:
                    print(f"  {our:>4}(✓) ", end='')
                else:
                    print(f"  {our:>4}({diff:+d})", end='')
            print()
        print()



# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main():
    parser = argparse.ArgumentParser(description="RF Ticket Tracking — Weekly Processor")
    parser.add_argument('--data',      required=True, help="Path to Data SD_Plan d'été.xlsx")
    parser.add_argument('--keywords',  required=True, help="Path to Alarm_Keywords_Matching.xlsx")
    parser.add_argument('--input',     required=True, nargs='+',
                        help="Input TT en cours files (glob patterns or explicit paths)")
    parser.add_argument('--output',    default='Update_Status_output.xlsx',
                        help="Output Excel path (default: Update_Status_output.xlsx)")
    parser.add_argument('--reference', default=None,
                        help="Optional path to reference Excel for validation comparison")
    parser.add_argument('--debug-tickets', default=None,
                        help="Optional path to dump IN/OUT ticket IDs to JSON")
    args = parser.parse_args()

    # Expand globs in input
    input_files = []
    for pattern in args.input:
        expanded = glob.glob(pattern)
        if expanded:
            input_files.extend(sorted(expanded))
        else:
            input_files.append(pattern)
    input_files = sorted(set(input_files),
                         key=lambda f: extract_date_from_filename(f) or __import__('datetime').date.min)

    if not input_files:
        print("ERROR: No input files found.", file=sys.stderr)
        sys.exit(1)

    print(f"Input files ({len(input_files)}):")
    for f in input_files:
        print(f"  {f}")

    print("\n=== Loading reference data ===")
    presta_crit, tmc_crit, tmc_nc = load_reference(args.data)

    print("\n=== Loading keywords ===")
    keywords = load_keywords(args.keywords)

    classifier = AlarmClassifier(presta_crit, tmc_crit, tmc_nc, keywords)

    print("\n=== Loading weekly tickets ===")
    weeks_data = []
    for filepath in input_files:
        week = extract_week(filepath)
        date = extract_date_from_filename(filepath)   # used for stable sort
        print(f"  {week} — {os.path.basename(filepath)}")
        ticket_map = load_week_tickets(filepath, classifier)
        weeks_data.append((week, ticket_map, date))

    # Sort by actual calendar date — NOT by week-number integer.
    # Sorting by int(week[1:]) would place W1 of 2027 before W23 of 2026.
    import datetime as _dt
    weeks_data.sort(key=lambda x: x[2] or _dt.date.min)
    # Strip the date out now that sorting is done
    weeks_data = [(w, tm) for w, tm, _ in weeks_data]

    print("\n=== Computing stats ===")
    results = compute_stats(weeks_data)

    # ── Summary table ──────────────────────────────────────────────────────
    print("\n=== Backlog Summary ===")
    hdr = f"{'Provider':<12} {'Category':<10} " + " ".join(f"{r['week']:>5}" for r in results)
    print(hdr)
    print("─" * len(hdr))
    for p in ['BTScom', 'Nomatis', 'Circet', 'TMC-Radio']:
        for cl in ['Critical', 'NonCritical']:
            key = f"{p}_{cl}"
            row_str = f"{p:<12} {cl:<10} "
            row_str += " ".join(f"{r.get(key + '_backlog', 0):>5}" for r in results)
            print(row_str)
        print()

    if args.reference:
        print_comparison(results, args.reference)

    print("\n=== Writing output Excel ===")
    write_output(results, args.output)

    if args.debug_tickets:
        print(f"\n=== Dumping debug tickets to {args.debug_tickets} ===")
        import json
        with open(args.debug_tickets, 'w', encoding='utf-8') as f:
            json.dump(results, f, indent=2)

if __name__ == '__main__':
    main()


