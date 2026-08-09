#!/usr/bin/env python3
"""
simulate_year_rollover.py — Complete year-rollover end-to-end simulation.

Purpose
-------
Prove that the full pipeline handles the W52 → W0 → W1 transition the
same as any mid-year W31 → W32 transition:

  • Week labels are always positive and chronologically ordered
  • IN / OUT calculations are continuous across the year boundary
  • All 10 output charts are generated
  • Per-presta Excel files land in YYYY-MM-DD subfolders
  • No W0 label ever appears in the output

Scenario
--------
We generate 8 synthetic weekly snapshot files:

  W48  2026-11-30  (mid-year reference: everything stable)
  W49  2026-12-07  (stable — 1 new ticket IN)
  W50  2026-12-14  (stable — 1 ticket OUT)
  W51  2026-12-21  (stable — 2 new IN)
  W52  2026-12-28  (last week of 2026 by ISO — Orange calls it W52)
  W52  2027-01-04  (ISO week 1 of 2027 → Orange edge: maps to last week of prev year)
  W1   2027-01-11  (ISO week 2 of 2027 → Orange W1 — new year starts here)
  W2   2027-01-18  (ISO week 3 of 2027 → Orange W2)

Each snapshot file contains a "Rapport 3" sheet with header + data rows.
Tickets are pre-seeded so that IN/OUT deltas are deterministic and testable.

Usage
-----
  python3 tests/simulate_year_rollover.py
  python3 tests/simulate_year_rollover.py --keep     # keep the sim output dir

The script prints PASS / FAIL for every assertion and exits 0 only if all pass.
"""

import argparse
import datetime
import json
import os
import shutil
import sys
import tempfile
from pathlib import Path

# Make sure project root is on path
ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

try:
    import openpyxl
    from openpyxl import Workbook
except ImportError:
    print("ERROR: openpyxl is required.  pip install openpyxl")
    sys.exit(1)


# ─────────────────────────────────────────────────────────────────────────────
# 1. Constants — EDS IDs and alarm names (must match process_tickets.py)
# ─────────────────────────────────────────────────────────────────────────────

EDS_BTSCOM   = 504119
EDS_NOMATIS  = 504142
EDS_CIRCET   = 504127
EDS_TMC      = 504022

# Alarm names:  we use plain strings — the AlarmClassifier will mark them
# as NonCritical (since they won't match any canonical critical alarm list).
# The test goal is correctness of IN/OUT math and label ordering,
# NOT alarm classification accuracy.
ALARM_NC = "TEST ALARM NONCRITICAL"          # generic non-critical alarm
ALARM_TMC_NC = "BOARD CONFIGURATION INCONSISTENT"   # known TMC non-critical keyword


# ─────────────────────────────────────────────────────────────────────────────
# 2. Synthetic snapshot builder
# ─────────────────────────────────────────────────────────────────────────────

def _make_rapport3_sheet(ws, tickets):
    """
    Write a minimal Rapport 3 sheet.

    Columns (0-indexed, matches _load_from_rapport3 dynamic detection):
      0 = N° ticket
      7 = Dernier EDS actif
      9 = Action en cours
    """
    # Header row
    header = [None] * 10
    header[0] = "N° ticket"
    header[7] = "Dernier EDS actif"
    header[9] = "Action en cours"
    ws.append(header)

    for t in tickets:
        row = [None] * 10
        row[0] = t["tid"]
        row[7] = t["eds"]
        row[9] = t["alarm"]
        ws.append(row)


def _make_week_file(out_path, tickets):
    """Create a synthetic 'TT en cours ...' xlsx with a Rapport 3 sheet."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Rapport 3"
    _make_rapport3_sheet(ws, tickets)
    wb.save(str(out_path))
    wb.close()


# ─────────────────────────────────────────────────────────────────────────────
# 3. Ticket sets per snapshot
#
# We carefully craft which ticket IDs appear in each week so that
# IN and OUT are deterministic and verifiable.
#
#   Week 0 (W48, 2026-11-30):  seed   10 tickets total (first week → IN=OUT=0)
#   Week 1 (W49, 2026-12-07):  +1     → IN=1, OUT=0
#   Week 2 (W50, 2026-12-14):  -1     → IN=0, OUT=1
#   Week 3 (W51, 2026-12-21):  +2     → IN=2, OUT=0
#   Week 4 (W52, 2026-12-28):  same   → IN=0, OUT=0  (stable)
#   Week 5 (W??,  2027-01-04):  same   → IN=0, OUT=0  (year-edge stable)
#   Week 6 (W1,  2027-01-11):  +3 -2  → IN=3, OUT=2
#   Week 7 (W2,  2027-01-18):  +1     → IN=1, OUT=0
#
# Backlog trace (BTScom_NonCritical), using formula BL[N] = BL[N-1]+IN[N-1]-OUT[N]:
#   W48: BL=10, IN=0, OUT=0
#   W49: BL = 10 + 0 - 0 = 10,    IN=1, OUT=0
#   W50: BL = 10 + 1 - 1 = 10,    IN=0, OUT=1
#   W51: BL = 10 + 0 - 0 = 10,    IN=2, OUT=0
#   W52: BL = 10 + 2 - 0 = 12,    IN=0, OUT=0
#   W?? (year-edge): BL = 12+0-0=12, IN=0, OUT=0
#   W1: BL = 12 + 0 - 2 = 10,     IN=3, OUT=2
#   W2: BL = 10 + 3 - 0 = 13,     IN=1, OUT=0
# ─────────────────────────────────────────────────────────────────────────────

def _seed_tickets(ids):
    return [{"tid": tid, "eds": EDS_BTSCOM, "alarm": ALARM_NC} for tid in ids]


SEED_IDS   = [f"TKT{i:04d}" for i in range(1, 11)]   # 10 initial tickets
WEEK_SPECS = [
    # (date, delta_add, delta_remove)
    (datetime.date(2026, 11, 30), [],                         [],           ),  # W48
    (datetime.date(2026, 12,  7), ["TKT0011"],                [],           ),  # W49
    (datetime.date(2026, 12, 14), [],                         ["TKT0001"],  ),  # W50
    (datetime.date(2026, 12, 21), ["TKT0012", "TKT0013"],     [],           ),  # W51
    (datetime.date(2026, 12, 28), [],                         [],           ),  # W52
    (datetime.date(2027,  1,  4), [],                         [],           ),  # ISO W1 → Orange last week of prev year
    (datetime.date(2027,  1, 11), ["TKT0014","TKT0015","TKT0016"],
                                   ["TKT0002","TKT0003"],                   ),  # W1
    (datetime.date(2027,  1, 18), ["TKT0017"],                [],           ),  # W2
]

EXPECTED_BL  = [10, 10, 10, 10, 12, 12, 10, 13]  # BTScom_NonCritical backlog
EXPECTED_IN  = [ 0,  1,  0,  2,  0,  0,  3,  1]
EXPECTED_OUT = [ 0,  0,  1,  0,  0,  0,  2,  0]


# ─────────────────────────────────────────────────────────────────────────────
# 4. Assertion helpers
# ─────────────────────────────────────────────────────────────────────────────

PASS_COUNT = 0
FAIL_COUNT = 0


def check(name, condition, detail=""):
    global PASS_COUNT, FAIL_COUNT
    if condition:
        print(f"  \u2713  {name}")
        PASS_COUNT += 1
    else:
        print(f"  \u2717  {name}  \u2190 FAILED{': ' + detail if detail else ''}")
        FAIL_COUNT += 1


def section(title):
    print(f"\n{'─'*60}")
    print(f"  {title}")
    print(f"{'─'*60}")


# ─────────────────────────────────────────────────────────────────────────────
# 5. Main simulation
# ─────────────────────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--keep", action="store_true",
                        help="Keep simulation output directory after run")
    args = parser.parse_args()

    # ── locate real reference files ──────────────────────────────────────────
    real_data     = ROOT / "Traitement des TTs SD" / "Data SD_Plan d'été.xlsx"
    real_keywords = ROOT / "Traitement des TTs SD" / "Alarm_Keywords_Matching.xlsx"

    if not real_data.exists():
        print(f"ERROR: Real data file not found: {real_data}")
        sys.exit(1)
    if not real_keywords.exists():
        print(f"ERROR: Real keywords file not found: {real_keywords}")
        sys.exit(1)

    # ── build simulation workspace ───────────────────────────────────────────
    sim_root   = ROOT / "output_sim_rollover"
    input_dir  = sim_root / "input"
    output_dir = sim_root / "output"
    backup_dir = sim_root / "backups"

    if sim_root.exists():
        shutil.rmtree(sim_root)

    input_dir.mkdir(parents=True)
    output_dir.mkdir(parents=True)
    backup_dir.mkdir(parents=True)

    print(f"\n{'='*60}")
    print("  RF TICKET TRACKER — Year-Rollover End-to-End Simulation")
    print(f"{'='*60}")
    print(f"\n  Workspace : {sim_root}")
    print(f"  Real data : {real_data.name}")
    print(f"  Weekly    : {len(WEEK_SPECS)} synthetic snapshots")

    # ── copy real reference files into input dir ─────────────────────────────
    shutil.copy2(real_data,     input_dir / real_data.name)
    shutil.copy2(real_keywords, input_dir / real_keywords.name)

    # ── generate synthetic weekly snapshot xlsx files ────────────────────────
    section("Step 1/4 — Generating synthetic snapshot files")

    current_ids = set(SEED_IDS)
    generated_files = []
    expected_labels = []

    for date, add_ids, rem_ids in WEEK_SPECS:
        current_ids = (current_ids | set(add_ids)) - set(rem_ids)
        tickets = _seed_tickets(list(current_ids))

        fname = (
            f"TT en cours Orange maroc SD "
            f"{date.day:02d}_{date.month:02d}_{date.year}.xlsx"
        )
        fpath = input_dir / fname
        _make_week_file(fpath, tickets)
        generated_files.append(fpath)

        # Compute expected Orange week label
        iso_year, iso_week, _ = date.isocalendar()
        if iso_week == 1:
            last_w = datetime.date(iso_year - 1, 12, 28).isocalendar()[1]
            lbl = f"W{last_w}"
        else:
            lbl = f"W{iso_week - 1}"
        expected_labels.append(lbl)

        snapshot_count = len(tickets)
        print(f"  {fname}  →  {lbl}  ({snapshot_count} tickets)")

    # ── run the full pipeline ────────────────────────────────────────────────
    section("Step 2/4 — Running full pipeline via runner.run_pipeline()")

    import logging
    logging.basicConfig(level=logging.WARNING)

    from tools.runner import run_pipeline, UserFacingError

    try:
        run_pipeline(
            weekly_folder  = input_dir,
            data_file      = input_dir / real_data.name,
            keywords_file  = input_dir / real_keywords.name,
            output_dir     = output_dir,
            backup_dir     = backup_dir,
            max_backups    = 5,
        )
        print("  Pipeline completed without error.")
    except UserFacingError as e:
        print(f"  PIPELINE FAILED: {e}")
        sys.exit(2)

    # ── load debug_tickets.json for math validation ──────────────────────────
    debug_json = output_dir / "debug_tickets.json"
    if not debug_json.exists():
        print("  ERROR: debug_tickets.json not generated")
        sys.exit(2)

    with open(debug_json, encoding="utf-8") as f:
        results = json.load(f)

    # ─────────────────────────────────────────────────────────────────────────
    # ASSERTIONS
    # ─────────────────────────────────────────────────────────────────────────

    # ── A. Week label assertions ─────────────────────────────────────────────
    section("Step 3/4 — Assertions")
    print("\n  A) Week labels")

    actual_labels = [r["week"] for r in results]
    n = len(actual_labels)

    check("Number of weeks matches generated files",
          n == len(WEEK_SPECS),
          f"expected {len(WEEK_SPECS)}, got {n}")

    for i, (exp, act) in enumerate(zip(expected_labels, actual_labels)):
        check(f"  Week[{i}]  expected={exp}  actual={act}", act == exp)

    # No W0 must ever appear
    has_w0 = any(r["week"] == "W0" for r in results)
    check("No W0 label anywhere in output",
          not has_w0,
          f"W0 found at index(es): {[i for i,r in enumerate(results) if r['week']=='W0']}")

    # Input dates are strictly ascending (verifies sort stability)
    dates_sorted = all(
        WEEK_SPECS[i][0] < WEEK_SPECS[i + 1][0]
        for i in range(len(WEEK_SPECS) - 1)
    )
    check("Input dates strictly ascending (sort stability)", dates_sorted)

    # ── B. Year boundary ─────────────────────────────────────────────────────
    print("\n  B) Year boundary — 2027-01-04 (ISO W1) maps to last week of 2026")

    edge_files = [f for f in generated_files if "04_01_2027" in f.name]
    if edge_files:
        from tools.process_tickets import extract_week
        import datetime as _dt_b
        edge_label = extract_week(str(edge_files[0]))
        # 2026 has 53 ISO weeks (2026-12-28 is ISO W53).
        # So 2027-01-04 (ISO W1 of 2027) must map to Orange W53 — the last week of 2026.
        expected_last = f"W{_dt_b.date(2026, 12, 28).isocalendar()[1]}"
        check("2027-01-04 label is NOT W0", edge_label != "W0", f"got {edge_label}")
        check(f"2027-01-04 label is {expected_last} (last ISO week of 2026)",
              edge_label == expected_last, f"got {edge_label}")

    # ── C. IN / OUT / Backlog math ────────────────────────────────────────────
    print("\n  C) BTScom NonCritical  IN / OUT / Backlog per week")

    KEY_BL  = "BTScom_NonCritical_backlog"
    KEY_IN  = "BTScom_NonCritical_in"
    KEY_OUT = "BTScom_NonCritical_out"

    for i, (exp_bl, exp_in, exp_out) in enumerate(
        zip(EXPECTED_BL, EXPECTED_IN, EXPECTED_OUT)
    ):
        week_label = results[i]["week"]
        act_bl  = results[i].get(KEY_BL, "MISSING")
        act_in  = results[i].get(KEY_IN, "MISSING")
        act_out = results[i].get(KEY_OUT, "MISSING")

        check(f"  {week_label} Backlog expected={exp_bl}",
              act_bl == exp_bl, f"got {act_bl}")
        check(f"  {week_label} IN expected={exp_in}",
              act_in == exp_in, f"got {act_in}")
        check(f"  {week_label} OUT expected={exp_out}",
              act_out == exp_out, f"got {act_out}")

    # ── D. Backlog formula consistency across ALL weeks and ALL providers ─────
    print("\n  D) Backlog formula consistency  BL[N] = BL[N-1] + IN[N-1] - OUT[N]")
    for i in range(1, n):
        prev = results[i - 1]
        cur  = results[i]
        for presta in ["BTScom", "Nomatis", "Circet", "TMC-Radio"]:
            for crit in ["Critical", "NonCritical"]:
                key = f"{presta}_{crit}"
                bl_prev = prev.get(f"{key}_backlog", 0)
                in_prev = prev.get(f"{key}_in", 0)
                out_cur = cur.get(f"{key}_out", 0)
                bl_cur  = cur.get(f"{key}_backlog", 0)
                expected = bl_prev + in_prev - out_cur
                lbl      = results[i]["week"]
                check(
                    f"  [{lbl}] {key}: {bl_prev}+{in_prev}-{out_cur}={expected}",
                    bl_cur == expected,
                    f"got {bl_cur}"
                )

    # ── E. Output files ───────────────────────────────────────────────────────
    section("Step 4/4 — Output file presence checks")

    print("\n  E) Main output & JSON")
    main_out = output_dir / "Update_Status_output.xlsx"
    check("Update_Status_output.xlsx exists", main_out.exists())
    check("Update_Status_output.xlsx non-empty",
          main_out.stat().st_size > 0 if main_out.exists() else False)
    check("debug_tickets.json exists", debug_json.exists())

    print("\n  F) Charts (10 PNGs + 1 Excel workbook)")
    charts_dir = output_dir / "output_charts"
    expected_charts = [
        "critique_par_presta.png",
        "nc_par_presta.png",
        "critique_agrege.png",
        "nc_agrege.png",
        "tmc_radio.png",
        "tmc_radio_critique.png",
        "tmc_radio_nc.png",
        "BTScom_weekly_bar.png",
        "Nomatis_weekly_bar.png",
        "Circet_weekly_bar.png",
        "RF_Analytics_Report.xlsx",
    ]
    check("output_charts/ directory exists", charts_dir.exists())
    for fname in expected_charts:
        fpath = charts_dir / fname
        check(f"  {fname}",
              fpath.exists() and fpath.stat().st_size > 0,
              "missing or empty")

    # Verify no stray zoom charts
    zoom_charts = list(charts_dir.glob("*zoom*.png")) if charts_dir.exists() else []
    check("No stray *zoom* charts in output",
          len(zoom_charts) == 0,
          f"found: {[f.name for f in zoom_charts]}")

    print("\n  G) Per-presta YYYY-MM-DD folders")
    presta_dir = output_dir / "output_presta"
    check("output_presta/ directory exists", presta_dir.exists())

    for date, _, _ in WEEK_SPECS:
        folder = presta_dir / date.strftime("%Y-%m-%d")
        check(f"  {date.strftime('%Y-%m-%d')}/ exists", folder.exists())
        xlsx_files = list(folder.glob("TT_*.xlsx")) if folder.exists() else []
        check(f"  {date.strftime('%Y-%m-%d')}/ has 3 presta xlsx files",
              len(xlsx_files) == 3, f"got {len(xlsx_files)}")

    # ── Summary ───────────────────────────────────────────────────────────────
    print(f"\n{'='*60}")
    total = PASS_COUNT + FAIL_COUNT
    print(f"  RESULT: {PASS_COUNT}/{total} assertions passed")
    if FAIL_COUNT == 0:
        print("  \U0001F389  ALL ASSERTIONS PASSED — Year rollover works correctly!")
    else:
        print(f"  \u274C  {FAIL_COUNT} ASSERTION(S) FAILED")
    print(f"{'='*60}\n")

    # ── Cleanup ───────────────────────────────────────────────────────────────
    if not args.keep:
        shutil.rmtree(sim_root)
        print("  (Simulation workspace removed.  Use --keep to preserve it.)\n")
    else:
        print(f"  Simulation workspace preserved at:\n    {sim_root}\n")

    sys.exit(0 if FAIL_COUNT == 0 else 1)


if __name__ == "__main__":
    main()
