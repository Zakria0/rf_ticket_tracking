"""
runner.py — Production-safe pipeline orchestrator for RF Ticket Tracker.

Responsibilities:
  1. Pre-flight validation of all inputs
  2. Input backup before any processing
  3. Run process_tickets → export_presta_tickets → generate_charts
  4. Atomic output writes (.tmp → rename)
  5. Output backup after success
  6. Clear French/English error messages on failure

All exceptions are caught, logged, and re-raised as UserFacingError
so the GUI or CLI can display a clean message without a traceback.
"""

import json
import logging
import os
import shutil
import sys
import traceback
from pathlib import Path
from typing import Callable

import openpyxl

log = logging.getLogger(__name__)

# ── French UI messages (shown to workers) ─────────────────────────────────────
MSG = {
    "preflight_missing": (
        "❌ Fichier introuvable :\n  {path}\n\n"
        "Vérifiez que ce fichier existe et n'a pas été déplacé."
    ),
    "preflight_corrupt": (
        "❌ Fichier Excel invalide ou corrompu :\n  {path}\n\n"
        "Essayez de le réouvrir dans Excel, d'enregistrer sous un nouveau nom,\n"
        "puis relancez l'analyse."
    ),
    "preflight_no_weekly": (
        "❌ Aucun fichier hebdomadaire (.xlsx) trouvé dans le dossier :\n  {folder}\n\n"
        "Déposez les fichiers 'TT en cours Orange maroc SD DD_MM_YYYY.xlsx'\n"
        "dans ce dossier et relancez."
    ),
    "processing_failed": (
        "❌ Erreur pendant le traitement :\n  {detail}\n\n"
        "Le fichier de sortie précédent n'a PAS été modifié.\n"
        "Consultez le fichier journal dans backups/logs/ pour plus de détails."
    ),
    "success": (
        "✅ Analyse terminée avec succès !\n\n"
        "Rapport principal : {output}\n"
        "Rapport presta   : {presta_dir}\n"
        "Graphiques        : {charts_dir}"
    ),
}


class UserFacingError(Exception):
    """An error with a clean French message suitable for display to the user."""
    pass


# ── Pre-flight validation ──────────────────────────────────────────────────────

def _assert_file(path: Path):
    """Raise UserFacingError if the file doesn't exist."""
    if not path.exists():
        raise UserFacingError(MSG["preflight_missing"].format(path=path))


def _assert_xlsx(path: Path):
    """Raise UserFacingError if the file cannot be opened as an xlsx."""
    _assert_file(path)
    try:
        wb = openpyxl.load_workbook(str(path), read_only=True, data_only=True)
        wb.close()
    except Exception:
        raise UserFacingError(MSG["preflight_corrupt"].format(path=path))


def preflight_check(
    weekly_folder: Path,
    data_file: Path,
    keywords_file: Path,
) -> list:
    """
    Validate all inputs before touching anything.
    Returns the sorted list of weekly xlsx Paths found.
    Raises UserFacingError on any problem.
    """
    log.info("Pre-flight check started")

    _assert_xlsx(data_file)
    log.info("  ✓ Data file: %s", data_file.name)

    _assert_xlsx(keywords_file)
    log.info("  ✓ Keywords file: %s", keywords_file.name)

    import datetime
    from tools.process_tickets import extract_date_from_filename
    
    weekly_files = sorted(
        (p for p in weekly_folder.glob("TT en cours*.xlsx") if "(1)" not in p.name),
        key=lambda p: extract_date_from_filename(str(p)) or datetime.date.min
    )
    if not weekly_files:
        raise UserFacingError(MSG["preflight_no_weekly"].format(folder=weekly_folder))

    for wf in weekly_files:
        _assert_xlsx(wf)
        log.info("  ✓ Weekly file: %s", wf.name)

    log.info("Pre-flight check passed (%d weekly files)", len(weekly_files))
    return weekly_files


# ── Atomic write helper ────────────────────────────────────────────────────────

def _atomic_rename(tmp_path: Path, final_path: Path):
    """Move tmp_path → final_path atomically (cross-platform safe)."""
    final_path.parent.mkdir(parents=True, exist_ok=True)
    if sys.platform == "win32":
        tmp_path.replace(final_path)
    else:
        os.rename(str(tmp_path), str(final_path))


# ── Main pipeline ──────────────────────────────────────────────────────────────

def run_pipeline(
    weekly_folder: Path,
    data_file: Path,
    keywords_file: Path,
    output_dir: Path,
    backup_dir: Path,
    max_backups: int = 30,
    progress_cb: Callable | None = None,
    reference_file: Path | None = None,
):
    """
    Full production pipeline with backups, atomic writes, and error recovery.

    progress_cb(message: str, percent: int) — called at each stage for GUI updates.
    """
    def _progress(msg: str, pct: int):
        log.info("[%d%%] %s", pct, msg)
        if progress_cb:
            progress_cb(msg, pct)

    # ── 0. Setup backup manager ──────────────────────────────────────────────
    from tools.backup import BackupManager
    bm = BackupManager(backup_dir, max_backups=max_backups)

    # ── 1. Pre-flight ────────────────────────────────────────────────────────
    _progress("Vérification des fichiers d'entrée…", 0)
    try:
        weekly_files = preflight_check(weekly_folder, data_file, keywords_file)
    except UserFacingError:
        raise
    except Exception as e:
        log.exception("Unexpected error during pre-flight")
        raise UserFacingError(MSG["processing_failed"].format(detail=str(e))) from e

    # ── 2. Backup inputs ─────────────────────────────────────────────────────
    _progress("Sauvegarde des fichiers d'entrée…", 5)
    all_inputs = list(weekly_files) + [data_file, keywords_file]
    if reference_file and reference_file.exists():
        all_inputs.append(reference_file)
    bm.backup_inputs(*all_inputs)

    # ── 3. Process tickets (mirrors process_tickets.main() exactly) ──────────
    _progress("Calcul des backlogs hebdomadaires…", 15)
    try:
        # Import exactly what process_tickets.main() uses
        from tools.process_tickets import (
            load_reference, load_keywords, AlarmClassifier,
            load_week_tickets, extract_week, extract_date_from_filename,
            compute_stats, write_output,
        )

        presta_crit, tmc_crit, tmc_nc = load_reference(str(data_file))
        keywords = load_keywords(str(keywords_file))
        classifier = AlarmClassifier(presta_crit, tmc_crit, tmc_nc, keywords)

        # Build weeks_data [(week_label, ticket_map, calendar_date), ...]
        weeks_data = []
        n = len(weekly_files)
        for i, wf in enumerate(weekly_files):
            week_label = extract_week(str(wf))
            cal_date   = extract_date_from_filename(str(wf))   # for stable sort
            _progress(f"Chargement {wf.name}…", 15 + int(40 * i / n))
            ticket_map = load_week_tickets(str(wf), classifier)
            weeks_data.append((week_label, ticket_map, cal_date))

        # Sort by actual calendar date — NOT by week-number integer.
        # int(W[1:]) would place W1 of 2027 before W23 of 2026.
        import datetime as _dt
        weeks_data.sort(key=lambda x: x[2] or _dt.date.min)
        weeks_data = [(w, tm) for w, tm, _ in weeks_data]   # drop date sentinel

        _progress("Calcul des statistiques…", 55)
        results = compute_stats(weeks_data)

    except UserFacingError:
        raise
    except Exception as e:
        log.exception("Error during process_tickets")
        raise UserFacingError(MSG["processing_failed"].format(detail=str(e))) from e

    # ── 4. Write main output atomically ─────────────────────────────────────
    _progress("Écriture du rapport principal…", 60)
    output_dir.mkdir(parents=True, exist_ok=True)
    main_out = output_dir / "Update_Status_output.xlsx"
    main_tmp = main_out.with_suffix(".tmp.xlsx")
    try:
        write_output(results, str(main_tmp))
        _atomic_rename(main_tmp, main_out)
        log.info("Main output written: %s", main_out)
    except Exception as e:
        main_tmp.unlink(missing_ok=True)
        log.exception("Error writing main output")
        raise UserFacingError(MSG["processing_failed"].format(detail=str(e))) from e

    # ── 5. Write debug_tickets.json atomically ───────────────────────────────
    # Format: json.dump(results, ...) — a list of per-week stat dicts.
    # This is exactly what process_tickets.py --debug-tickets writes,
    # and exactly what generate_charts.py load() reads.
    _progress("Écriture du fichier de données JSON…", 62)
    debug_path = output_dir / "debug_tickets.json"
    debug_tmp  = debug_path.with_suffix(".tmp.json")
    try:
        debug_tmp.write_text(
            json.dumps(results, ensure_ascii=False, indent=2), encoding="utf-8"
        )
        _atomic_rename(debug_tmp, debug_path)
        log.info("debug_tickets.json written: %s", debug_path)
    except Exception as e:
        debug_tmp.unlink(missing_ok=True)
        log.warning("Could not write debug_tickets.json (non-fatal): %s", e)

    # ── 6. Export per-presta Excel files (one folder per date) ─────────────
    _progress("Génération des fichiers presta…", 65)
    presta_dir = output_dir / "output_presta"
    presta_dir.mkdir(parents=True, exist_ok=True)
    try:
        import re as _re
        from tools.export_presta_tickets import (
            load_site_info, extract_tickets, write_presta_excel, PRESTA_LIST,
        )
        from tools.process_tickets import extract_date_from_filename

        site_info = load_site_info(str(data_file))

        for wf in weekly_files:
            # ── Determine YYYY-MM-DD folder name ────────────────────────────
            d = extract_date_from_filename(str(wf))
            if d:
                folder_name = d.strftime('%Y-%m-%d')
            else:
                m = _re.search(r'(\d{2})_(\d{2})_(\d{4})', wf.name)
                folder_name = (
                    f"{m.group(3)}-{m.group(2)}-{m.group(1)}" if m else wf.stem
                )

            # ── Sheet label e.g. "W23 08-06" ────────────────────────────────
            week_lbl = extract_week(str(wf))
            m2 = _re.search(r'(\d{2})_(\d{2})_(\d{4})', wf.name)
            sheet_name = (
                f"{week_lbl} {m2.group(1)}-{m2.group(2)}" if m2 else week_lbl
            )

            # ── Extract & write ──────────────────────────────────────────────
            week_dir = presta_dir / folder_name
            tickets  = extract_tickets(str(wf), classifier, site_info)
            log.info("Presta export %s → %s (%d tickets)",
                     wf.name, week_dir, len(tickets))
            for presta in PRESTA_LIST:
                presta_tickets = [t for t in tickets if t["presta"] == presta]
                write_presta_excel(
                    presta, presta_tickets, str(week_dir), sheet_name=sheet_name
                )

    except Exception as e:
        log.exception("Error during presta export")
        raise UserFacingError(MSG["processing_failed"].format(detail=str(e))) from e

    # ── 7. Generate charts ───────────────────────────────────────────────────
    _progress("Génération des graphiques…", 80)
    charts_dir = output_dir / "output_charts"
    charts_dir.mkdir(parents=True, exist_ok=True)

    try:
        # generate_charts.py's main() reads the JSON file and produces PNGs + Excel.
        # We call its internal functions directly to avoid subprocess overhead.
        from tools.generate_charts import (
            load as charts_load,
            chart_lollipop_par_presta,
            chart_lollipop_agrege,
            chart_tmc_radio,
            chart_tmc_radio_split,
            chart_team_weekly,
            chart_team_weekly_zoom,
            build_excel,
            PRESTA,
        )
        weeks_c, bl, inn, out = charts_load(str(debug_path))
        log.info("Charts: weeks=%s", weeks_c)

        paths = []
        # 1-5: lollipop charts (unchanged style)
        paths.append(chart_lollipop_par_presta(weeks_c, bl, inn, out, str(charts_dir), 'Critical'))
        paths.append(chart_lollipop_par_presta(weeks_c, bl, inn, out, str(charts_dir), 'NonCritical'))
        paths.append(chart_lollipop_agrege(weeks_c, bl, inn, out, str(charts_dir), 'Critical'))
        paths.append(chart_lollipop_agrege(weeks_c, bl, inn, out, str(charts_dir), 'NonCritical'))
        paths.append(chart_tmc_radio(weeks_c, bl, str(charts_dir)))
        # 6-7: TMC Radio zoom-in splits (new)
        paths.append(chart_tmc_radio_split(weeks_c, bl, str(charts_dir), 'Critical'))
        paths.append(chart_tmc_radio_split(weeks_c, bl, str(charts_dir), 'NonCritical'))
        # 8-10: per-team weekly bar, Version A (orange/grey, standard scale)
        for p in PRESTA:
            paths.append(chart_team_weekly(p, weeks_c, bl, inn, out, str(charts_dir)))
        # 11-13: per-team weekly bar, Version B (zoom / A/B test)
        for p in PRESTA:
            paths.append(chart_team_weekly_zoom(p, weeks_c, bl, inn, out, str(charts_dir)))
        build_excel(paths, str(charts_dir))
        log.info("Charts generated: %d files", len(paths))

    except Exception as e:
        log.warning("Chart generation failed (non-fatal): %s", e, exc_info=True)
        # Charts are nice-to-have — don't abort the whole run for this

    # ── 8. Backup outputs ────────────────────────────────────────────────────
    _progress("Sauvegarde des résultats…", 95)
    output_files = [main_out, debug_path] + \
                   list(presta_dir.rglob("*.xlsx")) + \
                   list(charts_dir.glob("*.xlsx")) + \
                   list(charts_dir.glob("*.png"))
    bm.backup_outputs(*output_files)

    _progress("Terminé !", 100)

    return {
        "output":     str(main_out),
        "presta_dir": str(presta_dir),
        "charts_dir": str(charts_dir),
        "weeks":      len(weekly_files),
    }
