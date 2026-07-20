"""
main.py — Single entry point for the RF Ticket Tracker executable.

Behaviour:
  - Windows + no CLI args  →  Launch Tkinter GUI (workers)
  - Any platform + CLI args →  Run CLI pipeline (developers / automation)
  - --help                 →  Print usage and exit
"""

import argparse
import logging
import os
import sys
from pathlib import Path


def _base_dir() -> Path:
    """
    Return the directory that contains the executable (or main.py when
    running from source).  This is the anchor for all relative paths.
    """
    if getattr(sys, "frozen", False):
        # PyInstaller bundle — sys.executable is the .exe
        return Path(sys.executable).parent
    return Path(__file__).parent


def _cli_main(base: Path, args: list[str]):
    """Run the pipeline from the command line."""
    parser = argparse.ArgumentParser(
        prog="rf_ticket_tracker",
        description="RF Ticket Tracker — Analyse hebdomadaire des TTs SD",
    )
    parser.add_argument(
        "--input-dir", "-i",
        default=str(base / "input"),
        help="Dossier contenant les fichiers TT en cours…xlsx (défaut: ./input)",
    )
    parser.add_argument(
        "--data", "-d",
        default=str(base / "reference" / "Data SD_Plan d'été.xlsx"),
        help="Fichier Data SD (référence sites + VIP + Plan d'été)",
    )
    parser.add_argument(
        "--keywords", "-k",
        default=str(base / "reference" / "Alarm_Keywords_Matching.xlsx"),
        help="Fichier Alarm_Keywords_Matching.xlsx",
    )
    parser.add_argument(
        "--output-dir", "-o",
        default=str(base / "output"),
        help="Dossier de sortie pour les rapports (défaut: ./output)",
    )
    parser.add_argument(
        "--backup-dir",
        default=str(base / "backups"),
        help="Dossier des sauvegardes automatiques (défaut: ./backups)",
    )
    parser.add_argument(
        "--max-backups", type=int, default=30,
        help="Nombre de sessions de sauvegarde à conserver (défaut: 30)",
    )
    parser.add_argument(
        "--reference", "-r",
        default=None,
        help="(optionnel) Fichier Update_Status de référence pour comparaison",
    )
    ns = parser.parse_args(args)

    def _progress(msg: str, pct: int):
        print(f"[{pct:3d}%] {msg}", flush=True)

    from tools.runner import run_pipeline, UserFacingError
    try:
        result = run_pipeline(
            weekly_folder  = Path(ns.input_dir),
            data_file      = Path(ns.data),
            keywords_file  = Path(ns.keywords),
            output_dir     = Path(ns.output_dir),
            backup_dir     = Path(ns.backup_dir),
            max_backups    = ns.max_backups,
            progress_cb    = _progress,
            reference_file = Path(ns.reference) if ns.reference else None,
        )
        print("\n✅  Analyse terminée !")
        print(f"   Rapport principal : {result['output']}")
        print(f"   Fichiers presta   : {result['presta_dir']}")
        print(f"   Graphiques        : {result['charts_dir']}")
        return 0
    except UserFacingError as e:
        print(f"\n{e}", file=sys.stderr)
        return 1
    except Exception as e:
        logging.exception("Unexpected error")
        print(f"\n❌  Erreur inattendue : {e}", file=sys.stderr)
        print("Consultez backups/logs/ pour les détails.", file=sys.stderr)
        return 2


def main():
    # ── Resolve base directory ─────────────────────────────────────────────
    base = _base_dir()

    # ── Add tools/ to path so imports work in both frozen and source modes ─
    tools_dir = Path(__file__).parent / "tools"
    if str(tools_dir) not in sys.path:
        sys.path.insert(0, str(tools_dir))
    if str(Path(__file__).parent) not in sys.path:
        sys.path.insert(0, str(Path(__file__).parent))

    # ── Configure root logging (file handler added by BackupManager later) ─
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s [%(levelname)s] %(name)s — %(message)s",
        handlers=[logging.StreamHandler(sys.stdout)],
    )

    # ── Decide: GUI or CLI? ────────────────────────────────────────────────
    cli_args = sys.argv[1:]
    use_gui = (
        sys.platform == "win32"
        and not cli_args          # no arguments → GUI
        and not getattr(sys, "frozen", False) is False   # always GUI when frozen on Windows
    )

    # Force GUI if frozen on Windows with no args
    if getattr(sys, "frozen", False) and sys.platform == "win32" and not cli_args:
        use_gui = True

    if use_gui:
        try:
            import tkinter as tk
            from tools.app_gui import RFTrackerApp
            app = RFTrackerApp(base_dir=base)
            app.mainloop()
        except ImportError:
            # Tkinter not available — fall through to CLI
            print("Interface graphique non disponible.  Mode ligne de commande.\n")
            sys.exit(_cli_main(base, cli_args))
    else:
        sys.exit(_cli_main(base, cli_args))


if __name__ == "__main__":
    main()
