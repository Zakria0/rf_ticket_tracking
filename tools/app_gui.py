"""
app_gui.py — Tkinter GUI for RF Ticket Tracker (Windows workers).

Workers double-click the executable.  This window guides them through:
  1. Selecting the input folder (drop weekly .xlsx files here)
  2. Selecting the Data SD reference file
  3. Selecting the Keywords file
  4. Clicking "Lancer l'analyse"

Progress is shown in real time.  Errors are shown in a popup with a
clear French message and a suggestion on how to fix the problem.
"""

import logging
import os
import sys
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, scrolledtext, ttk

log = logging.getLogger(__name__)

# ── Palette ────────────────────────────────────────────────────────────────────
BG        = "#1a1a2e"
PANEL     = "#16213e"
ACCENT    = "#FF7900"     # Orange Maroc brand orange
BTN_FG    = "#ffffff"
TEXT_FG   = "#e0e0e0"
MUTED     = "#888888"
SUCCESS   = "#2ecc71"
ERROR_CLR = "#e74c3c"
FONT_MAIN = ("Segoe UI", 10)
FONT_BIG  = ("Segoe UI", 12, "bold")
FONT_MONO = ("Consolas", 9)

_VERSION = "1.0.0"


class RFTrackerApp(tk.Tk):
    def __init__(self, base_dir: Path):
        super().__init__()
        self.base_dir = base_dir
        self.title(f"RF Ticket Tracker — v{_VERSION}")
        self.configure(bg=BG)
        self.resizable(True, True)
        self.minsize(700, 520)

        # ── Default paths (resolved relative to the executable) ──
        self._input_folder  = tk.StringVar(value=str(base_dir / "input"))
        self._data_file     = tk.StringVar(value=str(base_dir / "reference" / "Data SD_Plan d'été.xlsx"))
        self._keywords_file = tk.StringVar(value=str(base_dir / "reference" / "Alarm_Keywords_Matching.xlsx"))
        self._output_folder = tk.StringVar(value=str(base_dir / "output"))

        self._build_ui()
        self._center_window()

    # ── UI construction ────────────────────────────────────────────────────────

    def _build_ui(self):
        # Header
        hdr = tk.Frame(self, bg=ACCENT, pady=10)
        hdr.pack(fill="x")
        tk.Label(hdr, text="RF Ticket Tracker", bg=ACCENT, fg="white",
                 font=("Segoe UI", 16, "bold")).pack()
        tk.Label(hdr, text="Orange Maroc — Analyse hebdomadaire des TTs SD",
                 bg=ACCENT, fg="white", font=FONT_MAIN).pack()

        # File selection panel
        form = tk.Frame(self, bg=PANEL, padx=20, pady=15)
        form.pack(fill="x", padx=10, pady=10)

        self._file_row(form, 0, "📁  Dossier des fichiers hebdomadaires :", self._input_folder,
                       is_folder=True, tooltip="Dossier contenant les fichiers 'TT en cours…xlsx'")
        self._file_row(form, 1, "📊  Fichier Data SD (référence sites) :",  self._data_file,
                       tooltip="Fichier 'Data SD_Plan d'été.xlsx'")
        self._file_row(form, 2, "🔑  Fichier des mots-clés alarmes :",       self._keywords_file,
                       tooltip="Fichier 'Alarm_Keywords_Matching.xlsx'")
        self._file_row(form, 3, "💾  Dossier de sortie :",                   self._output_folder,
                       is_folder=True, tooltip="Les rapports seront créés ici")

        form.columnconfigure(1, weight=1)

        # Progress bar
        prog_frame = tk.Frame(self, bg=BG)
        prog_frame.pack(fill="x", padx=10)
        self._progress_label = tk.Label(prog_frame, text="Prêt.", bg=BG, fg=MUTED, font=FONT_MAIN, anchor="w")
        self._progress_label.pack(fill="x")
        self._progress_bar = ttk.Progressbar(prog_frame, length=400, mode="determinate")
        self._progress_bar.pack(fill="x", pady=4)

        # Log panel
        log_frame = tk.Frame(self, bg=BG)
        log_frame.pack(fill="both", expand=True, padx=10, pady=(0, 5))
        tk.Label(log_frame, text="Journal :", bg=BG, fg=MUTED, font=FONT_MAIN, anchor="w").pack(fill="x")
        self._log_box = scrolledtext.ScrolledText(
            log_frame, height=10, bg="#0d1117", fg=TEXT_FG, font=FONT_MONO,
            state="disabled", wrap="word", bd=0
        )
        self._log_box.pack(fill="both", expand=True)

        # Buttons
        btn_frame = tk.Frame(self, bg=BG, pady=8)
        btn_frame.pack(fill="x", padx=10)
        self._run_btn = tk.Button(
            btn_frame, text="▶  Lancer l'analyse", command=self._start_run,
            bg=ACCENT, fg="white", font=FONT_BIG, relief="flat",
            padx=20, pady=8, cursor="hand2", activebackground="#e06800", activeforeground="white"
        )
        self._run_btn.pack(side="left")
        tk.Button(
            btn_frame, text="Ouvrir le dossier de sortie", command=self._open_output,
            bg=PANEL, fg=TEXT_FG, font=FONT_MAIN, relief="flat", padx=10, cursor="hand2"
        ).pack(side="right")

    def _file_row(self, parent, row, label, var, is_folder=False, tooltip=""):
        tk.Label(parent, text=label, bg=PANEL, fg=TEXT_FG, font=FONT_MAIN, anchor="w"
                 ).grid(row=row, column=0, sticky="w", pady=4, padx=(0, 8))
        entry = tk.Entry(parent, textvariable=var, bg="#0d1117", fg=TEXT_FG,
                         font=FONT_MONO, relief="flat", bd=4)
        entry.grid(row=row, column=1, sticky="ew", pady=4)
        cmd = (lambda v=var: v.set(
            filedialog.askdirectory(initialdir=v.get(), title=label) or v.get()
        )) if is_folder else (lambda v=var: v.set(
            filedialog.askopenfilename(
                initialdir=str(Path(v.get()).parent),
                filetypes=[("Excel", "*.xlsx"), ("Tous", "*")],
                title=label
            ) or v.get()
        ))
        tk.Button(parent, text="…", command=cmd, bg=ACCENT, fg="white",
                  font=FONT_MAIN, relief="flat", padx=6, cursor="hand2"
                  ).grid(row=row, column=2, padx=(4, 0), pady=4)

    def _center_window(self):
        self.update_idletasks()
        w, h = 750, 560
        x = (self.winfo_screenwidth()  - w) // 2
        y = (self.winfo_screenheight() - h) // 2
        self.geometry(f"{w}x{h}+{x}+{y}")

    # ── Log helpers ────────────────────────────────────────────────────────────

    def _log(self, msg: str, color: str = TEXT_FG):
        self._log_box.configure(state="normal")
        self._log_box.insert("end", msg + "\n", (color,))
        self._log_box.tag_config(color, foreground=color)
        self._log_box.see("end")
        self._log_box.configure(state="disabled")

    def _set_progress(self, msg: str, pct: int):
        self._progress_label.config(text=msg)
        self._progress_bar["value"] = pct
        self._log(f"[{pct:3d}%] {msg}", TEXT_FG)

    # ── Run logic ──────────────────────────────────────────────────────────────

    def _start_run(self):
        self._run_btn.config(state="disabled", text="⏳  Analyse en cours…")
        self._progress_bar["value"] = 0
        self._log("─" * 60)
        self._log("Démarrage de l'analyse…", ACCENT)
        threading.Thread(target=self._run_worker, daemon=True).start()

    def _run_worker(self):
        try:
            from tools.runner import run_pipeline, UserFacingError

            result = run_pipeline(
                weekly_folder  = Path(self._input_folder.get()),
                data_file      = Path(self._data_file.get()),
                keywords_file  = Path(self._keywords_file.get()),
                output_dir     = Path(self._output_folder.get()),
                backup_dir     = self.base_dir / "backups",
                max_backups    = 30,
                progress_cb    = lambda msg, pct: self.after(0, self._set_progress, msg, pct),
            )
            self.after(0, self._on_success, result)

        except Exception as e:
            self.after(0, self._on_error, e)

    def _on_success(self, result: dict):
        self._run_btn.config(state="normal", text="▶  Lancer l'analyse")
        self._log("", SUCCESS)
        self._log("✅  Analyse terminée avec succès !", SUCCESS)
        self._log(f"   Rapport principal : {result['output']}", SUCCESS)
        self._log(f"   Fichiers presta   : {result['presta_dir']}", SUCCESS)
        self._log(f"   Graphiques        : {result['charts_dir']}", SUCCESS)
        messagebox.showinfo(
            "Analyse terminée",
            f"✅ L'analyse est terminée ({result['weeks']} semaines traitées).\n\n"
            f"Rapport principal : {result['output']}"
        )

    def _on_error(self, exc: Exception):
        from tools.runner import UserFacingError
        self._run_btn.config(state="normal", text="▶  Lancer l'analyse")
        self._progress_bar["value"] = 0

        if isinstance(exc, UserFacingError):
            msg = str(exc)
        else:
            msg = f"Erreur inattendue :\n{exc}\n\nConsultez backups/logs/ pour les détails."

        self._log("", ERROR_CLR)
        self._log("❌  Erreur !", ERROR_CLR)
        for line in msg.splitlines():
            self._log(f"   {line}", ERROR_CLR)

        log.exception("Pipeline error")
        messagebox.showerror("Erreur d'analyse", msg)

    # ── Helpers ────────────────────────────────────────────────────────────────

    def _open_output(self):
        p = Path(self._output_folder.get())
        p.mkdir(parents=True, exist_ok=True)
        if sys.platform == "win32":
            os.startfile(p)
        else:
            os.system(f'xdg-open "{p}"')
