"""
backup.py — Timestamped backup system for RF Ticket Tracker.

On every run:
  - Input files  → backups/inputs/YYYY-MM-DD_HH-MM-SS/
  - Output files → backups/outputs/YYYY-MM-DD_HH-MM-SS/

Old sessions beyond max_backups are pruned automatically.
A rotating log is also stored under backups/logs/.
"""

import hashlib
import logging
import os
import shutil
import sys
from datetime import datetime
from pathlib import Path

log = logging.getLogger(__name__)


def _md5(path: Path) -> str:
    h = hashlib.md5()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def _copy_verified(src: Path, dst: Path) -> bool:
    """Copy src → dst and verify integrity. Returns True on success."""
    try:
        dst.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(src, dst)
        if _md5(src) != _md5(dst):
            log.warning("Backup integrity mismatch for %s — keeping copy anyway", src.name)
            return False
        return True
    except Exception as e:
        log.warning("Could not back up %s: %s", src.name, e)
        return False


def _prune_old_sessions(base_dir: Path, max_keep: int):
    """Remove oldest session folders beyond max_keep."""
    if not base_dir.exists():
        return
    sessions = sorted(base_dir.iterdir(), key=lambda p: p.name)
    to_remove = sessions[: max(0, len(sessions) - max_keep)]
    for old in to_remove:
        try:
            shutil.rmtree(old)
            log.info("Pruned old backup: %s", old.name)
        except Exception as e:
            log.warning("Could not prune old backup %s: %s", old.name, e)


class BackupManager:
    """Manages input/output backups and rotating log files."""

    def __init__(self, backup_root: Path, max_backups: int = 30):
        self.backup_root = Path(backup_root)
        self.max_backups = max_backups
        self.session_ts = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")

        # Ensure base directories exist
        for sub in ("inputs", "outputs", "logs"):
            (self.backup_root / sub).mkdir(parents=True, exist_ok=True)

        self._setup_logging()

    # ------------------------------------------------------------------
    # Logging
    # ------------------------------------------------------------------

    def _setup_logging(self):
        log_dir = self.backup_root / "logs"
        log_file = log_dir / f"rf_tracker_{datetime.now():%Y-%m-%d}.log"

        # Rotating handler: one file per calendar day
        file_handler = logging.FileHandler(log_file, encoding="utf-8")
        file_handler.setFormatter(
            logging.Formatter("%(asctime)s [%(levelname)s] %(name)s — %(message)s")
        )
        root_logger = logging.getLogger()
        root_logger.setLevel(logging.DEBUG)
        if not any(isinstance(h, logging.FileHandler) for h in root_logger.handlers):
            root_logger.addHandler(file_handler)

        log.info("Session started: %s", self.session_ts)

    # ------------------------------------------------------------------
    # Input backup
    # ------------------------------------------------------------------

    def backup_inputs(self, *file_paths: Path) -> Path:
        """Copy all input files into a timestamped session folder."""
        session_dir = self.backup_root / "inputs" / self.session_ts
        session_dir.mkdir(parents=True, exist_ok=True)

        backed = 0
        for src in file_paths:
            src = Path(src)
            if src.exists():
                dst = session_dir / src.name
                if _copy_verified(src, dst):
                    backed += 1
                    log.info("Input backed up: %s", src.name)
            else:
                log.warning("Input file not found for backup: %s", src)

        _prune_old_sessions(self.backup_root / "inputs", self.max_backups)
        log.info("Input backup complete (%d/%d files) → %s", backed, len(file_paths), session_dir)
        return session_dir

    # ------------------------------------------------------------------
    # Output backup
    # ------------------------------------------------------------------

    def backup_outputs(self, *file_paths: Path) -> Path:
        """Copy all output files into a timestamped session folder."""
        session_dir = self.backup_root / "outputs" / self.session_ts
        session_dir.mkdir(parents=True, exist_ok=True)

        backed = 0
        for src in file_paths:
            src = Path(src)
            if src.exists():
                dst = session_dir / src.name
                if _copy_verified(src, dst):
                    backed += 1
                    log.info("Output backed up: %s", src.name)
            else:
                log.debug("Output not found for backup (may be optional): %s", src)

        _prune_old_sessions(self.backup_root / "outputs", self.max_backups)
        log.info("Output backup complete (%d files) → %s", backed, session_dir)
        return session_dir
