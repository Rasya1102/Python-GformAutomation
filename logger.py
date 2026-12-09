"""
Modul Logger untuk aplikasi Excel -> Google Form Auto Tester.
Mencatat log aktivitas ke file logs/run_YYYYMMDD_HHMMSS.log dan mengirimkan log ke GUI secara real-time.
Aman: Tidak mencatat password, token, atau session credential.
"""

from __future__ import annotations
import datetime
import logging
from pathlib import Path
from typing import Callable, List, Optional


class AppLogger:
    """Singleton-friendly Logger yang mendukung logging ke file dan callback GUI."""

    def __init__(self, log_dir: str = "logs") -> None:
        self.log_dir = Path(log_dir)
        self.log_dir.mkdir(parents=True, exist_ok=True)
        self.listeners: List[Callable[[str, str, str], None]] = []
        self.current_log_file: Optional[Path] = None
        self._setup_file_logger()

    def _setup_file_logger(self) -> None:
        now_str = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        self.current_log_file = self.log_dir / f"run_{now_str}.log"

        self.internal_logger = logging.getLogger(f"GFormTester_{now_str}")
        self.internal_logger.setLevel(logging.INFO)
        self.internal_logger.handlers.clear()

        # File handler
        file_handler = logging.FileHandler(self.current_log_file, encoding="utf-8")
        file_handler.setLevel(logging.INFO)
        formatter = logging.Formatter(
            "[%(asctime)s] [%(levelname)s] %(message)s", datefmt="%Y-%m-%d %H:%M:%S"
        )
        file_handler.setFormatter(formatter)
        self.internal_logger.addHandler(file_handler)

    def add_listener(self, callback: Callable[[str, str, str], None]) -> None:
        """Menambahkan callback untuk menerima log di GUI (time_str, level, message)."""
        if callback not in self.listeners:
            self.listeners.append(callback)

    def remove_listener(self, callback: Callable[[str, str, str], None]) -> None:
        if callback in self.listeners:
            self.listeners.remove(callback)

    def _notify_listeners(self, time_str: str, level: str, message: str) -> None:
        for callback in self.listeners:
            try:
                callback(time_str, level, message)
            except Exception:
                pass

    def log(self, level: str, message: str) -> None:
        time_str = datetime.datetime.now().strftime("%H:%M:%S")
        clean_msg = str(message).strip()

        # Filter sanitasi jika ada pola sensitif
        for sensitive in ["password", "token", "secret", "cookie"]:
            if sensitive in clean_msg.lower() and "=" in clean_msg:
                clean_msg = "[REDACTED SENSITIVE DATA]"

        if level == "INFO":
            self.internal_logger.info(clean_msg)
        elif level == "WARNING":
            self.internal_logger.warning(clean_msg)
        elif level == "ERROR":
            self.internal_logger.error(clean_msg)
        elif level == "DEBUG":
            self.internal_logger.debug(clean_msg)
        else:
            self.internal_logger.info(clean_msg)

        self._notify_listeners(time_str, level, clean_msg)

    def info(self, message: str) -> None:
        self.log("INFO", message)

    def warning(self, message: str) -> None:
        self.log("WARNING", message)

    def error(self, message: str) -> None:
        self.log("ERROR", message)

    def debug(self, message: str) -> None:
        self.log("DEBUG", message)


# Instance default global untuk kemudahan import
app_logger = AppLogger()
