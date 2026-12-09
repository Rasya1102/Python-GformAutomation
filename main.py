"""
EXCEL -> GOOGLE FORM AUTO TESTER
Testing Tool untuk Google Form Milik Sendiri Menggunakan Data Excel & Jawaban Acak.

Entry point utama aplikasi.
Menjalankan validasi lingkungan Python, memastikan folder logs/ dan output/ tersedia,
lalu membuka antarmuka GUI (CustomTkinter).
"""

from __future__ import annotations
import sys
from pathlib import Path


def check_environment() -> None:
    """Memvalidasi versi Python dan kesiapan direktori kerja."""
    # Cek versi Python
    if sys.version_info < (3, 11):
        print(f"[PERINGATAN] Disarankan menggunakan Python 3.11+. Versi terdeteksi: {sys.version}")

    # Buat direktori logs dan output jika belum ada
    Path("logs").mkdir(parents=True, exist_ok=True)
    Path("output").mkdir(parents=True, exist_ok=True)


def main() -> None:
    """Fungsi utama untuk memulai aplikasi."""
    try:
        check_environment()
        from gui import launch_gui
        launch_gui()
    except KeyboardInterrupt:
        print("\n[INFO] Aplikasi ditutup oleh pengguna.")
        sys.exit(0)
    except ImportError as e:
        print(f"[ERROR IMPORT] Modul yang dibutuhkan tidak ditemukan: {e}")
        print("Silakan jalankan: pip install -r requirements.txt")
        print("Lalu instal browser Playwright: playwright install chromium")
        sys.exit(1)
    except Exception as e:
        print(f"[FATAL ERROR] Gagal menjalankan aplikasi: {e}")
        sys.exit(1)


if __name__ == "__main__":
    main()
