"""
Modul Excel Processor untuk aplikasi Excel -> Google Form Auto Tester.
Membaca file Excel (.xlsx), memvalidasi kolom, menampilkan preview data,
serta mempertahankan leading zero (seperti NIM "001234") sebagai string.
"""

from __future__ import annotations
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple
import pandas as pd


class ExcelDataProcessor:
    """Pemroses file Excel (.xlsx) untuk membaca data responden testing."""

    def __init__(self) -> None:
        self.file_path: Optional[Path] = None
        self.df: Optional[pd.DataFrame] = None
        self.columns: List[str] = []
        self.rows: List[Dict[str, str]] = []

    def load_excel(self, path: str | Path) -> Tuple[bool, str]:
        """
        Membaca file Excel (.xlsx) dan mengonversi semua nilai ke string.
        Mempertahankan leading zeros (contoh: '001234' tidak menjadi 1234).
        Mengabaikan baris kosong.
        
        Returns:
            (success: bool, message: str)
        """
        p = Path(path)
        if not p.exists():
            return False, f"File tidak ditemukan: {p}"

        if not p.suffix.lower() in [".xlsx", ".xls"]:
            return False, "File harus berformat Excel (.xlsx atau .xls)."

        try:
            # Baca semua data sebagai string murni untuk mempertahankan leading zero
            df = pd.read_excel(p, dtype=str, keep_default_na=False)

            # Bersihkan nama kolom (trim spasi)
            df.columns = [str(col).strip() for col in df.columns]

            # Hapus baris yang seluruh isinya kosong atau whitespace
            is_non_empty = df.apply(lambda row: any(str(val).strip() != "" for val in row), axis=1)
            df = df[is_non_empty]

            if df.empty:
                return False, "File Excel kosong atau tidak memiliki baris data."

            # Konversi setiap sel menjadi string yang bersih
            self.file_path = p
            self.df = df
            self.columns = list(df.columns)
            
            # Ubah ke list of dict dengan string murni
            records: List[Dict[str, str]] = []
            for _, row in df.iterrows():
                row_dict = {col: str(row[col]).strip() for col in self.columns}
                records.append(row_dict)

            self.rows = records
            return True, f"Berhasil membaca {len(self.rows)} baris data dari Excel."

        except Exception as e:
            return False, f"Gagal membaca file Excel: {str(e)}"

    def validate_columns(self, required_columns: List[str]) -> Tuple[bool, List[str]]:
        """
        Mengecek apakah kolom-kolom yang dibutuhkan ada dalam file Excel.
        
        Returns:
            (is_valid: bool, missing_columns: list)
        """
        if not self.columns:
            return False, required_columns

        missing = [col for col in required_columns if col not in self.columns]
        return len(missing) == 0, missing

    def get_columns(self) -> List[str]:
        """Mengembalikan daftar nama kolom Excel."""
        return list(self.columns)

    def get_total_rows(self) -> int:
        """Mengembalikan jumlah baris data yang ditemukan."""
        return len(self.rows)

    def get_rows(self) -> List[Dict[str, str]]:
        """Mengembalikan seluruh baris data sebagai list of dictionary."""
        return self.rows

    def get_preview(self, max_rows: int = 10) -> List[Dict[str, str]]:
        """Mengembalikan maksimal 10 baris data untuk preview di antarmuka."""
        return self.rows[:max_rows]
