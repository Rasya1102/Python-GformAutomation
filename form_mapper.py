"""
Modul Form Mapper untuk aplikasi Excel -> Google Form Auto Tester.
Menghubungkan kolom data Excel dan generator jawaban acak dengan struktur pertanyaan Google Form.
Mendukung penyimpanan, pemuatan, dan validasi konfigurasi form_mapping.json.
"""

from __future__ import annotations
import json
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from random_answers import RandomAnswerGenerator


class FormMapper:
    """Pengelola konfigurasi pemetaan antara Excel/Randomizer dan pertanyaan Google Form."""

    def __init__(self, mapping_path: Optional[str | Path] = None) -> None:
        self.mapping_path = Path(mapping_path) if mapping_path else None
        self.mapping_data: Dict[str, Any] = {"fields": {}}
        if self.mapping_path and self.mapping_path.exists():
            self.load_mapping(self.mapping_path)

    def load_mapping(self, path: str | Path) -> Tuple[bool, str]:
        """Memuat file JSON konfigurasi pemetaan."""
        p = Path(path)
        if not p.exists():
            return False, f"File mapping tidak ditemukan: {p}"

        try:
            with open(p, "r", encoding="utf-8") as f:
                data = json.load(f)

            if "fields" not in data or not isinstance(data["fields"], dict):
                return False, "Format JSON tidak valid: wajib memiliki key 'fields' berupa object."

            self.mapping_path = p
            self.mapping_data = data
            return True, f"Mapping berhasil dimuat ({len(data['fields'])} field)."
        except json.JSONDecodeError as e:
            return False, f"Sintaks JSON tidak valid pada file mapping: {str(e)}"
        except Exception as e:
            return False, f"Gagal membaca mapping: {str(e)}"

    def save_mapping(self, path: str | Path, mapping_data: Optional[Dict[str, Any]] = None) -> Tuple[bool, str]:
        """Menyimpan konfigurasi pemetaan ke file JSON."""
        p = Path(path)
        data_to_save = mapping_data if mapping_data is not None else self.mapping_data
        try:
            p.parent.mkdir(parents=True, exist_ok=True)
            with open(p, "w", encoding="utf-8") as f:
                json.dump(data_to_save, f, indent=2, ensure_ascii=False)
            self.mapping_path = p
            self.mapping_data = data_to_save
            return True, f"Mapping berhasil disimpan ke {p.name}"
        except Exception as e:
            return False, f"Gagal menyimpan mapping: {str(e)}"

    def validate_mapping(
        self, mapping: Optional[Dict[str, Any]] = None, excel_columns: Optional[List[str]] = None
    ) -> Tuple[bool, List[str]]:
        """
        Validasi seluruh mapping sebelum proses testing dimulai.
        - Mengecek apakah kolom Excel yang dipetakan benar-benar ada.
        - Mengecek apakah probabilitas bobot valid (100%, non-negatif).
        - Mengecek tipe pertanyaan yang didukung.
        """
        target = mapping if mapping is not None else self.mapping_data
        fields = target.get("fields", {})
        errors: List[str] = []

        if not fields:
            errors.append("Mapping kosong: belum ada konfigurasi pertanyaan.")
            return False, errors

        cols_set = set(excel_columns or [])

        for q_title, cfg in fields.items():
            if not isinstance(cfg, dict):
                errors.append(f"Pertanyaan '{q_title}': konfigurasi harus berupa object.")
                continue

            field_type = cfg.get("type", "text")

            # Jika mengambil dari Excel
            if "excel_column" in cfg and cfg["excel_column"]:
                col_name = str(cfg["excel_column"]).strip()
                if excel_columns is not None and col_name not in cols_set:
                    errors.append(f"Pertanyaan '{q_title}': Kolom Excel '{col_name}' tidak ditemukan di file Excel.")

            # Jika weighted_choice
            if field_type == "weighted_choice":
                choices = cfg.get("choices")
                if isinstance(choices, dict):
                    valid, err = RandomAnswerGenerator.validate_weighted_choices(choices)
                    if not valid:
                        errors.append(f"Pertanyaan '{q_title}': {err}")
                elif isinstance(choices, list):
                    weights = cfg.get("weights", [])
                    if len(choices) != len(weights):
                        errors.append(f"Pertanyaan '{q_title}': Jumlah choices ({len(choices)}) dan weights ({len(weights)}) tidak sama.")
                    else:
                        d = {str(c): w for c, w in zip(choices, weights)}
                        valid, err = RandomAnswerGenerator.validate_weighted_choices(d)
                        if not valid:
                            errors.append(f"Pertanyaan '{q_title}': {err}")
                else:
                    errors.append(f"Pertanyaan '{q_title}': weighted_choice memerlukan pilihan bobot.")

            # Jika random_choice
            elif field_type == "random_choice":
                choices = cfg.get("choices", [])
                if not choices:
                    errors.append(f"Pertanyaan '{q_title}': random_choice memerlukan daftar pilihan.")

        return len(errors) == 0, errors

    def map_row_to_form(
        self,
        row: Dict[str, str],
        answer_generator: RandomAnswerGenerator,
        mapping: Optional[Dict[str, Any]] = None,
    ) -> Tuple[Dict[str, Any], Dict[str, Any]]:
        """
        Menghasilkan dictionary pasangan {Pertanyaan: Nilai_Jawaban} untuk 1 baris responden.
        
        Returns:
            (answers_dict, generated_random_meta)
            - answers_dict: {pertanyaan: isi_jawaban}
            - generated_random_meta: {pertanyaan: jawaban_acak} (untuk pencatatan hasil kolom Jawaban_1 dsb)
        """
        target = mapping if mapping is not None else self.mapping_data
        fields = target.get("fields", {})

        answers: Dict[str, Any] = {}
        random_meta: Dict[str, Any] = {}

        for q_title, cfg in fields.items():
            field_type = cfg.get("type", "text")
            excel_col = cfg.get("excel_column")

            # Prioritas 1: Jika dipetakan ke kolom Excel
            if excel_col and excel_col in row:
                val = row[excel_col]
                answers[q_title] = val

            # Prioritas 2: Random Choice / Weighted Choice / Random Checkbox
            elif field_type in ["random_choice", "weighted_choice", "random_checkbox"]:
                generated = answer_generator.generate_answer(cfg)
                answers[q_title] = generated
                random_meta[q_title] = generated

            # Prioritas 3: Fixed value
            elif field_type in ["fixed", "fixed_answer"]:
                val = cfg.get("value", "")
                answers[q_title] = val

            # Default: string kosong
            else:
                answers[q_title] = ""

        return answers, random_meta

    @staticmethod
    def auto_create_mapping(
        detected_questions: List[Dict[str, Any]], excel_columns: List[str]
    ) -> Dict[str, Any]:
        """
        Secara otomatis mencocokkan pertanyaan yang terdeteksi dari Google Form
        dengan kolom Excel berdasarkan kesamaan nama, atau membuat random_choice untuk pilihan ganda.
        """
        fields: Dict[str, Any] = {}
        excel_cols_lower = {col.lower().strip(): col for col in excel_columns}

        for q in detected_questions:
            title = q.get("title", "").strip()
            if not title:
                continue

            q_type = q.get("type", "text")
            choices = q.get("choices", [])
            title_lower = title.lower()

            # Cek kecocokan persis atau kemiripan dengan kolom Excel
            matched_col = None
            if title_lower in excel_cols_lower:
                matched_col = excel_cols_lower[title_lower]
            else:
                # Cek parsial substring, misal "Nama Lengkap" cocok dengan "Nama"
                for col_low, orig_col in excel_cols_lower.items():
                    if col_low in title_lower or title_lower in col_low:
                        matched_col = orig_col
                        break

            if matched_col and q_type in ["text", "paragraph"]:
                fields[title] = {
                    "type": q_type,
                    "excel_column": matched_col
                }
            elif choices and q_type in ["multiple_choice", "dropdown"]:
                fields[title] = {
                    "type": "random_choice",
                    "choices": choices
                }
            elif choices and q_type == "checkbox":
                fields[title] = {
                    "type": "random_checkbox",
                    "choices": choices,
                    "min_select": 1,
                    "max_select": min(2, len(choices))
                }
            else:
                fields[title] = {
                    "type": q_type,
                    "excel_column": matched_col if matched_col else ""
                }

        return {"fields": fields}
