"""
Modul Random Answers Generator untuk aplikasi Excel -> Google Form Auto Tester.
Menangani pemilihan jawaban acak untuk pengujian form:
- random_choice (50:50 atau bobot seragam)
- weighted_choice (probabilitas khusus dengan validasi total 100%)
- fixed_answer (jawaban teks statis/tetap)
- random_checkbox (pemilihan checkbox acak 1 atau beberapa opsi)
Mendukung pengacakan deterministik menggunakan seed (opsional).
"""

from __future__ import annotations
import random
from typing import Any, Dict, List, Optional, Union


class RandomAnswerGenerator:
    """Mesin pembangkit jawaban acak untuk pertanyaan pilihan pada Google Form."""

    def __init__(self, seed: Optional[int] = None) -> None:
        self.seed: Optional[int] = seed
        self.rng = random.Random()
        if seed is not None:
            self.rng.seed(seed)

    def set_seed(self, seed: Optional[int]) -> None:
        """Mengatur seed pengacakan ulang."""
        self.seed = seed
        if seed is not None:
            self.rng = random.Random(seed)
        else:
            self.rng = random.Random()

    @staticmethod
    def validate_weighted_choices(choices: Dict[str, Union[int, float]]) -> tuple[bool, str]:
        """
        Validasi konfigurasi weighted_choice:
        - weight tidak boleh negatif
        - choices minimal 2
        - total bobot harus tepat 100%
        """
        if not choices or not isinstance(choices, dict):
            return False, "Pilihan bobot harus berupa dictionary {pilihan: persentase}."

        if len(choices) < 2:
            return False, f"Minimal harus ada 2 pilihan (saat ini: {len(choices)})."

        total_weight = 0.0
        for opt, weight in choices.items():
            try:
                w = float(weight)
            except (ValueError, TypeError):
                return False, f"Nilai bobot untuk '{opt}' bukan angka yang valid."

            if w < 0:
                return False, f"Bobot untuk '{opt}' tidak boleh negatif ({w}%)."
            total_weight += w

        if abs(total_weight - 100.0) > 0.001:
            return False, f"Total persentase probabilitas harus 100% (total saat ini: {total_weight:.1f}%)."

        return True, ""

    def generate_answer(self, question_config: Dict[str, Any]) -> Union[str, List[str]]:
        """
        Menghasilkan jawaban berdasarkan konfigurasi pertanyaan.

        Format question_config:
        1. random_choice:
           {"type": "random_choice", "choices": ["Setuju", "Tidak Setuju"]}
        2. weighted_choice:
           {"type": "weighted_choice", "choices": {"Setuju": 70, "Tidak Setuju": 30}}
           ATAU
           {"type": "weighted_choice", "choices": ["Setuju", "Tidak Setuju"], "weights": [70, 30]}
        3. fixed / fixed_answer:
           {"type": "fixed", "value": "Jawaban Tetap"}
        4. random_checkbox:
           {"type": "random_checkbox", "choices": ["Opsi A", "Opsi B", "Opsi C"], "k": 2}
        """
        q_type = question_config.get("type", "random_choice")

        if q_type == "fixed" or q_type == "fixed_answer":
            return str(question_config.get("value", ""))

        if q_type == "random_choice":
            raw_choices = question_config.get("choices", [])
            if isinstance(raw_choices, dict):
                choices_list = list(raw_choices.keys())
            elif isinstance(raw_choices, list):
                choices_list = [str(c) for c in raw_choices]
            else:
                choices_list = []

            if not choices_list:
                return ""
            return self.rng.choice(choices_list)

        if q_type == "weighted_choice":
            choices_data = question_config.get("choices")

            if isinstance(choices_data, dict):
                is_valid, err_msg = self.validate_weighted_choices(choices_data)
                if not is_valid:
                    raise ValueError(f"Konfigurasi weighted_choice tidak valid: {err_msg}")
                population = list(choices_data.keys())
                weights = [float(choices_data[k]) for k in population]
            elif isinstance(choices_data, list):
                weights = question_config.get("weights", [])
                if len(choices_data) != len(weights):
                    raise ValueError("Jumlah choices dan weights tidak cocok pada weighted_choice.")
                dict_repr = {str(c): w for c, w in zip(choices_data, weights)}
                is_valid, err_msg = self.validate_weighted_choices(dict_repr)
                if not is_valid:
                    raise ValueError(f"Konfigurasi weighted_choice tidak valid: {err_msg}")
                population = [str(c) for c in choices_data]
                weights = [float(w) for w in weights]
            else:
                raise ValueError("Format choices untuk weighted_choice tidak dikenali.")

            picked = self.rng.choices(population, weights=weights, k=1)
            return picked[0]

        if q_type == "random_checkbox":
            raw_choices = question_config.get("choices", [])
            if not raw_choices:
                return []
            choices_list = [str(c) for c in raw_choices]
            # Pilih secara acak antara 1 sampai seluruh opsi
            max_k = min(len(choices_list), question_config.get("max_select", len(choices_list)))
            min_k = max(1, min(question_config.get("min_select", 1), max_k))
            sample_size = self.rng.randint(min_k, max_k)
            return self.rng.sample(choices_list, sample_size)

        return ""
