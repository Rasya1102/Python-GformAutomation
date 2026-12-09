"""
Unit test sederhana untuk memverifikasi fungsionalitas modul-modul inti.
"""

from excel_processor import ExcelDataProcessor
from random_answers import RandomAnswerGenerator
from form_mapper import FormMapper

# 1. Test Excel
processor = ExcelDataProcessor()
success, msg = processor.load_excel("sample_data.xlsx")
assert success, f"Excel load failed: {msg}"
rows = processor.get_rows()
assert len(rows) == 10, f"Expected 10 rows, got {len(rows)}"
first_nim = rows[0]["NIM"]
assert first_nim == "001234", f"Leading zero lost! Got '{first_nim}'"
print(f"[OK] Excel Processor passed. Rows: {len(rows)}, First NIM: {first_nim}")

# 2. Test Random Answers
rng = RandomAnswerGenerator(seed=42)
ans1 = rng.generate_answer({"type": "random_choice", "choices": ["Setuju", "Tidak Setuju"]})
assert ans1 in ["Setuju", "Tidak Setuju"], f"Unexpected answer: {ans1}"

weighted_cfg = {
    "type": "weighted_choice",
    "choices": {"Setuju": 70, "Tidak Setuju": 30}
}
ans2 = rng.generate_answer(weighted_cfg)
assert ans2 in ["Setuju", "Tidak Setuju"]

# Test validation
is_val, err = rng.validate_weighted_choices({"Setuju": 80, "Tidak Setuju": 30})
assert not is_val and "100%" in err, f"Should fail 100% check: {err}"
print("[OK] Random Answer Generator passed.")

# 3. Test Form Mapper
mapper = FormMapper("sample_form_mapping.json")
is_valid, errors = mapper.validate_mapping(excel_columns=processor.get_columns())
assert is_valid, f"Mapping validation failed: {errors}"

mapped_answers, random_meta = mapper.map_row_to_form(rows[0], rng)
assert mapped_answers["Nama Lengkap"] == "Andi Pratama"
assert mapped_answers["NIM"] == "001234"
assert mapped_answers["Kelas"] == "TI01"
assert "Apakah aplikasi mudah digunakan?" in mapped_answers
assert "Tingkat Kepuasan" in mapped_answers
print(f"[OK] Form Mapper passed. Mapped data: {mapped_answers}")
print("ALL CORE UNIT TESTS PASSED SUCCESSFULLY!")
