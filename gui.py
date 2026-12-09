"""
Modul GUI untuk aplikasi Excel -> Google Form Auto Tester.
Dibangun dengan CustomTkinter untuk antarmuka modern, interaktif, dan mudah digunakan.
Mendukung Wizard 7 Langkah, Pemetaan Pertanyaan, Preview Data, Preview Random,
Test 1 Data, Mode Dry Run, Graceful Stop, Resume Manual Login, dan Export Hasil ke Excel.
"""

from __future__ import annotations
import datetime
import json
import os
import subprocess
import sys
import threading
import time
from pathlib import Path
from typing import Any, Dict, List, Optional

import customtkinter as ctk
from tkinter import filedialog, messagebox
import pandas as pd

from excel_processor import ExcelDataProcessor
from form_automation import GoogleFormAdapter
from form_mapper import FormMapper
from logger import app_logger
from random_answers import RandomAnswerGenerator


class AppGUI(ctk.CTk):
    """Jendela utama aplikasi Excel -> Google Form Auto Tester."""

    def __init__(self) -> None:
        super().__init__()

        # Inisialisasi tema
        ctk.set_appearance_mode("System")
        ctk.set_default_color_theme("blue")

        self.title("EXCEL → GOOGLE FORM AUTO TESTER")
        self.geometry("1100 goss-free-820")
        self.geometry("1120x860")
        self.minsize(980, 750)

        # Inisialisasi modul
        self.excel_processor = ExcelDataProcessor()
        self.answer_generator = RandomAnswerGenerator()
        self.form_mapper = FormMapper("form_mapping.json")

        # Status & Variabel Threading
        self.is_running = False
        self.stop_event = threading.Event()
        self.manual_login_event = threading.Event()
        self.worker_thread: Optional[threading.Thread] = None
        self.adapter: Optional[GoogleFormAdapter] = None
        self.results_data: List[Dict[str, Any]] = []

        # Konfigurasi aplikasi default
        self.config_file = Path("config.json")
        self.app_config = self._load_config()

        # Build UI
        self._build_ui()

        # Daftarkan logger listener ke GUI
        app_logger.add_listener(self._on_log_received)

        # Log awal
        app_logger.info("Aplikasi Excel -> Google Form Auto Tester siap digunakan.")
        app_logger.info("Silakan ikuti panduan langkah (STEP 1 s/d STEP 7) di bawah.")

    def _load_config(self) -> Dict[str, Any]:
        default_cfg = {
            "browser": "chromium",
            "headless": False,
            "question_delay": 1.0,
            "response_delay": 2.0,
            "random_mode": "50_50",
            "random_seed": None,
            "dry_run": False,
            "timeout": 30000,
            "form_url": ""
        }
        if self.config_file.exists():
            try:
                with open(self.config_file, "r", encoding="utf-8") as f:
                    data = json.load(f)
                    default_cfg.update(data)
            except Exception:
                pass
        return default_cfg

    def _save_config(self) -> None:
        try:
            with open(self.config_file, "w", encoding="utf-8") as f:
                json.dump(self.app_config, f, indent=2)
        except Exception:
            pass

    # =========================================================================
    # BUILD USER INTERFACE
    # =========================================================================
    def _build_ui(self) -> None:
        # 1. Header Frame
        header_frame = ctk.CTkFrame(self, corner_radius=10, fg_color=("gray90", "#1e293b"))
        header_frame.pack(fill="x", padx=14, pady=(12, 6))

        title_box = ctk.CTkFrame(header_frame, fg_color="transparent")
        title_box.pack(side="left", padx=16, pady=10)

        main_title = ctk.CTkLabel(
            title_box,
            text="EXCEL → GOOGLE FORM AUTO TESTER",
            font=ctk.CTkFont(size=20, weight="bold"),
            text_color=("#1e3a8a", "#60a5fa")
        )
        main_title.pack(anchor="w")

        subtitle = ctk.CTkLabel(
            title_box,
            text="Testing Tool Dummy Data Google Form Berbasis Spreadsheet & Randomizer",
            font=ctk.CTkFont(size=12),
            text_color=("gray40", "gray70")
        )
        subtitle.pack(anchor="w")

        # Status Badge
        status_box = ctk.CTkFrame(header_frame, fg_color="transparent")
        status_box.pack(side="right", padx=16, pady=10)

        self.status_badge = ctk.CTkLabel(
            status_box,
            text="STATUS: READY",
            font=ctk.CTkFont(size=12, weight="bold"),
            fg_color=("#10b981", "#059669"),
            text_color="white",
            corner_radius=8,
            padx=12,
            pady=4
        )
        self.status_badge.pack()

        # 2. Wizard Step Navigation Bar
        step_bar = ctk.CTkFrame(self, corner_radius=8, fg_color=("gray95", "#0f172a"))
        step_bar.pack(fill="x", padx=14, pady=4)

        steps = [
            "1. Pilih Excel",
            "2. Input Form URL",
            "3. Load Form",
            "4. Mapping Field",
            "5. Test 1 Data",
            "6. Dry Run",
            "7. Start Testing"
        ]
        for idx, st in enumerate(steps):
            lbl = ctk.CTkLabel(
                step_bar,
                text=st,
                font=ctk.CTkFont(size=11, weight="bold" if idx == 0 else "normal"),
                text_color=("#2563eb", "#93c5fd") if idx == 0 else ("gray50", "gray60")
            )
            lbl.pack(side="left", expand=True, padx=4, pady=6)

        # 3. Main Scrollable Container
        main_container = ctk.CTkScrollableFrame(self, corner_radius=10)
        main_container.pack(fill="both", expand=True, padx=14, pady=6)

        # --- SECTION A: INPUT & TARGET ---
        row1_frame = ctk.CTkFrame(main_container, fg_color="transparent")
        row1_frame.pack(fill="x", pady=4)

        # Card A1: File Excel
        card_excel = ctk.CTkFrame(row1_frame, corner_radius=8)
        card_excel.pack(side="left", fill="both", expand=True, padx=(0, 6), pady=4)

        lbl_c1 = ctk.CTkLabel(card_excel, text="📁 [STEP 1] File Excel Data Responden", font=ctk.CTkFont(size=13, weight="bold"))
        lbl_c1.pack(anchor="w", padx=12, pady=(10, 4))

        excel_input_row = ctk.CTkFrame(card_excel, fg_color="transparent")
        excel_input_row.pack(fill="x", padx=12, pady=4)

        self.excel_path_entry = ctk.CTkEntry(excel_input_row, placeholder_text="Pilih file .xlsx...")
        self.excel_path_entry.pack(side="left", fill="x", expand=True, padx=(0, 8))

        btn_browse_excel = ctk.CTkButton(excel_input_row, text="PILIH FILE", width=90, command=self._on_browse_excel)
        btn_browse_excel.pack(side="left", padx=(0, 6))

        btn_prev_excel = ctk.CTkButton(
            excel_input_row, text="PREVIEW", width=80, fg_color=("#4b5563", "#374151"), command=self._on_preview_excel
        )
        btn_prev_excel.pack(side="left")

        self.lbl_excel_info = ctk.CTkLabel(
            card_excel, text="Belum ada file Excel dipilih.", font=ctk.CTkFont(size=11), text_color=("gray50", "gray60")
        )
        self.lbl_excel_info.pack(anchor="w", padx=12, pady=(2, 10))

        # Card A2: Google Form URL
        card_gform = ctk.CTkFrame(row1_frame, corner_radius=8)
        card_gform.pack(side="right", fill="both", expand=True, padx=(6, 0), pady=4)

        lbl_c2 = ctk.CTkLabel(card_gform, text="🌐 [STEP 2 & 3] Link Target Google Form", font=ctk.CTkFont(size=13, weight="bold"))
        lbl_c2.pack(anchor="w", padx=12, pady=(10, 4))

        gform_input_row = ctk.CTkFrame(card_gform, fg_color="transparent")
        gform_input_row.pack(fill="x", padx=12, pady=4)

        self.form_url_entry = ctk.CTkEntry(
            gform_input_row, placeholder_text="https://docs.google.com/forms/d/e/.../viewform"
        )
        if self.app_config.get("form_url"):
            self.form_url_entry.insert(0, self.app_config["form_url"])
        self.form_url_entry.pack(side="left", fill="x", expand=True, padx=(0, 8))

        self.btn_load_form = ctk.CTkButton(
            gform_input_row, text="LOAD FORM", width=100, fg_color=("#2563eb", "#1d4ed8"), command=self._on_load_form
        )
        self.btn_load_form.pack(side="left")

        self.lbl_form_info = ctk.CTkLabel(
            card_gform,
            text="Pastikan Form adalah milik sendiri untuk kebutuhan testing dummy.",
            font=ctk.CTkFont(size=11),
            text_color=("gray50", "gray60")
        )
        self.lbl_form_info.pack(anchor="w", padx=12, pady=(2, 10))

        # --- SECTION B: FORM MAPPING & RANDOMIZER ---
        mapping_frame = ctk.CTkFrame(main_container, corner_radius=8)
        mapping_frame.pack(fill="x", pady=6)

        map_header_row = ctk.CTkFrame(mapping_frame, fg_color="transparent")
        map_header_row.pack(fill="x", padx=12, pady=(10, 4))

        lbl_map = ctk.CTkLabel(map_header_row, text="📋 [STEP 4] Pemetaan Pertanyaan (Form Mapping)", font=ctk.CTkFont(size=13, weight="bold"))
        lbl_map.pack(side="left")

        # Tombol aksi mapping
        btn_add_field = ctk.CTkButton(map_header_row, text="+ TAMBAH FIELD", width=110, command=self._on_add_mapping_field)
        btn_add_field.pack(side="right", padx=(4, 0))

        btn_save_map = ctk.CTkButton(
            map_header_row, text="SIMPAN MAPPING", width=110, fg_color=("#059669", "#047857"), command=self._on_save_mapping
        )
        btn_save_map.pack(side="right", padx=(4, 0))

        btn_load_map = ctk.CTkButton(
            map_header_row, text="MUAT JSON", width=90, fg_color=("#4b5563", "#374151"), command=self._on_load_mapping_file
        )
        btn_load_map.pack(side="right", padx=(4, 0))

        # Tabel Mapping Container
        self.mapping_table_container = ctk.CTkFrame(mapping_frame, fg_color=("gray95", "#111827"), corner_radius=6)
        self.mapping_table_container.pack(fill="x", padx=12, pady=(6, 12))

        # Render list mapping awal dari form_mapping.json
        self.mapping_rows_widgets: List[Dict[str, Any]] = []
        self._render_mapping_ui()

        # --- SECTION C: PENGATURAN TESTING & RANDOMIZER ---
        settings_frame = ctk.CTkFrame(main_container, corner_radius=8)
        settings_frame.pack(fill="x", pady=6)

        lbl_set = ctk.CTkLabel(settings_frame, text="⚙️ Pengaturan Delay, Browser & Random Seed", font=ctk.CTkFont(size=13, weight="bold"))
        lbl_set.pack(anchor="w", padx=12, pady=(10, 6))

        set_grid = ctk.CTkFrame(settings_frame, fg_color="transparent")
        set_grid.pack(fill="x", padx=12, pady=(0, 10))

        # Delay pertanyaan
        ctk.CTkLabel(set_grid, text="Delay Pertanyaan (detik):", font=ctk.CTkFont(size=11)).grid(row=0, column=0, sticky="w", padx=4, pady=4)
        self.entry_delay_q = ctk.CTkEntry(set_grid, width=70)
        self.entry_delay_q.insert(0, str(self.app_config.get("question_delay", 1.0)))
        self.entry_delay_q.grid(row=0, column=1, sticky="w", padx=4, pady=4)

        # Delay responden
        ctk.CTkLabel(set_grid, text="Delay Responden (detik):", font=ctk.CTkFont(size=11)).grid(row=0, column=2, sticky="w", padx=(14, 4), pady=4)
        self.entry_delay_r = ctk.CTkEntry(set_grid, width=70)
        self.entry_delay_r.insert(0, str(self.app_config.get("response_delay", 2.0)))
        self.entry_delay_r.grid(row=0, column=3, sticky="w", padx=4, pady=4)

        # Random Seed
        ctk.CTkLabel(set_grid, text="Random Seed (opsional):", font=ctk.CTkFont(size=11)).grid(row=0, column=4, sticky="w", padx=(14, 4), pady=4)
        self.entry_seed = ctk.CTkEntry(set_grid, width=100, placeholder_text="Kosong = Acak")
        if self.app_config.get("random_seed") is not None:
            self.entry_seed.insert(0, str(self.app_config["random_seed"]))
        self.entry_seed.grid(row=0, column=5, sticky="w", padx=4, pady=4)

        # Checkbox DRY RUN & Headless
        self.dry_run_var = ctk.BooleanVar(value=self.app_config.get("dry_run", False))
        cb_dry = ctk.CTkCheckBox(
            set_grid,
            text="[✓] DRY RUN (Isi Form tanpa klik Submit)",
            variable=self.dry_run_var,
            font=ctk.CTkFont(size=11, weight="bold")
        )
        cb_dry.grid(row=1, column=0, columnspan=2, sticky="w", padx=4, pady=6)

        self.headless_var = ctk.BooleanVar(value=self.app_config.get("headless", False))
        cb_headless = ctk.CTkCheckBox(
            set_grid,
            text="Headless Browser (Sembunyikan jendela browser)",
            variable=self.headless_var,
            font=ctk.CTkFont(size=11)
        )
        cb_headless.grid(row=1, column=2, columnspan=2, sticky="w", padx=(14, 4), pady=6)

        # --- SECTION D: ACTION BUTTONS ---
        actions_frame = ctk.CTkFrame(main_container, corner_radius=8, fg_color=("gray90", "#1e293b"))
        actions_frame.pack(fill="x", pady=6)

        act_btn_row = ctk.CTkFrame(actions_frame, fg_color="transparent")
        act_btn_row.pack(fill="x", padx=12, pady=10)

        # Tombol-tombol eksekusi
        self.btn_preview_rand = ctk.CTkButton(
            act_btn_row, text="PREVIEW RANDOM", width=130, fg_color=("#4b5563", "#374151"), command=self._on_preview_random
        )
        self.btn_preview_rand.pack(side="left", padx=4)

        self.btn_test_one = ctk.CTkButton(
            act_btn_row,
            text="[STEP 5] TEST 1 DATA",
            width=150,
            fg_color=("#8b5cf6", "#7c3aed"),
            hover_color=("#7c3aed", "#6d28d9"),
            command=self._on_test_one_data
        )
        self.btn_test_one.pack(side="left", padx=4)

        self.btn_start = ctk.CTkButton(
            act_btn_row,
            text="[STEP 7] MULAI TEST",
            width=150,
            fg_color=("#10b981", "#059669"),
            hover_color=("#059669", "#047857"),
            command=self._on_start_full_test
        )
        self.btn_start.pack(side="left", padx=4)

        self.btn_stop = ctk.CTkButton(
            act_btn_row,
            text="STOP",
            width=100,
            state="disabled",
            fg_color=("#ef4444", "#dc2626"),
            hover_color=("#dc2626", "#b91c1c"),
            command=self._on_stop_test
        )
        self.btn_stop.pack(side="left", padx=4)

        self.btn_resume_login = ctk.CTkButton(
            act_btn_row,
            text="LANJUTKAN (LOGIN)",
            width=140,
            state="disabled",
            fg_color=("#f59e0b", "#d97706"),
            command=self._on_resume_manual_login
        )
        self.btn_resume_login.pack(side="left", padx=4)

        self.btn_open_output = ctk.CTkButton(
            act_btn_row, text="BUKA OUTPUT", width=120, fg_color=("#4b5563", "#374151"), command=self._on_open_output_folder
        )
        self.btn_open_output.pack(side="right", padx=4)

        # 4. Status Counters & Progress Bar Frame
        progress_frame = ctk.CTkFrame(self, corner_radius=8, fg_color=("gray95", "#0f172a"))
        progress_frame.pack(fill="x", padx=14, pady=4)

        prog_counter_row = ctk.CTkFrame(progress_frame, fg_color="transparent")
        prog_counter_row.pack(fill="x", padx=14, pady=(6, 2))

        self.lbl_stat_total = ctk.CTkLabel(prog_counter_row, text="Total Excel: 0", font=ctk.CTkFont(size=11, weight="bold"))
        self.lbl_stat_total.pack(side="left", padx=(0, 16))

        self.lbl_stat_success = ctk.CTkLabel(
            prog_counter_row, text="Berhasil: 0", text_color=("#10b981", "#34d399"), font=ctk.CTkFont(size=11, weight="bold")
        )
        self.lbl_stat_success.pack(side="left", padx=(0, 16))

        self.lbl_stat_failed = ctk.CTkLabel(
            prog_counter_row, text="Gagal: 0", text_color=("#ef4444", "#f87171"), font=ctk.CTkFont(size=11, weight="bold")
        )
        self.lbl_stat_failed.pack(side="left", padx=(0, 16))

        self.lbl_stat_remain = ctk.CTkLabel(prog_counter_row, text="Sisa: 0", font=ctk.CTkFont(size=11))
        self.lbl_stat_remain.pack(side="left")

        self.lbl_stat_percent = ctk.CTkLabel(prog_counter_row, text="Progress: 0%", font=ctk.CTkFont(size=11, weight="bold"))
        self.lbl_stat_percent.pack(side="right")

        self.progress_bar = ctk.CTkProgressBar(progress_frame)
        self.progress_bar.set(0.0)
        self.progress_bar.pack(fill="x", padx=14, pady=(2, 8))

        # 5. Live Console Log Box
        log_frame = ctk.CTkFrame(self, corner_radius=8)
        log_frame.pack(fill="both", expand=True, padx=14, pady=(2, 10))

        log_head_row = ctk.CTkFrame(log_frame, fg_color="transparent")
        log_head_row.pack(fill="x", padx=10, pady=(6, 2))

        lbl_log = ctk.CTkLabel(log_head_row, text="📝 Log Aktivitas Real-time", font=ctk.CTkFont(size=11, weight="bold"))
        lbl_log.pack(side="left")

        btn_clear_log = ctk.CTkButton(
            log_head_row, text="Bersihkan Log", width=90, height=22, font=ctk.CTkFont(size=10),
            fg_color=("gray75", "#334155"), command=self._clear_log
        )
        btn_clear_log.pack(side="right")

        self.log_textbox = ctk.CTkTextbox(log_frame, font=ctk.CTkFont(family="Consolas", size=11))
        self.log_textbox.pack(fill="both", expand=True, padx=10, pady=(2, 8))

        # Otomatis muat sample_data.xlsx jika tersedia di folder
        if Path("sample_data.xlsx").exists():
            self._load_excel_file(Path("sample_data.xlsx").resolve())

    # =========================================================================
    # LOGGING & STATUS UPDATE HELPERS
    # =========================================================================
    def _on_log_received(self, time_str: str, level: str, message: str) -> None:
        """Callback thread-safe saat logger menulis log baru."""
        def append_log() -> None:
            if not self.winfo_exists():
                return
            log_line = f"[{time_str}] [{level}] {message}\n"
            self.log_textbox.insert("end", log_line)
            self.log_textbox.see("end")

        self.after(0, append_log)

    def _clear_log(self) -> None:
        self.log_textbox.delete("1.0", "end")

    def _update_status(self, status: str, color_mode: str = "green") -> None:
        color_map = {
            "green": ("#10b981", "#059669"),
            "blue": ("#2563eb", "#1d4ed8"),
            "yellow": ("#f59e0b", "#d97706"),
            "red": ("#ef4444", "#dc2626"),
            "gray": ("#6b7280", "#4b5563")
        }
        fg = color_map.get(color_mode, ("#10b981", "#059669"))
        self.status_badge.configure(text=f"STATUS: {status.upper()}", fg_color=fg)

    # =========================================================================
    # EXCEL OPERATIONS
    # =========================================================================
    def _on_browse_excel(self) -> None:
        file_path = filedialog.askopenfilename(
            title="Pilih File Excel Data Responden",
            filetypes=[("Excel Files", "*.xlsx *.xls"), ("All Files", "*.*")]
        )
        if file_path:
            self._load_excel_file(Path(file_path))

    def _load_excel_file(self, path: Path) -> None:
        success, msg = self.excel_processor.load_excel(path)
        if success:
            self.excel_path_entry.delete(0, "end")
            self.excel_path_entry.insert(0, str(path))
            cols = self.excel_processor.get_columns()
            tot = self.excel_processor.get_total_rows()
            self.lbl_excel_info.configure(
                text=f"✓ {tot} data ditemukan | Kolom: {', '.join(cols)}",
                text_color=("#10b981", "#34d399")
            )
            self.lbl_stat_total.configure(text=f"Total Excel: {tot}")
            self.lbl_stat_remain.configure(text=f"Sisa: {tot}")
            app_logger.info(f"File Excel berhasil dibaca: {path.name} ({tot} data, {len(cols)} kolom).")
            # Refresh opsi dropdown kolom pada mapping UI
            self._render_mapping_ui()
        else:
            self.lbl_excel_info.configure(text=f"✗ {msg}", text_color=("#ef4444", "#f87171"))
            app_logger.error(f"Gagal memuat Excel: {msg}")
            messagebox.showerror("Error Excel", msg)

    def _on_preview_excel(self) -> None:
        rows = self.excel_processor.get_preview(10)
        if not rows:
            messagebox.showwarning("Preview Excel", "Belum ada file Excel yang berhasil dimuat.")
            return

        preview_win = ctk.CTkToplevel(self)
        preview_win.title("Preview Data Excel (Maks. 10 Baris)")
        preview_win.geometry("750x420")
        preview_win.grab_set()

        lbl = ctk.CTkLabel(
            preview_win,
            text=f"Menampilkan 10 baris pertama dari {self.excel_processor.get_total_rows()} data:",
            font=ctk.CTkFont(size=12, weight="bold")
        )
        lbl.pack(anchor="w", padx=16, pady=(12, 6))

        scroll_box = ctk.CTkScrollableFrame(preview_win)
        scroll_box.pack(fill="both", expand=True, padx=16, pady=8)

        cols = self.excel_processor.get_columns()

        # Render Header Tabel
        header_row = ctk.CTkFrame(scroll_box, fg_color=("gray80", "#334155"))
        header_row.pack(fill="x", pady=2)
        ctk.CTkLabel(header_row, text="No", width=40, font=ctk.CTkFont(weight="bold")).pack(side="left", padx=4)
        for col in cols:
            ctk.CTkLabel(header_row, text=col, width=150, font=ctk.CTkFont(weight="bold")).pack(side="left", padx=4)

        # Render Rows
        for idx, row in enumerate(rows, 1):
            r_frame = ctk.CTkFrame(scroll_box, fg_color="transparent")
            r_frame.pack(fill="x", pady=1)
            ctk.CTkLabel(r_frame, text=str(idx), width=40).pack(side="left", padx=4)
            for col in cols:
                val = row.get(col, "")
                ctk.CTkLabel(r_frame, text=val, width=150).pack(side="left", padx=4)

    # =========================================================================
    # GOOGLE FORM DETECTION & AUTO MAPPING
    # =========================================================================
    def _on_load_form(self) -> None:
        url = self.form_url_entry.get().strip()
        if not url:
            messagebox.showwarning("Input URL", "Silakan masukkan link target Google Form.")
            return

        self._update_status("LOADING", "blue")
        self.btn_load_form.configure(state="disabled", text="MEMBUKA...")
        app_logger.info(f"Membuka Google Form untuk mendeteksi struktur pertanyaan: {url}")

        def detect_worker() -> None:
            adapter = GoogleFormAdapter(
                browser_type="chromium",
                headless=False,  # Buka browser agar user bisa lihat / login manual jika perlu
                timeout_ms=25000,
                on_manual_login_needed=lambda: self.after(0, self._prompt_manual_login_detected),
                on_captcha_detected=lambda: self.after(0, self._prompt_captcha_detected),
            )
            success, msg = adapter.open_form(url)
            if not success:
                self.after(0, lambda: self._on_form_detection_finished(False, msg, []))
                adapter.close_browser()
                return

            detected_q = adapter.detect_all_pages_questions(url)
            adapter.close_browser()
            self.after(0, lambda: self._on_form_detection_finished(True, f"Ditemukan {len(detected_q)} pertanyaan di seluruh halaman.", detected_q))

        threading.Thread(target=detect_worker, daemon=True).start()

    def _prompt_manual_login_detected(self) -> None:
        self._update_status("LOGIN REQUIRED", "yellow")
        self.btn_resume_login.configure(state="normal")
        app_logger.warning("Silakan login secara manual pada jendela browser. Tekan tombol [LANJUTKAN (LOGIN)] jika sudah selesai.")
        messagebox.showinfo("Login Google Diperlukan", "Google meminta autentikasi akun.\nSilakan login secara manual di browser yang terbuka, lalu tekan tombol [LANJUTKAN (LOGIN)].")

    def _prompt_captcha_detected(self) -> None:
        self._update_status("CAPTCHA DETECTED", "red")
        app_logger.warning("CAPTCHA terdeteksi! Silakan selesaikan CAPTCHA secara manual atau hentikan testing.")
        messagebox.showwarning("CAPTCHA Terdeteksi", "Muncul verifikasi CAPTCHA pada browser.\nHarap selesaikan secara manual.")

    def _on_form_detection_finished(self, success: bool, msg: str, detected_q: List[Dict[str, Any]]) -> None:
        self.btn_load_form.configure(state="normal", text="LOAD FORM")
        self._update_status("READY", "green")

        if not success:
            self.lbl_form_info.configure(text=f"✗ {msg}", text_color=("#ef4444", "#f87171"))
            app_logger.error(f"Gagal memuat form: {msg}")
            return

        self.lbl_form_info.configure(
            text=f"✓ Berhasil mendeteksi {len(detected_q)} pertanyaan dari Google Form.",
            text_color=("#10b981", "#34d399")
        )
        app_logger.info(f"Struktur pertanyaan Google Form berhasil dibaca ({len(detected_q)} pertanyaan).")

        # Otomatis buat mapping berdasarkan pertanyaan yang terdeteksi dan kolom Excel
        cols = self.excel_processor.get_columns()
        auto_mapped = FormMapper.auto_create_mapping(detected_q, cols)
        self.form_mapper.mapping_data = auto_mapped
        self._render_mapping_ui()

    # =========================================================================
    # FORM MAPPING UI RENDERER
    # =========================================================================
    def _render_mapping_ui(self) -> None:
        """Merender baris pemetaan pertanyaan secara dinamis."""
        for widget in self.mapping_table_container.winfo_children():
            widget.destroy()

        self.mapping_rows_widgets.clear()
        fields = self.form_mapper.mapping_data.get("fields", {})

        # Header Kolom Tabel Mapping
        hdr = ctk.CTkFrame(self.mapping_table_container, fg_color="transparent")
        hdr.pack(fill="x", padx=6, pady=(4, 2))

        ctk.CTkLabel(hdr, text="Pertanyaan Google Form", width=260, anchor="w", font=ctk.CTkFont(size=11, weight="bold")).pack(side="left", padx=4)
        ctk.CTkLabel(hdr, text="Tipe Sumber", width=140, anchor="w", font=ctk.CTkFont(size=11, weight="bold")).pack(side="left", padx=4)
        ctk.CTkLabel(hdr, text="Kolom Excel / Opsi & Probabilitas", width=380, anchor="w", font=ctk.CTkFont(size=11, weight="bold")).pack(side="left", padx=4)
        ctk.CTkLabel(hdr, text="Aksi", width=60, anchor="center", font=ctk.CTkFont(size=11, weight="bold")).pack(side="left", padx=4)

        if not fields:
            empty_lbl = ctk.CTkLabel(
                self.mapping_table_container,
                text="Belum ada mapping field. Klik '+ TAMBAH FIELD' atau 'LOAD FORM' untuk mendeteksi form secara otomatis.",
                font=ctk.CTkFont(size=11),
                text_color=("gray50", "gray60")
            )
            empty_lbl.pack(pady=12)
            return

        excel_cols = ["-- Pilih Kolom --"] + self.excel_processor.get_columns()

        for q_title, cfg in fields.items():
            row_frame = ctk.CTkFrame(self.mapping_table_container, fg_color=("gray90", "#1e293b"), corner_radius=6)
            row_frame.pack(fill="x", padx=6, pady=3)

            # Entry Judul Pertanyaan
            entry_title = ctk.CTkEntry(row_frame, width=260)
            entry_title.insert(0, q_title)
            entry_title.pack(side="left", padx=4, pady=4)

            # OptionMenu Tipe Sumber
            type_options = ["excel_column", "random_choice", "weighted_choice", "fixed"]
            current_type = cfg.get("type", "text")
            if current_type in ["text", "paragraph"]:
                if cfg.get("excel_column"):
                    current_type = "excel_column"
                else:
                    current_type = "fixed"

            opt_type = ctk.CTkOptionMenu(
                row_frame,
                values=type_options,
                width=140,
                command=lambda val, q=q_title: self._on_mapping_type_changed()
            )
            opt_type.set(current_type)
            opt_type.pack(side="left", padx=4, pady=4)

            # Entry / Selector Detail Sumber
            detail_container = ctk.CTkFrame(row_frame, fg_color="transparent", width=380)
            detail_container.pack(side="left", fill="x", expand=True, padx=4, pady=4)

            detail_entry = self._create_detail_widget(detail_container, current_type, cfg, excel_cols)

            # Tombol Hapus Baris
            btn_del = ctk.CTkButton(
                row_frame,
                text="✕",
                width=35,
                fg_color=("#ef4444", "#dc2626"),
                hover_color=("#dc2626", "#b91c1c"),
                command=lambda q=q_title: self._delete_mapping_row(q)
            )
            btn_del.pack(side="left", padx=4, pady=4)

            self.mapping_rows_widgets.append({
                "original_title": q_title,
                "title_widget": entry_title,
                "type_widget": opt_type,
                "detail_container": detail_container,
                "detail_widget": detail_entry,
                "cfg": cfg
            })

    def _create_detail_widget(
        self, parent: ctk.CTkFrame, field_type: str, cfg: Dict[str, Any], excel_cols: List[str]
    ) -> Any:
        """Membuat widget konfigurasi spesifik sesuai tipe field."""
        for w in parent.winfo_children():
            w.destroy()

        if field_type == "excel_column":
            cur_col = cfg.get("excel_column", "")
            combo = ctk.CTkOptionMenu(parent, values=excel_cols, width=280)
            if cur_col in excel_cols:
                combo.set(cur_col)
            elif excel_cols:
                combo.set(excel_cols[0])
            combo.pack(side="left", fill="x", expand=True)
            return combo

        elif field_type == "random_choice":
            choices = cfg.get("choices", ["Setuju", "Tidak Setuju"])
            if isinstance(choices, list):
                val_str = ", ".join(str(c) for c in choices)
            elif isinstance(choices, dict):
                val_str = ", ".join(choices.keys())
            else:
                val_str = "Setuju, Tidak Setuju"

            ent = ctk.CTkEntry(parent, placeholder_text="Pisahkan dengan koma (contoh: Setuju, Tidak Setuju)")
            ent.insert(0, val_str)
            ent.pack(side="left", fill="x", expand=True)
            return ent

        elif field_type == "weighted_choice":
            # Format JSON string: {"Setuju": 70, "Tidak Setuju": 30}
            choices = cfg.get("choices", {"Setuju": 70, "Tidak Setuju": 30})
            if not isinstance(choices, dict):
                choices = {"Setuju": 70, "Tidak Setuju": 30}
            val_str = json.dumps(choices, ensure_ascii=False)

            ent = ctk.CTkEntry(parent, placeholder_text='{"Setuju": 70, "Tidak Setuju": 30}')
            ent.insert(0, val_str)
            ent.pack(side="left", fill="x", expand=True)
            return ent

        elif field_type == "fixed":
            val_str = str(cfg.get("value", ""))
            ent = ctk.CTkEntry(parent, placeholder_text="Masukkan teks jawaban statis...")
            ent.insert(0, val_str)
            ent.pack(side="left", fill="x", expand=True)
            return ent

        return None

    def _on_mapping_type_changed(self) -> None:
        """Memperbarui widget detail saat dropdown tipe sumber diubah."""
        excel_cols = ["-- Pilih Kolom --"] + self.excel_processor.get_columns()
        for row_data in self.mapping_rows_widgets:
            field_type = row_data["type_widget"].get()
            container = row_data["detail_container"]
            cfg = row_data["cfg"]
            row_data["detail_widget"] = self._create_detail_widget(container, field_type, cfg, excel_cols)

    def _delete_mapping_row(self, title: str) -> None:
        self._harvest_mapping_from_ui()
        fields = self.form_mapper.mapping_data.get("fields", {})
        if title in fields:
            del fields[title]
        self._render_mapping_ui()

    def _on_add_mapping_field(self) -> None:
        self._harvest_mapping_from_ui()
        fields = self.form_mapper.mapping_data.setdefault("fields", {})
        new_name = f"Pertanyaan Baru #{len(fields) + 1}"
        fields[new_name] = {
            "type": "random_choice",
            "choices": ["Setuju", "Tidak Setuju"]
        }
        self._render_mapping_ui()

    def _harvest_mapping_from_ui(self) -> Tuple[bool, str]:
        """Mengambil data konfigurasi dari widget GUI ke struktur dictionary form_mapping."""
        new_fields: Dict[str, Any] = {}

        for item in self.mapping_rows_widgets:
            title = item["title_widget"].get().strip()
            if not title:
                continue

            field_type = item["type_widget"].get()
            detail_w = item["detail_widget"]

            if field_type == "excel_column":
                selected_col = detail_w.get() if detail_w else ""
                if selected_col == "-- Pilih Kolom --":
                    selected_col = ""
                new_fields[title] = {
                    "type": "text",
                    "excel_column": selected_col
                }

            elif field_type == "random_choice":
                raw_choices = detail_w.get() if detail_w else ""
                choice_list = [c.strip() for c in raw_choices.split(",") if c.strip()]
                new_fields[title] = {
                    "type": "random_choice",
                    "choices": choice_list if choice_list else ["Setuju", "Tidak Setuju"]
                }

            elif field_type == "weighted_choice":
                raw_json = detail_w.get() if detail_w else "{}"
                try:
                    weight_dict = json.loads(raw_json)
                    if not isinstance(weight_dict, dict):
                        return False, f"Pertanyaan '{title}': Format weighted_choice harus berupa JSON objek {{\"Pilihan\": Persen}}."
                    # Validasi bobot 100%
                    is_valid, err_msg = RandomAnswerGenerator.validate_weighted_choices(weight_dict)
                    if not is_valid:
                        return False, f"Pertanyaan '{title}': {err_msg}"
                    new_fields[title] = {
                        "type": "weighted_choice",
                        "choices": weight_dict
                    }
                except json.JSONDecodeError:
                    return False, f"Pertanyaan '{title}': Format JSON bobot tidak valid. Contoh: {{\"Setuju\": 70, \"Tidak Setuju\": 30}}"

            elif field_type == "fixed":
                val = detail_w.get() if detail_w else ""
                new_fields[title] = {
                    "type": "fixed",
                    "value": val
                }

        self.form_mapper.mapping_data = {"fields": new_fields}
        return True, ""

    def _on_save_mapping(self) -> None:
        ok, err = self._harvest_mapping_from_ui()
        if not ok:
            messagebox.showerror("Validasi Mapping", err)
            return

        file_path = filedialog.asksaveasfilename(
            title="Simpan File Form Mapping",
            defaultextension=".json",
            initialfile="form_mapping.json",
            filetypes=[("JSON Files", "*.json")]
        )
        if file_path:
            success, msg = self.form_mapper.save_mapping(file_path)
            if success:
                messagebox.showinfo("Simpan Mapping", msg)
                app_logger.info(msg)
            else:
                messagebox.showerror("Error Simpan", msg)

    def _on_load_mapping_file(self) -> None:
        file_path = filedialog.askopenfilename(
            title="Pilih File Form Mapping JSON",
            filetypes=[("JSON Files", "*.json"), ("All Files", "*.*")]
        )
        if file_path:
            success, msg = self.form_mapper.load_mapping(file_path)
            if success:
                self._render_mapping_ui()
                messagebox.showinfo("Muat Mapping", msg)
                app_logger.info(msg)
            else:
                messagebox.showerror("Error", msg)

    # =========================================================================
    # PREVIEW RANDOM ANSWERS (STEP TEST PREPARATION)
    # =========================================================================
    def _on_preview_random(self) -> None:
        ok, err = self._harvest_mapping_from_ui()
        if not ok:
            messagebox.showerror("Error Mapping", err)
            return

        rows = self.excel_processor.get_rows()
        if not rows:
            messagebox.showwarning("Preview Random", "Silakan muat file Excel terlebih dahulu.")
            return

        seed_val = None
        seed_txt = self.entry_seed.get().strip()
        if seed_txt:
            try:
                seed_val = int(seed_txt)
            except ValueError:
                messagebox.showerror("Error Seed", "Nilai seed harus berupa bilangan bulat (angka).")
                return

        preview_rng = RandomAnswerGenerator(seed=seed_val)

        prev_win = ctk.CTkToplevel(self)
        prev_win.title("Preview Jawaban Acak (Simulasi Responden)")
        prev_win.geometry("700x480")
        prev_win.grab_set()

        ctk.CTkLabel(
            prev_win,
            text=f"Simulasi Jawaban Acak untuk 3 Responden Pertama (Seed: {seed_val if seed_val is not None else 'None/Acak'}):",
            font=ctk.CTkFont(size=12, weight="bold")
        ).pack(anchor="w", padx=16, pady=(12, 6))

        text_area = ctk.CTkTextbox(prev_win, font=ctk.CTkFont(family="Consolas", size=11))
        text_area.pack(fill="both", expand=True, padx=16, pady=8)

        preview_lines = []
        for i, row in enumerate(rows[:3], 1):
            mapped_ans, meta = self.form_mapper.map_row_to_form(row, preview_rng)
            preview_lines.append(f"==================================================")
            preview_lines.append(f"DATA #{i} - Responden: {row.get('Nama', row.get('Nama Lengkap', 'Responden'))}")
            preview_lines.append(f"--------------------------------------------------")
            for q, a in mapped_ans.items():
                is_rand = q in meta
                tag = " [RANDOM]" if is_rand else ""
                preview_lines.append(f"  • {q}: {a}{tag}")
            preview_lines.append("")

        text_area.insert("1.0", "\n".join(preview_lines))

    # =========================================================================
    # VALIDATION BEFORE EXECUTION
    # =========================================================================
    def _validate_ready_to_run(self) -> Tuple[bool, str]:
        # 1. Cek Excel
        if self.excel_processor.get_total_rows() == 0:
            return False, "File Excel belum dipilih atau tidak memiliki baris data."

        # 2. Cek URL Form
        url = self.form_url_entry.get().strip()
        if not url:
            return False, "Link Google Form belum dimasukkan."
        if not (url.startswith("https://docs.google.com/forms/") or url.startswith("https://forms.gle/")):
            return False, "Link Google Form tidak valid (harus https://docs.google.com/forms/...)."

        # 3. Cek Mapping
        ok, err = self._harvest_mapping_from_ui()
        if not ok:
            return False, err

        valid, map_errors = self.form_mapper.validate_mapping(excel_columns=self.excel_processor.get_columns())
        if not valid:
            return False, "Mapping tidak valid:\n• " + "\n• ".join(map_errors)

        # 4. Cek Delays
        try:
            q_d = float(self.entry_delay_q.get())
            r_d = float(self.entry_delay_r.get())
            if q_d < 0 or r_d < 0:
                return False, "Nilai delay tidak boleh negatif."
        except ValueError:
            return False, "Nilai delay harus berupa angka desimal atau integer."

        return True, ""

    # =========================================================================
    # EXECUTION: TEST 1 DATA & FULL RUN
    # =========================================================================
    def _on_test_one_data(self) -> None:
        """Menjalankan pengujian hanya untuk baris data pertama."""
        is_ok, err_msg = self._validate_ready_to_run()
        if not is_ok:
            messagebox.showerror("Validasi Gagal", err_msg)
            return

        self._start_automation(is_single_test=True)

    def _on_start_full_test(self) -> None:
        """Menjalankan bulk testing untuk semua baris data Excel."""
        is_ok, err_msg = self._validate_ready_to_run()
        if not is_ok:
            messagebox.showerror("Validasi Gagal", err_msg)
            return

        self._start_automation(is_single_test=False)

    def _start_automation(self, is_single_test: bool) -> None:
        if self.is_running:
            return

        self.is_running = True
        self.stop_event.clear()
        self.manual_login_event.clear()
        self.results_data.clear()

        # Update status UI
        status_text = "TESTING 1 DATA" if is_single_test else "RUNNING"
        self._update_status(status_text, "blue")
        self.btn_start.configure(state="disabled")
        self.btn_test_one.configure(state="disabled")
        self.btn_stop.configure(state="normal")
        self.btn_resume_login.configure(state="disabled")

        # Parsing konfigurasi runtime
        url = self.form_url_entry.get().strip()
        q_delay = float(self.entry_delay_q.get())
        r_delay = float(self.entry_delay_r.get())
        dry_run = self.dry_run_var.get()
        headless = self.headless_var.get()

        seed_val = None
        seed_txt = self.entry_seed.get().strip()
        if seed_txt:
            try:
                seed_val = int(seed_txt)
            except ValueError:
                seed_val = None

        self.answer_generator.set_seed(seed_val)

        # Simpan URL terakhir ke config
        self.app_config["form_url"] = url
        self.app_config["question_delay"] = q_delay
        self.app_config["response_delay"] = r_delay
        self.app_config["dry_run"] = dry_run
        self.app_config["headless"] = headless
        self._save_config()

        # Mulai worker thread
        self.worker_thread = threading.Thread(
            target=self._run_automation_worker,
            args=(url, is_single_test, q_delay, r_delay, dry_run, headless),
            daemon=True
        )
        self.worker_thread.start()

    def _on_stop_test(self) -> None:
        """Menghentikan proses testing secara graceful."""
        if not self.is_running:
            return

        app_logger.warning("Permintaan penghentian diterima. Menunggu aksi browser saat ini selesai...")
        self._update_status("STOPPING", "yellow")
        self.stop_event.set()
        if self.adapter:
            self.adapter.request_stop()
        self.manual_login_event.set()

    def _on_resume_manual_login(self) -> None:
        """Dipanggil saat user menekan LANJUTKAN setelah login manual."""
        app_logger.info("Pengguna mengonfirmasi login selesai. Melanjutkan testing...")
        self.btn_resume_login.configure(state="disabled")
        self.manual_login_event.set()

    # =========================================================================
    # BACKGROUND WORKER THREAD
    # =========================================================================
    def _run_automation_worker(
        self,
        url: str,
        is_single_test: bool,
        q_delay: float,
        r_delay: float,
        dry_run: bool,
        headless: bool,
    ) -> None:
        total_rows = 1 if is_single_test else self.excel_processor.get_total_rows()
        rows_to_process = self.excel_processor.get_rows()[:total_rows]

        app_logger.info("==================================================")
        mode_str = "TEST 1 DATA" if is_single_test else f"BULK TESTING ({total_rows} DATA)"
        dry_str = " [DRY RUN: TANPA SUBMIT]" if dry_run else ""
        app_logger.info(f"MEMULAI {mode_str}{dry_str}")
        app_logger.info(f"Target URL: {url}")

        self.adapter = GoogleFormAdapter(
            browser_type="chromium",
            headless=headless,
            timeout_ms=30000,
            on_manual_login_needed=self._worker_handle_login_needed,
            on_captcha_detected=self._worker_handle_captcha,
        )

        success_count = 0
        fail_count = 0

        try:
            # 1. Buka Form di browser
            open_ok, open_msg = self.adapter.open_form(url)
            if not open_ok and open_msg == "LOGIN_NEEDED":
                # Tunggu login manual dari pengguna
                self.after(0, lambda: self.btn_resume_login.configure(state="normal"))
                self.manual_login_event.wait(timeout=180)  # Tunggu maks 3 menit
                if self.stop_event.is_set():
                    raise InterruptedError("Proses dibatalkan oleh pengguna.")

            elif not open_ok:
                raise RuntimeError(open_msg)

            # 2. Proses tiap baris data
            for index, row in enumerate(rows_to_process, 1):
                if self.stop_event.is_set():
                    app_logger.warning("Proses dihentikan oleh pengguna.")
                    break

                app_logger.info(f"[{index}/{total_rows}] Memproses data: {row.get('Nama', row.get('Nama Lengkap', f'Baris #{index}'))}")

                # Update progress di GUI
                self.after(0, lambda idx=index, tot=total_rows, sc=success_count, fc=fail_count: self._update_progress_ui(idx, tot, sc, fc))

                # Petakan baris data & generate jawaban acak
                mapped_answers, random_meta = self.form_mapper.map_row_to_form(row, self.answer_generator)

                # Rekam data hasil
                result_entry: Dict[str, Any] = {
                    "No": index,
                    "Nama": row.get("Nama", row.get("Nama Lengkap", "")),
                    "NIM": row.get("NIM", ""),
                    "Status": "PENDING",
                    "Timestamp": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                    "Error": ""
                }
                # Catat kolom jawaban random
                ans_idx = 1
                for q_title, q_ans in random_meta.items():
                    result_entry[f"Jawaban_{ans_idx} ({q_title[:15]})"] = str(q_ans)
                    ans_idx += 1

                # Gabungkan data baris Excel dengan mapped_answers & randomizer
                all_data_for_row = dict(row)
                all_data_for_row.update(mapped_answers)

                row_success = True
                row_error_msg = ""
                current_page = 1
                max_pages = 15

                while current_page <= max_pages and not self.stop_event.is_set():
                    app_logger.info(f"Mengisi seluruh pertanyaan & tombol di Halaman #{current_page}...")

                    # ISI SELURUH PERTANYAAN DI HALAMAN AKTIF SECARA LENGKAP TERLEBIH DAHULU
                    filled_on_page = self.adapter.fill_current_page(
                        mapped_answers=all_data_for_row,
                        answer_generator=self.answer_generator,
                        question_delay=q_delay
                    )
                    app_logger.info(f"Halaman #{current_page}: {filled_on_page} pertanyaan & tombol berhasil diisi.")

                    if self.stop_event.is_set():
                        break

                    # Cek apakah ada tombol 'Berikutnya' (Next)
                    if self.adapter.has_next_button():
                        app_logger.info(f"Halaman #{current_page} selesai diisi lengkap. Menekan tombol 'Berikutnya'...")
                        next_ok, next_msg = self.adapter.click_next()
                        if not next_ok:
                            row_success = False
                            row_error_msg = f"Gagal berpindah dari Halaman #{current_page}: {next_msg}"
                            app_logger.error(row_error_msg)
                            break
                        current_page += 1
                        time.sleep(1.0)
                        continue

                    # Jika tidak ada tombol 'Berikutnya', periksa apakah ada tombol 'Submit' / 'Kirim'
                    elif self.adapter.has_submit_button():
                        app_logger.info(f"Mencapai halaman terakhir (#{current_page}). Seluruh tombol & field sudah terisi.")
                        break

                    else:
                        time.sleep(1.0)
                        if self.adapter.has_next_button():
                            continue
                        if self.adapter.has_submit_button():
                            break
                        break

                # Submit atau Dry Run di halaman terakhir
                if self.stop_event.is_set():
                    break

                if dry_run:
                    app_logger.info(f"Data #{index} berhasil disimulasikan (Dry Run: Seluruh halaman terisi tanpa submit).")
                    result_entry["Status"] = "DRY_RUN"
                    success_count += 1
                else:
                    if row_success:
                        sub_ok, sub_msg = self.adapter.submit()
                        if sub_ok:
                            app_logger.info(f"Data #{index} berhasil disubmit.")
                            result_entry["Status"] = "SUCCESS"
                            success_count += 1
                        else:
                            app_logger.error(f"Data #{index} gagal submit: {sub_msg}")
                            result_entry["Status"] = "FAILED"
                            result_entry["Error"] = sub_msg
                            fail_count += 1
                    else:
                        result_entry["Status"] = "FAILED"
                        result_entry["Error"] = row_error_msg
                        fail_count += 1

                self.results_data.append(result_entry)

                # Kembali ke form untuk baris berikutnya jika masih ada data
                if index < total_rows and not self.stop_event.is_set():
                    if r_delay > 0:
                        time.sleep(r_delay)
                    self.adapter.return_to_form(url)

        except InterruptedError:
            app_logger.warning("Testing dihentikan oleh pengguna.")
        except Exception as e:
            app_logger.error(f"Terjadi kesalahan saat pengujian: {str(e)}")
        finally:
            # Tutup browser dengan aman
            if self.adapter:
                self.adapter.close_browser()
                self.adapter = None

            # Simpan hasil ke Excel jika ada data hasil
            self._save_results_to_excel(is_single_test)

            # Update status akhir
            final_status = "STOPPED" if self.stop_event.is_set() else "COMPLETED"
            self.after(0, lambda: self._on_automation_finished(final_status, total_rows, success_count, fail_count))

    def _worker_handle_login_needed(self) -> None:
        self.after(0, self._prompt_manual_login_detected)

    def _worker_handle_captcha(self) -> None:
        self.after(0, self._prompt_captcha_detected)

    def _update_progress_ui(self, current: int, total: int, success: int, failed: int) -> None:
        prog = float(current) / float(total) if total > 0 else 0.0
        self.progress_bar.set(prog)
        self.lbl_stat_percent.configure(text=f"Progress: {current} / {total} ({int(prog * 100)}%)")
        self.lbl_stat_success.configure(text=f"Berhasil: {success}")
        self.lbl_stat_failed.configure(text=f"Gagal: {failed}")
        self.lbl_stat_remain.configure(text=f"Sisa: {max(0, total - current)}")

    def _save_results_to_excel(self, is_single_test: bool) -> None:
        """Menyimpan seluruh log hasil pengujian ke file hasil_testing.xlsx."""
        if not self.results_data:
            return

        out_dir = Path("output")
        out_dir.mkdir(parents=True, exist_ok=True)

        now_str = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        ts_filename = out_dir / f"hasil_testing_{now_str}.xlsx"
        latest_filename = out_dir / "hasil_testing.xlsx"

        try:
            df = pd.DataFrame(self.results_data)
            # Simpan timestamp file dan update file utama
            df.to_excel(ts_filename, index=False)
            df.to_excel(latest_filename, index=False)
            app_logger.info(f"Hasil testing berhasil disimpan ke: {latest_filename.name}")
        except Exception as e:
            app_logger.error(f"Gagal menyimpan hasil ke Excel: {e}")

    def _on_automation_finished(self, final_status: str, total: int, success: int, failed: int) -> None:
        self.is_running = False
        self._update_status(final_status, "green" if final_status == "COMPLETED" else "yellow")
        self.btn_start.configure(state="normal")
        self.btn_test_one.configure(state="normal")
        self.btn_stop.configure(state="disabled")
        self.btn_resume_login.configure(state="disabled")

        app_logger.info("==================================================")
        app_logger.info(f"TESTING SELESAI | Status: {final_status}")
        app_logger.info(f"Total: {total} | Berhasil: {success} | Gagal: {failed}")
        app_logger.info("File laporan tersimpan di folder 'output/hasil_testing.xlsx'.")
        app_logger.info("==================================================")

        messagebox.showinfo(
            "Testing Selesai",
            f"Testing telah selesai!\n\n"
            f"Status: {final_status}\n"
            f"Total Data: {total}\n"
            f"Berhasil: {success}\n"
            f"Gagal: {failed}\n\n"
            f"File hasil pengujian tersimpan di:\noutput/hasil_testing.xlsx"
        )

    def _on_open_output_folder(self) -> None:
        out_dir = Path("output").resolve()
        out_dir.mkdir(parents=True, exist_ok=True)
        try:
            if sys.platform == "win32":
                os.startfile(str(out_dir))
            else:
                subprocess.Popen(["xdg-open", str(out_dir)])
        except Exception as e:
            messagebox.showerror("Buka Folder", f"Gagal membuka folder output: {e}")


def launch_gui() -> None:
    """Entry point untuk menjalankan aplikasi GUI."""
    app = AppGUI()
    app.mainloop()


if __name__ == "__main__":
    launch_gui()
