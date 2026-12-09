"""
Modul Form Automation untuk aplikasi Excel -> Google Form Auto Tester.
Menggunakan Playwright untuk berinteraksi dengan Google Forms.
Menggunakan abstraction GoogleFormAdapter dan selector semantik (role, label, text)
tanpa bergantung pada nth-child atau ID acak yang rapuh.
Mendukung deteksi login manual, penanganan CAPTCHA, Dry Run, dan graceful stop.
"""

from __future__ import annotations
import re
import time
from dataclasses import dataclass
from typing import Any, Callable, Dict, List, Optional, Tuple
from playwright.sync_api import Playwright, Browser, BrowserContext, Page, Locator, sync_playwright

from logger import app_logger


@dataclass
class DetectedQuestion:
    """Metadata pertanyaan yang terdeteksi dari halaman Google Form."""
    title: str
    type: str  # text, paragraph, multiple_choice, dropdown, checkbox, unknown
    choices: List[str]
    is_required: bool


class GoogleFormAdapter:
    """Adapter untuk berinteraksi dengan Google Form menggunakan Playwright."""

    def __init__(
        self,
        browser_type: str = "chromium",
        headless: bool = False,
        timeout_ms: int = 30000,
        on_manual_login_needed: Optional[Callable[[], None]] = None,
        on_captcha_detected: Optional[Callable[[], None]] = None,
    ) -> None:
        self.browser_type_name = browser_type
        self.headless = headless
        self.timeout_ms = timeout_ms
        self.on_manual_login_needed = on_manual_login_needed
        self.on_captcha_detected = on_captcha_detected

        self.playwright: Optional[Playwright] = None
        self.browser: Optional[Browser] = None
        self.context: Optional[BrowserContext] = None
        self.page: Optional[Page] = None
        self._stop_requested = False

    def request_stop(self) -> None:
        """Menandai permintaan pembatalan dari pengguna."""
        self._stop_requested = True

    def is_stop_requested(self) -> bool:
        return self._stop_requested

    def start_browser(self) -> None:
        """Inisialisasi Playwright dan membuka window browser."""
        if self.page and not self.page.is_closed():
            return

        app_logger.info(f"Membuka browser ({self.browser_type_name}, headless={self.headless})...")
        self.playwright = sync_playwright().start()

        browser_launcher = getattr(self.playwright, self.browser_type_name, self.playwright.chromium)
        self.browser = browser_launcher.launch(
            headless=self.headless,
            args=["--disable-blink-features=AutomationControlled"]
        )
        self.context = self.browser.new_context(
            viewport={"width": 1280, "height": 850},
            locale="id-ID",
        )
        self.page = self.context.new_page()
        self.page.set_default_timeout(self.timeout_ms)

    def close_browser(self) -> None:
        """Menutup browser dan menghentikan session Playwright dengan aman."""
        try:
            if self.page and not self.page.is_closed():
                self.page.close()
            if self.context:
                self.context.close()
            if self.browser:
                self.browser.close()
            if self.playwright:
                self.playwright.stop()
        except Exception as e:
            app_logger.debug(f"Pembersihan browser: {e}")
        finally:
            self.page = None
            self.context = None
            self.browser = None
            self.playwright = None

    def validate_url(self, url: str) -> Tuple[bool, str]:
        """Validasi format URL Google Form."""
        clean_url = str(url).strip()
        if not clean_url:
            return False, "Link Google Form tidak boleh kosong."

        # Izinkan docs.google.com/forms atau forms.gle
        if not (clean_url.startswith("https://docs.google.com/forms/") or clean_url.startswith("https://forms.gle/")):
            return False, "URL harus berupa link Google Forms (https://docs.google.com/forms/... atau https://forms.gle/...)."

        return True, clean_url

    def detect_captcha(self) -> bool:
        """Mengecek apakah muncul CAPTCHA pada halaman."""
        if not self.page:
            return False
        try:
            recaptcha = self.page.locator('iframe[src*="recaptcha"], div.g-recaptcha, iframe[title*="reCAPTCHA"]').first
            return recaptcha.is_visible(timeout=1000)
        except Exception:
            return False

    def is_login_page(self) -> bool:
        """Mengecek apakah browser diarahkan ke halaman Login Google."""
        if not self.page:
            return False
        try:
            current_url = self.page.url.lower()
            if "accounts.google.com" in current_url or "servicelogin" in current_url:
                return True
            # Cek elemen input password atau login header
            login_form = self.page.locator('input[type="password"], #identifierId').first
            return login_form.is_visible(timeout=1000)
        except Exception:
            return False

    def open_form(self, url: str) -> Tuple[bool, str]:
        """Membuka form di browser dan menangani kasus login atau CAPTCHA."""
        valid, result = self.validate_url(url)
        if not valid:
            return False, result

        self.start_browser()
        assert self.page is not None

        app_logger.info(f"Membuka URL Google Form: {result}")
        try:
            self.page.goto(result, wait_until="domcontentloaded")
            time.sleep(1.0)
        except Exception as e:
            return False, f"Gagal membuka URL: {str(e)}"

        # 1. Cek CAPTCHA
        if self.detect_captcha():
            msg = "CAPTCHA terdeteksi. Silakan selesaikan secara manual atau hentikan testing."
            app_logger.warning(msg)
            if self.on_captcha_detected:
                self.on_captcha_detected()
            return False, msg

        # 2. Cek Login Google
        if self.is_login_page():
            app_logger.warning("Google meminta autentikasi akun. Silakan login secara manual jika diperlukan.")
            if self.on_manual_login_needed:
                self.on_manual_login_needed()
            return False, "LOGIN_NEEDED"

        # Tunggu konten form siap
        try:
            self.page.wait_for_selector('div[role="listitem"], form, div[role="heading"]', timeout=10000)
            return True, "Halaman Google Form berhasil dimuat."
        except Exception:
            # Tetap lanjutkan jika halaman merender lambat namun ada form
            return True, "Halaman dimuat."

    def _clean_text(self, text: str) -> str:
        """Membersihkan teks dari tanda baca format, spasi non-breaking, dan menormalkan spasi."""
        t = re.sub(r'[\*\?\.\:\,\;\-\_\(\)\"\'\“\”\‘\’\xa0]', ' ', str(text))
        t = re.sub(r'\s+', ' ', t).strip().lower()
        return t

    def detect_questions(self) -> List[Dict[str, Any]]:
        """
        Menganalisis halaman Form secara otomatis untuk mendeteksi pertanyaan,
        tipe input (text, multiple_choice, dropdown, checkbox), dan pilihan opsinya.
        """
        if not self.page:
            return []

        detected_list: List[Dict[str, Any]] = []

        # Ambil seluruh card pertanyaan (biasanya role=listitem)
        items = self.page.locator('div[role="listitem"]').all()
        if not items:
            items = self.page.locator('.Qr7Oae, .geS5n').all()

        for idx, item in enumerate(items):
            try:
                # 1. Cari judul pertanyaan
                heading_el = item.locator('[role="heading"], .M7eMe, .exportItemTitle').first
                if not heading_el.is_visible(timeout=400):
                    continue

                full_text = heading_el.inner_text().strip()
                is_required = "*" in full_text
                title = full_text.rstrip("*").strip()
                if not title:
                    continue

                q_type = "unknown"
                choices: List[str] = []

                # 2. Cek Radio / Multiple Choice (Tombol Pilihan)
                radios = item.locator('div[role="radio"]').all()
                if radios:
                    q_type = "multiple_choice"
                    # Ambil teks pilihan dari label atau container opsi
                    option_labels = item.locator('.docssharedWizToggleLabeledContainer, label').all()
                    for opt in option_labels:
                        txt = opt.inner_text().strip()
                        lines = [l.strip() for l in txt.split("\n") if l.strip()]
                        c_text = lines[0] if lines else txt
                        if c_text and c_text not in choices:
                            choices.append(c_text)

                    # Fallback jika option_labels kosong: cek data-value / aria-label pada radio
                    if not choices:
                        for r in radios:
                            lbl = (r.get_attribute("data-value") or r.get_attribute("aria-label") or "").strip()
                            if lbl and lbl not in choices:
                                choices.append(lbl)

                # 3. Cek Checkbox (Kotak Centang)
                elif item.locator('div[role="checkbox"]').count() > 0:
                    q_type = "checkbox"
                    option_labels = item.locator('.docssharedWizToggleLabeledContainer, label').all()
                    for opt in option_labels:
                        txt = opt.inner_text().strip()
                        lines = [l.strip() for l in txt.split("\n") if l.strip()]
                        c_text = lines[0] if lines else txt
                        if c_text and c_text not in choices:
                            choices.append(c_text)

                # 4. Cek Dropdown (role=listbox)
                elif item.locator('div[role="listbox"]').count() > 0:
                    q_type = "dropdown"
                    options = item.locator('div[role="option"]').all()
                    for opt in options:
                        lbl = opt.get_attribute("data-value") or opt.inner_text()
                        lbl = lbl.strip()
                        if lbl and lbl not in ["Pilih", "Choose"] and lbl not in choices:
                            choices.append(lbl)

                # 5. Cek Paragraph Textarea
                elif item.locator('textarea').count() > 0:
                    q_type = "paragraph"

                # 6. Cek Short Answer Text Input
                elif item.locator('input[type="text"]').count() > 0:
                    q_type = "text"

                else:
                    q_type = "unknown"
                    app_logger.warning(f"Jenis pertanyaan belum didukung atau tidak dikenali: '{title}'")

                detected_list.append({
                    "title": title,
                    "type": q_type,
                    "choices": choices,
                    "is_required": is_required
                })

            except Exception as e:
                app_logger.debug(f"Gagal mendeteksi pertanyaan item #{idx}: {e}")

        return detected_list

    def _find_item_container(self, question_label: str) -> Optional[Locator]:
        """Menemukan container pertanyaan berdasarkan judul pertanyaan secara fleksibel."""
        assert self.page is not None
        clean_target = self._clean_text(question_label)

        # 1. Cari semua card pertanyaan
        items = self.page.locator('div[role="listitem"]').all()
        if not items:
            items = self.page.locator('.Qr7Oae, .geS5n').all()

        for item in items:
            try:
                heading = item.locator('[role="heading"], .M7eMe, .exportItemTitle').first
                if heading.is_visible(timeout=200):
                    h_text = self._clean_text(heading.inner_text())
                    if clean_target == h_text or clean_target in h_text or h_text in clean_target:
                        return item
            except Exception:
                continue

        # 2. Fallback: Cari langsung heading di seluruh halaman
        try:
            # Cari berdasarkan potongan teks pertanyaan
            words = [w for w in clean_target.split() if len(w) > 3][:4]
            search_str = " ".join(words) if words else clean_target
            heading_loc = self.page.locator(f'[role="heading"]:has-text("{search_str}"), .M7eMe:has-text("{search_str}")').first
            if heading_loc.is_visible(timeout=500):
                parent_card = heading_loc.locator('xpath=ancestor::div[@role="listitem" or contains(@class, "Qr7Oae") or contains(@class, "geS5n")][1]')
                if parent_card.count() > 0:
                    return parent_card
        except Exception:
            pass

        return None

    def fill_text(self, question_label: str, text: str) -> bool:
        """Mengisi jawaban bertipe teks / KETIKAN (Short Answer atau Paragraph)."""
        if not self.page:
            return False

        item = self._find_item_container(question_label)
        if not item:
            app_logger.error(f"Field pertanyaan '{question_label}' tidak ditemukan di halaman.")
            return False

        try:
            item.scroll_into_view_if_needed()
            time.sleep(0.1)

            # Coba input teks terlebih dahulu
            input_box = item.locator('input[type="text"]').first
            if input_box.is_visible(timeout=1000):
                input_box.click(force=True)
                input_box.fill(str(text))
                return True

            # Coba textarea (Paragraph)
            text_area = item.locator('textarea').first
            if text_area.is_visible(timeout=1000):
                text_area.click(force=True)
                text_area.fill(str(text))
                return True

            app_logger.error(f"Elemen input teks pada '{question_label}' tidak ditemukan.")
            return False
        except Exception as e:
            app_logger.error(f"Gagal mengisi teks pada '{question_label}': {str(e)}")
            return False

    def select_option(self, question_label: str, choice_text: str) -> bool:
        """
        Memilih opsi pilihan ganda / TOMBOL RADIO pada Google Form.
        Mencakup berbagai bentuk tombol di Google Forms (klik label, lingkaran radio, atau teks).
        """
        if not self.page:
            return False

        item = self._find_item_container(question_label)
        if not item:
            app_logger.error(f"Field pertanyaan '{question_label}' tidak ditemukan.")
            return False

        target_str = str(choice_text).strip()
        target_lower = target_str.lower()

        try:
            item.scroll_into_view_if_needed()
            time.sleep(0.1)

            # 1. Cari lewat container opsi (.docssharedWizToggleLabeledContainer / label)
            # Ini cara paling handal karena mencakup lingkaran tombol dan teks labelnya
            containers = item.locator('.docssharedWizToggleLabeledContainer, label, div[role="radio"]').all()
            for c in containers:
                try:
                    c_text = c.inner_text().strip().lower()
                    data_val = (c.get_attribute("data-value") or "").strip().lower()
                    aria_lbl = (c.get_attribute("aria-label") or "").strip().lower()

                    matched = False
                    if target_lower == c_text or target_lower == data_val or target_lower == aria_lbl:
                        matched = True
                    elif target_lower in c_text.split("\n") or (c_text and target_lower in c_text):
                        matched = True

                    if matched:
                        c.scroll_into_view_if_needed()
                        time.sleep(0.1)
                        try:
                            c.click(timeout=1500)
                        except Exception:
                            c.click(force=True, timeout=1500)
                        app_logger.info(f"Berhasil memilih tombol '{target_str}' pada pertanyaan '{question_label}'.")
                        return True
                except Exception:
                    continue

            # 2. Fallback: Cari elemen span/div teks langsung di dalam item
            text_locators = [
                item.locator(f'span:text-is("{target_str}")').first,
                item.locator(f'div:text-is("{target_str}")').first,
                item.locator(f'span:has-text("{target_str}")').first,
                item.locator(f'[role="radio"][data-value*="{target_str}"]').first,
                item.locator(f'[role="radio"][aria-label*="{target_str}"]').first,
            ]

            for loc in text_locators:
                try:
                    if loc.is_visible(timeout=300):
                        loc.scroll_into_view_if_needed()
                        time.sleep(0.1)
                        try:
                            loc.click(timeout=1500)
                        except Exception:
                            loc.click(force=True, timeout=1500)
                        app_logger.info(f"Berhasil memilih tombol '{target_str}' pada pertanyaan '{question_label}'.")
                        return True
                except Exception:
                    continue

            app_logger.error(f"Tombol pilihan '{choice_text}' pada pertanyaan '{question_label}' tidak ditemukan.")
            return False
        except Exception as e:
            app_logger.error(f"Gagal memilih opsi '{choice_text}' pada '{question_label}': {str(e)}")
            return False

    def select_dropdown(self, question_label: str, choice_text: str) -> bool:
        """Memilih opsi pada dropdown (Listbox)."""
        if not self.page:
            return False

        item = self._find_item_container(question_label)
        if not item:
            app_logger.error(f"Pertanyaan dropdown '{question_label}' tidak ditemukan.")
            return False

        try:
            item.scroll_into_view_if_needed()
            time.sleep(0.1)

            target_str = str(choice_text).strip()
            listbox = item.locator('div[role="listbox"]').first
            if not listbox.is_visible(timeout=1000):
                app_logger.error(f"Elemen dropdown pada '{question_label}' tidak ditemukan.")
                return False

            listbox.click()
            time.sleep(0.5)

            option = self.page.locator(f'div[role="option"]:has-text("{target_str}")').first
            if not option.is_visible(timeout=2000):
                option = self.page.locator(f'div[role="option"][data-value*="{target_str}"]').first

            if option and option.is_visible(timeout=2000):
                option.click()
                time.sleep(0.3)
                return True

            app_logger.error(f"Opsi '{choice_text}' pada dropdown '{question_label}' tidak ditemukan.")
            return False
        except Exception as e:
            app_logger.error(f"Gagal memilih dropdown '{choice_text}': {str(e)}")
            return False

    def fill_checkbox(self, question_label: str, choice_list: List[str]) -> bool:
        """Memilih satu atau beberapa kotak centang (Checkbox)."""
        if not self.page:
            return False

        item = self._find_item_container(question_label)
        if not item:
            app_logger.error(f"Pertanyaan checkbox '{question_label}' tidak ditemukan.")
            return False

        try:
            item.scroll_into_view_if_needed()
            time.sleep(0.1)

            for choice in choice_list:
                target_str = str(choice).strip()
                target_lower = target_str.lower()

                # Coba cari lewat container checkbox atau label
                clicked = False
                containers = item.locator('.docssharedWizToggleLabeledContainer, label, div[role="checkbox"]').all()
                for c in containers:
                    try:
                        txt = c.inner_text().strip().lower()
                        if target_lower in txt:
                            cb = c if c.get_attribute("role") == "checkbox" else c.locator('div[role="checkbox"]').first
                            if cb.count() > 0 and cb.get_attribute("aria-checked") != "true":
                                c.click(force=True)
                            clicked = True
                            break
                    except Exception:
                        continue

                if not clicked:
                    # Fallback locator
                    cb = item.locator(f'div[role="checkbox"]:has-text("{target_str}"), div[role="checkbox"][aria-label*="{target_str}"]').first
                    if cb.is_visible(timeout=1000):
                        if cb.get_attribute("aria-checked") != "true":
                            cb.click(force=True)
                    else:
                        app_logger.warning(f"Checkbox '{choice}' pada '{question_label}' tidak ditemukan.")
            return True
        except Exception as e:
            app_logger.error(f"Gagal mengisi checkbox pada '{question_label}': {str(e)}")
            return False

    def fill_smart(self, question_label: str, value: Any, preferred_type: Optional[str] = None) -> bool:
        """
        Secara cerdas mendeteksi apakah pertanyaan di Google Form berupa KETIKAN (text)
        atau TOMBOL (radio button, checkbox, dropdown), lalu mengisi/mengkliknya secara akurat.
        Mendukung data baik dari kolom Excel maupun Randomizer.
        """
        if not self.page:
            return False

        item = self._find_item_container(question_label)
        if not item:
            app_logger.error(f"Field pertanyaan '{question_label}' tidak ditemukan di form.")
            return False

        val_str = str(value).strip() if value is not None else ""
        if not val_str:
            return True

        # Inspeksi elemen form nyata di halaman web
        has_radio = item.locator('div[role="radio"], div[role="radiogroup"]').count() > 0
        has_checkbox = item.locator('div[role="checkbox"]').count() > 0
        has_dropdown = item.locator('div[role="listbox"]').count() > 0
        has_input = item.locator('input[type="text"]').count() > 0
        has_textarea = item.locator('textarea').count() > 0

        # Kasus 1: TOMBOL PILIHAN GANDA (Radio button seperti: 1-2 kali, 3-4 kali)
        if has_radio:
            app_logger.info(f"Pertanyaan '{question_label}' dideteksi sebagai TOMBOL PILIHAN.")
            ok = self.select_option(question_label, val_str)
            if ok:
                return True
            # Jika opsi tombol gagal dan ada opsi 'Lainnya' bertipe text
            if has_input:
                return self.fill_text(question_label, val_str)
            return False

        # Kasus 2: KOTAK CENTANG (Checkbox)
        if has_checkbox:
            app_logger.info(f"Pertanyaan '{question_label}' dideteksi sebagai CHECKBOX.")
            c_list = value if isinstance(value, list) else [c.strip() for c in val_str.split(",") if c.strip()]
            return self.fill_checkbox(question_label, c_list)

        # Kasus 3: DROPDOWN
        if has_dropdown:
            app_logger.info(f"Pertanyaan '{question_label}' dideteksi sebagai DROPDOWN.")
            return self.select_dropdown(question_label, val_str)

        # Kasus 4: KETIKAN TEKS (Short Answer / Paragraph)
        if has_input or has_textarea:
            app_logger.info(f"Pertanyaan '{question_label}' dideteksi sebagai KETIKAN TEKS.")
            return self.fill_text(question_label, val_str)

    def fill_current_page(
        self,
        mapped_answers: Dict[str, Any],
        answer_generator: Optional[Any] = None,
        question_delay: float = 0.5
    ) -> int:
        """
        Mengisi SEMUA pertanyaan yang muncul di halaman aktif saat ini secara tuntas!
        Menjamin seluruh tombol radio, checkbox, dan input teks terisi sebelum berpindah halaman.
        """
        if not self.page:
            return 0

        time.sleep(0.4)
        cards = self.page.locator('div[role="listitem"]').all()
        if not cards:
            cards = self.page.locator('.Qr7Oae, .geS5n').all()

        filled_count = 0

        for card in cards:
            if self._stop_requested:
                break

            h = card.locator('[role="heading"], .M7eMe').first
            title = h.inner_text().strip() if h.is_visible(timeout=300) else ""
            clean_title = self._clean_text(title)

            has_radio = card.locator('[role="radio"]').count() > 0
            has_input = card.locator('input[type="text"]').count() > 0
            has_textarea = card.locator('textarea').count() > 0
            has_checkbox = card.locator('[role="checkbox"]').count() > 0
            has_dropdown = card.locator('[role="listbox"]').count() > 0

            # Jika card bukan pertanyaan (misal header/banner halaman), lewati
            if not (has_radio or has_input or has_textarea or has_checkbox or has_dropdown):
                continue

            # Cari nilai yang cocok dari mapped_answers
            val_to_fill = None
            for k, v in mapped_answers.items():
                ck = self._clean_text(k)
                if ck == clean_title or ck in clean_title or clean_title in ck or (len(ck) > 8 and ck[:15] in clean_title):
                    val_to_fill = v
                    break

            # Handle NaN / None
            if val_to_fill is not None:
                import math
                if isinstance(val_to_fill, float) and math.isnan(val_to_fill):
                    val_to_fill = None
                elif str(val_to_fill).strip() == "" or str(val_to_fill).strip().lower() == "nan":
                    val_to_fill = None

            try:
                card.scroll_into_view_if_needed()
                time.sleep(0.08)

                # 1. KASUS TOMBOL RADIO (PILIHAN GANDA / SKALA LIKERT)
                if has_radio:
                    radios = card.locator('[role="radio"]').all()
                    target_val = str(val_to_fill).strip() if val_to_fill is not None else ""
                    if target_val.endswith(".0"):
                        target_val = target_val[:-2]

                    clicked = False

                    if target_val:
                        # Prioritas A: Cari radio berdasarkan data-value atau aria-label
                        for r in radios:
                            dv = (r.get_attribute("data-value") or "").strip()
                            al = (r.get_attribute("aria-label") or "").strip()
                            if target_val.lower() == dv.lower() or target_val.lower() == al.lower():
                                r.scroll_into_view_if_needed()
                                time.sleep(0.05)
                                try:
                                    r.click(timeout=1000)
                                except Exception:
                                    r.click(force=True)
                                clicked = True
                                app_logger.info(f"Mengisi tombol: '{title[:35]}...' -> '{dv or al}'")
                                break

                        # Prioritas B: Cari di container teks label
                        if not clicked:
                            containers = card.locator('.docssharedWizToggleLabeledContainer, label').all()
                            for c in containers:
                                c_text = c.inner_text().lower()
                                if target_val.lower() in c_text.split("\n") or target_val.lower() == c_text.strip() or target_val.lower() in c_text:
                                    c.scroll_into_view_if_needed()
                                    time.sleep(0.05)
                                    try:
                                        c.click(timeout=1000)
                                    except Exception:
                                        c.click(force=True)
                                    clicked = True
                                    app_logger.info(f"Mengisi tombol label: '{title[:35]}...' -> '{target_val}'")
                                    break

                    # JIKA BELUM TERPILIH (karena nilai kosong atau tidak cocok di Excel):
                    # JANGAN BIARKAN KOSONG! Pilih salah satu tombol agar form bisa lanjut
                    if not clicked and radios:
                        import random
                        r_to_click = random.choice(radios) if answer_generator else radios[0]
                        r_to_click.scroll_into_view_if_needed()
                        time.sleep(0.05)
                        try:
                            r_to_click.click(timeout=1000)
                        except Exception:
                            r_to_click.click(force=True)
                        clicked_val = r_to_click.get_attribute("data-value") or r_to_click.get_attribute("aria-label") or "Opsi #1"
                        app_logger.info(f"Mengisi tombol pilihan: '{title[:35]}...' -> '{clicked_val}'")

                    filled_count += 1

                # 2. KASUS INPUT TEKS SINGKAT
                elif has_input:
                    inp = card.locator('input[type="text"]').first
                    txt_val = str(val_to_fill) if val_to_fill is not None and str(val_to_fill).strip() != "" else "Test"
                    inp.fill(txt_val)
                    app_logger.info(f"Mengisi teks: '{title[:35]}...' -> '{txt_val}'")
                    filled_count += 1

                # 3. KASUS TEXTAREA (PARAGRAF / SARAN)
                elif has_textarea:
                    ta = card.locator('textarea').first
                    txt_val = str(val_to_fill) if val_to_fill is not None and str(val_to_fill).strip() != "" else "-"
                    ta.fill(txt_val)
                    app_logger.info(f"Mengisi paragraf: '{title[:35]}...' -> '{txt_val[:30]}'")
                    filled_count += 1

                # 4. KASUS CHECKBOX
                elif has_checkbox:
                    cb = card.locator('[role="checkbox"]').first
                    if cb.get_attribute("aria-checked") != "true":
                        cb.click(force=True)
                    filled_count += 1

                # 5. KASUS DROPDOWN
                elif has_dropdown:
                    self.select_dropdown(title, str(val_to_fill) if val_to_fill else "")
                    filled_count += 1

                if question_delay > 0:
                    time.sleep(question_delay)

            except Exception as e:
                app_logger.warning(f"Gagal memproses card '{title[:30]}': {e}")

        # SAFETY CHECK: Pastikan tidak ada satupun grup radio yang masih kosong di halaman ini
        try:
            for rg in self.page.locator('div[role="radiogroup"]').all():
                if not rg.is_visible(timeout=200):
                    continue
                checked = rg.locator('[role="radio"][aria-checked="true"]').count()
                if checked == 0:
                    first_r = rg.locator('[role="radio"]').first
                    if first_r.is_visible(timeout=200):
                        first_r.scroll_into_view_if_needed()
                        first_r.click(force=True)
        except Exception:
            pass

        return filled_count

    def has_next_button(self) -> bool:
        """Mengecek apakah tombol 'Berikutnya' / 'Next' ada di halaman saat ini."""
        if not self.page:
            return False

        next_selectors = [
            'div[role="button"]:has-text("Berikutnya")',
            'div[role="button"]:has-text("Next")',
            'button:has-text("Berikutnya")',
            'button:has-text("Next")',
            'span:text-is("Berikutnya")',
            'span:text-is("Next")',
        ]
        for sel in next_selectors:
            try:
                btn = self.page.locator(sel).first
                if btn.is_visible(timeout=400):
                    return True
            except Exception:
                continue
        return False

    def click_next(self) -> Tuple[bool, str]:
        """Mengklik tombol 'Berikutnya' / 'Next' untuk beralih ke halaman form selanjutnya."""
        if not self.page:
            return False, "Browser belum diinisialisasi."

        next_selectors = [
            'div[role="button"]:has-text("Berikutnya")',
            'div[role="button"]:has-text("Next")',
            'button:has-text("Berikutnya")',
            'button:has-text("Next")',
            'span:text-is("Berikutnya")',
            'span:text-is("Next")',
        ]

        next_btn = None
        for sel in next_selectors:
            try:
                btn = self.page.locator(sel).first
                if btn.is_visible(timeout=500):
                    next_btn = btn
                    break
            except Exception:
                continue

        if not next_btn:
            return False, "Tombol 'Berikutnya' tidak ditemukan pada halaman."

        try:
            next_btn.scroll_into_view_if_needed()
            time.sleep(0.2)
            try:
                next_btn.click(timeout=2000)
            except Exception:
                next_btn.click(force=True, timeout=2000)

            time.sleep(1.2)  # Tunggu transisi antar halaman Google Form

            # Periksa jika ada pesan error required pada halaman sebelumnya yang belum terisi
            error_alert = self.page.locator('div[role="alert"]:has-text("wajib"), div[role="alert"]:has-text("required")').first
            if error_alert.is_visible(timeout=600):
                return False, f"Ada pertanyaan wajib yang belum terisi: {error_alert.inner_text().strip()}"

            return True, "Berhasil berpindah ke halaman berikutnya."
        except Exception as e:
            return False, f"Gagal mengklik tombol Berikutnya: {str(e)}"

    def has_submit_button(self) -> bool:
        """Mengecek apakah tombol 'Kirim' / 'Submit' ada di halaman saat ini."""
        if not self.page:
            return False

        submit_selectors = [
            'div[role="button"]:has-text("Kirim")',
            'div[role="button"]:has-text("Submit")',
            'button:has-text("Kirim")',
            'button:has-text("Submit")',
            'span:text-is("Kirim")',
            'span:text-is("Submit")',
        ]
        for sel in submit_selectors:
            try:
                btn = self.page.locator(sel).first
                if btn.is_visible(timeout=400):
                    return True
            except Exception:
                continue
        return False

    def detect_all_pages_questions(self, original_url: str, max_pages: int = 10) -> List[Dict[str, Any]]:
        """
        Mendeteksi seluruh pertanyaan dari semua halaman (multi-page Google Form).
        Berpindah dari Page 1 -> Page 2 -> dst., lalu memuat ulang form bersih.
        """
        all_questions: List[Dict[str, Any]] = []
        seen_titles = set()
        page_num = 1

        while page_num <= max_pages:
            q_list = self.detect_questions()
            for q in q_list:
                t = q["title"]
                if t not in seen_titles:
                    all_questions.append(q)
                    seen_titles.add(t)

            if self.has_next_button():
                app_logger.info(f"Mendeteksi pertanyaan halaman {page_num + 1}...")
                # Isi nilai dummy sementara pada field required agar Google Form mengizinkan klik Berikutnya
                for q in q_list:
                    t_type = q["type"]
                    if t_type in ["text", "paragraph"]:
                        self.fill_text(q["title"], "Test")
                    elif t_type in ["multiple_choice", "dropdown"] and q["choices"]:
                        self.select_option(q["title"], q["choices"][0])
                    elif t_type == "checkbox" and q["choices"]:
                        self.fill_checkbox(q["title"], [q["choices"][0]])

                ok, _ = self.click_next()
                if not ok:
                    break
                page_num += 1
                time.sleep(1.0)
            else:
                break

        # Kembalikan ke halaman awal URL asli yang bersih
        try:
            self.page.goto(original_url, wait_until="domcontentloaded")
            time.sleep(1.0)
        except Exception:
            pass

        return all_questions

    def submit(self) -> Tuple[bool, str]:
        """Mengirim form dengan mengklik tombol Kirim / Submit."""
        if not self.page:
            return False, "Browser belum diinisialisasi."

        try:
            # Selector semantik untuk tombol Submit / Kirim
            submit_selectors = [
                'div[role="button"]:has-text("Kirim")',
                'div[role="button"]:has-text("Submit")',
                'button:has-text("Kirim")',
                'button:has-text("Submit")',
                'span:text-is("Kirim")',
                'span:text-is("Submit")'
            ]

            submit_btn = None
            for sel in submit_selectors:
                btn = self.page.locator(sel).first
                if btn.is_visible(timeout=800):
                    submit_btn = btn
                    break

            if not submit_btn:
                return False, "Tombol Submit / Kirim tidak ditemukan pada form."

            submit_btn.scroll_into_view_if_needed()
            time.sleep(0.2)
            try:
                submit_btn.click(timeout=2000)
            except Exception:
                submit_btn.click(force=True, timeout=2000)
            time.sleep(1.5)

            # Verifikasi apakah response berhasil tersubmit
            if self.is_submitted():
                return True, "Form berhasil disubmit."
            else:
                # Cek jika ada required error
                error_alert = self.page.locator('div[role="alert"]:has-text("wajib"), div[role="alert"]:has-text("required")').first
                if error_alert.is_visible(timeout=1000):
                    return False, f"Gagal submit: Ada field wajib yang belum terisi valid ({error_alert.inner_text()})."
                return True, "Submit diklik (sedang menunggu konfirmasi)."

        except Exception as e:
            return False, f"Terjadi kesalahan saat submit form: {str(e)}"

    def is_submitted(self) -> bool:
        """Mengecek apakah halaman menunjukkan konfirmasi berhasil submit."""
        if not self.page:
            return False

        try:
            # Teks konfirmasi khas Google Form
            confirm_indicators = [
                "Tanggapan Anda telah direkam",
                "Your response has been recorded",
                "Kirim tanggapan lain",
                "Submit another response"
            ]
            for text in confirm_indicators:
                if self.page.locator(f':text("{text}")').first.is_visible(timeout=1000):
                    return True
            return False
        except Exception:
            return False

    def return_to_form(self, original_url: str) -> None:
        """
        Kembali ke halaman form pengisian kosong untuk responden berikutnya.
        Prioritas: klik 'Kirim tanggapan lain' / 'Submit another response',
        atau navigasi ulang ke URL.
        """
        if not self.page:
            return

        try:
            another_link = self.page.locator(
                'a:has-text("Kirim tanggapan lain"), a:has-text("Submit another response")'
            ).first
            if another_link.is_visible(timeout=1500):
                another_link.click()
                time.sleep(1.0)
                return
        except Exception:
            pass

        # Fallback: navigasi ulang ke URL form
        try:
            self.page.goto(original_url, wait_until="domcontentloaded")
            time.sleep(1.0)
        except Exception as e:
            app_logger.debug(f"Navigasi ulang ke form: {e}")
