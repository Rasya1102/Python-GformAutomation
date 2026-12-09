# EXCEL → GOOGLE FORM AUTO TESTER 📋🚀

Aplikasi desktop berbasis Python untuk **testing dummy data** pada Google Form milik sendiri menggunakan data dari spreadsheet Excel (`.xlsx`) dan pembangkit jawaban acak (*random choice* / *weighted probability*).

---

## ⚠️ PERNYATAAN PENTING & ETIKA PENGGUNAAN
1. **Tujuan Eksklusif:** Aplikasi ini dibuat **hanya untuk keperluan pengujian teknis (testing/QA) dan simulasi dummy data** pada Google Forms yang Anda miliki secara sah atau Anda memiliki izin eksplisit untuk mengujinya.
2. **Tanpa Bypass Keamanan:** Aplikasi ini **tidak** melewati sistem keamanan Google, CAPTCHA, Multifactor Authentication (MFA), atau login akun.
3. **Login Manual:** Jika form mengharuskan akun Google login, pengguna wajib melakukan autentikasi secara mandiri pada jendela browser yang terbuka.
4. **Tanpa Hardcode & Pencurian Data:** Aplikasi ini **tidak menyimpan** sandi, cookie, sesi, atau token Google.
5. **Dilarang untuk Manipulasi:** Jangan gunakan aplikasi ini untuk memalsukan hasil survei nyata, spamming, atau manipulasi data publik.

---

## 📁 Struktur Direktori Project

```text
Python-GformAutomation/
│
├── main.py                  # Entry point utama aplikasi
├── gui.py                   # Antarmuka desktop modern (CustomTkinter)
├── excel_processor.py       # Pembaca file Excel (.xlsx) dengan proteksi leading zero
├── form_automation.py       # Engine otomasi Playwright (GoogleFormAdapter)
├── form_mapper.py           # Logika pemetaan field Excel/Randomizer ke Google Form
├── random_answers.py        # Mesin pengacak jawaban (uniform, weighted probability, seed)
├── logger.py                # Pencatat aktivitas ke file logs/ dan live console GUI
├── config.json              # File konfigurasi default (delays, headless, browser)
├── form_mapping.json        # File konfigurasi pemetaan pertanyaan aktif
├── sample_form_mapping.json # Contoh konfigurasi pemetaan
├── sample_data.xlsx         # Contoh file data Excel responden dummy
├── requirements.txt         # Daftar dependency library Python
├── test_core.py             # Script verifikasi modul inti
├── logs/                    # Folder log proses harian (run_YYYYMMDD_HHMMSS.log)
├── output/                  # Folder hasil laporan export Excel (hasil_testing.xlsx)
└── README.md                # Dokumentasi lengkap panduan aplikasi
```

---

## 🛠️ Persyaratan Sistem & Instalasi (Menggunakan Virtual Environment `venv`)

### 1. Prasyarat
- **Sistem Operasi:** Windows 10/11, macOS, atau Linux
- **Python:** Versi **3.11 atau lebih baru** (disarankan Python 3.11 s/d 3.13)

### 2. Membuat & Mengaktifkan Virtual Environment (`.venv`)
Buka Terminal atau Command Prompt di folder project:

**Untuk Windows (Command Prompt / CMD):**
```cmd
python -m venv .venv
.\.venv\Scripts\activate.bat
```

**Untuk Windows (PowerShell):**
```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
```

*Tip:* Jika PowerShell memblokir script execution, jalankan perintah ini sekali:
`Set-ExecutionPolicy -ExecutionPolicy RemoteSigned -Scope CurrentUser`

### 3. Instalasi Dependensi di dalam `.venv`
Pastikan virtual environment telah aktif (ditandai dengan awalan `(.venv)` di terminal), lalu jalankan:

```bash
pip install -r requirements.txt
```

### 4. Instalasi Browser Playwright
Setelah pustaka terinstal di dalam `.venv`, pasang browser Chromium Playwright:

```bash
playwright install chromium
```

---

## 🚀 Cara Menjalankan Aplikasi

Tersedia beberapa cara mudah untuk menjalankan aplikasi:

### Cara 1: Menggunakan Launcher `run.bat` (Paling Praktis di Windows)
Cukup **klik ganda (double-click)** pada file **`run.bat`**. Skrip ini akan otomatis mengaktifkan `.venv` dan membuka GUI aplikasi.

### Cara 2: Melalui Terminal (CMD / PowerShell)
Pastikan Anda berada di direktori project:

```cmd
# Aktifkan venv jika belum aktif
.\.venv\Scripts\activate

# Jalankan aplikasi
python main.py
```
Atau jalankan langsung tanpa aktivasi manual:
```cmd
.\.venv\Scripts\python.exe main.py
```

---

## 📖 Panduan 7 Langkah Penggunaan (Wizard Flow)

Aplikasi dirancang dengan alur kerja bertahap untuk memastikan pengujian aman dan akurat:

### STEP 1: Pilih File Excel
1. Klik tombol **[PILIH FILE]** dan arahkan ke file spreadsheet Anda (misal `sample_data.xlsx`).
2. Klik tombol **[PREVIEW]** untuk melihat 10 baris pertama dan memastikan data terbaca dengan benar.
3. *Catatan Penting:* Format kolom seperti NIM (`001234`) tetap dibaca sebagai string utuh tanpa kehilangan angka nol di depan (*leading zero*).

### STEP 2 & 3: Masukkan Form URL & Load Form
1. Salin link Google Form pengujian Anda (contoh: `https://docs.google.com/forms/d/e/.../viewform`).
2. Tempel pada kolom URL.
3. Klik tombol **[LOAD FORM]**. Jendela browser akan terbuka sebentar untuk membaca dan mendeteksi seluruh pertanyaan beserta tipe dan opsi pilihan secara otomatis.

### STEP 4: Pemetaan Pertanyaan (Form Mapping)
Pada tabel pemetaan, sesuaikan sumber data untuk tiap pertanyaan:
- **`excel_column`**: Mengambil nilai dari kolom Excel (misal: *Nama Lengkap* → *Nama*, *NIM* → *NIM*).
- **`random_choice`**: Memilih secara acak merata (*uniform*) dari pilihan yang tersedia (misal: *Setuju, Tidak Setuju*).
- **`weighted_choice`**: Memilih berdasarkan persentase probabilitas khusus (misal: `{"Setuju": 70, "Tidak Setuju": 30}`).
  - *Syarat:* Total probabilitas harus tepat **100%** dan nilai tidak boleh negatif.
- **`fixed`**: Mengisi jawaban teks statis/tetap.
- Anda dapat menyimpan konfigurasi pemetaan dengan tombol **[SIMPAN MAPPING]** atau memuat file JSON yang sudah ada dengan tombol **[MUAT JSON]**.

### STEP 5: Uji Satu Baris Data (TEST 1 DATA)
1. Sebelum memproses puluhan/ratusan data, klik **[TEST 1 DATA]**.
2. Aplikasi hanya akan mengambil data baris pertama dari Excel untuk mengisi form dan memastikan selector cocok.
3. Jendela browser akan terbuka sehingga Anda dapat mengamati proses pengisian.

### STEP 6: Uji Simulasi Tanpa Submit (DRY RUN)
1. Beri centang pada opsi **[✓] DRY RUN**.
2. Saat mode ini aktif, aplikasi akan membuka browser, mengisi seluruh jawaban, tetapi **TIDAK AKAN menekan tombol submit**.
3. Sangat berguna untuk memverifikasi kebenaran pengisian tanpa menambah baris respons di Google Sheets hasil survei Anda.

### STEP 7: Mulai Bulk Testing (MULAI TEST)
1. Hapus centang DRY RUN jika Anda siap mengirim data respons.
2. Klik **[MULAI TEST]**.
3. Aplikasi akan memproses setiap baris secara berurutan disertai jeda waktu (*delay*) yang telah ditentukan.

---

## 🎲 Pembangkit Jawaban Acak (Randomizer Engine)

### 1. Random Seed (Reproducible Testing)
Jika Anda ingin hasil randomisasi dapat diulang persis sama di pengujian berikutnya, isi kolom **Random Seed** dengan bilangan bulat (misal `12345`). Jika dikosongkan, sistem akan mengacak ulang setiap putaran.

### 2. Preview Random Answers
Klik tombol **[PREVIEW RANDOM]** untuk melihat simulasi jawaban acak yang akan dihasilkan untuk 3 responden pertama tanpa perlu membuka browser.

---

## 📊 Hasil Output Laporan

Setiap kali pengujian selesai, laporan otomatis disimpan di folder `output/`:
- **`output/hasil_testing.xlsx`** (file terbaru)
- **`output/hasil_testing_YYYYMMDD_HHMMSS.xlsx`** (arsip riwayat)

Struktur kolom laporan:
| No | Nama | NIM | Status | Timestamp | Error | Jawaban_1 | Jawaban_2 |
|:---|:-----|:----|:-------|:----------|:------|:----------|:----------|
| 1 | Andi Pratama | 001234 | SUCCESS | 2026-09-28 15:30:00 | | Setuju | Puas |
| 2 | Budi Santoso | 001235 | SUCCESS | 2026-09-28 15:30:04 | | Tidak Setuju | Sangat Puas |
| 3 | Siti Rahma | 001236 | FAILED | 2026-09-28 15:30:08 | Field tidak ditemukan | Setuju | Puas |

---

## 🛡️ Penanganan Kasus Khusus (Security & Edge Cases)

1. **Google Meminta Login Manual:**
   - Aplikasi tidak menyimpan password atau kredensial Anda.
   - Browser akan tetap terbuka dan status berubah menjadi `LOGIN REQUIRED`.
   - Lakukan login akun Google Anda secara manual di browser tersebut.
   - Setelah selesai masuk ke form, klik tombol **[LANJUTKAN (LOGIN)]** di aplikasi untuk meneruskan proses otomatisasi.
2. **Muncul Verifikasi CAPTCHA:**
   - Aplikasi akan otomatis berhenti dan memunculkan peringatan.
   - Pengguna dapat menyelesaikan CAPTCHA secara manual atau menekan tombol **[STOP]**.
3. **Pertanyaan Form Tidak Dikenali:**
   - Jika Google Form memuat tipe pertanyaan di luar *Short Answer*, *Paragraph*, *Multiple Choice*, *Dropdown*, dan *Checkbox* (misalnya upload file), aplikasi tidak akan crash; pesan akan dicatat di log: `Jenis pertanyaan belum didukung: XXXXX`.
4. **Pembatalan Aman (Graceful Stop):**
   - Menekan tombol **[STOP]** akan menunggu aksi baris yang sedang aktif selesai, menutup browser dengan aman, dan menyimpan progress baris yang sudah berhasil diproses ke file Excel.

---

## ❓ Troubleshooting

| Masalah | Penyebab | Solusi |
|:---|:---|:---|
| `playwright._impl._errors.Error: Executable doesn't exist` | Browser Chromium belum terunduh | Jalankan `playwright install chromium` di terminal. |
| Kolom NIM kehilangan angka 0 di depan | Terkonversi menjadi tipe angka numerik | Format kolom Excel sebagai Text (`@`), aplikasi sudah membaca seluruh sel dengan mode `dtype=str`. |
| Error `Total persentase probabilitas harus 100%` | Jumlah bobot pada `weighted_choice` tidak pas | Pastikan jumlah nilai persentase tepat 100 (contoh: 70 + 30 = 100). |
| Browser tidak muncul | Opsi `Headless Browser` tercentang | Hapus centang pada checkbox `Headless Browser` agar jendela terlihat. |
| Submit gagal karena field wajib | Ada field form yang belum terisi | Periksa apakah ada pertanyaan baru di form yang belum dimasukkan ke dalam mapping. |
