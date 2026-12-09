import pandas as pd
from form_automation import GoogleFormAdapter

excel_path = r"C:\Users\rasya arraz\Downloads\simulasi_kuesioner_myunpam.xlsx"
df = pd.read_excel(excel_path)
row0 = {str(k).strip(): v for k, v in df.iloc[0].to_dict().items()}

adapter = GoogleFormAdapter(headless=True)
adapter.start_browser()
try:
    ok, msg = adapter.open_form("https://docs.google.com/forms/d/e/1FAIpQLScoUeV0Lb_Ktrk0wYuEOEJCrEIO0_RdKFCb3TF1yvSviDmvTQ/viewform")
    print("Open form:", ok, msg)

    page = 1
    while page <= 10:
        print(f"\n==================== HALAMAN {page} ====================")
        cards = adapter.page.locator('div[role="listitem"]').all()
        print(f"Cards count: {len(cards)}")
        for idx, c in enumerate(cards):
            h = c.locator('[role="heading"], .M7eMe').first
            title = h.inner_text().strip() if h.is_visible(timeout=300) else ""
            radios = c.locator('[role="radio"]').count()
            inputs = c.locator('input[type="text"]').count()
            textareas = c.locator('textarea').count()
            print(f"  Card {idx}: '{title[:45]}' | radios={radios}, inputs={inputs}, textareas={textareas}")

        filled = adapter.fill_current_page(row0)
        print(f"--> Selesai isi Halaman {page}: {filled} item terisi.")

        if adapter.has_next_button():
            next_ok, next_msg = adapter.click_next()
            print(f"--> Klik Berikutnya: {next_ok}, {next_msg}")
            page += 1
        elif adapter.has_submit_button():
            print(f"--> BERHASIL SAMPAI HALAMAN TERAKHIR (SUBMIT BUTTON DITEMUKAN)!")
            break
        else:
            print("--> Tidak ada tombol Berikutnya ataupun Submit.")
            break
finally:
    adapter.close_browser()
