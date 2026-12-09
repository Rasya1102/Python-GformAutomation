"""
Inspeksi langsung struktur Google Form live milik user untuk melihat
seluruh halaman, judul pertanyaan, dan tombol-tombolnya.
"""

from form_automation import GoogleFormAdapter

url = "https://docs.google.com/forms/d/e/1FAIpQLScoUeV0Lb_Ktrk0wYuEOEJCrEIO0_RdKFCb3TF1yvSviDmvTQ/viewform"

adapter = GoogleFormAdapter(headless=True)
try:
    adapter.start_browser()
    ok, msg = adapter.open_form(url)
    print("Open form:", ok, msg)

    # Cek Halaman 1
    p1 = adapter.detect_questions()
    print(f"\n--- HALAMAN 1 ({len(p1)} pertanyaan) ---")
    for q in p1:
        print(f"  • {q['title']} ({q['type']})")

    # Cek apakah ada Berikutnya
    if adapter.has_next_button():
        print("Tombol Berikutnya ditemukan di Halaman 1!")
        # Isi required di Halaman 1 untuk lanjut ke Halaman 2
        for q in p1:
            if q['type'] in ['text', 'paragraph']:
                adapter.fill_text(q['title'], "Dummy Test")
            elif q['type'] in ['multiple_choice', 'dropdown'] and q['choices']:
                adapter.select_option(q['title'], q['choices'][0])
            elif q['type'] == 'checkbox' and q['choices']:
                adapter.fill_checkbox(q['title'], [q['choices'][0]])

        next_ok, next_msg = adapter.click_next()
        print("Klik berikutnya:", next_ok, next_msg)

        # Cek Halaman 2
        p2 = adapter.detect_questions()
        print(f"\n--- HALAMAN 2 ({len(p2)} pertanyaan) ---")
        for q in p2:
            print(f"  • {q['title']} ({q['type']}) Choices: {q['choices'][:3]}")

        # Cek apakah di Halaman 2 ada tipe pertanyaannya Likert / Grid / Matrix atau apa
        # Print raw HTML snippet of item
        items = adapter.page.locator('div[role="listitem"]').all()
        print(f"Jumlah listitem di Halaman 2: {len(items)}")
        for idx, it in enumerate(items):
            h = it.locator('[role="heading"], .M7eMe').first
            h_text = h.inner_text() if h.is_visible(timeout=300) else "NO_HEADING"
            print(f"Item #{idx}: Heading = '{h_text}'")
            # Cek apakah ini Likert Scale / Linear scale / Grid
            print("  Radios:", it.locator('[role="radio"]').count())
            print("  Checkboxes:", it.locator('[role="checkbox"]').count())
            print("  Text inputs:", it.locator('input[type="text"]').count())
            print("  Class:", it.get_attribute("class"))

finally:
    adapter.close_browser()
