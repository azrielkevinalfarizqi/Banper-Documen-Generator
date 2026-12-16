"""Menjaga aplikasi Streamlit Community Cloud tidak tidur (dijalankan terjadwal oleh GitHub Actions).

Membuka aplikasi dengan browser sungguhan (Chromium headless). Permintaan HTTP biasa tidak cukup,
karena aplikasi baru dihitung "ada pengunjung" setelah halaman dimuat dan terhubung lewat websocket.
Bila aplikasi sedang tidur, tombol "Yes, get this app back up!" diklik otomatis.
Keluar dengan kode 1 jika aplikasi tidak berhasil aktif, supaya GitHub mengirim email notifikasi gagal.
"""
import os
import re
import sys

from playwright.sync_api import TimeoutError as PWTimeout
from playwright.sync_api import sync_playwright

URL = os.environ.get("STREAMLIT_APP_URL", "").strip()
TOMBOL = re.compile(r"get this app back up", re.I)
# aplikasi sudah termuat bila elemen utama Streamlit ada (langsung di halaman, atau di dalam iframe Community Cloud)
APP_AKTIF_JS = """() => !!document.querySelector('[data-testid="stApp"]')
                      || !!document.querySelector('iframe[title="streamlitApp"]')"""


def main() -> int:
    if not URL.startswith("http"):
        print("STREAMLIT_APP_URL belum diisi (Settings > Secrets and variables > Actions > Variables).")
        return 2
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        page = browser.new_page()
        try:
            page.goto(URL, wait_until="domcontentloaded", timeout=120_000)
            page.wait_for_timeout(8_000)  # beri waktu halaman 'tidur' muncul bila ada
            tombol = page.get_by_role("button", name=TOMBOL)
            if tombol.count() > 0:
                print("Aplikasi sedang tidur -> klik tombol bangun.")
                tombol.first.click()
            else:
                print("Tombol bangun tidak muncul (aplikasi sudah aktif atau sedang dimuat).")
            page.wait_for_function(APP_AKTIF_JS, timeout=240_000)  # cold start bisa beberapa menit
            page.wait_for_timeout(15_000)  # tahan sesi sebentar agar tercatat sebagai kunjungan
            print("OK: aplikasi aktif.")
            return 0
        except PWTimeout:
            print("GAGAL: aplikasi tidak aktif dalam batas waktu. Cek manual di", URL)
            return 1
        finally:
            browser.close()


if __name__ == "__main__":
    sys.exit(main())