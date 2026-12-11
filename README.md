# Generator Dokumen Pengadaan — SP • SHP • BAST • Invoice • Kuitansi

Aplikasi Streamlit untuk menerbitkan 5 dokumen per pesanan paket bantuan perlengkapan menulis MI.
Kop surat tiap perusahaan memakai file `.docx` aslinya (`docxtpl`); nomor urut & riwayat disimpan di Google Sheets.

## Menjalankan
```bash
pip install -r requirements.txt
# Linux/Mac: apt install libreoffice-writer fonts-liberation   (Windows: LibreOffice, atau Word + docx2pdf)
streamlit run app.py
```
Tanpa `.streamlit/secrets.toml`, aplikasi jalan dalam **mode uji coba** (data ke `data/orders_local.csv`).
Google Sheets: lihat `.streamlit/secrets.toml.example` (service account + share spreadsheet ke emailnya).

## Dokumen & penomoran
| Dokumen | Kode | Contoh nomor |
|---|---|---|
| Surat Pesanan | SP | `001/SP/SP001/SKS/XII/2026` |
| Surat Hasil Pemeriksaan | SHP | `001/SHP/SP001/SKS/XII/2026` |
| BAST | BAST | `001/BAST/SP001/SKS/XII/2026` |
| Proforma Invoice | INV | `001/INV/SP001/SKS/XII/2026` |
| Kuitansi | KUI | `001/KUI/SP001/SKS/XII/2026` |

ID pesanan `SP001, SP002…` (global). Bulan Romawi & tahun diambil dari tanggal SP. Kode `SKS` dapat diubah per perusahaan.

## Pajak pada Invoice (bisa diubah per pesanan)
Harga satuan dianggap **sudah termasuk PPN 12%** (PMK 131/2024): harga sebelum PPN = harga ÷ 1,11,
DPP Nilai Lain = 11/12 × DPP, PPh Pasal 22 = tarif % × DPP (default 1,5%). Ongkos kirim (default 0) dihitung
sama dan hanya masuk ke Invoice & Kuitansi. Matikan centang PPN bila barang tidak kena PPN.

## Template
* Sumber: `templates/kop/*.docx` (kop asli). Dokumen dibangun otomatis di atas kop, area kop dideteksi sendiri,
  ukuran font menyesuaikan agar SP/SHP/INV/KUI = 1 halaman dan BAST = 2 halaman.
* Edit manual: buka `templates/<jenis>_<perusahaan>.docx` di Word (pertahankan tag `{{ … }}`).
* Saat `BUILD_VERSION` di `create_dummy_templates.py` naik, template hasil otomatis dibuat ulang; file lama
  dicadangkan ke `templates/backup_<waktu>/`. Dokumen yang **diunggah manual** lewat aplikasi tidak pernah ditimpa.
* Perusahaan baru: menu *Perusahaan & Template* → pilih “+ Tambah / custom perusahaan baru” (unggah kop saja, atau
  unggah template sendiri per dokumen — yang tidak diunggah dibuat otomatis).

## Struktur
`app.py` UI • `config_companies.py` data perusahaan • `create_dummy_templates.py` pembuat template •
`doc_engine.py` docxtpl + PDF • `order_logic.py` nomor, pajak, context • `sheets_db.py` Sheets/CSV •
`batch_excel.py` template Excel • `utils.py` terbilang, tanggal.
