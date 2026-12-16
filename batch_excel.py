"""Template & parser Excel untuk input massal (batch)."""
from __future__ import annotations

import io
import re

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

import config_companies as cc
from utils import parse_tanggal, teks_hari

# (nama kolom, wajib?, keterangan, contoh)
KOLOM = [
    ("perusahaan", True, "Wajib. Pilih dari dropdown.", "GKS"),
    ("nama_mi", True, "Nama Madrasah Ibtidaiyah pemesan.", "MI Negeri 1 Sidoarjo"),
    ("tanggal_sp", True, "Tanggal SP, format tanggal/bulan/tahun, mis. 11/12/2026 atau 11 Desember 2026.", "11/12/2026"),
    ("tanggal_nego", False, "Opsional, format tanggal/bulan/tahun. Kosong = '-'.", "05/12/2026"),
    ("waktu_pengerjaan", True, "Wajib. Isi jumlah hari saja (angka), mis. 7. Sistem otomatis menulis '7 (tujuh) hari'. "
                               "Semua hari dihitung, termasuk Sabtu, Minggu, dan tanggal merah.", 7),
    ("waktu_penyelesaian", True, "Teks bebas. Tanggal SP + jumlah hari pengerjaan "
                                "(11/12/2026 + 7 hari = 18 Desember 2026).", "18 Desember 2026"),
    ("qty_paket", True, "Jumlah paket (angka).", 2),
    ("nama_kepala_mi", False, "Opsional. Nama penandatangan pihak pembeli.", "Drs. H. Ahmad Fauzi, M.Pd."),
    ("nip_kepala_mi", False, "Opsional.", "196609161988031003"),
    ("alamat_mi", False, "Opsional. Dipakai di BAST, BAP, dan Invoice.", "Jl. Raya Waru No. 10, Sidoarjo"),
    ("telp_mi", False, "Opsional. Dipakai di BAST, BAP, dan Invoice.", "081234567890"),
    ("kota_mi", False, "Opsional. Muncul di baris 'Kota, tanggal' pada BAST dan BAP.", "Kab. Sidoarjo"),
    ("tanggal_terima", False, "Opsional, format tanggal/bulan/tahun. Tanggal barang diterima, juga dipakai sebagai tanggal BAP. "
                              "Kosong = sama dengan tanggal SP.", "11/12/2026"),
    ("npsn_mi", False, "Opsional. Dipakai di Invoice.", "20215764"),
    ("npwp_mi", False, "Opsional. NPWP madrasah, mis. 00.000.000.0-000.000.", "00.000.000.0-000.000"),
    ("tanggal_shp", False, "Opsional, format tanggal/bulan/tahun. Kosong = tanggal barang diterima / tanggal SP.", "11/12/2026"),
    ("tanggal_invoice", False, "Opsional, format tanggal/bulan/tahun. Kosong = tanggal barang diterima / tanggal SP.", "11/12/2026"),
    ("tanggal_bayar", False, "Opsional, format tanggal/bulan/tahun. Kosong = Kuitansi berstatus 'Menunggu Pembayaran'.", "20/12/2026"),
    ("metode_pengiriman", False, "Opsional: Kurir Toko / Ekspedisi. Kosong = Kurir Toko. Muncul di Invoice dan BAP.", "Kurir Toko"),
    ("catatan_pesanan", False, "Opsional. Muncul di Invoice.", "Dikirim sebelum jam 12.00 ke ruang guru"),
    ("ongkir", False, "Opsional. Ongkos kirim (Rp), kosong = 0.", 50000),
    ("kena_ppn", False, "Opsional: Ya / Tidak. Kosong = Ya (harga sudah termasuk PPN 12%).", "Ya"),
]

# Kolom yang sudah tidak ada di template, tetapi tetap dibaca bila masih ada di file Excel lama:
#   tarif_pph22 (PPh tidak dicetak lagi), batas_waktu_bayar (tidak dicetak),
#   nama_bank_va / nomor_va (rekening diambil dari data perusahaan).
KOLOM_LAMA = ["tarif_pph22", "batas_waktu_bayar", "nama_bank_va", "nomor_va"]
KOLOM_TANGGAL = ["tanggal_sp", "tanggal_nego", "tanggal_terima", "tanggal_shp", "tanggal_invoice", "tanggal_bayar"]
KOLOM_TEKS = ["nama_kepala_mi", "nip_kepala_mi", "alamat_mi", "telp_mi", "kota_mi", "npsn_mi", "npwp_mi"]

NAMA_KOLOM = [k[0] for k in KOLOM]


def _huruf(nama: str) -> str:
    """Huruf kolom Excel untuk nama kolom (A, B, C, ...)."""
    return get_column_letter(NAMA_KOLOM.index(nama) + 1)


def _header_dengan_contoh(nama: str, contoh):
    """Isi sel header: 'nama_kolom' + baris kedua 'contoh: ...' (tetap terbaca sebagai nama kolom oleh parser)."""
    teks_contoh = f"contoh: {contoh}"
    try:
        from openpyxl.cell.rich_text import CellRichText, TextBlock
        from openpyxl.cell.text import InlineFont
        return CellRichText(TextBlock(InlineFont(b=True, color="FFFFFF"), nama),
                            TextBlock(InlineFont(i=True, sz=9, color="FFE7B3"), "\n" + teks_contoh))
    except ImportError:  # openpyxl lama: teks biasa
        return f"{nama}\n{teks_contoh}"


def make_template_bytes(nama_perusahaan: list[str]) -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = "Pesanan"
    head_fill = PatternFill("solid", fgColor="1F3A5F")
    req_fill = PatternFill("solid", fgColor="B45309")
    for i, (nama, wajib, _, contoh) in enumerate(KOLOM, 1):
        # satu sel header: baris 1 = nama kolom (tebal), baris 2 = contoh pengisian (kecil, miring)
        c = ws.cell(row=1, column=i, value=_header_dengan_contoh(nama, contoh))
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = req_fill if wajib else head_fill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.column_dimensions[get_column_letter(i)].width = max(18, len(nama) + 4, min(len(str(contoh)) + 12, 40))
    ws.row_dimensions[1].height = 48
    ws.freeze_panes = "A2"
    for nama, lebar in (("nama_mi", 34), ("waktu_penyelesaian", 24), ("alamat_mi", 34),
                          ("npwp_mi", 24)):
        ws.column_dimensions[_huruf(nama)].width = lebar
    # kolom teks agar NIP / telepon tidak jadi angka ilmiah, dan tanggal tidak diubah Excel mengikuti locale (bulan/tanggal)
    for nama in KOLOM_TEKS + KOLOM_TANGGAL:
        col = _huruf(nama)
        for r in range(2, 502):
            ws[f"{col}{r}"].number_format = "@"

    # dropdown perusahaan
    ref = wb.create_sheet("Daftar")
    for i, n in enumerate(nama_perusahaan, 1):
        ref.cell(row=i, column=1, value=n)
    dv = DataValidation(type="list", formula1=f"=Daftar!$A$1:$A${len(nama_perusahaan)}", allow_blank=False,
                        showErrorMessage=True, errorTitle="Perusahaan", error="Pilih perusahaan dari daftar dropdown.")
    ws.add_data_validation(dv)
    dv.add(f"{_huruf('perusahaan')}2:{_huruf('perusahaan')}501")
    ref.sheet_state = "hidden"

    # dropdown pilihan tetap (metode pengiriman, kena PPN)
    try:
        import order_logic as ol
        metode = [str(m) for m in ol.METODE_KIRIM]
    except Exception:
        metode = ["Kurir Toko", "Ekspedisi"]
    for nama, pilihan in (("metode_pengiriman", metode), ("kena_ppn", ["Ya", "Tidak"])):
        rumus = '"' + ",".join(pilihan) + '"'
        if len(rumus) <= 255 and not any("," in p for p in pilihan):
            d = DataValidation(type="list", formula1=rumus, allow_blank=True, showErrorMessage=True,
                               errorTitle=nama, error="Pilih dari daftar dropdown.")
            ws.add_data_validation(d)
            d.add(f"{_huruf(nama)}2:{_huruf(nama)}501")

    dv_hari = DataValidation(type="whole", operator="between", formula1="1", formula2="999", allow_blank=False,
                             showErrorMessage=True, errorTitle="Waktu pengerjaan",
                             error="Isi jumlah hari saja (angka 1-999), mis. 7.")
    ws.add_data_validation(dv_hari)
    dv_hari.add(f"{_huruf('waktu_pengerjaan')}2:{_huruf('waktu_pengerjaan')}501")

    info = wb.create_sheet("Petunjuk")
    info["A1"] = "Cara pengisian"
    info["A1"].font = Font(bold=True, size=14)
    info.append(["Kolom", "Wajib?", "Keterangan"])
    for c in info[2]:
        c.font = Font(bold=True)
    for nama, wajib, ket, _ in KOLOM:
        info.append([nama, "Ya" if wajib else "Tidak", ket])
    info.append([])
    info.append(["Setiap header kolom berisi nama kolom dan contoh pengisiannya. Isi data pesanan mulai baris 2 (tepat di bawah header)."])
    info.append(["Semua tanggal memakai urutan TANGGAL/BULAN/TAHUN, mis. 11/12/2026 = 11 Desember 2026. "
                 "Boleh juga ditulis 11 Desember 2026. Kolom tanggal sudah berformat teks agar Excel tidak mengubah urutannya."])
    info.append(["Header oranye = kolom wajib. Nomor SP/BAST/BAP dan ID pesanan dibuat otomatis oleh aplikasi."])
    info.column_dimensions["A"].width = 22
    info.column_dimensions["C"].width = 90

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def parse_upload(file, default_perusahaan: str = "") -> tuple[list[tuple[int, str, dict]], list[dict]]:
    """Baca Excel -> ([(no_baris_excel, perusahaan, input)], [error]).

    error = {"baris": n, "masalah": "..."}
    """
    df = pd.read_excel(file, sheet_name=0, dtype=str).fillna("")
    df.columns = [str(c).split("\n")[0].strip().lower() for c in df.columns]  # abaikan baris 'contoh: ...' di header
    hilang = [k[0] for k in KOLOM if k[1] and k[0] not in df.columns]
    if hilang:
        return [], [{"baris": 1, "masalah": f"Kolom wajib tidak ditemukan: {', '.join(hilang)}. "
                                            "Gunakan template resmi dari aplikasi."}]
    companies = cc.load_companies()
    lookup = {n.lower(): n for n in companies}
    ok, errors = [], []
    for idx, row in df.iterrows():
        baris = idx + 2
        if not any(str(v).strip() for v in row.values):
            continue  # baris kosong
        masalah = []
        inp = {k: str(row.get(k, "")).strip() for k in NAMA_KOLOM + KOLOM_LAMA if k != "perusahaan"}
        inp["harga_satuan"] = ""  # harga satuan tetap (default dari konfigurasi), tidak bisa diubah dari Excel
        nama_p = str(row.get("perusahaan", "")).strip() or default_perusahaan
        if not nama_p:
            masalah.append("perusahaan kosong (pilih dari dropdown)")
        elif nama_p.lower() in lookup:
            nama_p = lookup[nama_p.lower()]
        else:
            masalah.append(f"Perusahaan '{nama_p}' tidak dikenal")
        if not inp["nama_mi"]:
            masalah.append("nama_mi kosong")

        # waktu_pengerjaan: cukup angka hari (7) -> '7 (tujuh) hari', sama seperti form. Teks lama '7 (tujuh) hari' tetap diterima.
        if not inp["waktu_pengerjaan"]:
            masalah.append("waktu_pengerjaan kosong (isi jumlah hari, mis. 7)")
        else:
            mh = re.fullmatch(r"(\d{1,3})(?:[.,]0+)?\s*(?:\(.*?\))?\s*(?:hari(?:\s+kalender)?)?", inp["waktu_pengerjaan"], re.I)
            if mh and int(mh.group(1)) >= 1:
                inp["waktu_pengerjaan"] = teks_hari(int(mh.group(1)))
            else:
                masalah.append(f"waktu_pengerjaan harus angka hari ≥ 1, mis. 7 ({inp['waktu_pengerjaan']})")
        if not inp["waktu_penyelesaian"]:
            masalah.append("waktu_penyelesaian kosong")

        # semua tanggal: dibaca hari/bulan/tahun lalu diseragamkan jadi dd/mm/yyyy
        for k in KOLOM_TANGGAL:
            if not inp[k]:
                if k == "tanggal_sp":
                    masalah.append("tanggal_sp kosong")
                continue
            try:
                inp[k] = parse_tanggal(inp[k]).strftime("%d/%m/%Y")
            except ValueError:
                masalah.append(f"{k} tidak valid ({inp[k]}); gunakan tanggal/bulan/tahun, mis. 11/12/2026")
        try:
            q = int(float(inp["qty_paket"]))
            if q < 1:
                raise ValueError
            inp["qty_paket"] = q
        except (ValueError, OverflowError):
            masalah.append(f"qty_paket harus angka ≥ 1 ({inp['qty_paket'] or 'kosong'})")
        if masalah:
            errors.append({"baris": baris, "masalah": "; ".join(masalah)})
        else:
            ok.append((baris, nama_p, inp))
    return ok, errors