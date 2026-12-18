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
import order_logic as ol
from utils import teks_hari

# (nama kolom, wajib?, keterangan, contoh)
KOLOM = [
    ("perusahaan", True, "Wajib. Pilih dari dropdown.", "GKS"),
    ("nama_mi", True, "Nama Madrasah Ibtidaiyah pemesan.", "MI Negeri 1 Sidoarjo"),
    ("npsn_mi", False, "Opsional. Bila diisi dan cocok dengan nama_mi, alamat dan kota yang kosong terisi otomatis. Kosong = tidak terisi otomatis.", "20215764"),
    ("tanggal_sp", False, "Opsional. Isi angka tanggalnya saja (1-31); otomatis Desember 2026. Kosong = titik-titik.", 11),
    ("tanggal_nego", False, "Opsional. Isi angka tanggalnya saja (1-31); otomatis Desember 2026. Kosong = '-'.", 5),
    ("waktu_pengerjaan", True, "Wajib. Isi jumlah hari saja (angka), mis. 7. Sistem otomatis menulis '7 (tujuh) hari'. "
                               "Semua hari dihitung, termasuk Sabtu, Minggu, dan tanggal merah.", 7),
    ("qty_paket", True, "Jumlah paket (angka).", 2),
    ("nama_kepala_mi", False, "Opsional. Nama penandatangan pihak pembeli.", "Drs. H. Ahmad Fauzi, M.Pd."),
    ("nip_kepala_mi", False, "Opsional.", "196609161988031003"),
    ("alamat_mi", False, "Opsional. Dipakai di BAST, BAP, dan Invoice.", "Jl. Raya Waru No. 10, Sidoarjo"),
    ("telp_mi", False, "Opsional. Dipakai di BAST, BAP, dan Invoice.", "081234567890"),
    ("kota_mi", False, "Opsional. Muncul di baris tempat di atas tanda tangan (BAST, BAP, SHP). Awalan Kab./Kota dibuang otomatis.", "Kab. Sidoarjo"),
    ("tanggal_terima", False, "Opsional. Isi angka tanggalnya saja (1-31); otomatis Desember 2026. Tanggal barang diterima (BAST). Kosong = titik-titik.", 16),
    ("tanggal_kirim", False, "Opsional. Isi angka tanggalnya saja (1-31); otomatis Desember 2026. Tanggal barang dikirim (BAP). Kosong = titik-titik.", 14),
    ("tanggal_shp", False, "Opsional. Isi angka tanggalnya saja (1-31); otomatis Desember 2026. Tanggal pemeriksaan (SHP). Kosong = titik-titik.", 16),
    ("tanggal_bayar", False, "Opsional. Isi angka tanggalnya saja (1-31); otomatis Desember 2026. Kosong = Kuitansi berstatus 'Menunggu Pembayaran'.", 20),
    ("metode_pengiriman", False, "Opsional: Kurir Toko / Ekspedisi. Kosong = Kurir Toko. Muncul di Invoice dan BAP.", "Kurir Toko"),
    ("catatan_pesanan", False, "Opsional. Muncul di Invoice.", "Dikirim sebelum jam 12.00 ke ruang guru"),
    ("ongkir", False, "Opsional. Ongkos kirim (Rp), kosong = 0.", 50000),
    ("kena_ppn", False, "Opsional: Ya / Tidak. Kosong = Ya (harga sudah termasuk PPN 12%).", "Ya"),
]

# Kolom yang sudah tidak ada di template, tetapi tetap dibaca bila masih ada di file Excel lama:
#   tarif_pph22 (PPh tidak dicetak lagi), batas_waktu_bayar (tidak dicetak),
#   nama_bank_va / nomor_va (rekening diambil dari data perusahaan).
KOLOM_LAMA = ["tarif_pph22", "batas_waktu_bayar", "nama_bank_va", "nomor_va"]
KOLOM_HARI = ["tanggal_nego", "tanggal_terima", "tanggal_kirim", "tanggal_shp", "tanggal_bayar"]  # cukup angka 1-31
KOLOM_HARI = ["tanggal_sp"] + KOLOM_HARI
KOLOM_TANGGAL = KOLOM_HARI
KOLOM_TEKS = ["nama_kepala_mi", "nip_kepala_mi", "alamat_mi", "telp_mi", "kota_mi", "npsn_mi"]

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


def make_template_bytes(nama_perusahaan: list[str], madrasah: dict | None = None) -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = "Pesanan"
    head_fill = PatternFill("solid", fgColor="2563EB")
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
    for nama, lebar in (("nama_mi", 34), ("alamat_mi", 34)):
        ws.column_dimensions[_huruf(nama)].width = lebar
    # kolom teks agar NIP / telepon tidak jadi angka ilmiah, dan tanggal tidak diubah Excel mengikuti locale (bulan/tanggal)
    for nama in KOLOM_TEKS:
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
    metode = [str(m) for m in ol.METODE_KIRIM]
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

    dv_tgl = DataValidation(type="whole", operator="between", formula1="1", formula2="31", allow_blank=True,
                            showErrorMessage=True, errorTitle="Tanggal", error="Isi angka tanggal saja (1-31).")
    ws.add_data_validation(dv_tgl)
    for nama in KOLOM_HARI:
        dv_tgl.add(f"{_huruf(nama)}2:{_huruf(nama)}501")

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
    info.append([f"Harga satuan otomatis Rp {cc.HARGA_SATUAN_DEFAULT:,}".replace(",", ".") + " per paket; perusahaan tertentu (mis. Global Gemilang) memakai harga khusus. Tidak diisi dari Excel."])
    info.append(["Semua kolom tanggal cukup diisi angka tanggalnya (1-31); bulan dan tahun otomatis Desember 2026."])
    info.append(["Header oranye = kolom wajib, biru = opsional. Nomor SP/BAST/BAP dan ID pesanan dibuat otomatis oleh aplikasi."])
    info.column_dimensions["A"].width = 22
    info.column_dimensions["C"].width = 90

    # sheet 3 (yang terlihat): daftar nama & NPSN dari data-penerima-banpem-kemenag, untuk dicari lalu disalin
    data = wb.create_sheet("Data Madrasah")
    data.append(["nama_mi", "npsn_mi"])
    for c in data[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = head_fill
    for r in sorted((madrasah or {}).values(), key=lambda r: r["nama"].lower()):
        data.append([r["nama"], r.get("npsn", "")])
    if not madrasah:
        data.append(["File data-penerima-banpem-kemenag belum ditemukan di aplikasi."])
    data.column_dimensions["A"].width = 55
    data.column_dimensions["B"].width = 16
    data.freeze_panes = "A2"
    data.auto_filter.ref = f"A1:B{data.max_row}"

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def _rapikan(nama: str) -> str:
    return " ".join(re.sub(r"[^0-9a-z]+", " ", nama.lower()).split())


def cocokkan_madrasah(npsn: str, nama: str, madrasah: dict) -> tuple[dict | None, str]:
    """-> (data madrasah atau None, pesan bila NPSN ada di data tetapi namanya berbeda)."""
    sama = [r for r in madrasah.values() if npsn and r.get("npsn") == npsn]
    if not sama:
        return None, ""
    for r in sama:
        if _rapikan(r["nama"]) == _rapikan(nama):
            return r, ""
    return None, f"NPSN {npsn} di data madrasah adalah '{sama[0]['nama']}', bukan '{nama}'"


def parse_upload(file, default_perusahaan: str = "", madrasah: dict | None = None) -> tuple[list[tuple[int, str, dict]], list[dict]]:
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
        inp["harga_satuan"] = ""  # harga satuan mengikuti perusahaan (lihat bawah), tidak bisa diubah dari Excel
        nama_p = str(row.get("perusahaan", "")).strip() or default_perusahaan
        if not nama_p:
            masalah.append("perusahaan kosong (pilih dari dropdown)")
        elif nama_p.lower() in lookup:
            nama_p = lookup[nama_p.lower()]
        else:
            masalah.append(f"Perusahaan '{nama_p}' tidak dikenal")
        if nama_p in companies:  # harga satuan otomatis menurut perusahaan (mis. Global Gemilang 91.000)
            inp["harga_satuan"] = cc.harga_satuan_untuk(nama_p, companies[nama_p].get("nama_resmi", ""))
        inp["npsn_mi"] = re.sub(r"\.0+$", "", inp["npsn_mi"])
        data, beda = cocokkan_madrasah(inp["npsn_mi"], inp["nama_mi"], madrasah or {})
        if beda and inp["nama_mi"]:
            masalah.append(beda)
        if data:
            inp["alamat_mi"] = inp["alamat_mi"] or data.get("alamat", "")
            inp["kota_mi"] = inp["kota_mi"] or data.get("kota", "")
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
        # semua tanggal (termasuk tanggal_sp, opsional) cukup angka tanggal; diseragamkan jadi dd/mm/yyyy
        for k in KOLOM_TANGGAL:
            if not inp[k]:
                # tanggal_sp opsional: tidak lagi dianggap error bila kosong
                # if k == "tanggal_sp":
                #     masalah.append("tanggal_sp kosong")
                continue
            try:
                d = ol.tanggal_dari_isian(inp[k])
                inp[k] = d.strftime("%d/%m/%Y")
            except ValueError:
                masalah.append(f"{k} tidak valid ({inp[k]}); isi angka 1-31")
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