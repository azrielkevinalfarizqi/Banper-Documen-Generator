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
from utils import parse_tanggal

# (nama kolom, wajib?, keterangan, contoh)
KOLOM = [
    ("perusahaan", True, "Wajib. Pilih dari dropdown.", "GKS"),
    ("nama_mi", True, "Nama Madrasah Ibtidaiyah pemesan.", "MI Negeri 1 Sidoarjo"),
    ("tanggal_sp", True, "Tanggal SP, mis. 11/12/2026 atau 11 Desember 2026.", "11/12/2026"),
    ("tanggal_nego", False, "Opsional. Kosong = '-'.", ""),
    ("waktu_pengerjaan", True, "Teks bebas. Semua hari dihitung, termasuk Sabtu, Minggu, dan tanggal merah.",
     "7 (tujuh) hari"),
    ("waktu_penyelesaian", True, "Teks bebas. Tanggal SP + jumlah hari pengerjaan "
                                "(11/12/2026 + 7 hari = 18 Desember 2026).", "18 Desember 2026"),
    ("qty_paket", True, "Jumlah paket (angka).", 120),
    ("nama_kepala_mi", False, "Opsional. Nama penandatangan pihak pembeli.", "Drs. H. Ahmad Fauzi, M.Pd."),
    ("nip_kepala_mi", False, "Opsional.", "196609161988031003"),
    ("alamat_mi", False, "Opsional. Dipakai di BAST, BAP, dan Invoice.", "Jl. Raya Waru No. 10, Sidoarjo"),
    ("telp_mi", False, "Opsional. Dipakai di BAST, BAP, dan Invoice.", "081234567890"),
    ("kota_mi", False, "Opsional. Muncul di baris 'Kota, tanggal' pada BAST dan BAP.", "Kab. Sidoarjo"),
    ("tanggal_terima", False, "Opsional. Tanggal barang diterima, juga dipakai sebagai tanggal BAP. "
                              "Kosong = sama dengan tanggal SP.", ""),
    ("npsn_mi", False, "Opsional. Dipakai di Invoice.", ""),
    ("npwp_mi", False, "Opsional. NPWP madrasah, mis. 00.000.000.0-000.000.", ""),
    ("tanggal_shp", False, "Opsional. Kosong = tanggal barang diterima / tanggal SP.", ""),
    ("tanggal_invoice", False, "Opsional. Kosong = tanggal barang diterima / tanggal SP.", ""),
    ("tanggal_bayar", False, "Opsional. Kosong = Kuitansi berstatus 'Menunggu Pembayaran'.", ""),
    ("metode_pengiriman", False, "Opsional: Kurir Toko / Ekspedisi. Kosong = Kurir Toko. Muncul di Invoice dan BAP.", ""),
    ("catatan_pesanan", False, "Opsional. Muncul di Invoice.", ""),
    ("ongkir", False, "Opsional. Ongkos kirim (Rp), kosong = 0.", ""),
    ("kena_ppn", False, "Opsional: Ya / Tidak. Kosong = Ya (harga sudah termasuk PPN 12%).", ""),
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


def _tgl_iso_ke_indonesia(s: str) -> str:
    """Sel tanggal Excel terbaca sebagai '2026-12-11 00:00:00' -> '11/12/2026'. Teks lain dibiarkan."""
    m = re.fullmatch(r"(\d{4})-(\d{2})-(\d{2})(?:[ T]00:00:00(?:\.0+)?)?", s.strip())
    return f"{m.group(3)}/{m.group(2)}/{m.group(1)}" if m else s.strip()


def make_template_bytes(nama_perusahaan: list[str]) -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = "Pesanan"
    head_fill = PatternFill("solid", fgColor="1F3A5F")
    req_fill = PatternFill("solid", fgColor="B45309")
    for i, (nama, wajib, _, contoh) in enumerate(KOLOM, 1):
        c = ws.cell(row=1, column=i, value=nama)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = req_fill if wajib else head_fill
        c.alignment = Alignment(horizontal="center", vertical="center")
        ws.cell(row=2, column=i, value=contoh)
        ws.column_dimensions[get_column_letter(i)].width = max(16, len(nama) + 4)
    ws.freeze_panes = "A2"
    for nama, lebar in (("nama_mi", 34), ("waktu_pengerjaan", 24), ("waktu_penyelesaian", 24), ("alamat_mi", 34),
                          ("npwp_mi", 24)):
        ws.column_dimensions[_huruf(nama)].width = lebar
    # kolom teks agar NIP / telepon tidak berubah jadi angka ilmiah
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

    info = wb.create_sheet("Petunjuk")
    info["A1"] = "Cara pengisian"
    info["A1"].font = Font(bold=True, size=14)
    info.append(["Kolom", "Wajib?", "Keterangan"])
    for c in info[2]:
        c.font = Font(bold=True)
    for nama, wajib, ket, _ in KOLOM:
        info.append([nama, "Ya" if wajib else "Tidak", ket])
    info.append([])
    info.append(["Baris 2 pada sheet 'Pesanan' adalah contoh — hapus/ganti sebelum diunggah."])
    info.append(["Kolom tanggal boleh diisi sebagai teks (11/12/2026) atau sebagai sel bertipe tanggal Excel."])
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
    df.columns = [str(c).strip().lower() for c in df.columns]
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
        for k in KOLOM_TANGGAL:
            inp[k] = _tgl_iso_ke_indonesia(inp[k])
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

        try:
            parse_tanggal(inp["tanggal_sp"])
        except ValueError:
            masalah.append(f"tanggal_sp tidak valid ({inp['tanggal_sp'] or 'kosong'})")

        for k in ("waktu_pengerjaan", "waktu_penyelesaian"):
            if not inp[k]:
                masalah.append(f"{k} kosong")

        for k in ("tanggal_terima", "tanggal_shp", "tanggal_invoice", "tanggal_bayar"):
            if inp[k]:
                try:
                    parse_tanggal(inp[k])
                except ValueError:
                    masalah.append(f"{k} tidak valid")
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