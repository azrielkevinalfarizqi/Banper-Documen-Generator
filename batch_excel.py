"""Template & parser Excel untuk input massal (batch)."""
from __future__ import annotations

import io

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

import config_companies as cc
from utils import parse_tanggal

# (nama kolom, wajib?, keterangan, contoh)
KOLOM = [
    ("perusahaan", False, "Pilih dari daftar. Kosong = pakai perusahaan default yang dipilih di aplikasi.", "GKS"),
    ("nama_mi", True, "Nama Madrasah Ibtidaiyah pemesan.", "MI Negeri 1 Sidoarjo"),
    ("tanggal_sp", True, "Tanggal SP, mis. 11/12/2026 atau 11 Desember 2026.", "11/12/2026"),
    ("tanggal_nego", False, "Opsional. Kosong = '-'.", ""),
    ("waktu_pengerjaan", True, "Teks bebas.", "7 (tujuh) hari kerja"),
    ("waktu_penyelesaian", True, "Teks bebas.", "18 Desember 2026"),
    ("qty_paket", True, "Jumlah paket (angka).", 120),
    ("nama_kepala_mi", False, "Opsional. Nama penandatangan pihak pembeli.", "Drs. H. Ahmad Fauzi, M.Pd."),
    ("nip_kepala_mi", False, "Opsional.", "196609161988031003"),
    ("alamat_mi", False, "Opsional. Dipakai di BAST.", "Jl. Raya Waru No. 10, Sidoarjo"),
    ("telp_mi", False, "Opsional. Dipakai di BAST.", "081234567890"),
    ("kota_mi", False, "Opsional. Muncul di baris 'Kota, tanggal' pada BAST.", "Kab. Sidoarjo"),
    ("tanggal_terima", False, "Opsional. Kosong = sama dengan tanggal SP.", ""),
    ("harga_satuan", False, "Opsional. Kosong = 100.000.", ""),
    ("npsn_mi", False, "Opsional. Dipakai di Invoice.", ""),
    ("npwp_mi", False, "Opsional. Dipakai di Invoice.", ""),
    ("tanggal_shp", False, "Opsional. Kosong = tanggal barang diterima / tanggal SP.", ""),
    ("tanggal_invoice", False, "Opsional. Kosong = tanggal barang diterima / tanggal SP.", ""),
    ("tanggal_bayar", False, "Opsional. Kosong = Kuitansi berstatus 'Menunggu Pembayaran'.", ""),
    ("nama_bank_va", False, "Opsional. Bank virtual account / rekening (Invoice).", "Bank Jateng"),
    ("nomor_va", False, "Opsional. Nomor VA / rekening (Invoice).", ""),
    ("batas_waktu_bayar", False, "Opsional. Teks bebas, mis. 31/12/2026 10:30:00.", ""),
    ("metode_pengiriman", False, "Opsional: Kurir Toko / Ekspedisi. Kosong = Kurir Toko.", ""),
    ("catatan_pesanan", False, "Opsional. Muncul di Invoice.", ""),
    ("ongkir", False, "Opsional. Ongkos kirim (Rp), kosong = 0.", ""),
    ("kena_ppn", False, "Opsional: Ya / Tidak. Kosong = Ya (harga sudah termasuk PPN 12%).", ""),
    ("tarif_pph22", False, "Opsional. Persen PPh Pasal 22, kosong = 1,5.", ""),
]
NAMA_KOLOM = [k[0] for k in KOLOM]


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
    ws.column_dimensions["B"].width = 34
    ws.column_dimensions["E"].width = 24
    ws.column_dimensions["F"].width = 24
    # kolom teks agar NIP / telepon tidak berubah jadi angka ilmiah
    for col in ("H", "I", "J", "K", "L", "O", "P", "U"):
        for r in range(2, 502):
            ws[f"{col}{r}"].number_format = "@"

    # dropdown perusahaan
    ref = wb.create_sheet("Daftar")
    for i, n in enumerate(nama_perusahaan, 1):
        ref.cell(row=i, column=1, value=n)
    dv = DataValidation(type="list", formula1=f"=Daftar!$A$1:$A${len(nama_perusahaan)}", allow_blank=True)
    ws.add_data_validation(dv)
    dv.add("A2:A501")
    ref.sheet_state = "hidden"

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
    info.append(["Header oranye = kolom wajib. Nomor SP/BAST dan ID pesanan dibuat otomatis oleh aplikasi."])
    info.column_dimensions["A"].width = 22
    info.column_dimensions["C"].width = 90

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def parse_upload(file, perusahaan_default: str) -> tuple[list[tuple[int, str, dict]], list[dict]]:
    """Baca Excel -> ([(no_baris_excel, perusahaan, input)], [error]).

    error = {"baris": n, "masalah": "..."}
    """
    df = pd.read_excel(file, sheet_name=0, dtype=str).fillna("")
    df.columns = [str(c).strip().lower() for c in df.columns]
    hilang = [c for c in ("nama_mi", "tanggal_sp", "qty_paket") if c not in df.columns]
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
        inp = {k: str(row.get(k, "")).strip() for k in NAMA_KOLOM if k != "perusahaan"}
        nama_p = str(row.get("perusahaan", "")).strip()
        if nama_p:
            if nama_p.lower() in lookup:
                nama_p = lookup[nama_p.lower()]
            else:
                masalah.append(f"Perusahaan '{nama_p}' tidak dikenal")
        else:
            nama_p = perusahaan_default
        if not inp["nama_mi"]:
            masalah.append("nama_mi kosong")
        for k in ("waktu_pengerjaan", "waktu_penyelesaian"):
            if not inp[k]:
                masalah.append(f"{k} kosong")
        try:
            parse_tanggal(inp["tanggal_sp"])
        except ValueError:
            masalah.append(f"tanggal_sp tidak valid ({inp['tanggal_sp'] or 'kosong'})")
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
        except ValueError:
            masalah.append(f"qty_paket harus angka ≥ 1 ({inp['qty_paket'] or 'kosong'})")
        if masalah:
            errors.append({"baris": baris, "masalah": "; ".join(masalah)})
        else:
            ok.append((baris, nama_p, inp))
    return ok, errors
