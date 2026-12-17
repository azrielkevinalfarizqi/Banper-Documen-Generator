"""Logika bisnis pesanan: penomoran, record Google Sheets, perhitungan pajak, context template."""
from __future__ import annotations

import re
from datetime import date, datetime
from decimal import ROUND_HALF_UP, Decimal

from docxtpl import RichText

import config_companies as cc
from utils import (
    BULAN_ID, bulan_romawi, format_ribuan, format_rupiah_desimal, hari_indonesia, parse_ribuan, parse_tanggal,
    tanggal_indonesia, terbilang_rupiah,
)

# Urutan kolom di worksheet "Orders" (= nama variabel tag Jinja2)
COLUMNS = [
    "timestamp", "id_pesanan", "perusahaan", "no_sp", "no_bast", "no_bap", "no_shp", "no_inv", "no_kui", "nama_mi",
    "tanggal_sp", "tanggal_nego", "waktu_pengerjaan", "waktu_penyelesaian",
    "qty_paket", "harga_satuan", "total_harga", "terbilang",
    "nama_direktur", "nama_kepala_mi", "nip_kepala_mi",
    # tambahan opsional (BAST / SHP / Invoice / Kuitansi)
    "alamat_mi", "telp_mi", "kota_mi", "tanggal_terima",
    "npsn_mi", "npwp_mi", "tanggal_shp", "tanggal_invoice", "tanggal_bayar",
    "nama_bank_va", "nomor_va", "batas_waktu_bayar", "metode_pengiriman", "catatan_pesanan",
    "ongkir", "kena_ppn", "tarif_pph22",
    "tanggal_kirim", "tanggal_bast", "tanggal_bap",
]

# Sebelumnya: INPUT_WAJIB = {"nama_mi": "Nama Madrasah Ibtidaiyah", "tanggal_sp": "Tanggal SP",
# Tanggal SP sekarang opsional (sama seperti tanggal lain), jadi tidak lagi masuk daftar wajib.
INPUT_WAJIB = {"nama_mi": "Nama Madrasah Ibtidaiyah",
               "waktu_pengerjaan": "Waktu pengerjaan"}
BULAN_DEFAULT, TAHUN_DEFAULT = 12, 2026  # bulan & tahun untuk semua tanggal (termasuk Tanggal SP)
TITIK_HARI, TITIK_TGL = "." * 30, "." * 8  # ruang tulis tangan
TITIK = "................"  # dicetak bila tanggal SP / waktu dikosongkan

TARIF_PPH22_DEFAULT = 1.5
METODE_KIRIM = ["Kurir Toko", "Ekspedisi"]


# --------------------------------------------------------------------------- #
# Penomoran
# --------------------------------------------------------------------------- #
def id_pesanan(seq: int) -> str:
    return f"SP{seq:03d}"


def seq_dari_id(id_: str) -> int:
    m = re.search(r"(\d+)", str(id_))
    return int(m.group(1)) if m else 0


def nomor_dokumen(jenis: str, seq: int, tgl: date, kode: str) -> str:
    """jenis = SP/SHP/BAST/BAP/INV/KUI -> '001/INV/SKS/XII/2026' (tanpa segmen ID pesanan SP001)."""
    return f"{seq:03d}/{jenis}/{kode}/{bulan_romawi(tgl.month)}/{tgl.year}"


# --------------------------------------------------------------------------- #
# Pajak (PMK 131/2024: DPP Nilai Lain = 11/12 x DPP, PPN 12% x DPP Nilai Lain => 11% dari DPP)
# --------------------------------------------------------------------------- #
def _pecah(nilai_incl: int, kena_ppn: bool) -> tuple[int, int, int]:
    """nilai termasuk pajak -> (DPP/harga sebelum PPN, PPN, DPP Nilai Lain)."""
    if nilai_incl <= 0:
        return 0, 0, 0
    if not kena_ppn:
        return nilai_incl, 0, 0
    base = round(nilai_incl / 1.11)
    return base, nilai_incl - base, round(base * 11 / 12)


def hitung_pajak(total_barang: int, ongkir: int, kena_ppn: bool, tarif_pph: float) -> dict:
    base, ppn, dpp = _pecah(total_barang, kena_ppn)
    o_base, o_ppn, o_dpp = _pecah(ongkir, kena_ppn)
    return dict(
        base=base, ppn=ppn, dpp_lain=dpp, pph=round(base * tarif_pph / 100),
        ong_base=o_base, ong_ppn=o_ppn, ong_dpp=o_dpp, ong_pph=round(o_base * tarif_pph / 100),
        grand=total_barang + ongkir,
    )


_SEN = Decimal("0.01")


def _q(x: Decimal) -> Decimal:
    return x.quantize(_SEN, rounding=ROUND_HALF_UP)


def _pecah_desimal(nilai_incl: int, kena_ppn: bool) -> tuple[Decimal, Decimal, Decimal]:
    """Versi 2 desimal dari _pecah (dipakai khusus tampilan Invoice): base + PPN selalu = nilai_incl."""
    nilai = Decimal(nilai_incl)
    if nilai <= 0:
        return Decimal(0), Decimal(0), Decimal(0)
    if not kena_ppn:
        return nilai, Decimal(0), Decimal(0)
    base = _q(nilai / Decimal("1.11"))
    return base, nilai - base, _q(base * 11 / 12)


def hitung_pajak_desimal(total_barang: int, ongkir: int, kena_ppn: bool, tarif_pph: float) -> dict:
    """Sama dengan hitung_pajak, tetapi semua nilai berupa Decimal dengan 2 angka di belakang koma."""
    tarif = Decimal(str(tarif_pph))
    base, ppn, dpp = _pecah_desimal(total_barang, kena_ppn)
    o_base, o_ppn, o_dpp = _pecah_desimal(ongkir, kena_ppn)
    return dict(
        base=base, ppn=ppn, dpp_lain=dpp, pph=_q(base * tarif / 100),
        ong_base=o_base, ong_ppn=o_ppn, ong_dpp=o_dpp, ong_pph=_q(o_base * tarif / 100),
        grand=Decimal(total_barang + ongkir),
    )


def _ya(v, default=True) -> bool:
    s = str(v).strip().lower()
    if not s:
        return default
    return s not in ("tidak", "no", "false", "0", "n", "t")


def _angka(v, default: float) -> float:
    s = str(v).strip().replace(",", ".")
    try:
        return float(s) if s else default
    except ValueError:
        return default


# --------------------------------------------------------------------------- #
def tanggal_dari_isian(nilai) -> date:
    """Angka 1-31 -> tanggal itu di Desember 2026. Tanggal lengkap (data lama) dibaca apa adanya."""
    teks = str(nilai).strip()
    if re.fullmatch(r"\d{1,2}([.,]0+)?", teks):
        return date(TAHUN_DEFAULT, BULAN_DEFAULT, int(re.split(r"[.,]", teks)[0]))
    return parse_tanggal(nilai)


def validasi_input(inp: dict) -> list[str]:
    err = []
    for k, label in INPUT_WAJIB.items():
        if not str(inp.get(k, "")).strip():
            err.append(f"{label} wajib diisi.")
    try:
        if int(inp.get("qty_paket", 0)) < 1:
            err.append("Jumlah paket minimal 1.")
    except (TypeError, ValueError):
        err.append("Jumlah paket harus berupa angka.")
    for k, label in (("tanggal_sp", "Tanggal SP"), ("tanggal_nego", "Tanggal negosiasi"),
                     ("tanggal_shp", "Tanggal SHP"), ("tanggal_bayar", "Tanggal pembayaran"),
                     ("tanggal_terima", "Tanggal barang diterima"), ("tanggal_kirim", "Tanggal barang dikirim")):
        if str(inp.get(k) or "").strip():
            try:
                tanggal_dari_isian(inp[k])
            except ValueError:
                err.append(f"{label} tidak valid.")
    return err


def _tgl_str(nilai, default: date | None = None) -> str:
    """Nilai tanggal opsional -> teks tanggal Indonesia ('' bila kosong & tanpa default)."""
    if nilai not in (None, "") and str(nilai).strip():
        return tanggal_indonesia(tanggal_dari_isian(nilai))
    return tanggal_indonesia(default) if default else ""


def buat_record(inp: dict, perusahaan: str, seq: int, now: datetime | None = None) -> dict:
    """Bangun satu baris data lengkap (siap disimpan ke Sheets)."""
    company = cc.load_companies()[perusahaan]
    ada_tgl_sp = bool(str(inp.get("tanggal_sp") or "").strip())
    # tgl_sp tetap dibutuhkan untuk nomor dokumen (bulan & tahun): bila kosong pakai Desember 2026
    # Sebelumnya: tgl_sp = tanggal_dari_isian(inp["tanggal_sp"]) if ada_tgl_sp else (now or datetime.now()).date()
    tgl_sp = (tanggal_dari_isian(inp["tanggal_sp"]) if ada_tgl_sp
              else date(TAHUN_DEFAULT, BULAN_DEFAULT, 1))
    qty = int(inp["qty_paket"])
    harga = parse_ribuan(inp.get("harga_satuan") or cc.HARGA_SATUAN_DEFAULT)
    total = qty * harga
    kode = company.get("kode_nomor") or cc.KODE_NOMOR_DEFAULT
    nego = str(inp.get("tanggal_nego") or "").strip()
    if nego:
        try:
            nego = tanggal_indonesia(tanggal_dari_isian(nego))
        except ValueError:
            pass
    s = lambda k: str(inp.get(k) or "").strip()
    tarif = _angka(inp.get("tarif_pph22"), TARIF_PPH22_DEFAULT)
    return {
        "timestamp": (now or datetime.now()).strftime("%Y-%m-%d %H:%M:%S"),
        "id_pesanan": id_pesanan(seq),
        "perusahaan": perusahaan,
        "no_sp": nomor_dokumen("SP", seq, tgl_sp, kode),
        "no_bast": nomor_dokumen("BAST", seq, tgl_sp, kode),
        "no_bap": nomor_dokumen("BAP", seq, tgl_sp, kode),
        "no_shp": nomor_dokumen("SHP", seq, tgl_sp, kode),
        "no_inv": nomor_dokumen("INV", seq, tgl_sp, kode),
        "no_kui": nomor_dokumen("KUI", seq, tgl_sp, kode),
        "nama_mi": s("nama_mi"),
        "tanggal_sp": tanggal_indonesia(tgl_sp) if ada_tgl_sp else "",
        "tanggal_nego": nego or "-",
        "waktu_pengerjaan": s("waktu_pengerjaan"),
        "waktu_penyelesaian": s("waktu_penyelesaian"),
        "qty_paket": qty,
        "harga_satuan": format_ribuan(harga),
        "total_harga": format_ribuan(total),
        "terbilang": terbilang_rupiah(total),
        "nama_direktur": company["direktur"],
        "nama_kepala_mi": s("nama_kepala_mi"),
        "nip_kepala_mi": s("nip_kepala_mi"),
        "alamat_mi": s("alamat_mi"),
        "telp_mi": s("telp_mi"),
        "kota_mi": s("kota_mi"),
        "tanggal_terima": _tgl_str(inp.get("tanggal_terima")),
        "npsn_mi": s("npsn_mi"),
        "npwp_mi": s("npwp_mi"),
        "tanggal_shp": _tgl_str(inp.get("tanggal_shp")),
        "tanggal_invoice": _tgl_str(inp.get("tanggal_invoice")),
        "tanggal_bayar": _tgl_str(inp.get("tanggal_bayar")),
        "nama_bank_va": s("nama_bank_va"),
        "nomor_va": s("nomor_va"),
        "batas_waktu_bayar": s("batas_waktu_bayar"),
        "metode_pengiriman": s("metode_pengiriman") or METODE_KIRIM[0],
        "catatan_pesanan": s("catatan_pesanan"),
        "ongkir": format_ribuan(parse_ribuan(inp.get("ongkir") or 0)),
        "kena_ppn": "Ya" if _ya(inp.get("kena_ppn")) else "Tidak",
        "tarif_pph22": f"{tarif:g}",
        "tanggal_kirim": _tgl_str(inp.get("tanggal_kirim")),
        "tanggal_bast": _tgl_str(inp.get("tanggal_bast")),
        "tanggal_bap": _tgl_str(inp.get("tanggal_bap")),
    }


def _rp(n: int) -> str:
    return format_ribuan(n)


def _rp2(n) -> str:
    """Nominal Invoice: 2 angka di belakang koma, mis. '1.234.567,00'."""
    return format_rupiah_desimal(n)


def _nama_tempat(kota: str) -> str:
    """'Kab. Sidoarjo' / 'Kota Surabaya' -> 'Sidoarjo' / 'Surabaya'."""
    return re.sub(r"^(kabupaten|kab\.?|kota\s+adm(\.|inistrasi)?|kota)(\s+|(?<=\.))", "", kota.strip(), flags=re.I)


def _tags_tanggal(g) -> dict:
    """Semua tanggal selain SP: bulan & tahun otomatis, tanggalnya titik-titik bila tidak diisi."""
    bulan, tahun = BULAN_ID[BULAN_DEFAULT], str(TAHUN_DEFAULT)
    kosong = f"{TITIK_TGL} {bulan} {tahun}"
    tempat = _nama_tempat(g("kota_mi")) or TITIK
    out = {"tanggal_inv_num": f"........./{BULAN_DEFAULT:02d}/{tahun}"}
    for x, kolom in (("bast", "tanggal_terima"), ("bap", "tanggal_kirim"), ("shp", "tanggal_shp")):
        d = parse_tanggal(g(kolom)) if g(kolom) else None
        out.update({
            f"hari_{x}": hari_indonesia(d) if d else TITIK_HARI,
            f"tgl_{x}_dd": f"{d.day:02d}" if d else TITIK_TGL,
            f"bulan_{x}": BULAN_ID[d.month] if d else bulan,
            f"tahun_{x}": str(d.year) if d else tahun,
            f"tempat_tanggal_{x}": f"{tempat}, {kosong}",
        })
    for tag, kolom in (("tanggal_terima_num", "tanggal_terima"), ("tanggal_kirim_num", "tanggal_kirim")):
        out[tag] = tanggal_indonesia(parse_tanggal(g(kolom))) if g(kolom) else kosong
    return out


def build_context(record: dict) -> dict:
    """Record (dari form / Sheets) -> context lengkap untuk docxtpl. Tahan terhadap data lama (kolom kosong)."""
    company = cc.load_companies().get(record.get("perusahaan"), {})
    g = lambda k, d="": (str(record.get(k)).strip() if record.get(k) not in (None,) and str(record.get(k)).strip() else d)

    ada_tgl_sp = bool(g("tanggal_sp"))
    tgl_sp = parse_tanggal(g("tanggal_sp") or g("timestamp")[:10] or date.today())
    tgl_bayar = parse_tanggal(g("tanggal_bayar")) if g("tanggal_bayar") else None
    kota = g("kota_mi")
    kode = company.get("kode_nomor") or cc.KODE_NOMOR_DEFAULT
    seq = seq_dari_id(record.get("id_pesanan", ""))

    # --- angka & pajak ---
    qty = int(float(g("qty_paket", "0") or 0))
    harga = parse_ribuan(g("harga_satuan", "0"))
    total = parse_ribuan(g("total_harga", "0")) or qty * harga
    ongkir = parse_ribuan(g("ongkir", "0"))
    kena = _ya(g("kena_ppn"))
    tarif = _angka(g("tarif_pph22"), TARIF_PPH22_DEFAULT)
    pj = hitung_pajak(total, ongkir, kena, tarif)
    base_u = round(harga / 1.11) if kena and harga > 0 else harga
    # Nominal Invoice (2 desimal)
    pjd = hitung_pajak_desimal(total, ongkir, kena, tarif)
    base_ud = _q(Decimal(harga) / Decimal("1.11")) if kena and harga > 0 else Decimal(harga)
    grand = pj["grand"]

    ctx = {k: ("" if record.get(k) is None else record.get(k)) for k in COLUMNS}
    lunas = tgl_bayar is not None
    ctx.update({
        # perusahaan
        "nama_perusahaan": company.get("nama_resmi", record.get("perusahaan", "")),
        "alamat_perusahaan": company.get("alamat", "-"),
        "telp_perusahaan": company.get("telp", "-"),
        "npwp_perusahaan": company.get("npwp", "-") or "-",
        "jabatan_direktur": company.get("jabatan", "Direktur"),
        "nama_perusahaan_upper": company.get("nama_resmi", "").upper(),
        "nama_direktur_upper": str(record.get("nama_direktur", "")).upper(),
        "jabatan_direktur_upper": company.get("jabatan", "Direktur").upper(),
        # nomor (fallback utk data lama yang belum punya nomor SHP/BAP/INV/KUI)
        "no_shp": g("no_shp") or nomor_dokumen("SHP", seq, tgl_sp, kode),
        "no_bap": g("no_bap") or nomor_dokumen("BAP", seq, tgl_sp, kode),
        "no_inv": g("no_inv") or nomor_dokumen("INV", seq, tgl_sp, kode),
        "no_kui": g("no_kui") or nomor_dokumen("KUI", seq, tgl_sp, kode),
        # SP (tanggal pemesanan)
        "tanggal_pesan_num": tgl_sp.strftime("%d/%m/%Y"),
        "tanggal_sp_hari": f"{hari_indonesia(tgl_sp)}, {tanggal_indonesia(tgl_sp)}",
        "tahun_sp": str(tgl_sp.year),
        **_tags_tanggal(g),
        "npsn_mi": g("npsn_mi", "-"),
        "npwp_mi": g("npwp_mi", "-"),
        "nama_bank_va": g("nama_bank_va", "-"),
        "nomor_va": g("nomor_va", "-"),
        "batas_waktu_bayar": g("batas_waktu_bayar", "-"),
        "metode_pengiriman": g("metode_pengiriman", METODE_KIRIM[0]),
        "catatan_pesanan": g("catatan_pesanan", "-"),
        "harga_sblm_ppn_satuan": _rp2(base_ud),
        "harga_satuan_inv": _rp2(harga),
        "total_harga_inv": _rp2(total),
        "ppn_satuan": _rp2(Decimal(harga) - base_ud),
        "total_sblm_ppn": _rp2(pjd["base"]),
        "dpp_lain": _rp2(pjd["dpp_lain"]),
        "ppn_total": _rp2(pjd["ppn"]),
        "ong_dpp": _rp2(pjd["ong_dpp"]),
        "ong_ppn": _rp2(pjd["ong_ppn"]),
        "dpp_pph": _rp2(pjd["base"]),
        "pph22": _rp2(pjd["pph"]),
        "ong_dpp_pph": _rp2(pjd["ong_base"]),
        "ong_pph22": _rp2(pjd["ong_pph"]),
        "ongkir_fmt": _rp(ongkir),
        "grand_total": _rp2(grand),
        "grand_terbilang": terbilang_rupiah(grand),
        # Kuitansi
        "tanggal_bayar_num": tgl_bayar.strftime("%d/%m/%Y") if lunas else f"{TITIK_TGL} {BULAN_ID[BULAN_DEFAULT]} {TAHUN_DEFAULT}",
        "status_bayar": "TERVERIFIKASI / LUNAS" if lunas else "MENUNGGU PEMBAYARAN",
        "badge_status": RichText("TERVERIFIKASI / LUNAS" if lunas else "MENUNGGU PEMBAYARAN",
                                 bold=True, color="16A34A" if lunas else "F54601"),
    })
    if not ada_tgl_sp:
        # Sebelumnya: ctx.update(tanggal_sp=TITIK, tanggal_sp_hari=TITIK, tahun_sp=TITIK, tanggal_pesan_num=TITIK)
        kosong_sp = f"{TITIK_TGL} {BULAN_ID[BULAN_DEFAULT]} {TAHUN_DEFAULT}"  # sama seperti tanggal opsional lain
        ctx.update(tanggal_sp=kosong_sp, tanggal_sp_hari=kosong_sp, tahun_sp=str(TAHUN_DEFAULT),
                   tanggal_pesan_num=kosong_sp)
    for k in ("waktu_pengerjaan", "waktu_penyelesaian"):
        if not str(ctx.get(k, "")).strip():
            ctx[k] = TITIK
    for k in ("alamat_mi", "telp_mi"):
        if not str(ctx.get(k, "")).strip():
            ctx[k] = "-"
    return ctx


def nama_file(record: dict, jenis: str) -> str:
    from utils import safe_filename
    return safe_filename(f"{jenis}_{record['id_pesanan']}_{record['nama_mi']}")