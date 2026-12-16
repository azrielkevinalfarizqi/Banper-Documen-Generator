"""Utilitas: format Rupiah, bulan Romawi, terbilang, tanggal Indonesia."""
from __future__ import annotations

import re
from datetime import date, datetime
from decimal import ROUND_HALF_UP, Decimal

from num2words import num2words

BULAN_ID = [
    "", "Januari", "Februari", "Maret", "April", "Mei", "Juni",
    "Juli", "Agustus", "September", "Oktober", "November", "Desember",
]
HARI_ID = ["Senin", "Selasa", "Rabu", "Kamis", "Jumat", "Sabtu", "Minggu"]
ROMAWI = ["", "I", "II", "III", "IV", "V", "VI", "VII", "VIII", "IX", "X", "XI", "XII"]


def format_ribuan(angka: int | float) -> str:
    """100000 -> '100.000' (pemisah ribuan titik)."""
    return f"{int(angka):,}".replace(",", ".")


def format_rupiah_desimal(angka: int | float | Decimal) -> str:
    """1234567 -> '1.234.567,00'; Decimal('90090.09') -> '90.090,09' (titik ribuan, koma desimal, 2 digit)."""
    d = Decimal(str(angka)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    return f"{d:,.2f}".replace(",", "\x00").replace(".", ",").replace("\x00", ".")


def parse_ribuan(teks: str | int | float) -> int:
    """'100.000' / 'Rp 100.000' / 100000 -> 100000."""
    if isinstance(teks, (int, float)):
        return int(teks)
    digits = re.sub(r"[^\d]", "", str(teks))
    return int(digits) if digits else 0


def bulan_romawi(bulan: int) -> str:
    return ROMAWI[bulan]


def terbilang_rupiah(angka: int) -> str:
    """1000000 -> 'Satu Juta Rupiah'."""
    if int(angka) == 0:
        return "Nol Rupiah"
    kata = num2words(int(angka), lang="id")
    return kata.title() + " Rupiah"


def tanggal_indonesia(tgl: date) -> str:
    """date(2026,12,11) -> '11 Desember 2026'."""
    return f"{tgl.day} {BULAN_ID[tgl.month]} {tgl.year}"


def hari_indonesia(tgl: date) -> str:
    return HARI_ID[tgl.weekday()]


_FORMAT_TGL = ("%d-%m-%Y", "%d/%m/%Y", "%d.%m.%Y", "%Y-%m-%d")
_BULAN_SINGKAT = {"jan": 1, "feb": 2, "mar": 3, "apr": 4, "jun": 6, "jul": 7, "agu": 8, "agt": 8, "ags": 8,
                  "sep": 9, "sept": 9, "okt": 10, "nov": 11, "des": 12}


def parse_tanggal(nilai) -> date:
    """Terima date/datetime/Timestamp/teks -> date.

    Format teks bertanda / - . SELALU tanggal/bulan/tahun ('10/12/2026' = 10 Desember 2026).
    Juga: '11 Desember 2026', 'Kamis, 11 Des 2026', dan '2026-12-11' (+ jam apa pun, hasil baca sel tanggal Excel).
    Tanggal mustahil (mis. '12/31/2026') ditolak dengan ValueError, tidak dibaca sebagai bulan/tanggal.
    """
    if nilai is None or (isinstance(nilai, float) and nilai != nilai):
        raise ValueError("tanggal kosong")
    if isinstance(nilai, datetime):
        return nilai.date()
    if isinstance(nilai, date):
        return nilai
    if hasattr(nilai, "to_pydatetime"):  # pandas Timestamp
        return nilai.to_pydatetime().date()
    teks = re.sub(r"\s+", " ", str(nilai)).strip()
    if not teks:
        raise ValueError("tanggal kosong")
    # '2026-12-11 00:00:00' / '2026-12-11T00:00:00' -> buang jam
    teks = re.sub(r"^(\d{4}-\d{1,2}-\d{1,2})[ T]\d{1,2}:\d{2}(:\d{2}(\.\d+)?)?$", r"\1", teks)
    # '11 Desember 2026' / 'Kamis, 11 Des 2026'
    m = re.match(r"^(?:[A-Za-z]+,? )?(\d{1,2}) ([A-Za-z]+)\.? (\d{4})$", teks)
    if m:
        nama = m.group(2).capitalize()
        if nama in BULAN_ID[1:]:
            return date(int(m.group(3)), BULAN_ID.index(nama), int(m.group(1)))
        if m.group(2).lower() in _BULAN_SINGKAT:
            return date(int(m.group(3)), _BULAN_SINGKAT[m.group(2).lower()], int(m.group(1)))
    teks_fmt = re.sub(r"\s*([/.-])\s*", r"\1", teks)  # '10 / 12 / 2026' -> '10/12/2026'
    for fmt in _FORMAT_TGL:
        try:
            return datetime.strptime(teks_fmt, fmt).date()
        except ValueError:
            continue
    raise ValueError(f"Format tanggal tidak dikenali: {nilai!r}")


_SATUAN = ["nol", "satu", "dua", "tiga", "empat", "lima", "enam", "tujuh", "delapan", "sembilan", "sepuluh", "sebelas"]


def terbilang_angka(n: int) -> str:
    """0-999 -> kata ('7' -> 'tujuh', '14' -> 'empat belas', '21' -> 'dua puluh satu')."""
    if n < 12:
        return _SATUAN[n]
    if n < 20:
        return f"{_SATUAN[n - 10]} belas"
    if n < 100:
        puluh, sisa = divmod(n, 10)
        return f"{_SATUAN[puluh]} puluh" + (f" {_SATUAN[sisa]}" if sisa else "")
    if n < 1000:
        ratus, sisa = divmod(n, 100)
        awal = "seratus" if ratus == 1 else f"{_SATUAN[ratus]} ratus"
        return awal + (f" {terbilang_angka(sisa)}" if sisa else "")
    return str(n)


def teks_hari(n: int) -> str:
    """7 -> '7 (tujuh) hari'."""
    return f"{n} ({terbilang_angka(n)}) hari"


def slugify(teks: str) -> str:
    return re.sub(r"[^a-z0-9]+", "_", teks.lower()).strip("_")


def safe_filename(teks: str) -> str:
    return re.sub(r'[\\/:*?"<>|]+', "-", teks).strip()