"""Backend data & penomoran otomatis.

* SheetsDB  : Google Sheets via gspread + Service Account (st.secrets) -> mode produksi.
* LocalDB   : CSV lokal (data/orders_local.csv) -> hanya cadangan untuk uji coba bila
              kredensial Google belum diisi. Antarmukanya identik.
"""
from __future__ import annotations

import re
import threading
from pathlib import Path

import pandas as pd

from order_logic import COLUMNS

_LOCK = threading.Lock()
SEQ_RE = re.compile(r"^SP(\d+)$", re.IGNORECASE)


class NomorBentrok(Exception):
    """Nomor yang akan disimpan sudah dipakai (mis. user lain menyimpan lebih dulu)."""


def _max_seq(ids) -> int:
    nums = [int(m.group(1)) for i in ids if (m := SEQ_RE.match(str(i).strip()))]
    return max(nums, default=0)


# --------------------------------------------------------------------------- #
class SheetsDB:
    mode = "Google Sheets"

    def __init__(self, service_account_info: dict, spreadsheet_id: str, worksheet: str = "Orders"):
        import gspread

        gc = gspread.service_account_from_dict(service_account_info)
        self.sh = gc.open_by_key(spreadsheet_id)
        try:
            self.ws = self.sh.worksheet(worksheet)
        except gspread.WorksheetNotFound:
            self.ws = self.sh.add_worksheet(title=worksheet, rows=1000, cols=len(COLUMNS) + 2)
        self._ensure_header()

    def _ensure_header(self) -> None:
        header = self.ws.row_values(1)
        if not header:
            self.ws.update(range_name="A1", values=[COLUMNS])
            self.header = list(COLUMNS)
            return
        missing = [c for c in COLUMNS if c not in header]
        if missing:  # tambahkan kolom baru di kanan, data lama tidak disentuh
            header = header + missing
            if len(header) > self.ws.col_count:
                self.ws.add_cols(len(header) - self.ws.col_count)
            self.ws.update(range_name="A1", values=[header])
        self.header = header

    # -- baca ---------------------------------------------------------------
    def _ids(self) -> list[str]:
        col = self.header.index("id_pesanan") + 1
        return self.ws.col_values(col)[1:]

    def next_sequence(self) -> int:
        return _max_seq(self._ids()) + 1

    def get_all(self) -> pd.DataFrame:
        values = self.ws.get_all_values()
        if len(values) <= 1:
            return pd.DataFrame(columns=COLUMNS)
        df = pd.DataFrame(values[1:], columns=values[0]).astype(str)
        for c in COLUMNS:
            if c not in df:
                df[c] = ""
        return df[COLUMNS + [c for c in df.columns if c not in COLUMNS]]

    # -- tulis --------------------------------------------------------------
    def append(self, records: list[dict]) -> None:
        with _LOCK:
            existing = {str(i).strip().upper() for i in self._ids()}
            bentrok = [r["id_pesanan"] for r in records if r["id_pesanan"].upper() in existing]
            if bentrok:
                raise NomorBentrok(", ".join(bentrok))
            rows = [[str(r.get(col, "")) for col in self.header] for r in records]
            self.ws.append_rows(rows, value_input_option="RAW")

    def delete_order(self, id_pesanan: str, timestamp: str | None = None) -> int:
        """Hapus PERMANEN baris pesanan dari worksheet. Mengembalikan jumlah baris yang dihapus."""
        with _LOCK:
            values = self.ws.get_all_values()
            if len(values) <= 1:
                return 0
            head = values[0]
            i_id = head.index("id_pesanan")
            i_ts = head.index("timestamp") if "timestamp" in head else None
            target = str(id_pesanan).strip().upper()
            baris = []
            for n, row in enumerate(values[1:], start=2):  # baris 1 = header
                if len(row) <= i_id or row[i_id].strip().upper() != target:
                    continue
                if timestamp is not None and i_ts is not None:
                    if (row[i_ts] if len(row) > i_ts else "") != str(timestamp):
                        continue
                baris.append(n)
            for n in sorted(baris, reverse=True):  # dari bawah agar nomor baris di atasnya tidak bergeser
                self.ws.delete_rows(n)
            return len(baris)


# --------------------------------------------------------------------------- #
class LocalDB:
    mode = "Lokal (CSV) — hanya uji coba"

    def __init__(self, path: Path):
        self.path = Path(path)
        self.path.parent.mkdir(exist_ok=True)
        if not self.path.exists():
            pd.DataFrame(columns=COLUMNS).to_csv(self.path, index=False)

    def get_all(self) -> pd.DataFrame:
        df = pd.read_csv(self.path, dtype=str, keep_default_na=False)
        for c in COLUMNS:
            if c not in df:
                df[c] = ""
        return df[COLUMNS]

    def next_sequence(self) -> int:
        return _max_seq(self.get_all()["id_pesanan"]) + 1

    def append(self, records: list[dict]) -> None:
        with _LOCK:
            df = self.get_all()
            existing = {i.upper() for i in df["id_pesanan"]}
            bentrok = [r["id_pesanan"] for r in records if r["id_pesanan"].upper() in existing]
            if bentrok:
                raise NomorBentrok(", ".join(bentrok))
            new = pd.DataFrame([{c: str(r.get(c, "")) for c in COLUMNS} for r in records])
            pd.concat([df, new], ignore_index=True).to_csv(self.path, index=False)

    def delete_order(self, id_pesanan: str, timestamp: str | None = None) -> int:
        """Hapus PERMANEN baris pesanan dari CSV. Mengembalikan jumlah baris yang dihapus."""
        with _LOCK:
            df = self.get_all()
            cocok = df["id_pesanan"].str.strip().str.upper() == str(id_pesanan).strip().upper()
            if timestamp is not None:
                cocok &= df["timestamp"].astype(str) == str(timestamp)
            n = int(cocok.sum())
            if n:
                df[~cocok].to_csv(self.path, index=False)
            return n


# --------------------------------------------------------------------------- #

def get_db(secrets, data_dir: Path):
    """Pilih backend Google Sheets atau Local CSV."""

    try:
        sa = secrets.get("gcp_service_account")
        sheets = secrets.get("sheets", {})

        spreadsheet_id = sheets.get("spreadsheet_id")

        if sa and spreadsheet_id:
            return SheetsDB(
                dict(sa),
                spreadsheet_id,
                sheets.get("worksheet", "Orders")
            )

    except Exception as e:
        print(f"Gagal membaca konfigurasi Google Sheets: {e}")

    return LocalDB(Path(data_dir) / "orders_local.csv")

