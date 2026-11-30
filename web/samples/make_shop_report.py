"""Writes samples/shop-report.xlsx: a made-up shop PO report in the same layout as the real one
(title rows, report date, headers split across two rows, category rows, subtotal rows).
Run from the repo root: python web/samples/make_shop_report.py"""
from pathlib import Path
import sys

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / "converter"))
from accurate5_converter.xlsxio import write_xlsx  # noqa: E402

E = ""
ROWS = [
    ["TOKO CONTOH", E, E, E, E, E, E, E],
    ["ORDER SPARE PART (DATA CONTOH)", E, E, E, E, E, E, E],
    ["Per Tgl. 15 Nov 2026", E, E, E, E, E, E, E],
    ["Filter berdasarkan :Reorder Qty, Nama Kategori Barang Item", E, E, E, E, E, E, E],
    [E, E, E, E, E, E, E, "Reorder Qty"],
    [E, E, "No. Item", "Keterangan Item", E, "Quantity", E, E],
    [E, "REM", E],
    [E, E, "SP-BRK-001", "KAMPAS REM DEPAN TIPE A (CONTOH)", E, 4, E, 2],
    [E, E, "SP-BRK-002", "KAMPAS REM BELAKANG TIPE A (CONTOH)", E, 0, E, 3],
    [E, E, "SP-BRK-007", "MASTER REM ATAS TIPE B (CONTOH)", E, 2, E, 0],
    [E, E, "SP-BRK-012", "SELANG REM 45CM (CONTOH)", E, 6, E, 1],
    [E, E, "4", E, E, E, E, 6],
    [E, "KAKI-KAKI", E],
    [E, E, "SP-SUS-003", "TIE ROD END KIRI TIPE C (CONTOH)", E, 3, E, 0],
    [E, E, "SP-SUS-004", "TIE ROD END KANAN TIPE C (CONTOH)", E, 3, E, 1],
    [E, E, "SP-SUS-010", "BALL JOINT BAWAH TIPE D (CONTOH)", E, 1, E, 4],
    [E, E, "SP-SUS-021", "KARET STABILIZER (CONTOH)", E, 10, E, 0],
    [E, E, "4", E, E, E, E, 5],
]

if __name__ == "__main__":
    out = Path(__file__).resolve().parent / "shop-report.xlsx"
    write_xlsx(out, {"Sheet1": ROWS})
    print(f"Wrote {out}")
