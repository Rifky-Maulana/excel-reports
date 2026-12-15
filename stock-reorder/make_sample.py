"""Make the fictional sample input: a master file and one stock file per warehouse per month.

Each warehouse keeps its file its own way (different headers, text numbers, title rows, typos),
the way real branch files tend to look. Everything here is made up.

    python stock-reorder/make_sample.py
"""
from datetime import date, timedelta
from pathlib import Path

import numpy as np
from openpyxl import Workbook
from openpyxl.styles import Font

OUT = Path(__file__).resolve().parent / "sample" / "input"
START, END = date(2026, 9, 1), date(2026, 11, 30)
OPENING_DATE = START - timedelta(days=1)
MONTHS = {9: "Sep", 10: "Oct", 11: "Nov"}
rng = np.random.default_rng(7)

# code, name, unit, pack, unit cost (Rp), lead days, longest lead days, base daily use
PRODUCTS = [
    ("SKU-101", "Dish soap 800 ml", "pcs", 12, 14500, 4, 7, 30),
    ("SKU-102", "Laundry detergent 1 kg", "pcs", 12, 23500, 4, 7, 34),
    ("SKU-103", "Floor cleaner 800 ml", "pcs", 12, 16000, 5, 8, 18),
    ("SKU-104", "Hand soap 400 ml", "pcs", 24, 12500, 5, 8, 14),
    ("SKU-105", "Toilet cleaner 750 ml", "pcs", 12, 18000, 5, 9, 11),
    ("SKU-106", "Glass cleaner 500 ml", "pcs", 12, 15500, 7, 12, 6),
    ("SKU-107", "Fabric softener 900 ml", "pcs", 12, 19000, 4, 7, 22),
    ("SKU-108", "Bleach 1 L", "pcs", 12, 11000, 6, 10, 9),
    ("SKU-109", "Kitchen towel 2 rolls", "pack", 24, 17500, 6, 9, 13),
    ("SKU-110", "Toilet paper 10 rolls", "pack", 6, 42000, 3, 5, 26),
    ("SKU-111", "Trash bags 30 pcs", "pack", 24, 13500, 7, 11, 15),
    ("SKU-112", "Sponge 3 pcs", "pack", 48, 9000, 8, 14, 17),
    ("SKU-113", "Mop refill", "pcs", 12, 27000, 10, 18, 4),
    ("SKU-114", "Broom", "pcs", 6, 32000, 10, 16, 3),
    ("SKU-115", "Plastic bucket 12 L", "pcs", 6, 29000, 9, 15, 3),
    ("SKU-116", "Rubber gloves M", "pair", 24, 11500, 8, 13, 8),
    ("SKU-117", "Air freshener 300 ml", "pcs", 12, 24500, 6, 10, 10),
    ("SKU-118", "Insect spray 600 ml", "pcs", 12, 38000, 6, 11, 9),
    ("SKU-119", "Mosquito coils 10 pcs", "box", 24, 8500, 5, 8, 20),
    ("SKU-120", "Shampoo 340 ml", "pcs", 12, 26000, 5, 8, 16),
    ("SKU-121", "Body wash 450 ml", "pcs", 12, 28500, 5, 8, 14),
    ("SKU-122", "Toothpaste 190 g", "pcs", 24, 15000, 4, 6, 24),
    ("SKU-123", "Toothbrush 3 pcs", "pack", 24, 21000, 7, 12, 8),
    ("SKU-124", "Baby wipes 50 pcs", "pack", 24, 16500, 6, 9, 12),
    ("SKU-125", "Tissue box 250 sheets", "box", 12, 19500, 4, 7, 19),
    ("SKU-126", "Aluminium foil 8 m", "roll", 12, 22000, 9, 15, 4),
    ("SKU-127", "Cling wrap 30 m", "roll", 12, 25000, 9, 15, 5),
    ("SKU-128", "Food container 1 L", "pcs", 24, 18500, 10, 18, 6),
    ("SKU-129", "LED bulb 9 W", "pcs", 24, 21500, 12, 21, 7),
    ("SKU-130", "AA batteries 4 pcs", "pack", 24, 31000, 8, 14, 9),
]
# name, code, size factor
BRANCHES = [("Jakarta", "JKT", 1.0), ("Surabaya", "SBY", 0.7), ("Medan", "MDN", 0.5), ("Makassar", "MKS", 0.35)]


def days():
    d = START
    while d <= END:
        yield d
        d += timedelta(days=1)


def simulate(branch_factor):
    """Daily receipts and dispatches for one warehouse. Sundays closed. The branch's own ordering
    habit is deliberately uneven, so some items run out and others pile up."""
    opening, rows = {}, []
    for code, _, _, pack, _, lead, max_lead, base in PRODUCTS:
        lam = base * branch_factor * rng.uniform(0.7, 1.3)
        stock = int(lam * rng.uniform(6, 30))
        opening[code] = stock
        reorder_at = lam * lead * rng.uniform(2.0, 5.0)
        order_size = max(pack, int(round(lam * rng.uniform(14, 50) / pack)) * pack)
        arriving = {}
        promo = rng.random() < 0.25
        stuck = rng.random() < 0.15
        for d in days():
            if d in arriving:
                q = arriving.pop(d)
                if d.weekday() == 6:
                    arriving[d + timedelta(days=1)] = arriving.get(d + timedelta(days=1), 0) + q
                else:
                    stock += q
                    rows.append((d, code, q, 0))
            if d.weekday() == 6:
                continue
            mult = 1.25 if d.weekday() == 0 else 1.0
            if promo and date(2026, 10, 10) <= d <= date(2026, 10, 24):
                mult *= 2.2
            want = rng.poisson(lam * 7 / 6 * mult * rng.gamma(4, 0.25))
            out = min(want, stock)
            stock -= out
            if out:
                rows.append((d, code, 0, out))
            if stock < reorder_at and not arriving:
                eta = d + timedelta(days=int(rng.integers(lead, max_lead + 1)))
                if stuck and d >= date(2026, 11, 1):  # supplier shipment held up
                    eta += timedelta(days=30)
                arriving[eta] = order_size
    rows.sort(key=lambda r: (r[0], r[1]))
    return opening, rows


def text_num(n):
    """Number typed as text with an Indonesian thousands dot, e.g. '1.200'."""
    return f"{n:,}".replace(",", ".")


def write_jakarta(path, rows, names):
    wb = Workbook()
    ws = wb.active
    ws.title = "Mutasi"
    ws.append(["Tanggal", "Kode Barang", "Nama Barang", "Masuk", "Keluar"])
    dup = set(rng.choice(len(rows), size=2, replace=False).tolist())
    for i, (d, code, qi, qo) in enumerate(rows):
        line = [d, code, names[code], qi or None, qo or None]
        ws.append(line)
        if i in dup:  # pasted twice
            ws.append(line)
    for c in ws["A"][1:]:
        c.number_format = "dd/mm/yyyy"
    wb.save(path)


def write_surabaya(path, rows, names):
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws.append(["Date", "SKU", "Description", "In", "Out"])
    for d, code, qi, qo in rows:
        ws.append([d.strftime("%d/%m/%Y"), code.lower() + " ", names[code].upper(),
                   text_num(qi) if qi else "", text_num(qo) if qo else ""])
    wb.save(path)


def write_medan(path, rows, names, month):
    wb = Workbook()
    ws = wb.active
    ws.title = "Laporan"
    ws.append(["LAPORAN MUTASI STOK"])
    ws.append(["Gudang Medan"])
    ws.append([f"Periode: {MONTHS[month]} 2026"])
    ws.append([])
    ws.append(["Tgl", "Kode", "Barang", "Qty", "Tipe"])
    ws["A1"].font = Font(bold=True, size=14)
    week = None
    total = 0
    for d, code, qi, qo in rows:
        w = d.isocalendar()[1]
        if week is not None and w != week:
            ws.append([])
        week = w
        q, kind = (qi, "MASUK") if qi else (qo, "KELUAR")
        total += q
        ws.append([d, code, names[code], q, kind])
        ws.cell(ws.max_row, 1).number_format = "d-mmm-yy"
    ws.append([])
    ws.append(["TOTAL", None, None, total, None])
    wb.save(path)


def write_makassar(path, rows, names, month):
    wb = Workbook()
    ws = wb.active
    ws.title = "data"
    ws.append(["tanggal transaksi", "kode", "nama", "qty masuk", "qty keluar"])
    picks = rng.choice(len(rows), size=6, replace=False).tolist()
    typo, neg, empty = set(picks[:2]), set(picks[2:3]), set(picks[3:4])
    wrong_year = picks[4]
    for i, (d, code, qi, qo) in enumerate(rows):
        if i == wrong_year:
            d = d.replace(year=2025)
        c = code.replace("1", "l", 1) if i in typo else code  # 'SKU-l05' typed with a letter l
        qo_cell = qo or None
        if i in neg and qo:
            ws.append([d, c, names[code].lower(), None, None])
            ws.append([d, c, names[code].lower(), None, -max(1, qo // 4)])  # a return typed as negative
            ws.append([d, c, names[code].lower(), qi or None, qo_cell])
            continue
        if i in empty:
            ws.append([d, c, names[code].lower(), None, None])
            continue
        ws.append([d, c, names[code].lower(), qi or None, qo_cell])
    for c in ws["A"][1:]:
        c.number_format = "yyyy-mm-dd"
    wb.save(path)


def write_master(path, openings):
    wb = Workbook()
    ws = wb.active
    ws.title = "Products"
    ws.append(["SKU", "Product", "Unit", "Pack size", "Unit cost", "Lead days", "Longest lead days"])
    for code, name, unit, pack, cost, lead, max_lead, _ in PRODUCTS:
        ws.append([code, name, unit, pack, cost, lead, max_lead])
    ws2 = wb.create_sheet("Branches")
    ws2.append(["Branch", "Code"])
    for name, code, _ in BRANCHES:
        ws2.append([name, code])
    ws3 = wb.create_sheet("Opening stock")
    ws3.append(["Date", "Branch", "SKU", "Qty"])
    for branch, op in openings.items():
        for code, q in op.items():
            ws3.append([OPENING_DATE, branch, code, q])
    for c in ws3["A"][1:]:
        c.number_format = "dd/mm/yyyy"
    wb.save(path)


def main():
    OUT.mkdir(parents=True, exist_ok=True)
    for f in OUT.glob("*.xlsx"):
        f.unlink()
    names = {p[0]: p[1] for p in PRODUCTS}
    openings = {}
    for branch, code, factor in BRANCHES:
        opening, rows = simulate(factor)
        openings[branch] = opening
        for m, mon in MONTHS.items():
            part = [r for r in rows if r[0].month == m]
            if branch == "Jakarta":
                write_jakarta(OUT / f"Mutasi Stok JKT {mon} 2026.xlsx", part, names)
            elif branch == "Surabaya":
                write_surabaya(OUT / f"surabaya_stock_{m:02d}-2026.xlsx", part, names)
            elif branch == "Medan":
                write_medan(OUT / f"LAPORAN STOK MEDAN {mon.upper()}.xlsx", part, names, m)
            else:
                write_makassar(OUT / f"stok mks {mon.lower()}.xlsx", part, names, m)
    write_master(OUT / "master.xlsx", openings)
    print(f"Wrote {len(list(OUT.glob('*.xlsx')))} files to {OUT}")


if __name__ == "__main__":
    main()
