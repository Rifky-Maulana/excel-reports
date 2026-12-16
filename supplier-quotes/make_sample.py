"""Make the fictional sample input: a request for quotation and five supplier quotes.

Every supplier answers in its own way (Indonesian or English, per pack or per piece, with or without PPN,
CSV, several sheets, a price typed per piece next to a pack unit...). Everything here is made up.
The true net price per base unit is written to a separate truth file, used only to test build.py.

    python supplier-quotes/make_sample.py
"""
import csv
import json
from datetime import date
from pathlib import Path

import numpy as np
from openpyxl import Workbook
from openpyxl.styles import Font

HERE = Path(__file__).resolve().parent
OUT = HERE / "sample" / "input"
QUOTE_DATE = date(2026, 12, 10)
rng = np.random.default_rng(11)

# code, name, base unit, quantity, typical net price per base unit (Rp)
ITEMS = [
    ("PK-01", "Paper cup 8 oz", "pcs", 6000, 450),
    ("PK-02", "Paper cup 12 oz", "pcs", 8000, 600),
    ("PK-03", "Paper cup 16 oz", "pcs", 5000, 750),
    ("PK-04", "Lid for paper cup 8 oz", "pcs", 6000, 250),
    ("PK-05", "Lid for paper cup 12-16 oz", "pcs", 13000, 300),
    ("PK-06", "Plastic cup 16 oz", "pcs", 7000, 550),
    ("PK-07", "Paper straw", "pcs", 15000, 150),
    ("PK-08", "Wooden stirrer", "pcs", 10000, 60),
    ("PK-09", "Kraft paper bag small", "pcs", 3000, 900),
    ("PK-10", "Kraft paper bag medium", "pcs", 2000, 1300),
    ("PK-11", "Takeaway food box", "pcs", 2500, 1800),
    ("PK-12", "Napkin", "pcs", 20000, 35),
    ("PK-13", "Cup sleeve", "pcs", 6000, 350),
    ("PK-14", "Cup carrier 2 slot", "pcs", 1500, 1200),
    ("PT-01", "Sugar stick 8 g", "pcs", 12000, 180),
    ("PT-02", "Granulated sugar", "kg", 150, 17500),
    ("PT-03", "UHT full cream milk", "L", 900, 19500),
    ("PT-04", "Non-dairy creamer", "kg", 60, 52000),
    ("PT-05", "Coffee beans house blend", "kg", 80, 210000),
    ("PT-06", "Vanilla syrup 750 ml", "bottle", 48, 95000),
    ("CL-01", "Dish soap", "L", 60, 17000),
    ("CL-02", "Kitchen tissue roll", "roll", 400, 4500),
    ("CL-03", "Disposable gloves", "pcs", 4000, 450),
    ("CL-04", "Trash bag large", "pcs", 1500, 800),
]
CODE = {i[0]: i for i in ITEMS}
VAT = 0.11


def price(code, level, spread=0.06):
    """Net price per base unit for one supplier: its general level times a little item noise."""
    return CODE[code][4] * level * rng.uniform(1 - spread, 1 + spread)


def rp(v, step=50):
    return int(round(v / step) * step)


truth = {}  # (supplier, code) -> net price per base unit, as the buyer should end up reading it


def note(supplier, code, net_per_base):
    truth[f"{supplier}|{code}"] = round(net_per_base, 4)


# ---------- Supplier A: packaging specialist, Indonesian, codes, pack + "Isi", excl. PPN, discounts ----------
def supplier_a():
    wb = Workbook()
    ws = wb.active
    ws.title = "Penawaran"
    ws.append(["PENAWARAN HARGA"])
    ws["A1"].font = Font(bold=True, size=14)
    ws.append(["Kepada: Bagian Pembelian"])
    ws.append([f"Tanggal: {QUOTE_DATE:%d/%m/%Y}"])
    ws.append(["Berlaku sampai: 31/12/2026"])
    ws.append([])
    ws.append(["No", "Kode", "Nama Barang", "Satuan", "Isi", "Harga Satuan", "Disc (%)"])
    rows = [("PK-01", "Pack", 50), ("PK-02", "Pack", 50), ("PK-03", "Pack", 50), ("PK-04", "Pack", 100),
            ("PK-05", "Pack", 100), ("PK-06", "Dus", 1000), ("PK-07", "Pack", 100), ("PK-08", "Pack", 500),
            ("PK-09", "Pack", 50), ("PK-10", "Pack", 50), ("PK-11", "Dus", 300), ("PK-13", "Pack", 100),
            ("PK-14", "Pack", 50)]
    for n, (code, unit, isi) in enumerate(rows, 1):
        net = price(code, 0.93)
        disc = 5 if code in ("PK-02", "PK-05", "PK-07") else 0
        list_price = rp(net * isi / (1 - disc / 100), 100)
        ws.append([n, code, CODE[code][1], unit, isi, list_price, disc or None])
        note("Supplier A", code, list_price * (1 - disc / 100) / isi)
    ws.append([])
    ws.append(["Harga belum termasuk PPN"])
    ws.append(["Ongkos kirim: Rp 150.000 per pengiriman"])
    ws.append(["Pembayaran: 30 hari setelah barang diterima"])
    ws.append(["Waktu pengiriman: 3 hari kerja"])
    wb.save(OUT / "Penawaran Harga - Supplier A.xlsx")


# ---------- Supplier B: wholesaler, English, no codes, UOM text, incl. VAT, lead time + MOQ, one price per piece ----------
def supplier_b():
    wb = Workbook()
    ws = wb.active
    ws.title = "Quotation"
    ws.append(["QUOTATION"])
    ws["A1"].font = Font(bold=True, size=14)
    ws.append(["Valid until: 20 Dec 2026"])
    ws.append(["Prices include VAT"])
    ws.append(["Payment terms: cash on delivery"])
    ws.append(["Delivery: free"])
    ws.append([])
    ws.append(["Item", "Description", "UOM", "Unit Price", "Lead time (days)", "MOQ"])
    rows = [
        ("PK-01", "PAPER CUP 8OZ WHITE", "pack of 50", 50, 2, None),
        ("PK-02", "PAPER CUP 12OZ WHITE", "pack of 50", 50, 2, None),
        ("PK-03", "PAPER CUP 16OZ WHITE", "carton (20x50)", 1000, 2, None),
        ("PK-04", "LID FOR CUP 8 OZ", "pack of 100", 100, 2, None),
        ("PK-06", "PLASTIC CUP PP 16 OZ", "carton 1,000 pcs", 1000, 2, "10 carton"),
        ("PK-07", "PAPER STRAW 6MM", "pack of 100", 100, 2, None),          # price typed per piece (error)
        ("PK-09", "KRAFT BAG SMALL", "pack of 50", 50, 2, None),
        ("PK-10", "KRAFT BAG MEDIUM", "pack of 50", 50, 2, None),
        ("PK-12", "NAPKIN 2 PLY", "pack of 500", 500, 2, None),
        ("PK-13", "CUP SLEEVE KRAFT", "pack of 100", 100, 2, None),
        ("PT-01", "SUGAR STICK 8 G", "box of 200", 200, 2, None),
        ("PT-02", "GRANULATED SUGAR", "bag 1 kg", 1, 2, None),
        ("PT-03", "UHT FULL CREAM MILK", "carton 12 x 1 L", 12, 2, None),
        ("PT-04", "NON DAIRY CREAMER", "bag 1 kg", 1, 2, None),
        ("PT-06", "VANILLA SYRUP 750 ML", "bottle", 1, 7, None),
        ("CL-01", "DISH SOAP", "jerry can 5 L", 5, 2, None),
        ("CL-02", "KITCHEN TISSUE ROLL", "pack of 2 rolls", 2, 2, None),
        ("CL-03", "DISPOSABLE GLOVES", "box 100 pcs", 100, 2, None),
        ("CL-04", "GARBAGE BAG BLACK LARGE", "pack of 10", 10, 2, None),
        ("XX-01", "CUP HOLDER 4 SLOT", "pack of 50", 50, 2, None),           # not requested
    ]
    for n, (code, desc, uom, factor, lead, moq) in enumerate(rows, 1):
        if code == "XX-01":
            ws.append([f"B-{n:03d}", desc, uom, 95000, lead, moq])
            continue
        # PK-06: cheapest per piece, but only sold from 10 cartons (more than the 7,000 needed)
        net = price(code, 0.80 if code == "PK-06" else 1.0)
        gross_per_unit = rp(net * factor * (1 + VAT), 100)
        if code == "PK-07":
            gross_per_unit = rp(net * (1 + VAT), 10)  # per piece, though the UOM says pack of 100
            note("Supplier B", code, gross_per_unit / (1 + VAT) / factor)
        else:
            note("Supplier B", code, gross_per_unit / (1 + VAT) / factor)
        ws.append([f"B-{n:03d}", desc, uom, gross_per_unit, lead, moq])
    wb.save(OUT / "quotation_supplierB_dec2026.xlsx")


# ---------- Supplier C: pantry distributor, CSV with ; and Indonesian numbers, PPN as an amount column ----------
def supplier_c():
    rows = [
        ("PT-01", "Gula stik 8 gr", "dus isi 500", 500),
        ("PT-02", "Gula pasir 500 gr", "pak", 0.5),
        ("PT-03", "Susu UHT full cream 1 liter", "karton isi 12", 12),
        ("PT-04", "Krimer nabati 500 gr", "pak", 0.5),
        ("PT-05", "Biji kopi house blend 1 kg", "pak", 1),
        ("PT-06", "Sirup vanila 750 ml", "botol", 1),
        ("CL-01", "Sabun cuci piring 800 ml", "pouch", 0.8),
        ("CL-02", "Tisu dapur gulung", "roll", 1),
    ]
    path = OUT / "SUPPLIER C harga.csv"
    with path.open("w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f, delimiter=";")
        w.writerow(["kode_barang", "nama", "satuan", "harga", "ppn"])
        for code, name, unit, factor in rows:
            net = price(code, 0.9)
            unit_price = rp(net * factor, 100)
            ppn = round(unit_price * VAT)
            fmt = lambda v: f"{v:,.2f}".replace(",", "#").replace(".", ",").replace("#", ".")  # noqa: E731
            w.writerow(["", name, unit, fmt(unit_price), fmt(ppn)])
            note("Supplier C", code, unit_price / factor)
        w.writerow(["ONGKIR", "", "", "75.000,00", ""])


# ---------- Supplier D: carton supplier, pack as "20 x 50", minimum order, slow on some items ----------
def supplier_d():
    wb = Workbook()
    ws = wb.active
    ws.title = "Daftar Harga"
    ws.append(["DAFTAR HARGA KEMASAN"])
    ws["A1"].font = Font(bold=True, size=14)
    ws.append(["Harga franco gudang pembeli, belum PPN"])
    ws.append(["Biaya kirim Rp 100.000"])
    ws.append(["TOP 14 hari"])
    ws.append([])
    ws.append(["Kode Brg", "Nama", "Kemasan", "Harga/Kemasan", "Min. Order", "Estimasi Kirim (hari)"])
    rows = [("PK-01", "20 x 50 pcs", 1000, "2 ktn", 5), ("PK-02", "20 x 50 pcs", 1000, "2 ktn", 5),
            ("PK-03", "20 x 50 pcs", 1000, "2 ktn", 5), ("PK-05", "10 x 100 pcs", 1000, "5 ktn", 5),
            ("PK-06", "1000 pcs", 1000, None, 5), ("PK-11", "300 pcs", 300, None, 12),
            ("PK-12", "40 x 500 lembar", 20000, None, 5), ("PK-14", "200 pcs", 200, None, 12)]
    for code, kem, factor, moq, lead in rows:
        net = price(code, 0.86)
        unit_price = rp(net * factor, 500)
        ws.append([code, CODE[code][1].upper(), kem, unit_price, moq, lead])
        note("Supplier D", code, unit_price / factor)
    wb.save(OUT / "Supplier D - Daftar Harga.xlsx")


# ---------- Supplier E: everything on two sheets, higher prices, free delivery above a threshold ----------
def supplier_e():
    wb = Workbook()
    pack = wb.active
    pack.title = "Packaging"
    pantry = wb.create_sheet("Pantry & Cleaning")
    for ws in (pack, pantry):
        ws.append(["Supplier E quotation", None, None, None])
        ws.append(["Prices exclude VAT. Delivery Rp 250,000, free for orders from Rp 5,000,000."])
        ws.append(["Payment: 14 days. Lead time: 2 days. Valid until 15 Jan 2027."])
        ws.append([])
        ws.append(["Code", "Product", "Unit", "Price"])
    units = {"pcs": ("per 100 pcs", 100), "kg": ("per kg", 1), "L": ("per liter", 1), "bottle": ("per bottle", 1),
             "roll": ("per roll", 1)}
    for code, name, base, _, _ in ITEMS:
        u, factor = units[base]
        if code == "PK-12":
            u, factor = "per 1,000 sheets", 1000
        net = price(code, 1.08)
        unit_price = rp(net * factor, 100)
        (pack if code.startswith("PK") else pantry).append([code, name, u, unit_price])
        note("Supplier E", code, unit_price / factor)
    wb.save(OUT / "SupplierE_quote.xlsx")


def write_request():
    wb = Workbook()
    ws = wb.active
    ws.title = "Request"
    ws.append(["Code", "Item", "Unit", "Qty", "Last price"])
    for code, name, unit, qty, base in ITEMS:
        ws.append([code, name, unit, qty, rp(base * rng.uniform(1.0, 1.12), 5 if base < 1000 else 100)])
    s = wb.create_sheet("Settings")
    s.append(["Setting", "Value"])
    s.append(["Comparison date", QUOTE_DATE])
    s.append(["Needed within (days)", 7])
    s.append(["PPN rate", 0.11])
    s["B2"].number_format = "dd/mm/yyyy"
    sup = wb.create_sheet("Suppliers")
    sup.append(["Supplier", "File name contains"])
    for k in "ABCDE":
        sup.append([f"Supplier {k}", f"Supplier {k}"])
    al = wb.create_sheet("Aliases")
    al.append(["Name used by a supplier", "Code"])
    for a, c in [("Gula pasir", "PT-02"), ("Susu UHT full cream", "PT-03"), ("Krimer nabati", "PT-04"),
                 ("Biji kopi house blend", "PT-05"), ("Sirup vanila 750 ml", "PT-06"), ("Sabun cuci piring", "CL-01"),
                 ("Tisu dapur gulung", "CL-02"), ("Gula stik 8 gr", "PT-01")]:
        al.append([a, c])
    wb.save(OUT / "request.xlsx")


def main():
    OUT.mkdir(parents=True, exist_ok=True)
    for f in OUT.iterdir():
        f.unlink()
    write_request()
    supplier_a(); supplier_b(); supplier_c(); supplier_d(); supplier_e()  # noqa: E702
    (HERE / "sample" / "truth.json").write_text(json.dumps(truth, indent=1), encoding="utf-8")
    print(f"Wrote {len(list(OUT.iterdir()))} files to {OUT}")


if __name__ == "__main__":
    main()
