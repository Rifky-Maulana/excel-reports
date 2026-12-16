"""Make the fictional sample input: one data file of a small wooden furniture workshop.

Products with their selling price and labour hours, the recipe (materials per product), the material list,
six months of purchase prices and the monthly costs. Everything here is made up.

    python product-costing/make_sample.py
"""
from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font

HERE = Path(__file__).resolve().parent
OUT = HERE / "sample" / "input" / "costing-data.xlsx"

# code, name, unit, prices over time as (date, price)
MATERIALS = [
    ("M01", "Teak wood, grade B", "m³", [(date(2026, 6, 8), 14_500_000), (date(2026, 9, 14), 15_100_000),
                                          (date(2026, 11, 23), 16_250_000)]),
    ("M02", "Mahogany wood", "m³", [(date(2026, 6, 8), 6_800_000), (date(2026, 11, 9), 7_150_000)]),
    ("M03", "Plywood 18 mm", "sheet", [(date(2026, 6, 15), 285_000), (date(2026, 9, 21), 296_000),
                                      (date(2026, 12, 7), 305_000)]),
    ("M04", "Plywood 12 mm", "sheet", [(date(2026, 6, 15), 215_000), (date(2026, 12, 7), 226_000)]),
    ("M05", "HPL sheet", "sheet", [(date(2026, 6, 15), 165_000), (date(2026, 10, 12), 168_000)]),
    ("M06", "Wood glue", "kg", [(date(2026, 6, 22), 38_000), (date(2026, 10, 5), 41_000)]),
    ("M07", "Contact glue", "kg", [(date(2026, 6, 22), 62_000)]),
    ("M08", "Wood screw 4 cm", "pcs", [(date(2026, 6, 22), 180), (date(2026, 11, 2), 190)]),
    ("M09", "Wood dowel 8 mm", "pcs", [(date(2026, 6, 22), 150)]),
    ("M10", "Cabinet hinge", "pcs", [(date(2026, 6, 29), 14_000), (date(2026, 11, 2), 15_500)]),
    ("M11", "Drawer slide 45 cm", "pair", [(date(2026, 6, 29), 48_000), (date(2026, 11, 2), 52_000)]),
    ("M12", "Handle", "pcs", [(date(2026, 6, 29), 16_000)]),
    ("M13", "Sandpaper", "sheet", [(date(2026, 7, 6), 3_500)]),
    ("M14", "Wood filler", "kg", [(date(2026, 7, 6), 46_000)]),
    ("M15", "Sanding sealer", "L", [(date(2026, 7, 6), 78_000), (date(2026, 11, 16), 86_000)]),
    ("M16", "Top coat", "L", [(date(2026, 7, 6), 98_000), (date(2026, 11, 16), 109_000)]),
    ("M17", "Thinner", "L", [(date(2026, 7, 6), 28_000), (date(2026, 11, 16), 30_000)]),
    ("M18", "Seat foam 3 cm", "pcs", [(date(2026, 7, 13), 38_000)]),
    ("M19", "Upholstery fabric", "m", [(date(2026, 7, 13), 72_000), (date(2026, 10, 19), 76_000)]),
    ("M20", "Carton box", "pcs", [(date(2026, 7, 13), 42_000), (date(2026, 12, 7), 45_000)]),
    ("M21", "Bubble wrap", "m", [(date(2026, 7, 13), 6_500)]),
    ("M22", "Rubber feet", "pcs", [(date(2026, 7, 13), 2_500)]),
]

GROUP = {"M01": "Wood", "M02": "Wood", "M03": "Panels", "M04": "Panels", "M05": "Panels",
         "M06": "Glue and fasteners", "M07": "Glue and fasteners", "M08": "Glue and fasteners",
         "M09": "Glue and fasteners", "M10": "Hardware", "M11": "Hardware", "M12": "Hardware", "M22": "Hardware",
         "M13": "Finishing", "M14": "Finishing", "M15": "Finishing", "M16": "Finishing", "M17": "Finishing",
         "M18": "Upholstery", "M19": "Upholstery", "M20": "Packaging", "M21": "Packaging"}

# code, name, selling price, labour hours per unit
PRODUCTS = [
    ("KR-01", "Teak dining chair", 1_750_000, 9.0),
    ("KR-02", "Teak bar stool", 1_450_000, 7.5),
    ("MJ-01", "Teak dining table 150 cm", 5_900_000, 20.0),
    ("MJ-02", "Mahogany coffee table", 1_450_000, 8.0),
    ("MJ-03", "Plywood study desk", 1_850_000, 9.0),
    ("RK-01", "Plywood bookcase", 1_950_000, 8.0),
    ("LM-01", "Two-door wardrobe", 4_750_000, 18.0),
    ("NK-01", "Mahogany bedside table", 1_150_000, 6.0),
]

FINISH = [("M13", 3, 0), ("M14", 0.05, 0), ("M15", 0.15, 0.10), ("M16", 0.20, 0.10), ("M17", 0.20, 0.10)]
PACK = [("M20", 1, 0), ("M21", 2, 0)]

# product -> (material, qty per unit, waste)
RECIPES = {
    "KR-01": [("M01", 0.032, 0.30), ("M09", 8, 0.05), ("M08", 12, 0.05), ("M06", 0.08, 0.05), *FINISH,
              ("M18", 1, 0), ("M19", 0.6, 0.10), ("M22", 4, 0), ("M21", 2, 0)],
    "KR-02": [("M01", 0.026, 0.30), ("M09", 8, 0.05), ("M08", 10, 0.05), ("M06", 0.07, 0.05), *FINISH,
              ("M18", 1, 0), ("M19", 0.4, 0.10), ("M22", 4, 0), ("M21", 2, 0)],
    "MJ-01": [("M01", 0.115, 0.30), ("M09", 16, 0.05), ("M08", 24, 0.05), ("M06", 0.25, 0.05),
              ("M13", 8, 0), ("M14", 0.15, 0), ("M15", 0.6, 0.10), ("M16", 0.8, 0.10), ("M17", 0.8, 0.10),
              ("M22", 4, 0), ("M20", 1, 0), ("M21", 6, 0)],
    "MJ-02": [("M02", 0.045, 0.25), ("M09", 8, 0.05), ("M08", 12, 0.05), ("M06", 0.1, 0.05), *FINISH,
              ("M22", 4, 0), *PACK],
    "MJ-03": [("M03", 1.3, 0.12), ("M05", 1.3, 0.12), ("M07", 0.5, 0.05), ("M08", 30, 0.05),
              ("M11", 1, 0), ("M12", 1, 0), ("M22", 4, 0), ("M20", 1, 0), ("M21", 3, 0)],
    "RK-01": [("M03", 1.6, 0.12), ("M05", 1.6, 0.12), ("M07", 0.6, 0.05), ("M08", 36, 0.05),
              ("M22", 4, 0), ("M20", 1, 0), ("M21", 3, 0)],
    "LM-01": [("M03", 3.2, 0.12), ("M04", 1.0, 0.12), ("M05", 4.4, 0.12), ("M07", 1.6, 0.05), ("M08", 60, 0.05),
              ("M10", 4, 0), ("M12", 2, 0), ("M22", 4, 0), ("M20", 2, 0), ("M21", 6, 0)],
    "NK-01": [("M02", 0.035, 0.25), ("M09", 8, 0.05), ("M08", 10, 0.05), ("M06", 0.08, 0.05), *FINISH,
              ("M11", 1, 0), ("M12", 1, 0), ("M22", 4, 0), *PACK],
}

# monthly costs: item, type, amount
COSTS = [
    ("Craftsmen wages (8 people)", "Labour", 30_400_000),
    ("Workshop rent", "Overhead", 6_000_000),
    ("Electricity", "Overhead", 4_200_000),
    ("Supervisor salary", "Overhead", 5_500_000),
    ("Machine depreciation", "Overhead", 2_500_000),
    ("Blades, bits and machine upkeep", "Overhead", 1_200_000),
    ("Other workshop costs", "Overhead", 1_600_000),
]
SETTINGS = [
    ("Productive hours per month", 1_100),
    ("Target margin", 0.30),
    ("Compare with prices on", date(2026, 7, 31)),
]


def bold_header(ws):
    for c in ws[1]:
        c.font = Font(bold=True)


def main():
    wb = Workbook()
    ws = wb.active
    ws.title = "Products"
    ws.append(["Code", "Product", "Selling price", "Labour hours"])
    for p in PRODUCTS:
        ws.append(list(p))
    bold_header(ws)

    ws = wb.create_sheet("Recipes")
    ws.append(["Product", "Material", "Qty per unit", "Waste"])
    for prod, lines in RECIPES.items():
        for m, q, w in lines:
            ws.append([prod, m, q, w])
    bold_header(ws)

    ws = wb.create_sheet("Materials")
    ws.append(["Code", "Material", "Group", "Unit"])
    for code, name, unit, _ in MATERIALS:
        ws.append([code, name, GROUP[code], unit])
    bold_header(ws)

    ws = wb.create_sheet("Prices")
    ws.append(["Date", "Material", "Price", "Note"])
    rows = sorted((d, code, p) for code, _, _, hist in MATERIALS for d, p in hist)
    for d, code, p in rows:
        ws.append([d, code, p, "Invoice"])
        ws.cell(ws.max_row, 1).number_format = "dd/mm/yyyy"
    bold_header(ws)

    ws = wb.create_sheet("Costs")
    ws.append(["Cost", "Type", "Per month"])
    for c in COSTS:
        ws.append(list(c))
    bold_header(ws)

    ws = wb.create_sheet("Settings")
    ws.append(["Setting", "Value"])
    for k, v in SETTINGS:
        ws.append([k, v])
    ws["B4"].number_format = "dd/mm/yyyy"
    bold_header(ws)

    OUT.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT)
    print(f"wrote {OUT}")


if __name__ == "__main__":
    main()
