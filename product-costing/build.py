"""Product costing: turn a plain list of products, recipes, material prices and monthly costs into an Excel
costing system. The workbook calculates by itself with formulas (Excel 2016 or newer): add a new price, product
or cost and every HPP, margin and warning updates.

    python product-costing/build.py product-costing/sample/input -o "Product costing.xlsx"

Input: one workbook with sheets Products, Recipes, Materials, Prices and Costs (Settings is optional).
Column names may be in English or Indonesian. See README.md.
"""
import argparse
import math
import re
import sys
from datetime import date, datetime
from pathlib import Path

import xlsxwriter
from openpyxl import load_workbook
from xlsxwriter.utility import xl_col_to_name
from xlsxwriter.worksheet import Worksheet

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from common import xlstyle as X  # noqa: E402

DEFAULT_HOURS = 1000
DEFAULT_TARGET = 0.30
SPARE_PRODUCTS = 12     # empty rows on Summary for products added later
CARD_LINES = 30         # recipe lines shown on the cost card

SHEET = {  # role -> sheet names (lowercase)
    "products": {"products", "produk", "product"},
    "recipes": {"recipes", "resep", "recipe", "bom", "bill of materials"},
    "materials": {"materials", "bahan", "material", "bahan baku"},
    "prices": {"prices", "harga", "price", "harga bahan", "price log"},
    "costs": {"costs", "biaya", "cost", "biaya bulanan", "monthly costs"},
    "settings": {"settings", "pengaturan", "setting"},
}
HEAD = {  # role -> header words (lowercase, spaces collapsed)
    "code": {"code", "kode", "sku", "product code", "kode produk", "material code", "kode bahan"},
    "name": {"product", "produk", "name", "nama", "nama produk", "material", "bahan", "nama bahan", "item"},
    "price": {"selling price", "harga jual", "price", "harga"},
    "hours": {"labour hours", "labor hours", "jam kerja", "hours", "jam", "labour hours per unit"},
    "product": {"product", "produk", "kode produk", "product code"},
    "material": {"material", "bahan", "kode bahan", "material code"},
    "qty": {"qty per unit", "qty", "quantity", "jumlah", "pemakaian", "kebutuhan"},
    "waste": {"waste", "susut", "scrap", "sisa", "waste %", "susut %"},
    "group": {"group", "kelompok", "category", "kategori", "jenis"},
    "unit": {"unit", "satuan", "uom"},
    "date": {"date", "tanggal", "tgl"},
    "note": {"note", "keterangan", "catatan", "supplier"},
    "cost": {"cost", "biaya", "item", "nama biaya"},
    "type": {"type", "jenis", "tipe"},
    "amount": {"per month", "per bulan", "amount", "jumlah", "nilai", "biaya per bulan"},
}
TYPE_WORDS = {"labour": "Labour", "labor": "Labour", "tenaga kerja": "Labour", "upah": "Labour", "gaji": "Labour",
              "overhead": "Overhead", "bop": "Overhead", "overhead pabrik": "Overhead"}

RP = X.RUPIAH
QTY = "General"
PCT1 = "0.0%"
PCT_SIGNED = '+0.0%;-0.0%;0.0%'
HOURS_FMT = '#,##0.0'


class InputError(Exception):
    """A problem with the input files that the user can fix."""


# ---------- reading ----------

def key(v):
    return re.sub(r"\s+", " ", re.sub(r"[()\[\]._/:]", " ", str(v or ""))).strip().lower()


def to_num(v):
    if v is None or v == "":
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = re.sub(r"(?i)rp|idr|\s", "", str(v)).rstrip("%")
    if not s:
        return None
    if re.fullmatch(r"-?\d{1,3}(\.\d{3})+(,\d+)?", s) or re.fullmatch(r"-?\d+,\d+", s):
        s = s.replace(".", "").replace(",", ".")  # Indonesian: 1.234.567,5
    else:
        s = s.replace(",", "")
    try:
        return float(s)
    except ValueError:
        return None


def to_rate(v):
    """0.3, 30% and 30 all mean 30%."""
    n = to_num(v)
    if n is None:
        return 0.0
    return n / 100 if (isinstance(v, str) and "%" in v) or n > 1 else n


def to_date(v):
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, (int, float)) and 20000 < v < 80000:  # Excel serial
        return date.fromordinal(date(1899, 12, 30).toordinal() + int(v))
    s = str(v or "").strip()
    for fmt in ("%d/%m/%Y", "%d-%m-%Y", "%Y-%m-%d", "%d/%m/%y", "%d %b %Y", "%d %B %Y"):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            pass
    return None


def text(v):
    return re.sub(r"\s+", " ", str(v)).strip() if v is not None else ""


def table(ws, roles):
    """Rows of a sheet as dicts keyed by role. The header is the first row that names the first role."""
    rows = [list(r) for r in ws.iter_rows(values_only=True)]
    for i, row in enumerate(rows[:15]):
        heads = [key(c) for c in row]
        col = {}
        for role in roles:
            for j, h in enumerate(heads):
                if h in HEAD[role] and j not in col.values():
                    col[role] = j
                    break
        if roles[0] in col and len(col) >= min(2, len(roles)):
            out = []
            for k, r in enumerate(rows[i + 1:], start=i + 2):
                rec = {role: (r[j] if j < len(r) else None) for role, j in col.items()}
                if all(v in (None, "") for v in rec.values()):
                    continue
                rec["_row"] = k
                out.append(rec)
            return out
    raise InputError(f"Sheet '{ws.title}': no header row with {', '.join(r.title() for r in roles)}.")


def find_sheet(wb, role, required=True):
    for name in wb.sheetnames:
        if key(name) in SHEET[role]:
            return wb[name]
    if required:
        raise InputError(f"No '{role.title()}' sheet in the data file.")
    return None


def read_data(path):
    wb = load_workbook(path, data_only=True, read_only=True)
    issues = []

    mats, by_name = {}, {}
    for r in table(find_sheet(wb, "materials"), ["code", "name", "group", "unit"]):
        code = text(r.get("code")).upper()
        if not code:
            continue
        if code in mats:
            issues.append(("Materials", r["_row"], code, "Same code twice: first one kept"))
            continue
        mats[code] = {"code": code, "name": text(r.get("name")) or code, "group": text(r.get("group")) or "Other",
                      "unit": text(r.get("unit"))}
        by_name[mats[code]["name"].lower()] = code
    if not mats:
        raise InputError("The Materials sheet has no materials.")

    def mat_code(v):
        c = text(v).upper()
        return c if c in mats else by_name.get(text(v).lower(), c)

    prods = {}
    for r in table(find_sheet(wb, "products"), ["code", "name", "price", "hours"]):
        code = text(r.get("code")).upper()
        if not code:
            continue
        if code in prods:
            issues.append(("Products", r["_row"], code, "Same code twice: first one kept"))
            continue
        prods[code] = {"code": code, "name": text(r.get("name")) or code, "price": to_num(r.get("price")) or 0.0,
                       "hours": to_num(r.get("hours")) or 0.0}
    if not prods:
        raise InputError("The Products sheet has no products.")
    prod_by_name = {p["name"].lower(): c for c, p in prods.items()}

    recipes = []
    for r in table(find_sheet(wb, "recipes"), ["product", "material", "qty", "waste"]):
        p = text(r.get("product")).upper()
        p = p if p in prods else prod_by_name.get(text(r.get("product")).lower(), p)
        m = mat_code(r.get("material"))
        q = to_num(r.get("qty"))
        if not p or not m or q is None:
            issues.append(("Recipes", r["_row"], p or m, "Product, material or qty missing: row left out"))
            continue
        if p not in prods:
            issues.append(("Recipes", r["_row"], p, "Product not in Products"))
        if m not in mats:
            issues.append(("Recipes", r["_row"], m, "Material not in Materials"))
        recipes.append({"product": p, "material": m, "qty": q, "waste": to_rate(r.get("waste"))})

    prices = []
    for r in table(find_sheet(wb, "prices"), ["date", "material", "price", "note"]):
        d, m, p = to_date(r.get("date")), mat_code(r.get("material")), to_num(r.get("price"))
        if d is None or not m or p is None:
            issues.append(("Prices", r["_row"], m, "Date, material or price missing: row left out"))
            continue
        if m not in mats:
            issues.append(("Prices", r["_row"], m, "Material not in Materials"))
        prices.append({"date": d, "material": m, "price": p, "note": text(r.get("note"))})
    prices.sort(key=lambda x: x["date"])  # stable: same-day prices keep their order, the last one counts

    costs = []
    for r in table(find_sheet(wb, "costs"), ["cost", "type", "amount"]):
        t = TYPE_WORDS.get(key(r.get("type")), "Overhead")
        costs.append({"cost": text(r.get("cost")), "type": t, "amount": to_num(r.get("amount")) or 0.0})

    settings = {"hours": DEFAULT_HOURS, "target": DEFAULT_TARGET, "compare": None}
    ws = find_sheet(wb, "settings", required=False)
    if ws is not None:
        for row in ws.iter_rows(values_only=True):
            if not row or row[0] is None or len(row) < 2:
                continue
            k = key(row[0])
            if "hour" in k or "jam" in k:
                settings["hours"] = to_num(row[1]) or DEFAULT_HOURS
            elif "margin" in k or "target" in k:
                settings["target"] = to_rate(row[1])
            elif "compare" in k or "banding" in k:
                settings["compare"] = to_date(row[1])
    wb.close()
    if settings["compare"] is None and prices:
        settings["compare"] = prices[0]["date"]
    return prods, recipes, mats, prices, costs, settings, issues


# ---------- the same calculation the workbook's formulas do ----------

def calculate(prods, recipes, mats, prices, costs, settings):
    hours = settings["hours"] or 1
    labour = sum(c["amount"] for c in costs if c["type"] == "Labour") / hours
    overhead = sum(c["amount"] for c in costs if c["type"] == "Overhead") / hours
    cmp_d = settings["compare"]
    for m in mats.values():
        own = [p for p in prices if p["material"] == m["code"]]
        if own:
            since = max(p["date"] for p in own)
            m["since"] = since
            m["now"] = [p for p in own if p["date"] == since][-1]["price"]
            before = [p for p in own if p["date"] <= cmp_d]
            if before:
                d = max(p["date"] for p in before)
                m["then"] = [p for p in before if p["date"] == d][-1]["price"]
            else:
                m["then"] = m["now"]
        else:
            m["since"], m["now"], m["then"] = None, 0.0, 0.0
        m["change"] = m["now"] / m["then"] - 1 if m["then"] else 0.0
        m["used"] = sum(1 for r in recipes if r["material"] == m["code"])
        m["status"] = "No price" if m["since"] is None else "Not used" if m["used"] == 0 else "OK"
    for r in recipes:
        m = mats.get(r["material"])
        r["name"] = m["name"] if m else "Unknown code"
        r["unit"] = m["unit"] if m else ""
        r["now"] = m["now"] if m else 0.0
        r["cost"] = r["qty"] * (1 + r["waste"]) * r["now"]
        r["cost_then"] = r["qty"] * (1 + r["waste"]) * (m["then"] if m else 0.0)
    for p in prods.values():
        lines = [r for r in recipes if r["product"] == p["code"]]
        p["target"] = settings["target"]
        p["materials"] = sum(r["cost"] for r in lines)
        p["labour"] = p["hours"] * labour
        p["overhead"] = p["hours"] * overhead
        p["hpp"] = p["materials"] + p["labour"] + p["overhead"]
        p["margin"] = p["price"] - p["hpp"]
        p["margin_pct"] = p["margin"] / p["price"] if p["price"] else 0.0
        p["status"] = ("No recipe" if p["materials"] == 0 else "Loss" if p["margin"] < 0
                       else "Below target" if p["margin_pct"] < p["target"] else "OK")
        p["price_for_target"] = math.ceil(p["hpp"] / (1 - p["target"]) / 1000) * 1000 if p["target"] < 1 else 0
        p["hpp_then"] = sum(r["cost_then"] for r in lines) + p["labour"] + p["overhead"]
        p["hpp_change"] = p["hpp"] / p["hpp_then"] - 1 if p["hpp_then"] else 0.0
        p["margin_then"] = 1 - p["hpp_then"] / p["price"] if p["price"] else 0.0
        p["lines"] = len(lines)
    return labour, overhead


# ---------- writing ----------

def tf(formula):
    """A table formula as stored in the file: [@Col] -> [[#This Row],Col]."""
    return Worksheet._prepare_table_formula(formula)


def add_table(wb, ws, st, name, top, cols, rows, first_col=1, min_rows=1, freeze=True):
    """An Excel table with plain banded rows and the site's header. cols: (header, width, fmt, input, formula).
    Formula columns get the formula for every row (with the value Python calculated) so the table grows by itself."""
    n = max(len(rows), min_rows)
    last_col = first_col + len(cols) - 1
    fmts = {}
    for j, (h, w, fmt, inp, _) in enumerate(cols):
        ws.set_column(first_col + j, first_col + j, w)
        extra = {"num_format": fmt} if fmt else {}
        if fmt == X.DATE:
            extra["align"] = "left"
        if h in ("Status", "Note"):
            extra["indent"] = 1
        # inputs: blue text on a light fill, no box (borders stay horizontal, see DESIGN.md)
        fmts[h] = st.get("input", border=0, **extra) if inp else st.get("body", **extra)
    spec = {"name": name, "style": None, "autofilter": True, "columns": []}
    for h, _, fmt, inp, f in cols:
        right = fmt not in (None, X.DATE)
        c = {"header": h, "format": fmts[h],
             "header_format": st.get("header_num" if right else "header", **({"indent": 1} if h in ("Status", "Note") else {}))}
        if f:
            c["formula"] = f
        spec["columns"].append(c)
    spec["data"] = [[None] * len(cols) for _ in range(n)]
    ws.add_table(top, first_col, top + n, last_col, spec)
    for i, row in enumerate(rows):
        r = top + 1 + i
        for j, (h, _, fmt, _, f) in enumerate(cols):
            v = row.get(h)
            if f:
                ws.write_formula(r, first_col + j, tf(f), fmts[h], v if v is not None else "")
            elif isinstance(v, date):
                ws.write_datetime(r, first_col + j, datetime.combine(v, datetime.min.time()), fmts[h])
            elif v is None or v == "":
                ws.write_blank(r, first_col + j, None, fmts[h])
            else:
                ws.write(r, first_col + j, v, fmts[h])
    ws.set_row(top, 30)
    # light band on every other filled row, also on rows added later
    a = xl_col_to_name(first_col)
    ws.conditional_format(top + 1, first_col, top + n + 500, last_col, {
        "type": "formula", "criteria": f'=AND(MOD(ROW(),2)=0,${a}{top + 2}<>"")',
        "format": wb.add_format({"bg_color": X.BAND})})
    if freeze:
        ws.freeze_panes(top + 1, 0)
    return top + n


def write_system(out, prods, recipes, mats, prices, costs, settings, labour, overhead, issues, sample=False):
    wb = xlsxwriter.Workbook(out, {"use_future_functions": True})
    st = X.Styles(wb)
    names = ["Summary", "Cost card", "Products", "Recipes", "Materials", "Prices", "Costs", "Tutorial"]
    sh = {n: wb.add_worksheet(n) for n in names}
    for ws in sh.values():
        X.setup_sheet(ws)
    warn = wb.add_format({"font_color": X.WARN, "bold": True})
    P = list(prods.values())
    M = list(mats.values())

    # ---- Costs: settings and monthly costs ----
    ws = sh["Costs"]
    ws.write("B2", "Costs", st.get("title"))
    ws.set_column("B:B", 32)
    ws.set_column("C:C", 12)
    ws.set_column("D:D", 16)
    ws.set_column("E:E", 3)
    ws.set_column("F:F", 20)
    ws.set_column("G:G", 12)
    ws.write("B4", "Productive hours per month")
    ws.write("C4", settings["hours"], st.get("input", num_format=X.INT))
    ws.data_validation("C4", {"validate": "decimal", "criteria": ">", "value": 0,
                              "error_message": "Enter the hours worked on products in a month."})
    ws.write("B5", "Target margin")
    ws.write("C5", settings["target"], st.get("input", num_format=PCT1))
    ws.data_validation("C5", {"validate": "decimal", "criteria": "between", "minimum": 0, "maximum": 0.95,
                              "error_message": "Enter a margin between 0% and 95%."})
    ws.write("B6", "Compare with prices on")
    ws.write_datetime("C6", datetime.combine(settings["compare"], datetime.min.time()),
                      st.get("input", num_format=X.DATE, align="right"))
    ws.data_validation("C6", {"validate": "date", "criteria": ">", "value": date(2000, 1, 1),
                              "error_message": "Enter a date."})
    wb.define_name("Hours", "=Costs!$C$4")
    wb.define_name("TargetMargin", "=Costs!$C$5")
    wb.define_name("CompareDate", "=Costs!$C$6")
    ws.write("F4", "Labour per hour")
    ws.write("F5", "Overhead per hour")
    ws.write("F6", "Per hour", st.get("total"))
    ws.write_formula("G4", '=SUMIFS(CostList[Per month],CostList[Type],"Labour")/Hours',
                     st.get("body", num_format=RP), labour)
    ws.write_formula("G5", '=SUMIFS(CostList[Per month],CostList[Type],"Overhead")/Hours',
                     st.get("body", num_format=RP), overhead)
    ws.write_formula("G6", "=G4+G5", st.get("total", num_format=RP), labour + overhead)
    wb.define_name("LabourRate", "=Costs!$G$4")
    wb.define_name("OverheadRate", "=Costs!$G$5")
    ws.write("B8", "Monthly costs", st.get("section"))
    last = add_table(wb, ws, st, "CostList", 8, [
        ("Cost", 32, None, True, None), ("Type", 12, None, True, None), ("Per month", 16, RP, True, None),
    ], [{"Cost": c["cost"], "Type": c["type"], "Per month": c["amount"]} for c in costs], freeze=False)
    ws.data_validation(9, 2, max(last, 9) + 200, 2, {"validate": "list", "source": ["Labour", "Overhead"]})
    ws.data_validation(9, 3, max(last, 9) + 200, 3, {"validate": "decimal", "criteria": ">=", "value": 0,
                                                     "error_message": "Enter an amount of 0 or more."})

    # ---- Materials ----
    ws = sh["Materials"]
    ws.write("B2", "Materials", st.get("title"))
    ws.write("B3", "Price now = the latest price in Prices", st.get("subtitle"))
    since = ('=IFERROR(AGGREGATE(14,6,PriceLog[Date]/(PriceLog[Material]=[@Code]),1),"")')
    now = '=IF([@Since]="",0,LOOKUP(2,1/((PriceLog[Material]=[@Code])*(PriceLog[Date]=[@Since])),PriceLog[Price]))'
    then = ('=IFERROR(LOOKUP(2,1/((PriceLog[Material]=[@Code])*(PriceLog[Date]=AGGREGATE(14,6,PriceLog[Date]/'
            '((PriceLog[Material]=[@Code])*(PriceLog[Date]<=CompareDate)),1))),PriceLog[Price]),[@[Price now]])')
    cols = [("Code", 8, None, True, None), ("Material", 24, None, True, None), ("Group", 17, None, True, None),
            ("Unit", 7, None, True, None), ("Since", 12, X.DATE, False, since),
            ("Price now", 13, RP, False, now), ("Price then", 13, RP, False, then),
            ("Change", 9, PCT_SIGNED, False, '=IF([@[Price then]]=0,0,[@[Price now]]/[@[Price then]]-1)'),
            ("Used in", 8, X.INT, False, "=COUNTIFS(RecipeLines[Material],[@Code])"),
            ("Status", 11, None, False, '=IF([@Since]="","No price",IF([@[Used in]]=0,"Not used","OK"))')]
    rows = [{"Code": m["code"], "Material": m["name"], "Group": m["group"], "Unit": m["unit"],
             "Since": (m["since"] - date(1899, 12, 30)).days if m["since"] else "", "Price now": m["now"],
             "Price then": m["then"], "Change": m["change"], "Used in": m["used"], "Status": m["status"]} for m in M]
    last = add_table(wb, ws, st, "MaterialList", 4, cols, rows)
    ws.conditional_format(5, 10, last + 200, 10, {"type": "cell", "criteria": "==", "value": '"No price"',
                                                   "format": warn})
    wb.define_name("MatCodes", "=MaterialList[Code]")
    wb.define_name("ProdCodes", "=ProductList[Code]")

    # ---- Prices (log) ----
    ws = sh["Prices"]
    ws.write("B2", "Prices", st.get("title"))
    ws.write("B3", "One row per purchase price. Add new prices at the bottom.", st.get("subtitle"))
    cols = [("Date", 12, X.DATE, True, None), ("Material", 9, None, True, None),
            ("Name", 24, None, False,
             '=IFERROR(INDEX(MaterialList[Material],MATCH([@Material],MaterialList[Code],0)),"Unknown code")'),
            ("Price", 13, RP, True, None), ("Note", 18, None, True, None)]
    rows = [{"Date": p["date"], "Material": p["material"], "Name": mats[p["material"]]["name"]
             if p["material"] in mats else "Unknown code", "Price": p["price"], "Note": p["note"]} for p in prices]
    last = add_table(wb, ws, st, "PriceLog", 4, cols, rows)
    ws.data_validation(5, 2, last + 500, 2, {"validate": "list", "source": "=MatCodes",
                                             "error_message": "Pick a code from Materials."})
    ws.data_validation(5, 4, last + 500, 4, {"validate": "decimal", "criteria": ">=", "value": 0,
                                             "error_message": "Enter a price of 0 or more."})
    ws.conditional_format(5, 3, last + 500, 3, {"type": "cell", "criteria": "==", "value": '"Unknown code"',
                                                 "format": warn})

    # ---- Recipes ----
    ws = sh["Recipes"]
    ws.write("B2", "Recipes", st.get("title"))
    ws.write("B3", "Materials for one unit of each product", st.get("subtitle"))
    look = lambda col, miss: (f'=IFERROR(INDEX(MaterialList[{col}],MATCH([@Material],MaterialList[Code],0)),'  # noqa
                              f'{miss})')
    cols = [("Product", 9, None, True, None), ("Material", 9, None, True, None),
            ("Name", 24, None, False, look("Material", '"Unknown code"')),
            ("Qty per unit", 10, QTY, True, None), ("Unit", 7, None, False, look("Unit", '""')),
            ("Waste", 8, X.PCT, True, None),
            ("Price now", 13, RP, False, look("Price now", "0")),
            ("Cost now", 13, RP, False, "=[@[Qty per unit]]*(1+[@Waste])*[@[Price now]]"),
            ("Cost then", 13, RP, False,
             "=[@[Qty per unit]]*(1+[@Waste])*IFERROR(INDEX(MaterialList[Price then],"
             "MATCH([@Material],MaterialList[Code],0)),0)")]
    rows = [{"Product": r["product"], "Material": r["material"], "Name": r["name"], "Qty per unit": r["qty"],
             "Unit": r["unit"], "Waste": r["waste"], "Price now": r["now"], "Cost now": r["cost"],
             "Cost then": r["cost_then"]} for r in recipes]
    last = add_table(wb, ws, st, "RecipeLines", 4, cols, rows)
    ws.data_validation(5, 1, last + 500, 1, {"validate": "list", "source": "=ProdCodes",
                                             "error_message": "Pick a code from Products."})
    ws.data_validation(5, 2, last + 500, 2, {"validate": "list", "source": "=MatCodes",
                                             "error_message": "Pick a code from Materials."})
    ws.data_validation(5, 4, last + 500, 4, {"validate": "decimal", "criteria": ">", "value": 0,
                                             "error_message": "Enter a quantity above 0."})
    ws.data_validation(5, 6, last + 500, 6, {"validate": "decimal", "criteria": "between", "minimum": 0,
                                             "maximum": 1, "error_message": "Enter waste between 0% and 100%."})
    ws.conditional_format(5, 3, last + 500, 3, {"type": "cell", "criteria": "==", "value": '"Unknown code"',
                                                 "format": warn})

    # ---- Products ----
    ws = sh["Products"]
    ws.write("B2", "Products", st.get("title"))
    ws.write("B3", "HPP per unit = materials + labour + overhead", st.get("subtitle"))
    cols = [("Code", 8, None, True, None), ("Product", 26, None, True, None),
            ("Selling price", 13, RP, True, None), ("Labour hours", 9, HOURS_FMT, True, None),
            ("Target", 8, X.PCT, True, "=TargetMargin"),
            ("Materials", 13, RP, False, "=SUMIFS(RecipeLines[Cost now],RecipeLines[Product],[@Code])"),
            ("Labour", 12, RP, False, "=[@[Labour hours]]*LabourRate"),
            ("Overhead", 12, RP, False, "=[@[Labour hours]]*OverheadRate"),
            ("HPP", 13, RP, False, "=[@Materials]+[@Labour]+[@Overhead]"),
            ("Margin", 13, RP, False, "=[@[Selling price]]-[@HPP]"),
            ("Margin %", 9, PCT1, False, "=IF([@[Selling price]]=0,0,[@Margin]/[@[Selling price]])"),
            ("Status", 13, None, False,
             '=IF([@Materials]=0,"No recipe",IF([@Margin]<0,"Loss",IF([@[Margin %]]<[@Target],"Below target","OK")))'),
            ("Price for target", 13, RP, False, "=IF([@Target]>=1,0,CEILING([@HPP]/(1-[@Target]),1000))"),
            ("HPP then", 13, RP, False,
             "=SUMIFS(RecipeLines[Cost then],RecipeLines[Product],[@Code])+[@Labour]+[@Overhead]"),
            ("HPP change", 9, PCT_SIGNED, False, "=IF([@[HPP then]]=0,0,[@HPP]/[@[HPP then]]-1)")]
    rows = [{"Code": p["code"], "Product": p["name"], "Selling price": p["price"], "Labour hours": p["hours"],
             "Target": p["target"], "Materials": p["materials"], "Labour": p["labour"], "Overhead": p["overhead"],
             "HPP": p["hpp"], "Margin": p["margin"], "Margin %": p["margin_pct"], "Status": p["status"],
             "Price for target": p["price_for_target"], "HPP then": p["hpp_then"], "HPP change": p["hpp_change"]}
            for p in P]
    last = add_table(wb, ws, st, "ProductList", 4, cols, rows)
    ws.conditional_format(5, 12, last + 200, 12, {"type": "formula", "criteria": '=$M6<>"OK"', "format": warn})
    ws.data_validation(5, 3, last + 200, 4, {"validate": "decimal", "criteria": ">=", "value": 0,
                                             "error_message": "Enter 0 or more."})
    ws.data_validation(5, 5, last + 200, 5, {"validate": "decimal", "criteria": "between", "minimum": 0,
                                             "maximum": 0.95, "error_message": "Enter a margin between 0% and 95%."})

    # ---- Summary ----
    ws = sh["Summary"]
    ws.fit_to_pages(1, 1)
    widths = {"B": 26, "C": 13, "D": 13, "E": 9, "F": 8, "G": 13, "H": 10, "I": 14, "J": 4,
              "K": 22, "L": 12, "M": 12, "N": 9}
    for c, w in widths.items():
        ws.set_column(f"{c}:{c}", w)
    ws.write("B2", "Product costs", st.get("title"))
    latest = max(p["date"] for p in prices) if prices else settings["compare"]
    # dates spelled out without TEXT(), whose format codes change with Excel's language
    months = ",".join(f'"{m}"' for m in ("Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct",
                                          "Nov", "Dec"))
    spell = lambda d: f'DAY({d})&" "&CHOOSE(MONTH({d}),{months})&" "&YEAR({d})'  # noqa: E731
    ws.write_formula("B3", f'="Prices up to "&{spell("MAX(PriceLog[Date])")}&", compared with "&'
                           f'{spell("CompareDate")}', st.get("subtitle"),
                     f"Prices up to {latest.day} {latest:%b %Y}, compared with {settings['compare'].day} "
                     f"{settings['compare']:%b %Y}")

    below = sum(1 for p in P if p["status"] in ("Below target", "Loss"))
    avg = sum(p["margin_pct"] for p in P) / len(P)
    rc_now, rc_then = sum(r["cost"] for r in recipes), sum(r["cost_then"] for r in recipes)
    rises = sorted([m for m in M if m["change"] > 0], key=lambda m: -m["change"])
    kpis = [
        ("B", "Below target margin",
         '=(COUNTIF(ProductList[Status],"Below target")+COUNTIF(ProductList[Status],"Loss"))&" of "&'
         'COUNTA(ProductList[Code])', f"{below} of {len(P)}", None),
        ("D", "Average margin", "=AVERAGE(ProductList[Margin %])", avg, PCT1),
        ("G", "Material cost change", "=IF(SUM(RecipeLines[Cost then])=0,0,"
         "SUM(RecipeLines[Cost now])/SUM(RecipeLines[Cost then])-1)", rc_now / rc_then - 1 if rc_then else 0,
         PCT_SIGNED),
        ("K", "Labour + overhead per hour", "=LabourRate+OverheadRate", labour + overhead, RP),
    ]
    for col, label, f, v, fmt in kpis:
        ws.write(f"{col}5", label, st.get("kpi_label"))
        nxt = chr(ord(col) + 1)
        ws.write_blank(f"{nxt}5", None, st.get("kpi_label"))
        ws.write_formula(f"{col}6", f, st.get("kpi_value", **({"num_format": fmt} if fmt else {}), align="left"), v)
    ws.conditional_format("B6", {"type": "formula", "criteria": '=LEFT($B$6,1)<>"0"',
                                 "format": wb.add_format({"font_color": X.WARN})})
    ws.write("B7", "Margin under target, or a loss", st.get("muted", font_size=10))

    # product table, linked to ProductList by position (spare rows stay empty until products are added)
    h0 = 9
    ws.write(h0 - 1, 1, "Products", st.get("section"))
    s_cols = [("Product", "Product", None), ("Selling price", "Selling price", RP), ("HPP", "HPP", RP),
              ("Margin %", "Margin %", PCT1), ("Target", "Target", X.PCT), ("Status", "Status", None),
              ("HPP change", "HPP change", PCT_SIGNED), ("Price for target", "Price for target", RP)]
    for j, (h, _, fmt) in enumerate(s_cols):
        ws.write(h0, 1 + j, h, st.get("header" if fmt is None else "header_num",
                                      **({"indent": 1} if h == "Status" else {})))
    ws.set_row(h0, 30)
    n_rows = len(P) + SPARE_PRODUCTS
    for i in range(n_rows):
        r = h0 + 1 + i
        k = i + 1
        p = P[i] if i < len(P) else None
        for j, (h, src, fmt) in enumerate(s_cols):
            f = f'=IF(ROWS(ProductList[Code])<{k},"",INDEX(ProductList[{src}],{k}))'
            val = "" if p is None else {"Product": p["name"], "Selling price": p["price"], "HPP": p["hpp"],
                                         "Margin %": p["margin_pct"], "Target": p["target"], "Status": p["status"],
                                         "HPP change": p["hpp_change"],
                                         "Price for target": p["price_for_target"]}[h]
            extra = {"num_format": fmt} if fmt else {}
            if h in ("Status", "Note"):
                extra["indent"] = 1
            ws.write_formula(r, 1 + j, f, st.get("body", **extra), val)
    t_last = h0 + n_rows
    ws.conditional_format(h0 + 1, 1, t_last, 8, {
        "type": "formula", "criteria": f'=AND(MOD(ROW(),2)=0,$B{h0 + 2}<>"")',
        "format": wb.add_format({"bg_color": X.BAND})})
    ws.conditional_format(h0 + 1, 6, t_last, 6, {
        "type": "formula", "criteria": f'=AND($G{h0 + 2}<>"OK",$G{h0 + 2}<>"")', "format": warn})
    ws.conditional_format(h0 + 1, 4, t_last, 4, {
        "type": "formula", "criteria": f'=AND($E{h0 + 2}<$F{h0 + 2},$B{h0 + 2}<>"")', "format": warn})

    # biggest price rises
    ws.write(h0 - 1, 10, "Biggest price rises", st.get("section"))
    for j, h in enumerate(["Material", "Then", "Now", "Change"]):
        ws.write(h0, 10 + j, h, st.get("header" if j == 0 else "header_num"))
    keyexpr = "MaterialList[Change]+ROW(MaterialList[Change])/1E9"
    for i in range(5):
        r = h0 + 1 + i
        k = i + 1
        pos = (f'MATCH(AGGREGATE(14,6,({keyexpr})/(MaterialList[Change]>0),{k}),INDEX({keyexpr},0),0)')
        m = rises[i] if i < len(rises) else None
        for j, (col, fmt) in enumerate([("Material", None), ("Price then", RP), ("Price now", RP),
                                        ("Change", PCT_SIGNED)]):
            val = "" if m is None else {"Material": m["name"], "Price then": m["then"], "Price now": m["now"],
                                         "Change": m["change"]}[col]
            ws.write_formula(r, 10 + j, f'=IFERROR(INDEX(MaterialList[{col}],{pos}),"")',
                             st.get("body", **({"num_format": fmt} if fmt else {})), val)
    ws.conditional_format(h0 + 1, 10, h0 + 5, 13, {
        "type": "formula", "criteria": f'=AND(MOD(ROW(),2)=0,$K{h0 + 2}<>"")',
        "format": wb.add_format({"bg_color": X.BAND})})

    # chart: margin % per product against the target (reads the Products table, so it grows with it)
    ch = wb.add_chart({"type": "column"})
    n = len(P)
    ch.add_series({"name": "Margin", "categories": ["Products", 5, 1, 4 + n, 1],
                   "values": ["Products", 5, 11, 4 + n, 11], "fill": {"color": X.ACCENT}, "gap": 60,
                   "data_labels": {"value": True, "num_format": "0%", "font": {"size": 9, "color": X.TEXT}}})
    line = wb.add_chart({"type": "line"})
    line.add_series({"name": "Target", "categories": ["Products", 5, 1, 4 + n, 1],
                     "values": ["Products", 5, 5, 4 + n, 5],
                     "line": {"color": X.WARN, "width": 1.75, "dash_type": "dash"}, "marker": {"type": "none"}})
    ch.combine(line)
    ch.set_title({"name": "Margin per product", "name_font": {"size": 11, "bold": True, "color": X.TEXT}})
    ch.set_legend({"position": "bottom", "font": {"size": 9, "color": X.TEXT}})
    ch.set_y_axis({"num_format": "0%", "min": 0, "major_gridlines": {"visible": True, "line": {"color": X.LINE}},
                   "line": {"none": True}, "num_font": {"size": 9, "color": X.MUTED}})
    ch.set_x_axis({"num_font": {"size": 9, "color": X.TEXT}, "line": {"color": X.LINE}})
    ch.set_chartarea({"border": {"none": True}})
    ch.set_size({"width": 560, "height": 330})
    ws.insert_chart(h0 + 7, 10, ch, {"x_offset": 0, "y_offset": 8})
    ws.protect("", {"format_columns": True})

    # ---- Cost card ----
    ws = sh["Cost card"]
    ws.fit_to_pages(1, 1)
    ws.set_landscape()
    for c, w in {"B": 9, "C": 24, "D": 10, "E": 7, "F": 8, "G": 13, "H": 13, "I": 4, "J": 20, "K": 14,
                 "M": 6}.items():
        ws.set_column(f"{c}:{c}", w)
    ws.set_column("M:M", 6, None, {"hidden": True})
    ws.write("B2", "Cost card", st.get("title"))
    first = P[0]
    ws.write("B4", "Product", st.get("body", bold=True))
    ws.write("C4", first["code"], st.get("input", bold=True))
    ws.data_validation("C4", {"validate": "list", "source": "=ProdCodes",
                              "error_message": "Pick a code from Products."})
    ws.write_formula("D4", '=IFERROR(INDEX(ProductList[Product],MATCH($C$4,ProductList[Code],0)),"")',
                     st.get("body", bold=True), first["name"])
    for j, (h, fmt) in enumerate([("Material", None), ("Name", None), ("Qty", QTY), ("Unit", None),
                                  ("Waste", X.PCT), ("Price", RP), ("Cost", RP)]):
        ws.write(5, 1 + j, h, st.get("header" if fmt is None else "header_num"))
    ws.set_row(5, 30)
    lines = [r for r in recipes if r["product"] == first["code"]]
    cap = max(CARD_LINES, max((p["lines"] for p in P), default=0) + 5)
    for i in range(cap):
        r = 6 + i
        k = i + 1
        ws.write_formula(r, 12, f'=IFERROR(AGGREGATE(15,6,(ROW(RecipeLines[Product])-ROW(RecipeLines[#Headers]))'
                                f'/(RecipeLines[Product]=$C$4),{k}),"")', None,
                         recipes.index(lines[i]) + 1 if i < len(lines) else "")
        ln = lines[i] if i < len(lines) else None
        for j, (col, fmt, v) in enumerate([
            ("Material", None, ln and ln["material"]), ("Name", None, ln and ln["name"]),
            ("Qty per unit", QTY, ln and ln["qty"]), ("Unit", None, ln and ln["unit"]),
            ("Waste", X.PCT, ln and ln["waste"]), ("Price now", RP, ln and ln["now"]),
            ("Cost now", RP, ln and ln["cost"]),
        ]):
            ws.write_formula(r, 1 + j, f'=IF($M{r + 1}="","",INDEX(RecipeLines[{col}],$M{r + 1}))',
                             st.get("body", **({"num_format": fmt} if fmt else {})), "" if ln is None else v)
    ws.conditional_format(6, 1, 5 + cap, 7, {"type": "formula", "criteria": '=AND(MOD(ROW(),2)=0,$B7<>"")',
                                             "format": wb.add_format({"bg_color": X.BAND})})
    look = lambda col: f'IFERROR(INDEX(ProductList[{col}],MATCH($C$4,ProductList[Code],0)),0)'  # noqa: E731
    block = [
        ("Materials", f"={look('Materials')}", first["materials"], RP, "body"),
        ("Labour", f"={look('Labour')}", first["labour"], RP, "body"),
        ("Overhead", f"={look('Overhead')}", first["overhead"], RP, "body"),
        ("HPP per unit", "=SUM(K7:K9)", first["hpp"], RP, "total"),
        (None, None, None, None, None),
        ("Selling price", f"={look('Selling price')}", first["price"], RP, "body"),
        ("Margin", "=K12-K10", first["margin"], RP, "body"),
        ("Margin %", "=IF(K12=0,0,K13/K12)", first["margin_pct"], PCT1, "body"),
        ("Target", f"={look('Target')}", first["target"], X.PCT, "body"),
        ("Status", f'=IFERROR(INDEX(ProductList[Status],MATCH($C$4,ProductList[Code],0)),"")', first["status"],
         None, "body"),
        ("Price for target", f"={look('Price for target')}", first["price_for_target"], RP, "total"),
    ]
    ws.write("J6", "Per unit", st.get("header"))
    ws.write("K6", "", st.get("header_num"))
    for i, (label, f, v, fmt, style) in enumerate(block):
        r = 6 + i
        if label is None:
            continue
        ws.write(r, 9, label, st.get(style))
        extra = {"num_format": fmt} if fmt else {"align": "right"}
        ws.write_formula(r, 10, f, st.get(style, **extra), v)
    ws.write_formula("J8", '="Labour ("&IFERROR(INDEX(ProductList[Labour hours],MATCH($C$4,ProductList[Code],0)),0)'
                           '&" h)"', st.get("body"), f"Labour ({first['hours']:g} h)")
    ws.conditional_format("K16", {"type": "cell", "criteria": "!=", "value": '"OK"', "format": warn})
    ws.protect("", {"format_columns": True})

    # ---- Tutorial ----
    ws = sh["Tutorial"]
    ws.set_column("B:B", 4)
    ws.set_column("C:C", 96)
    ws.write("B2", "How to use", st.get("title"))
    r = 3
    blocks = [
        ("Read it", [
            "Summary: which products are under the target margin, and which material prices rose most.",
            "Cost card: pick a product code in the blue cell to see every material, labour and overhead.",
            "Blue cells are the ones you fill in. Everything else is calculated.",
        ]),
        ("Keep it up to date", [
            "New purchase price: add a row at the bottom of Prices (date, material code, price).",
            "New product: add it to Products, then one row per material in Recipes.",
            "New material: add it to Materials, then its first price in Prices.",
            "Costs: change a monthly cost, the productive hours, the target margin or the compare date.",
            "A product can have its own target: type it over the formula in the Target column of Products.",
        ]),
        ("How HPP is counted", [
            "Material cost = qty per unit × (1 + waste) × latest price",
            "Labour = labour hours × labour costs per month ÷ productive hours per month",
            "Overhead = labour hours × overhead per month ÷ productive hours per month",
            "HPP = materials + labour + overhead.   Margin % = (selling price − HPP) ÷ selling price",
            "Price for target = HPP ÷ (1 − target margin), rounded up to Rp 1,000",
            "Then = prices on the compare date in Costs. HPP change shows how much prices moved since.",
        ]),
        ("Make a new file from your own lists", [
            "Fill one workbook with sheets Products, Recipes, Materials, Prices and Costs.",
            "Run: python product-costing/build.py \"<folder>\"",
        ]),
    ]
    k = 0
    for title, lns in blocks:
        r += 1
        ws.write(r, 1, title, st.get("section"))
        for ln in lns:
            r += 1
            k += 1
            ws.write(r, 1, k, st.get("step_no"))
            ws.write(r, 2, ln)
        r += 1
    if issues:
        r += 1
        ws.write(r, 1, "Found in the data file", st.get("section"))
        for sheet, row, what, why in issues:
            r += 1
            ws.write(r, 2, f"{sheet} row {row}: {what} — {why}")
        r += 1
    if sample:
        ws.write(r + 1, 1, "All names and numbers in this file are made up.", st.get("muted"))
    sh["Summary"].activate()
    wb.close()


# ---------- run ----------

def run(folder, out, progress=None, sample=False):
    """Read the data workbook in `folder`, write the costing system to `out` and return a short summary."""
    folder, out = Path(folder), Path(out)
    paths = sorted(p for p in folder.iterdir() if p.suffix.lower() in (".xlsx", ".xlsm") and not p.name.startswith("~$"))
    data = None
    for p in paths:
        try:
            wb = load_workbook(p, read_only=True)
            names = {key(n) for n in wb.sheetnames}
            wb.close()
        except Exception:
            continue
        if names & SHEET["products"] and names & SHEET["recipes"]:
            data = p
            break
    if data is None:
        raise InputError("No data file found: a workbook with Products and Recipes sheets.")
    if progress:
        progress(1, 2, data.name)
    prods, recipes, mats, prices, costs, settings, issues = read_data(data)
    if not prices:
        raise InputError("The Prices sheet has no prices.")
    labour, overhead = calculate(prods, recipes, mats, prices, costs, settings)
    out.parent.mkdir(parents=True, exist_ok=True)
    write_system(out, prods, recipes, mats, prices, costs, settings, labour, overhead, issues, sample)
    if progress:
        progress(2, 2, out.name)
    return summarise(prods, recipes, mats, prices, settings, labour, overhead, issues)


def summarise(prods, recipes, mats, prices, settings, labour, overhead, issues):
    P = list(prods.values())
    return {
        "latest": max(p["date"] for p in prices).isoformat(),
        "compare": settings["compare"].isoformat(),
        "hours": settings["hours"], "target": settings["target"],
        "labour_rate": labour, "overhead_rate": overhead,
        "products": [{k: p[k] for k in ("code", "name", "price", "hours", "materials", "labour", "overhead", "hpp",
                                        "margin_pct", "status", "price_for_target", "hpp_then", "hpp_change",
                                        "margin_then")} for p in P],
        "materials": [{"code": m["code"], "name": m["name"], "group": m["group"], "unit": m["unit"],
                       "now": m["now"], "then": m["then"], "change": m["change"], "used": m["used"]}
                      for m in mats.values()],
        "recipes": [{"product": r["product"], "material": r["material"], "qty": r["qty"], "waste": r["waste"]}
                    for r in recipes],
        "below": [p["code"] for p in P if p["status"] in ("Below target", "Loss")],
        "issues": [{"sheet": s, "row": r, "what": w, "why": y} for s, r, w, y in issues],
    }


def main():
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("folder", type=Path)
    ap.add_argument("-o", "--out", type=Path, default=Path("Product costing.xlsx"))
    ap.add_argument("--sample", action="store_true", help="label the workbook as made from sample files")
    a = ap.parse_args()
    try:
        s = run(a.folder, a.out, sample=a.sample)
    except InputError as e:
        sys.exit(str(e))
    print(f"{len(s['products'])} products, {len(s['materials'])} materials -> {a.out}")
    for p in s["products"]:
        print(f"  {p['code']} HPP Rp {p['hpp']:,.0f}  margin {p['margin_pct']:.1%} (then {p['margin_then']:.1%})"
              f"  {p['status']}")


if __name__ == "__main__":
    main()
