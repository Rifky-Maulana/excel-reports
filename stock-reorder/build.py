"""Combine every warehouse's stock file into one report with a reorder list.

    python stock-reorder/build.py <folder> [-o "Stock reorder report.xlsx"]

The folder holds master.xlsx (sheets Products, Branches, Opening stock) and the warehouses' monthly
files in any layout the reader recognises. See ../DESIGN.md for the look.
"""
import argparse
import math
import re
import sys
from collections import Counter, defaultdict
from datetime import date, datetime, timedelta
from pathlib import Path

from openpyxl import load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import xlsxwriter  # noqa: E402

from common import xlstyle as X  # noqa: E402

WINDOW = 90          # days of history used for usage
DEFAULT_CYCLE = 14   # order cycle (days), editable in the Settings sheet
STATUS_ORDER = ["Out of stock", "Order now", "Overstock", "OK"]

SYNONYMS = {
    "date": {"tanggal", "date", "tgl", "tanggal transaksi", "transaction date"},
    "sku": {"kode barang", "sku", "kode", "item code", "product code", "kode produk"},
    "name": {"nama barang", "description", "barang", "nama", "item", "product", "nama produk"},
    "in": {"masuk", "in", "qty in", "qty masuk", "received"},
    "out": {"keluar", "out", "qty out", "qty keluar", "issued"},
    "qty": {"qty", "jumlah", "quantity"},
    "type": {"tipe", "jenis", "type"},
}
IN_WORDS, OUT_WORDS = {"masuk", "in", "receipt"}, {"keluar", "out", "issue"}

FIX = {  # issue -> what was done
    "Date typed as text": "Read as a date",
    "Number typed as text": "Read as a number",
    "Code in lowercase or with spaces": "Cleaned",
    "Negative quantity": "Counted as a return",
    "Duplicate row": "Left out (first copy kept)",
    "Unknown product code": "Left out",
    "No quantity": "Left out",
    "Date outside the file's month": "Left out",
    "Date not readable": "Left out",
    "Quantity not readable": "Left out",
    "Total row": "Left out",
}
FORMAT_ONLY = {"Date typed as text", "Number typed as text", "Code in lowercase or with spaces"}


# ---------- reading ----------

def norm(v):
    return re.sub(r"\s+", " ", str(v).strip().lower()) if v is not None else ""


def read_master(path):
    wb = load_workbook(path, data_only=True, read_only=True)

    def table(name):
        rows = list(wb[name].iter_rows(values_only=True))
        head = [norm(h) for h in rows[0]]
        return [dict(zip(head, r)) for r in rows[1:] if any(v is not None for v in r)]

    products = {}
    for r in table("Products"):
        products[str(r["sku"]).strip().upper()] = {
            "name": r["product"], "unit": r["unit"], "pack": int(r["pack size"]), "cost": float(r["unit cost"]),
            "lead": int(r["lead days"]), "max_lead": int(r["longest lead days"]),
        }
    branches = [(r["branch"], str(r["code"])) for r in table("Branches")]
    opening, opening_date = defaultdict(float), None
    for r in table("Opening stock"):
        opening[(r["branch"], str(r["sku"]).strip().upper())] += float(r["qty"])
        opening_date = to_date(r["date"])[0]
    return products, branches, opening, opening_date


def is_master(path):
    try:
        return "Products" in load_workbook(path, read_only=True).sheetnames
    except Exception:
        return False


def which_branch(path, branches):
    stem = norm(path.stem)
    for name, code in branches:
        if re.search(rf"(^|[^a-z]){re.escape(name.lower())}([^a-z]|$)", stem) or \
           re.search(rf"(^|[^a-z]){re.escape(code.lower())}([^a-z]|$)", stem):
            return name
    return None


def to_date(v):
    """-> (date or None, typed_as_text)"""
    if isinstance(v, datetime):
        return v.date(), False
    if isinstance(v, date):
        return v, False
    if isinstance(v, str) and v.strip():
        s = v.strip()
        for fmt in ("%d/%m/%Y", "%d-%m-%Y", "%Y-%m-%d", "%d/%m/%y", "%d-%b-%y", "%d %b %Y"):
            try:
                return datetime.strptime(s, fmt).date(), True
            except ValueError:
                pass
    return None, False


def to_num(v):
    """-> (number or None, typed_as_text, readable)"""
    if v is None or (isinstance(v, str) and not v.strip()):
        return None, False, True
    if isinstance(v, (int, float)):
        return float(v), False, True
    s = str(v).strip().replace(" ", "")
    if re.fullmatch(r"-?\d{1,3}(\.\d{3})+(,\d+)?", s):      # 1.234,5
        s = s.replace(".", "").replace(",", ".")
    elif re.fullmatch(r"-?\d{1,3}(,\d{3})+(\.\d+)?", s):    # 1,234.5
        s = s.replace(",", "")
    else:
        s = s.replace(",", ".")
    try:
        return float(s), True, True
    except ValueError:
        return None, True, False


def find_header(rows):
    for i, r in enumerate(rows[:20]):
        cols = {}
        for j, v in enumerate(r):
            for role, words in SYNONYMS.items():
                if norm(v) in words and role not in cols:
                    cols[role] = j
        if "date" in cols and "sku" in cols and (("in" in cols and "out" in cols) or ("qty" in cols and "type" in cols)):
            return i, cols
    return None, None


def read_branch_file(path, branch, products, issues, counts):
    ws = load_workbook(path, data_only=True, read_only=True).worksheets[0]
    rows = [list(r) for r in ws.iter_rows(values_only=True)]
    h, cols = find_header(rows)
    fname = path.name
    if h is None:
        issues.append((fname, None, "No header row found", "File left out", ""))
        return [], None, None

    def flag(kind, row_no, value=""):
        counts[(fname, kind)] += 1
        if kind not in FORMAT_ONLY:
            issues.append((fname, row_no, kind, FIX[kind], value))

    got, seen = [], set()
    for i in range(h + 1, len(rows)):
        r, row_no = rows[i], i + 1
        cell = lambda role: r[cols[role]] if role in cols and cols[role] < len(r) else None  # noqa: E731
        if all(v is None or (isinstance(v, str) and not v.strip()) for v in r):
            continue
        if any(isinstance(v, str) and "total" in v.lower() for v in r) and cell("sku") in (None, ""):
            flag("Total row", row_no)
            continue
        d, d_text = to_date(cell("date"))
        if d is None:
            flag("Date not readable", row_no, str(cell("date")))
            continue
        raw_sku = cell("sku")
        sku = str(raw_sku or "").strip().upper().replace(" ", "")
        if sku and sku != str(raw_sku):
            counts[(fname, "Code in lowercase or with spaces")] += 1
        if sku not in products:
            flag("Unknown product code", row_no, str(raw_sku))
            continue
        if "in" in cols:
            (qi, ti, oki), (qo, to, oko) = to_num(cell("in")), to_num(cell("out"))
        else:
            q, tq, okq = to_num(cell("qty"))
            kind = norm(cell("type"))
            ti = to = tq
            oki = oko = okq and (kind in IN_WORDS or kind in OUT_WORDS)
            qi, qo = (q, None) if kind in IN_WORDS else (None, q)
        if not (oki and oko):
            flag("Quantity not readable", row_no, f"{cell('in') if 'in' in cols else cell('qty')}")
            continue
        qi, qo = qi or 0.0, qo or 0.0
        if qi == 0 and qo == 0:
            flag("No quantity", row_no)
            continue
        if d_text:
            counts[(fname, "Date typed as text")] += 1
        if ti or to:
            counts[(fname, "Number typed as text")] += 1
        if qo < 0 or qi < 0:
            flag("Negative quantity", row_no, f"{(qo if qo < 0 else qi):g}")
            qi, qo = qi + max(0, -qo), qo + max(0, -qi)
            qi, qo = max(qi, 0), max(qo, 0)
        key = (d, sku, qi, qo)
        if key in seen:
            flag("Duplicate row", row_no, f"{d:%d %b} {sku}")
            continue
        seen.add(key)
        got.append({"date": d, "branch": branch, "sku": sku, "in": qi, "out": qo, "file": fname, "row": row_no})

    if not got:
        return [], None, h
    main_month = Counter((g["date"].year, g["date"].month) for g in got).most_common(1)[0][0]
    keep = []
    for g in got:
        if (g["date"].year, g["date"].month) != main_month:
            flag("Date outside the file's month", g["row"], g["date"].strftime("%d %b %Y"))
        else:
            keep.append(g)
    return keep, main_month, h


# ---------- numbers ----------

def roundup(x):
    return math.ceil(round(x, 9))


def ceiling(x, sig):
    return math.ceil(round(x / sig, 9)) * sig


def compute(moves, products, branches, opening, report_date, cycle):
    start = report_date - timedelta(days=WINDOW - 1)
    daily = defaultdict(float)
    onhand = defaultdict(float, opening)
    for m in moves:
        onhand[(m["branch"], m["sku"])] += m["in"] - m["out"]
        if m["date"] >= start:
            daily[(m["branch"], m["sku"], m["date"])] += m["out"]
    items = []
    for b, _ in branches:
        for sku, p in products.items():
            series = [daily.get((b, sku, start + timedelta(days=k)), 0.0) for k in range(WINDOW)]
            avg = sum(series) / WINDOW
            peak = max(sum(series[k:k + 7]) for k in range(WINDOW - 6)) / 7
            it = {"branch": b, "sku": sku, **p, "onhand": onhand[(b, sku)], "avg": avg, "peak": peak}
            it.update(levels(it, cycle))
            items.append(it)
    for it in items:   # units other warehouses hold above their max
        it["spare_elsewhere"] = (sum(o["spare"] for o in items if o["sku"] == it["sku"]) - it["spare"]) \
            if it["order"] > 0 else 0
    return items


def levels(it, cycle):
    safety = max(0.0, it["peak"] * it["max_lead"] - it["avg"] * it["lead"])
    mn = roundup(it["avg"] * it["lead"] + safety)
    mx = roundup(mn + it["avg"] * cycle)
    oh = it["onhand"]
    status = "Out of stock" if oh <= 0 else "Order now" if oh < mn else "Overstock" if oh > mx else "OK"
    order = ceiling(mx - oh, it["pack"]) if oh < mn else 0
    return {"safety": safety, "min": mn, "max": mx, "status": status, "order": order,
            "days_left": oh / it["avg"] if it["avg"] > 0 else None,
            "spare": max(0.0, oh - mx)}


# ---------- writing ----------

def write_report(out, items, moves, files, issues, counts, products, branches, report_date, sample=False):
    wb = xlsxwriter.Workbook(out)
    st = X.Styles(wb)
    nb = len(branches)
    sheets = {n: wb.add_worksheet(n) for n in ["Summary", "Reorder", "Settings", "Checks", "Movements", "Tutorial"]}
    for ws in sheets.values():
        X.setup_sheet(ws)
    rupiah_dash = '"Rp" #,##0;-"Rp" #,##0;"–"'
    MILLIONS = '"Rp" #,##0.0,," m"'

    # Settings (written first: other sheets point at it)
    ws = sheets["Settings"]
    ws.set_column("B:B", 14)
    ws.set_column("C:C", 26)
    ws.set_column("D:H", 13)
    ws.write("B2", "Settings", st.get("title"))
    ws.write("B4", "Order cycle", st.get("body"))
    ws.write("C4", DEFAULT_CYCLE, st.get("input", num_format='0 "days"', align="left"))
    ws.data_validation("C4", {"validate": "integer", "criteria": "between", "minimum": 1, "maximum": 120,
                              "error_message": "Enter whole days, 1 to 120."})
    ws.write("B6", "Products", st.get("section"))
    head = ["SKU", "Product", "Unit", "Pack size", "Unit cost", "Lead days", "Longest lead"]
    p0 = 7
    for j, h in enumerate(head):
        ws.write(p0 - 1, 1 + j, h, st.get("header_num" if j >= 3 else "header"))
    for i, (sku, p) in enumerate(products.items()):
        r = p0 + i
        ws.write(r, 1, sku)
        ws.write(r, 2, p["name"])
        ws.write(r, 3, p["unit"])
        ws.write(r, 4, p["pack"], st.get("input", num_format=X.INT))
        ws.write(r, 5, p["cost"], st.get("input", num_format=X.RUPIAH))
        ws.write(r, 6, p["lead"], st.get("input", num_format=X.INT))
        ws.write(r, 7, p["max_lead"], st.get("input", num_format=X.INT))
    pl = p0 + len(products) - 1
    ws.data_validation(p0, 4, pl, 7, {"validate": "integer", "criteria": ">=", "value": 0,
                                       "error_message": "Enter a whole number."})
    ws.data_validation(p0, 5, pl, 5, {"validate": "decimal", "criteria": ">=", "value": 0,
                                       "error_message": "Enter a price of 0 or more."})
    ws.data_validation(p0, 7, pl, 7, {"validate": "custom", "value": f"=H{p0 + 1}>=G{p0 + 1}",
                                       "error_message": "Longest lead must be at least the lead days."})
    for name, col in [("SetSKU", "B"), ("SetPack", "E"), ("SetCost", "F"), ("SetLead", "G"), ("SetMaxLead", "H")]:
        wb.define_name(name, f"=Settings!${col}${p0 + 1}:${col}${pl + 1}")
    wb.define_name("OrderCycle", "=Settings!$C$4")
    ws.freeze_panes(p0, 0)
    ws.protect("", {"format_columns": True, "autofilter": True, "sort": True})

    # Reorder
    ws = sheets["Reorder"]
    items = sorted(items, key=lambda it: (STATUS_ORDER.index(it["status"]),
                                          it["days_left"] if it["days_left"] is not None else 1e9, it["branch"]))
    cols = [  # header, width, format, numeric
        ("Warehouse", 12, None), ("SKU", 10, None), ("Product", 24, None), ("On hand", 10, X.INT),
        ("Days left", 9, X.INT), ("Min", 9, X.INT), ("Max", 9, X.INT), ("Status", 14, None),
        ("Order qty", 10, X.INT_DASH), ("Order value", 14, rupiah_dash), ("Spare elsewhere", 12, X.INT_DASH),
        ("Avg per day", 9, X.DEC1), ("Peak per day", 9, X.DEC1), ("Lead days", 8, X.INT),
        ("Longest lead", 8, X.INT), ("Safety", 9, X.DEC1), ("Pack", 7, X.INT), ("Unit cost", 12, X.RUPIAH),
        ("Above max", 9, X.INT), ("Stock value", 14, X.RUPIAH), ("Overstock value", 14, X.RUPIAH),
    ]
    ws.write("B2", "Reorder list", st.get("title"))
    ws.write("B3", f"Stock on {report_date:%d %b %Y}", st.get("subtitle"))
    ws.write("M3", "Calculation", st.get("muted"))
    h0 = 4
    first, last = h0 + 1, h0 + len(items)
    L = {c[0]: xlsxwriter.utility.xl_col_to_name(1 + j) for j, c in enumerate(cols)}
    rng_ = lambda name: f"${L[name]}${first + 1}:${L[name]}${last + 1}"  # noqa: E731
    for j, (h, w, fmt) in enumerate(cols):
        numeric = fmt is not None
        ws.set_column(1 + j, 1 + j, w, None, {"level": 1, "hidden": True} if j >= 11 else {})
        ws.write(h0, 1 + j, h, st.get("header_num" if numeric else "header"))
    ws.set_column(1 + len(cols), 1 + len(cols), 2, None, {"collapsed": True})
    for i, it in enumerate(items):
        r = first + i
        n = r + 1
        c = lambda name: f"{L[name]}{n}"  # noqa: E731
        f = lambda name: st.get("body", num_format=dict((h, fm) for h, _, fm in cols)[name])  # noqa: E731
        ws.write(r, 1, it["branch"])
        ws.write(r, 2, it["sku"])
        ws.write(r, 3, it["name"])
        ws.write(r, 4, it["onhand"], f("On hand"))
        ws.write(r, 12, it["avg"], f("Avg per day"))
        ws.write(r, 13, it["peak"], f("Peak per day"))
        look = lambda nm: f"INDEX({nm},MATCH({c('SKU')},SetSKU,0))"  # noqa: E731
        ws.write_formula(r, 14, "=" + look("SetLead"), f("Lead days"), it["lead"])
        ws.write_formula(r, 15, "=" + look("SetMaxLead"), f("Longest lead"), it["max_lead"])
        ws.write_formula(r, 17, "=" + look("SetPack"), f("Pack"), it["pack"])
        ws.write_formula(r, 18, "=" + look("SetCost"), f("Unit cost"), it["cost"])
        ws.write_formula(r, 16, f"=MAX(0,{c('Peak per day')}*{c('Longest lead')}-{c('Avg per day')}*{c('Lead days')})",
                         f("Safety"), it["safety"])
        ws.write_formula(r, 6, f"=ROUNDUP({c('Avg per day')}*{c('Lead days')}+{c('Safety')},0)", f("Min"), it["min"])
        ws.write_formula(r, 7, f"=ROUNDUP({c('Min')}+{c('Avg per day')}*OrderCycle,0)", f("Max"), it["max"])
        ws.write_formula(r, 5, f'=IF({c("Avg per day")}>0,{c("On hand")}/{c("Avg per day")},"")', f("Days left"),
                         "" if it["days_left"] is None else it["days_left"])
        ws.write_formula(
            r, 8, f'=IF({c("On hand")}<=0,"Out of stock",IF({c("On hand")}<{c("Min")},"Order now",'
                  f'IF({c("On hand")}>{c("Max")},"Overstock","OK")))', st.get("body", align="center"), it["status"])
        ws.write_formula(r, 9, f"=IF({c('On hand')}<{c('Min')},CEILING({c('Max')}-{c('On hand')},{c('Pack')}),0)",
                         f("Order qty"), it["order"])
        ws.write_formula(r, 10, f"={c('Order qty')}*{c('Unit cost')}", f("Order value"), it["order"] * it["cost"])
        ws.write_formula(r, 19, f"=MAX(0,{c('On hand')}-{c('Max')})", f("Above max"), it["spare"])
        ws.write_formula(r, 11, f"=IF({c('Order qty')}>0,SUMIFS({rng_('Above max')},{rng_('SKU')},{c('SKU')})"
                                f"-{c('Above max')},0)", f("Spare elsewhere"), it["spare_elsewhere"])
        ws.write_formula(r, 20, f"={c('On hand')}*{c('Unit cost')}", f("Stock value"), it["onhand"] * it["cost"])
        ws.write_formula(r, 21, f"={c('Above max')}*{c('Unit cost')}", f("Overstock value"),
                         it["spare"] * it["cost"])
    ws.add_table(h0, 1, last, len(cols), {"name": "Reorder", "style": None,
                                          "columns": [{"header": h} for h, _, _ in cols]})
    for j, (h, _, fmt) in enumerate(cols):   # add_table rewrites the header row: restore its look
        ws.write(h0, 1 + j, h, st.get("header_center" if h == "Status" else "header" if fmt is None else "header_num"))
    sc = f"{L['Status']}{first + 1}:{L['Status']}{last + 1}"
    for text, fmt in [("Out of stock", {"bg_color": X.WARN, "font_color": "#FFFFFF", "bold": True}),
                      ("Order now", {"bg_color": X.WARN_SOFT, "font_color": X.WARN, "bold": True}),
                      ("Overstock", {"bg_color": X.GREY})]:
        ws.conditional_format(sc, {"type": "cell", "criteria": "==", "value": f'"{text}"',
                                   "format": wb.add_format(fmt)})
    X.band_rows(ws, first, last, 1, len(cols), wb)   # after the status colours, so those win
    ws.freeze_panes(h0 + 1, 4)
    ws.repeat_rows(h0)
    ws.set_row(h0, 32)

    # Summary
    ws = sheets["Summary"]
    ws.set_column("B:B", 14)
    ws.set_column("C:I", 18)
    ws.write("B2", "Stock and reorder report", st.get("title"))
    ws.write("B3", f"{nb} warehouses · stock on {report_date:%d %b %Y}" + (" · sample data" if sample else ""),
             st.get("subtitle"))
    t0 = 10
    tl = t0 + nb
    heads = ["Warehouse", "Items", "Out of stock", "Order now", "OK", "Overstock", "Order value", "Stock value"]
    for j, h in enumerate(heads):
        ws.write(t0 - 1, 1 + j, h, st.get("header" if j == 0 else "header_num"))
    ws.set_row(t0 - 1, 20)
    R = lambda name: f"Reorder!{rng_(name)}"  # noqa: E731
    tot = Counter()
    for i, (b, _) in enumerate(branches):
        r, n = t0 + i, t0 + i + 1
        mine = [it for it in items if it["branch"] == b]
        cnt = Counter(it["status"] for it in mine)
        vals = [len(mine), cnt["Out of stock"], cnt["Order now"], cnt["OK"], cnt["Overstock"],
                sum(it["order"] * it["cost"] for it in mine), sum(it["onhand"] * it["cost"] for it in mine)]
        tot.update(dict(zip(heads[1:], vals)))
        ws.write(r, 1, b)
        ws.write_formula(r, 2, f"=COUNTIF({R('Warehouse')},$B{n})", st.get("body", num_format=X.INT), vals[0])
        for j, s in enumerate(["Out of stock", "Order now", "OK", "Overstock"]):
            warn = s in ("Out of stock", "Order now")
            ws.write_formula(r, 3 + j, f'=COUNTIFS({R("Warehouse")},$B{n},{R("Status")},"{s}")',
                             st.get("body", num_format=X.INT_DASH, **({"font_color": X.WARN} if warn else {})),
                             vals[1 + j])
        ws.write_formula(r, 7, f"=SUMIFS({R('Order value')},{R('Warehouse')},$B{n})",
                         st.get("body", num_format=rupiah_dash), vals[5])
        ws.write_formula(r, 8, f"=SUMIFS({R('Stock value')},{R('Warehouse')},$B{n})",
                         st.get("body", num_format=X.RUPIAH), vals[6])
    X.band_rows(ws, t0, tl - 1, 1, 8, wb)
    ws.write(tl, 1, "Total", st.get("total"))
    fmts = [X.INT, X.INT_DASH, X.INT_DASH, X.INT_DASH, X.INT_DASH, rupiah_dash, X.RUPIAH]
    for j in range(7):
        col = xlsxwriter.utility.xl_col_to_name(2 + j)
        ws.write_formula(tl, 2 + j, f"=SUM({col}{t0 + 1}:{col}{tl})", st.get("total", num_format=fmts[j]),
                         tot[heads[1 + j]])

    # KPI tiles (rows 5-6), pointing at the totals
    over_val = sum(it["spare"] * it["cost"] for it in items)
    tiles = [("Items to order", f"=D{tl + 1}+E{tl + 1}", tot["Out of stock"] + tot["Order now"], "kpi_warn", X.INT),
             ("Out of stock", f"=D{tl + 1}", tot["Out of stock"], "kpi_warn", X.INT),
             ("Order value", f"=H{tl + 1}", tot["Order value"], "kpi_value", MILLIONS),
             ("Stock above max", f"=SUM({R('Overstock value')})", over_val, "kpi_value", MILLIONS)]
    for j, (label, formula, val, sty, fmt) in enumerate(tiles):
        col = 1 + j * 2
        ws.write(4, col, label, st.get("kpi_label"))
        ws.write(4, col + 1, "", st.get("kpi_label"))
        ws.write_formula(5, col, formula, st.get(sty, num_format=fmt, align="left"), val)
    ws.set_row(5, 30)

    chart = wb.add_chart({"type": "bar", "subtype": "stacked"})
    colors = {"Out of stock": X.WARN, "Order now": "#F87171", "OK": "#CBD5E1", "Overstock": "#64748B"}
    for j, s in enumerate(["Out of stock", "Order now", "OK", "Overstock"]):
        col = 3 + j
        chart.add_series({
            "name": ["Summary", t0 - 1, col], "categories": ["Summary", t0, 1, tl - 1, 1],
            "values": ["Summary", t0, col, tl - 1, col], "fill": {"color": colors[s]}, "border": {"none": True},
            "gap": 60, "data_labels": {"value": True, "num_format": "#,##0;;", "font": {"color": "#FFFFFF" if j in (0, 3) else X.TEXT,
                                                                "size": 9}},
        })
    chart.set_title({"name": "Items by status", "name_font": {"size": 12, "bold": True, "color": X.TEXT}})
    chart.set_x_axis({"major_gridlines": {"visible": False}, "visible": False})
    chart.set_y_axis({"reverse": True, "num_font": {"color": X.TEXT}, "line": {"none": True}})
    chart.set_legend({"position": "top", "font": {"color": X.TEXT}})
    chart.set_chartarea({"border": {"none": True}})
    chart.set_size({"width": (14 * 7 + 5) + 7 * (18 * 7 + 5), "height": 260})
    ws.insert_chart(tl + 2, 1, chart, {"x_offset": 0, "y_offset": 8})
    ws.activate()
    ws.protect("", {"format_columns": True})

    # Checks
    ws = sheets["Checks"]
    ws.set_column("B:B", 32)
    ws.set_column("C:C", 30)
    ws.set_column("D:D", 26)
    ws.set_column("E:G", 13)
    ws.write("B2", "Checks", st.get("title"))
    ws.write("B3", f"{len(files)} files read", st.get("subtitle"))
    ws.write("B5", "Files", st.get("section"))
    fh = ["File", "Warehouse", "Month", "Header row", "Rows used", "Rows left out"]
    for j, h in enumerate(fh):
        ws.write(5, 1 + j, h, st.get("header_num" if j >= 3 else "header"))
    left_by_file = Counter(i[0] for i in issues if i[3].startswith("Left out") or i[3] == "File left out")
    for i, fi in enumerate(files):
        r = 6 + i
        ws.write(r, 1, fi["file"])
        ws.write(r, 2, fi["branch"] or "Not recognised", st.get("body", **({} if fi["branch"] else
                                                                            {"font_color": X.WARN})))
        ws.write(r, 3, fi["month"] or "")
        ws.write(r, 4, fi["header"] or "", st.get("body", num_format=X.INT))
        ws.write(r, 5, fi["used"], st.get("body", num_format=X.INT))
        ws.write(r, 6, left_by_file[fi["file"]], st.get("body", num_format=X.INT_DASH))
    X.band_rows(ws, 6, 5 + len(files), 1, 6, wb)
    r = 7 + len(files)
    ws.write(r, 1, "What the program did", st.get("section"))
    r += 1
    for j, h in enumerate(["Issue", "What was done", "Rows"]):
        ws.write(r, 1 + j, h, st.get("header_num" if j == 2 else "header"))
    by_kind = Counter()
    for (_, kind), n in counts.items():
        by_kind[kind] += n
    s0 = r + 1
    for kind in FIX:
        if by_kind[kind]:
            r += 1
            ws.write(r, 1, kind)
            ws.write(r, 2, FIX[kind])
            ws.write(r, 3, by_kind[kind], st.get("body", num_format=X.INT))
    X.band_rows(ws, s0, r, 1, 3, wb)
    r += 2
    ws.write(r, 1, "Rows left out or changed", st.get("section"))
    r += 1
    dh = ["File", "Issue", "What was done", "Row", "Value"]
    for j, h in enumerate(dh):
        ws.write(r, 1 + j, h, st.get("header_num" if j == 3 else "header", **({"indent": 1} if h == "Value" else {})))
    d0 = r + 1
    for fname, row_no, kind, done, value in sorted(issues, key=lambda x: (x[0], x[1] or 0)):
        r += 1
        ws.write(r, 1, fname)
        ws.write(r, 2, kind)
        ws.write(r, 3, done)
        ws.write(r, 4, row_no or "", st.get("body", num_format=X.INT))
        ws.write(r, 5, value, st.get("body", indent=1))
    X.band_rows(ws, d0, r, 1, 5, wb)

    # Movements
    ws = sheets["Movements"]
    mh = [("Date", 12, X.DATE), ("Warehouse", 12, None), ("SKU", 10, None), ("Product", 24, None),
          ("In", 9, X.INT_DASH), ("Out", 9, X.INT_DASH), ("File", 30, None), ("Row", 7, X.INT)]
    ws.write("B2", "Movements", st.get("title"))
    ws.write("B3", f"{len(moves):,} rows from all files, cleaned", st.get("subtitle"))
    m0 = 4
    for j, (h, w, fmt) in enumerate(mh):
        ws.set_column(1 + j, 1 + j, w)
    moves = sorted(moves, key=lambda m: (m["date"], m["branch"], m["sku"]))
    fm = {h: st.get("body", num_format=fmt) if fmt else None for h, _, fmt in mh}
    for i, m in enumerate(moves):
        r = m0 + 1 + i
        ws.write_datetime(r, 1, datetime.combine(m["date"], datetime.min.time()), fm["Date"])
        ws.write(r, 2, m["branch"])
        ws.write(r, 3, m["sku"])
        ws.write(r, 4, products[m["sku"]]["name"])
        ws.write(r, 5, m["in"], fm["In"])
        ws.write(r, 6, m["out"], fm["Out"])
        ws.write(r, 7, m["file"])
        ws.write(r, 8, m["row"], fm["Row"])
    ws.add_table(m0, 1, m0 + len(moves), len(mh), {"name": "Movements", "style": None,
                                                    "columns": [{"header": h} for h, _, _ in mh]})
    for j, (h, _, fmt) in enumerate(mh):
        ws.write(m0, 1 + j, h, st.get("header" if fmt in (None, X.DATE) else "header_num"))
    X.band_rows(ws, m0 + 1, m0 + len(moves), 1, len(mh), wb)
    ws.freeze_panes(m0 + 1, 0)
    ws.repeat_rows(m0)

    # Tutorial
    ws = sheets["Tutorial"]
    ws.set_column("B:B", 4)
    ws.set_column("C:C", 90)
    ws.write("B2", "How to use", st.get("title"))
    r = 3
    blocks = [
        ("Read the report", [
            "Summary: one row per warehouse. Red numbers need action.",
            "Reorder: filter Status for Out of stock or Order now.",
            "Order qty is rounded up to the supplier's pack size.",
            "Spare elsewhere: units other warehouses hold above their max. Move these before buying more.",
            "Click + above column M (Reorder) to see the calculation.",
        ]),
        ("Change the rules", [
            "Settings: change any blue cell. The whole report updates.",
            "Order cycle = days between two orders to the supplier.",
            "Lead days = usual days from order to arrival. Longest lead = the slowest it has been.",
        ]),
        ("Make next month's report", [
            "Put every warehouse file and master.xlsx in one folder.",
            "Run: python stock-reorder/build.py \"<folder>\"",
            "Open Checks to see what the program fixed or left out.",
        ]),
        ("How the numbers are worked out", [
            f"Avg per day = units out in the last {WINDOW} days ÷ {WINDOW}",
            "Peak per day = busiest 7 days ÷ 7",
            "Safety = peak per day × longest lead − avg per day × lead days",
            "Min = avg per day × lead days + safety",
            "Max = min + avg per day × order cycle",
            "Order qty = max − on hand, rounded up to the pack size, when on hand is below min",
            "On hand = opening stock + all in − all out",
        ]),
    ]
    k = 0
    for title, lines in blocks:
        r += 1
        ws.write(r, 1, title, st.get("section"))
        for line in lines:
            r += 1
            k += 1
            ws.write(r, 1, k, st.get("step_no"))
            ws.write(r, 2, line)
        r += 1
    if sample:
        ws.write(r + 1, 1, "All names and numbers in this file are made up.", st.get("muted"))
    ws.set_landscape()

    wb.close()


class InputError(Exception):
    """A problem with the input folder, worded for the person who made it."""


def run(folder, out, progress=None, sample=False):
    """Read every file in `folder`, write the report to `out` and return a short summary.
    `progress(done, total, name)` is called after each file (used by the web version).
    `sample` marks the workbook as made from the made-up sample files."""
    folder, out = Path(folder), Path(out)
    paths = sorted(p for p in folder.iterdir() if p.suffix.lower() in (".xlsx", ".xlsm") and not p.name.startswith("~$"))
    masters = [p for p in paths if is_master(p)]
    if not masters:
        raise InputError("No master file found: a workbook with a 'Products' sheet.")
    products, branches, opening, opening_date = read_master(masters[0])

    moves, files, issues, counts = [], [], [], Counter()
    todo = [p for p in paths if p not in masters]
    for k, p in enumerate(todo):
        b = which_branch(p, branches)
        if b is None:
            issues.append((p.name, None, "Warehouse not recognised from the file name", "File left out", ""))
            files.append({"file": p.name, "branch": None, "month": None, "header": None, "used": 0})
        else:
            got, month, h = read_branch_file(p, b, products, issues, counts)
            files.append({"file": p.name, "branch": b, "month": date(*month, 1).strftime("%b %Y") if month else None,
                          "header": h + 1 if h is not None else None, "used": len(got)})
            moves += [m for m in got if opening_date is None or m["date"] > opening_date]
        if progress:
            progress(k + 1, len(todo), p.name)
    if not moves:
        raise InputError("No usable rows found in the warehouse files.")
    files.sort(key=lambda f: (f["branch"] or "~", datetime.strptime(f["month"], "%b %Y") if f["month"] else datetime.max))

    report_date = max(m["date"] for m in moves)
    items = compute(moves, products, branches, opening, report_date, DEFAULT_CYCLE)
    out.parent.mkdir(parents=True, exist_ok=True)
    write_report(out, items, moves, files, issues, counts, products, branches, report_date, sample)
    return summarise(items, moves, files, issues, counts, branches, report_date)


def summarise(items, moves, files, issues, counts, branches, report_date):
    by_kind = Counter()
    for (_, kind), n in counts.items():
        by_kind[kind] += n
    order = sorted((it for it in items if it["order"] > 0),
                   key=lambda it: (STATUS_ORDER.index(it["status"]), it["days_left"] or 0))
    return {
        "report_date": report_date.isoformat(),
        "rows": len(moves),
        "files": len(files),
        "files_left_out": sum(1 for f in files if not f["used"]),
        "status": {s: sum(1 for it in items if it["status"] == s) for s in STATUS_ORDER},
        "order_value": sum(it["order"] * it["cost"] for it in items),
        "over_value": sum(it["spare"] * it["cost"] for it in items),
        "branches": [{
            "name": b,
            **{s: sum(1 for it in items if it["branch"] == b and it["status"] == s) for s in STATUS_ORDER},
            "order_value": sum(it["order"] * it["cost"] for it in items if it["branch"] == b),
        } for b, _ in branches],
        "to_order": [{
            "branch": it["branch"], "sku": it["sku"], "name": it["name"], "onhand": it["onhand"],
            "status": it["status"], "order": it["order"], "spare_elsewhere": it["spare_elsewhere"],
        } for it in order],
        "fixes": [{"issue": k, "done": FIX[k], "rows": by_kind[k]} for k in FIX if by_kind[k]],
    }


def main():
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("folder", type=Path)
    ap.add_argument("-o", "--out", type=Path, default=Path("Stock reorder report.xlsx"))
    ap.add_argument("--sample", action="store_true", help="label the workbook as made from sample files")
    a = ap.parse_args()
    try:
        s = run(a.folder, a.out, sample=a.sample)
    except InputError as e:
        sys.exit(str(e))
    print(f"{s['rows']:,} rows from {s['files']} files -> {a.out}")
    print("  " + ", ".join(f"{k}: {v}" for k, v in s["status"].items()), f"| issues listed: {sum(f['rows'] for f in s['fixes'])}")


if __name__ == "__main__":
    main()
