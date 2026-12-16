"""Bank reconciliation: match a month of incoming bank transfers to the open invoices and build one workbook.

    python bank-reconciliation/build.py bank-reconciliation/sample/input -o "Bank reconciliation.xlsx"

Input: one folder with the bank statement (CSV or Excel, as the bank exports it) and the invoice list
(Excel, with an optional Clients sheet of the names clients use at the bank). See README.md.
"""
import argparse
import csv
import io
import re
import sys
from collections import Counter, defaultdict
from datetime import date, datetime, timedelta
from itertools import combinations
from pathlib import Path

import xlsxwriter
from openpyxl import load_workbook
from xlsxwriter.utility import xl_col_to_name
from xlsxwriter.worksheet import Worksheet

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from common import xlstyle as X  # noqa: E402

TOLERANCE = 10_000      # Rp: a difference this small is a transfer fee or rounding, not a part payment
PPH23 = 0.02            # withheld by clients on services, on the price before PPN
MAX_GROUP = 4           # most invoices one transfer is tried against

HEAD = {  # role -> header words (lowercase, spaces collapsed)
    "date": {"tanggal", "tanggal transaksi", "tgl", "date", "transaction date", "posting date", "tgl transaksi"},
    "desc": {"keterangan", "deskripsi", "description", "uraian", "remark", "remarks", "details", "berita"},
    "amount": {"jumlah", "nominal", "amount", "mutasi"},
    "credit": {"kredit", "credit", "cr", "masuk", "uang masuk"},
    "debit": {"debet", "debit", "db", "keluar", "uang keluar"},
    "side": {"db/cr", "d/k", "cr/db", "dk", "type", "jenis"},
    "balance": {"saldo", "balance"},
    "inv": {"no invoice", "no. invoice", "invoice", "invoice no", "nomor invoice", "no faktur", "no. faktur",
            "faktur", "nomor", "no"},
    "inv_date": {"tanggal", "tanggal invoice", "tgl", "date", "invoice date"},
    "client": {"pelanggan", "customer", "client", "klien", "nama pelanggan", "customer name"},
    "dpp": {"dpp", "subtotal", "net", "harga jual", "nilai", "amount before tax", "dasar pengenaan pajak"},
    "ppn": {"ppn", "vat", "tax"},
    "total": {"total", "grand total", "jumlah tagihan", "total tagihan", "amount due", "jumlah"},
    "due": {"jatuh tempo", "due", "due date", "tgl jatuh tempo"},
    "bank_name": {"nama di bank", "bank name", "nama rekening", "alias", "nama lain"},
}
GENERIC = {"pt", "cv", "tbk", "ud", "the", "and", "dan"}


class InputError(Exception):
    """A problem with the input files that the user can fix."""


# ---------- reading ----------

def key(v):
    return re.sub(r"\s+", " ", re.sub(r"[()\[\]._:]", " ", str(v or ""))).strip().lower()


def clean(v):
    return str(v).strip().strip("'\"").strip() if v is not None else ""


def to_num(v):
    """Rupiah in any common form: 1234567, '1.234.567,00', '1,234,567.00', '1.234.567,00 CR'."""
    if v is None or v == "":
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = re.sub(r"(?i)rp|idr|cr|db|\s|'", "", str(v))
    if not s:
        return None
    if re.fullmatch(r"-?\d{1,3}(\.\d{3})+(,\d+)?", s) or re.fullmatch(r"-?\d+,\d{1,2}", s):
        s = s.replace(".", "").replace(",", ".")
    else:
        s = s.replace(",", "")
    try:
        return float(s)
    except ValueError:
        return None


def to_date(v, year=None):
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, (int, float)) and 20000 < v < 80000:
        return date(1899, 12, 30) + timedelta(days=int(v))
    s = clean(v)
    for fmt in ("%d/%m/%Y", "%d-%m-%Y", "%Y-%m-%d", "%d/%m/%y", "%d %b %Y", "%d %B %Y"):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            pass
    m = re.fullmatch(r"(\d{1,2})[/-](\d{1,2})", s)
    if m and year:
        return date(year, int(m.group(2)), int(m.group(1)))
    return None


def rows_of(path):
    """Every sheet of a workbook, or the CSV, as lists of rows (CSV delimiter detected)."""
    if path.suffix.lower() == ".csv":
        raw = path.read_bytes()
        for enc in ("utf-8-sig", "cp1252", "latin-1"):
            try:
                text = raw.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        lines = text.splitlines()
        delim = max(";,\t|", key=lambda d: sum(ln.count(d) for ln in lines[:40]))
        return [("csv", list(csv.reader(io.StringIO(text), delimiter=delim)))]
    wb = load_workbook(path, data_only=True, read_only=True)
    out = [(ws.title, [list(r) for r in ws.iter_rows(values_only=True)]) for ws in wb.worksheets]
    wb.close()
    return out


def find_header(rows, need, roles):
    for i, row in enumerate(rows[:30]):
        heads = [key(c) for c in row]
        col = {}
        for role in roles:
            for j, h in enumerate(heads):
                if h in HEAD[role] and j not in col.values():
                    col[role] = j
                    break
        if all(r in col for r in need):
            return i, col
    return None, None


def read_statement(path):
    """Bank lines and the statement's own totals (if printed), from any common export layout."""
    for _, rows in rows_of(path):
        i, col = find_header(rows, ["date", "desc"], ["date", "desc", "credit", "debit", "amount", "side",
                                                      "balance"])
        if i is None or not ({"amount", "credit"} & col.keys()):
            continue
        text = " ".join(" ".join(clean(c) for c in r) for r in rows[:i])
        years = re.findall(r"\b(20\d\d)\b", text)
        year = int(years[-1]) if years else None
        totals = {}
        lines = []
        for k, r in enumerate(rows[i + 1:], start=i + 2):
            cell = lambda role: r[col[role]] if role in col and col[role] < len(r) else None  # noqa: E731
            first = clean(r[0]) if r else ""
            m = re.match(r"(?i)(saldo awal|opening balance|mutasi kredit|total credit|mutasi debet|total debit|"
                         r"saldo akhir|closing balance)\s*:?\s*(.*)", first)
            if m:
                rest = m.group(2) or (clean(r[1]) if len(r) > 1 else "")
                kind = {"saldo awal": "opening", "opening balance": "opening", "mutasi kredit": "credit",
                        "total credit": "credit", "mutasi debet": "debit", "total debit": "debit",
                        "saldo akhir": "closing", "closing balance": "closing"}[m.group(1).lower()]
                totals[kind] = to_num(rest)
                continue
            d = to_date(cell("date"), year)
            desc = clean(cell("desc"))
            if d is None or not desc:
                continue
            if "credit" in col:
                cr, db = to_num(cell("credit")) or 0.0, to_num(cell("debit")) or 0.0
            else:
                raw = clean(cell("amount"))
                amt = to_num(raw) or 0.0
                side = clean(cell("side")).upper() if "side" in col else ""
                if not side:
                    side = "DB" if re.search(r"(?i)\bD[BK]?\b|-$", raw) or amt < 0 else \
                        "CR" if re.search(r"(?i)\bCR\b|\bK\b", raw) else ("DB" if amt < 0 else "CR")
                cr, db = (abs(amt), 0.0) if side.startswith(("C", "K")) else (0.0, abs(amt))
            lines.append({"row": k, "date": d, "desc": desc, "in": cr, "out": db,
                          "balance": to_num(cell("balance"))})
        if lines:
            return lines, totals
    raise InputError(f"{path.name}: no table with a date, a description and an amount.")


def read_invoices(path):
    sheets = rows_of(path)
    invoices, aliases = [], {}
    for name, rows in sheets:
        i, col = find_header(rows, ["inv", "client", "total"], ["inv", "inv_date", "client", "dpp", "ppn", "total",
                                                                "due"])
        if i is not None:
            for k, r in enumerate(rows[i + 1:], start=i + 2):
                cell = lambda role: r[col[role]] if role in col and col[role] < len(r) else None  # noqa: E731
                no, client, total = clean(cell("inv")), clean(cell("client")), to_num(cell("total"))
                if not no or not client or total is None:
                    continue
                dpp = to_num(cell("dpp"))
                ppn = to_num(cell("ppn"))
                if dpp is None:
                    dpp = round(total / 1.11) if ppn is None else total - ppn
                if ppn is None:
                    ppn = total - dpp
                d = to_date(cell("inv_date"))
                due = to_date(cell("due")) or (d + timedelta(days=30) if d else None)
                invoices.append({"no": no, "date": d, "client": client, "dpp": dpp, "ppn": ppn, "total": total,
                                 "due": due, "row": k})
            continue
        i, col = find_header(rows, ["client", "bank_name"], ["client", "bank_name"])
        if i is not None:
            for r in rows[i + 1:]:
                c = clean(r[col["client"]]) if col["client"] < len(r) else ""
                a = clean(r[col["bank_name"]]) if col["bank_name"] < len(r) else ""
                if c and a:
                    aliases.setdefault(c, []).extend(x.strip() for x in re.split(r"[;,]", a) if x.strip())
    return invoices, aliases


# ---------- matching ----------

def words(s):
    return [w for w in re.split(r"[^a-z0-9]+", s.lower()) if w]


def client_of(desc, clients, aliases):
    """The client whose name (or a known bank name) appears in the description as a whole phrase."""
    text = " " + " ".join(words(desc)) + " "
    best, score = None, 0
    for c in clients:
        for name in [c] + aliases.get(c, []):
            need = [w for w in words(name) if w not in GENERIC]
            phrase = " " + " ".join(need) + " "
            if need and phrase in text and len(phrase) > score:
                best, score = c, len(phrase)
    return best


def invoice_refs(desc, invoices):
    """Invoice numbers written in the description: INV-2026-1043, INV 1043, inv 1043."""
    found = []
    for m in re.finditer(r"(?i)\binv(?:oice)?\b[\s\-.:#/]*((?:no\.?\s*)?[\d\-/ ]{3,14})", desc):
        digits = re.sub(r"\D", "", m.group(1))
        if len(digits) < 3:
            continue
        for inv in invoices:
            own = re.sub(r"\D", "", inv["no"])
            if own == digits or own.endswith(digits):
                found.append(inv)
    return list(dict.fromkeys(i["no"] for i in found))


def fit(amount, invs, rem, rate, tol):
    """How `amount` settles these invoices: exact, minus PPh 23, short by a fee, or not at all.
    Returns (kind, pph per invoice, difference) or None."""
    owed = sum(rem[i["no"]] for i in invs)
    pph = {i["no"]: (round(i["dpp"] * rate) if abs(rem[i["no"]] - i["total"]) < 1 else 0) for i in invs}
    tax = sum(pph.values())
    if abs(amount - owed) <= 1:
        return "exact", {k: 0 for k in pph}, 0.0
    if tax and abs(amount - (owed - tax)) <= 1:
        return "pph", pph, 0.0
    if 0 < owed - amount <= tol:
        return "fee", {k: 0 for k in pph}, owed - amount
    if tax and 0 < owed - tax - amount <= tol:
        return "pph+fee", pph, owed - tax - amount
    return None


def reconcile(lines, invoices, aliases, tol=TOLERANCE, rate=PPH23):
    by_no = {i["no"]: i for i in invoices}
    clients = sorted({i["client"] for i in invoices} | set(aliases))
    rem = {i["no"]: i["total"] for i in invoices}
    matches, review = [], []

    def apply(line, invs, kind, pph, diff, rule):
        """Record a settlement: cash per invoice, PPh 23 per invoice, the difference on the last one."""
        left = line["in"]
        for n, inv in enumerate(invs):
            last = n == len(invs) - 1
            owed = rem[inv["no"]]
            tax = pph.get(inv["no"], 0)
            d = diff if last else 0.0
            cash = left if last else min(left, owed - tax)
            matches.append({"line": line["id"], "date": line["date"], "invoice": inv["no"], "client": inv["client"],
                            "cash": cash, "pph": tax, "diff": d, "rule": rule})
            rem[inv["no"]] = owed - cash - tax - d
            left -= cash
        line["rule"] = rule
        line["invoices"] = [i["no"] for i in invs]

    def subset_fit(amount, pool):
        pool = sorted(pool, key=lambda i: (i["date"] or date.min, i["no"]))[:12]
        for size in range(2, min(MAX_GROUP, len(pool)) + 1):
            for combo in combinations(pool, size):
                f = fit(amount, list(combo), rem, rate, tol)
                if f:
                    return list(combo), f
        return None, None

    for ln in lines:
        ln.setdefault("rule", "")
        ln.setdefault("invoices", [])
        if not ln["in"]:
            d = ln["desc"].upper()
            ln["category"] = ("Bank charges" if re.search(r"BIAYA|ADM|CHARGE|FEE", d) else
                              "Tax" if re.search(r"PAJAK|TAX", d) else "Payment out")
            continue
        if re.search(r"(?i)\b(bunga|interest|jasa giro)\b", ln["desc"]):
            ln["category"] = "Bank interest"
            continue
        ln["category"] = "Client payment"
        amount = ln["in"]
        client = client_of(ln["desc"], clients, aliases)
        ln["client"] = client
        refs = [by_no[n] for n in invoice_refs(ln["desc"], invoices)]
        own_open = [i for i in invoices if i["client"] == client and rem[i["no"]] > tol] if client else []
        own_open.sort(key=lambda i: (i["date"] or date.min, i["no"]))

        if refs:
            open_refs = [i for i in refs if rem[i["no"]] > tol]
            if not open_refs:
                inv = refs[0]
                apply(ln, [inv], "exact", {}, 0.0, "Already paid")
                review.append((ln, "Paid twice?", f"{inv['no']} was already paid. Refund or keep as credit?"))
                continue
            f = fit(amount, open_refs, rem, rate, tol)
            if f:
                apply(ln, open_refs, *f, "Invoice number")
                continue
            single = next((i for i in own_open if fit(amount, [i], rem, rate, tol)), None)
            if single:
                apply(ln, [single], *fit(amount, [single], rem, rate, tol), "Client and amount")
                review.append((ln, "Number does not fit",
                               f"Says {', '.join(i['no'] for i in refs)}; the amount fits {single['no']}."))
                continue
            owed = sum(rem[i["no"]] for i in open_refs)
            if amount < owed:
                apply(ln, open_refs, "part", {}, 0.0, "Part payment")
                review.append((ln, "Part payment", f"Rp {owed - amount:,.0f} still owed on "
                                                   f"{', '.join(i['no'] for i in open_refs)}."))
            else:
                apply(ln, open_refs, "over", {}, 0.0, "Invoice number")
                review.append((ln, "Paid too much", f"Rp {amount - owed:,.0f} more than owed."))
            continue

        if client:
            single = next((i for i in own_open if fit(amount, [i], rem, rate, tol)), None)
            if single:
                f = fit(amount, [single], rem, rate, tol)
                apply(ln, [single], *f, "Client and amount")
                continue
            combo, f = subset_fit(amount, own_open)
            if combo:
                apply(ln, combo, *f, "Several invoices")
                continue
            if own_open and amount < rem[own_open[0]["no"]]:
                apply(ln, [own_open[0]], "part", {}, 0.0, "Part payment")
                review.append((ln, "Part payment", f"Rp {rem[own_open[0]['no']]:,.0f} still owed on "
                                                   f"{own_open[0]['no']}."))
                continue
            ln["category"] = "Money in"
            review.append((ln, "Not matched", f"From {client}, but the amount fits no open invoice."))
            continue

        exact = [i for i in invoices if rem[i["no"]] > tol and abs(rem[i["no"]] - amount) <= 1]
        if len(exact) == 1:
            apply(ln, exact, "exact", {}, 0.0, "Amount only")
            review.append((ln, "Amount only", f"No name or number: matched to {exact[0]['no']} on the amount alone."))
            continue
        ln["category"] = "Money in"
        review.append((ln, "Not matched", "No client name, no invoice number and no unique amount."))
    return matches, review, rem


# ---------- writing ----------

RP = X.RUPIAH
RP_DASH = '"Rp" #,##0;-"Rp" #,##0;"–"'
MILLIONS = '"Rp" #,##0.0,," m"'
WARN_WORDS = {"Overdue", "Paid twice?", "Overpaid", "Not matched", "Part matched"}


def tf(formula):
    return Worksheet._prepare_table_formula(formula)


def serial(d):
    return (d - date(1899, 12, 30)).days if d else ""


def add_table(wb, ws, st, name, top, cols, rows, first_col=1, freeze=True):
    """Excel table, plain banded rows, the site's header. cols: (header, width, fmt, input, formula)."""
    n = max(len(rows), 1)
    last_col = first_col + len(cols) - 1
    fmts = {}
    for j, (h, w, fmt, inp, _) in enumerate(cols):
        ws.set_column(first_col + j, first_col + j, w)
        extra = {"num_format": fmt} if fmt else {}
        if fmt == X.DATE:
            extra["align"] = "left"
        if h in ("Status", "Rule", "Category") or (fmt == X.DATE and j > 0):
            extra["indent"] = 1
        fmts[h] = st.get("input", border=0, **extra) if inp else st.get("body", **extra)
    spec = {"name": name, "style": None, "autofilter": True, "columns": []}
    for h, _, fmt, _, f in cols:
        right = fmt not in (None, X.DATE)
        c = {"header": h, "format": fmts[h],
             "header_format": st.get("header_num" if right else "header",
                                     **({"indent": 1} if h in ("Status", "Rule", "Category") or
                                        (fmt == X.DATE and len(spec["columns"]) > 0) else {}))}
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
    a = xl_col_to_name(first_col)
    ws.conditional_format(top + 1, first_col, top + n + 500, last_col, {
        "type": "formula", "criteria": f'=AND(MOD(ROW(),2)=0,${a}{top + 2}<>"")',
        "format": wb.add_format({"bg_color": X.BAND})})
    if freeze:
        ws.freeze_panes(top + 1, 0)
    return top + n


def warn_words(wb, ws, first_row, col, last_row):
    fmt = wb.add_format({"font_color": X.WARN, "bold": True})
    for w in WARN_WORDS:
        ws.conditional_format(first_row, col, last_row, col, {"type": "cell", "criteria": "==",
                                                              "value": f'"{w}"', "format": fmt})


def status_of(inv, m_rows, asof, tol):
    cash = sum(m["cash"] for m in m_rows)
    pph = sum(m["pph"] for m in m_rows)
    diff = sum(m["diff"] for m in m_rows)
    settled = cash + pph + diff
    remaining = inv["total"] - settled
    if settled == 0:
        st = "Overdue" if inv["due"] and asof > inv["due"] else "Open"
    elif settled > inv["total"] + tol:
        st = "Paid twice?" if len(m_rows) > 1 else "Overpaid"
    elif remaining > tol:
        st = "Partly paid"
    else:
        st = "Paid, PPh 23 cut" if pph > 0 else "Paid"
    days = (asof - inv["due"]).days if inv["due"] and remaining > tol and asof > inv["due"] else 0
    return cash, pph, diff, settled, remaining, st, days


AGE = [("Not due yet", None, 0), ("1–30 days late", 1, 30), ("31–60 days late", 31, 60),
       ("61–90 days late", 61, 90), ("Over 90 days late", 91, None)]


def write_report(out, lines, invoices, matches, review, totals, settings, files, sample=False):
    wb = xlsxwriter.Workbook(out, {"use_future_functions": True})
    st = X.Styles(wb)
    names = ["Summary", "Review", "Invoices", "Bank", "Matches", "Settings", "Tutorial"]
    sh = {n: wb.add_worksheet(n) for n in names}
    for ws in sh.values():
        X.setup_sheet(ws)
    asof, tol, rate = settings["asof"], settings["tol"], settings["rate"]
    by_inv = defaultdict(list)
    for m in matches:
        by_inv[m["invoice"]].append(m)

    # ---- Settings ----
    ws = sh["Settings"]
    ws.write("B2", "Settings", st.get("title"))
    ws.set_column("B:B", 26)
    ws.set_column("C:C", 14)
    ws.write("B4", "Status on")
    ws.write_datetime("C4", datetime.combine(asof, datetime.min.time()),
                      st.get("input", num_format=X.DATE, align="right"))
    ws.write("B5", "Small difference up to")
    ws.write("C5", tol, st.get("input", num_format=RP))
    ws.write("B6", "PPh 23 rate")
    ws.write("C6", rate, st.get("input", num_format="0.0%"))
    ws.data_validation("C4", {"validate": "date", "criteria": ">", "value": date(2000, 1, 1),
                              "error_message": "Enter a date."})
    ws.data_validation("C5", {"validate": "decimal", "criteria": ">=", "value": 0,
                              "error_message": "Enter an amount of 0 or more."})
    ws.data_validation("C6", {"validate": "decimal", "criteria": "between", "minimum": 0, "maximum": 0.2,
                              "error_message": "Enter a rate between 0% and 20%."})
    wb.define_name("AsOf", "=Settings!$C$4")
    wb.define_name("Tolerance", "=Settings!$C$5")
    ws.write("B8", "Files read", st.get("section"))
    for j, h in enumerate(["File", "What it is", "Rows"]):
        ws.write(8, 1 + j, h, st.get("header_num" if h == "Rows" else "header"))
    ws.set_column("D:D", 16)
    for k, f in enumerate(files):
        ws.write(9 + k, 1, f["file"])
        ws.write(9 + k, 2, f["kind"])
        ws.write(9 + k, 3, f["rows"], st.get("body", num_format=X.INT))
    ws.set_column("C:C", 18)
    r = 10 + len(files)
    if totals:
        ws.write(r, 1, "Statement check", st.get("section"))
        for j, h in enumerate(["", "From the lines", "Statement", ""]):
            ws.write(r + 1, 1 + j, h, st.get("header_num" if j in (1, 2) else "header"))
        ws.set_column("E:E", 16)
        got_in = sum(ln["in"] for ln in lines)
        got_out = sum(ln["out"] for ln in lines)
        opening = totals.get("opening")
        checks = [("Money in", got_in, totals.get("credit")), ("Money out", got_out, totals.get("debit"))]
        if opening is not None:
            checks.append(("Closing balance", opening + got_in - got_out, totals.get("closing")))
        for k, (label, ours, printed) in enumerate(checks):
            rr = r + 2 + k
            ws.write(rr, 1, label)
            ws.write(rr, 2, ours, st.get("body", num_format=RP))
            ws.write(rr, 3, printed if printed is not None else "–", st.get("body", num_format=RP, align="right"))
            ok = printed is not None and abs(printed - ours) < 1
            ws.write(rr, 4, "Agrees" if ok else "Check" if printed is not None else "",
                     st.get("body", indent=1, **({} if ok else {"font_color": X.WARN, "bold": True})))
        X.band_rows(ws, r + 2, r + 1 + len(checks), 1, 4, wb)

    # ---- Matches (the audit trail; add a row to place money by hand) ----
    ws = sh["Matches"]
    ws.write("B2", "Matches", st.get("title"))
    ws.write("B3", "Which bank line paid which invoice. Add a row to match one by hand.", st.get("subtitle"))
    cols = [("Line", 7, X.INT, True, None), ("Date", 13, X.DATE, False,
                                              '=IFERROR(INDEX(BankLines[Date],MATCH([@Line],BankLines[Line],0)),"")'),
            ("Invoice", 15, None, True, None),
            ("Client", 14, None, False, '=IFERROR(INDEX(InvoiceList[Client],MATCH([@Invoice],InvoiceList[Invoice],0)),'
                                        '"Unknown invoice")'),
            ("Cash", 14, RP, True, None), ("PPh 23", 12, RP_DASH, True, None),
            ("Difference", 11, RP_DASH, True, None), ("Rule", 18, None, True, None)]
    rows = [{"Line": m["line"], "Date": serial(m["date"]), "Invoice": m["invoice"], "Client": m["client"],
             "Cash": m["cash"], "PPh 23": m["pph"], "Difference": m["diff"], "Rule": m["rule"]} for m in matches]
    last = add_table(wb, ws, st, "MatchList", 4, cols, rows)
    ws.data_validation(5, 3, last + 300, 3, {"validate": "list", "source": "=InvoiceNos",
                                             "error_message": "Pick an invoice number from Invoices."})
    ws.data_validation(5, 1, last + 300, 1, {"validate": "integer", "criteria": ">", "value": 0,
                                             "error_message": "Enter a line number from Bank."})
    ws.conditional_format(5, 4, last + 300, 4, {"type": "cell", "criteria": "==", "value": '"Unknown invoice"',
                                                 "format": wb.add_format({"font_color": X.WARN, "bold": True})})

    # ---- Invoices ----
    ws = sh["Invoices"]
    ws.write("B2", "Invoices", st.get("title"))
    ws.write("B3", "Status on the date in Settings", st.get("subtitle"))
    cols = [("Invoice", 15, None, False, None), ("Date", 13, X.DATE, False, None), ("Client", 14, None, False, None),
            ("DPP", 14, RP, False, None), ("PPN", 13, RP, False, None), ("Total", 14, RP, False, None),
            ("Due", 14, X.DATE, False, None),
            ("Cash", 14, RP_DASH, False, "=SUMIFS(MatchList[Cash],MatchList[Invoice],[@Invoice])"),
            ("PPh 23", 12, RP_DASH, False, "=SUMIFS(MatchList[PPh 23],MatchList[Invoice],[@Invoice])"),
            ("Difference", 11, RP_DASH, False, "=SUMIFS(MatchList[Difference],MatchList[Invoice],[@Invoice])"),
            ("Still owed", 14, RP_DASH, False, "=[@Total]-[@Cash]-[@[PPh 23]]-[@Difference]"),
            ("Status", 15, None, False,
             '=IF([@Cash]+[@[PPh 23]]+[@Difference]=0,IF(AsOf>[@Due],"Overdue","Open"),'
             'IF([@[Still owed]]<-Tolerance,IF(COUNTIFS(MatchList[Invoice],[@Invoice])>1,"Paid twice?","Overpaid"),'
             'IF([@[Still owed]]>Tolerance,"Partly paid",IF([@[PPh 23]]>0,"Paid, PPh 23 cut","Paid"))))'),
            ("Days late", 10, X.INT_DASH, False,
             "=IF(AND([@[Still owed]]>Tolerance,AsOf>[@Due]),AsOf-[@Due],0)"),
            ("Paid by line", 12, None, False,
             '=IFERROR(INDEX(MatchList[Line],MATCH([@Invoice],MatchList[Invoice],0)),"")')]
    rows = []
    inv_state = {}
    for inv in invoices:
        cash, pph, diff, settled, remaining, s, days = status_of(inv, by_inv[inv["no"]], asof, tol)
        inv_state[inv["no"]] = (remaining, s, days, pph)
        first = by_inv[inv["no"]][0]["line"] if by_inv[inv["no"]] else ""
        rows.append({"Invoice": inv["no"], "Date": inv["date"], "Client": inv["client"], "DPP": inv["dpp"],
                     "PPN": inv["ppn"], "Total": inv["total"], "Due": inv["due"], "Cash": cash, "PPh 23": pph,
                     "Difference": diff, "Still owed": remaining, "Status": s, "Days late": days,
                     "Paid by line": first})
    last = add_table(wb, ws, st, "InvoiceList", 4, cols, rows)
    warn_words(wb, ws, 5, 12, last + 300)
    wb.define_name("InvoiceNos", "=InvoiceList[Invoice]")

    # ---- Bank ----
    ws = sh["Bank"]
    ws.write("B2", "Bank", st.get("title"))
    ws.write("B3", "Every line of the statement", st.get("subtitle"))
    cols = [("Line", 6, X.INT, False, None), ("Date", 13, X.DATE, False, None),
            ("Description", 64, None, False, None), ("In", 14, RP_DASH, False, None),
            ("Out", 14, RP_DASH, False, None), ("Category", 15, None, False, None),
            ("Matched", 14, RP_DASH, False,
             "=SUMIFS(MatchList[Cash],MatchList[Line],[@Line])"),
            ("Status", 13, None, False,
             '=IF([@In]=0,"",IF([@Category]="Bank interest","Interest",IF([@In]-[@Matched]<=Tolerance,"Matched",'
             'IF([@Matched]>0,"Part matched","Not matched"))))'),
            ("Rule", 19, None, False, None), ("Invoices", 46, None, False, None)]
    rows = []
    for ln in lines:
        matched = sum(m["cash"] for m in matches if m["line"] == ln["id"])
        s = ("" if not ln["in"] else "Interest" if ln["category"] == "Bank interest" else
             "Matched" if ln["in"] - matched <= tol else "Part matched" if matched > 0 else "Not matched")
        rows.append({"Line": ln["id"], "Date": ln["date"], "Description": ln["desc"], "In": ln["in"],
                     "Out": ln["out"], "Category": ln["category"], "Matched": matched, "Status": s,
                     "Invoices": ", ".join(ln["invoices"]), "Rule": ln["rule"]})
        ln["status"] = s
    last = add_table(wb, ws, st, "BankLines", 4, cols, rows)
    warn_words(wb, ws, 5, 8, last + 300)

    # ---- Review ----
    ws = sh["Review"]
    ws.write("B2", "Review", st.get("title"))
    ws.write("B3", "Lines a person should look at before closing the month", st.get("subtitle"))
    for c, w in {"B": 7, "C": 12, "D": 68, "E": 14, "F": 20, "G": 56}.items():
        ws.set_column(f"{c}:{c}", w)
    decide = ("Not matched", "Paid twice?", "Paid too much")
    order = ["Not matched", "Paid twice?", "Paid too much", "Number does not fit", "Amount only", "Part payment"]
    rv = sorted(review, key=lambda x: (order.index(x[1]) if x[1] in order else 99, x[0]["date"], x[0]["id"]))
    r = 3
    for title, part in (("Needs a decision", [x for x in rv if x[1] in decide]),
                        ("Matched, worth a look", [x for x in rv if x[1] not in decide])):
        r += 2
        ws.write(r, 1, title, st.get("section"))
        r += 1
        for j, h in enumerate(["Line", "Date", "Description", "In", "Why", "What to do"]):
            ws.write(r, 1 + j, h, st.get("header_num" if h in ("Line", "In") else "header",
                                         **({"indent": 1} if h in ("Why", "Date") else {})))
        r0 = r + 1
        for ln, why, todo in part:
            r += 1
            ws.write(r, 1, ln["id"], st.get("body", num_format=X.INT))
            ws.write_datetime(r, 2, datetime.combine(ln["date"], datetime.min.time()),
                              st.get("body", num_format=X.DATE, align="left", indent=1))
            ws.write(r, 3, ln["desc"])
            ws.write(r, 4, ln["in"], st.get("body", num_format=RP))
            ws.write(r, 5, why, st.get("body", indent=1, **({"font_color": X.WARN, "bold": True}
                                                             if why in decide else {})))
            ws.write(r, 6, todo)
        if not part:
            r += 1
            ws.write(r, 1, "Nothing here", st.get("muted"))
        X.band_rows(ws, r0, r, 1, 6, wb)
    # bukti potong to ask for
    pph_by_client = defaultdict(lambda: [0.0, []])
    for m in matches:
        if m["pph"]:
            pph_by_client[m["client"]][0] += m["pph"]
            pph_by_client[m["client"]][1].append(m["invoice"])
    r += 2
    ws.write(r, 1, "Ask for the PPh 23 withholding slip (bukti potong)", st.get("section"))
    r += 1
    ws.write(r, 1, "Client", st.get("header"))
    ws.write(r, 2, "", st.get("header"))
    ws.write(r, 3, "Invoices", st.get("header"))
    ws.write(r, 4, "PPh 23", st.get("header_num"))
    r1 = r + 1
    for c in sorted(pph_by_client):
        r += 1
        amt, invs = pph_by_client[c]
        ws.write(r, 1, c)
        ws.write(r, 3, ", ".join(invs))
        ws.write(r, 4, amt, st.get("body", num_format=RP))
    if pph_by_client:
        r += 1
        ws.write(r, 1, "Total", st.get("total"))
        for c in (2, 3):
            ws.write_blank(r, c, None, st.get("total"))
        ws.write(r, 4, sum(v[0] for v in pph_by_client.values()), st.get("total", num_format=RP))
    X.band_rows(ws, r1, r - 1, 1, 4, wb)

    # ---- Summary ----
    ws = sh["Summary"]
    ws.fit_to_pages(1, 1)
    for c, w in {"B": 24, "C": 10, "D": 16, "E": 4, "F": 22, "G": 10, "H": 16, "I": 4, "J": 16, "K": 16}.items():
        ws.set_column(f"{c}:{c}", w)
    ws.write("B2", "Bank reconciliation", st.get("title"))
    first_d, last_d = min(ln["date"] for ln in lines), max(ln["date"] for ln in lines)
    ws.write("B3", f"{first_d.day} {first_d:%b %Y} to {last_d.day} {last_d:%b %Y}", st.get("subtitle"))
    money_in = sum(ln["in"] for ln in lines if ln["category"] != "Bank interest")
    cash_matched = sum(m["cash"] for m in matches)
    paid_n = sum(1 for v in inv_state.values() if v[1].startswith("Paid"))
    owed = sum(v[0] for v in inv_state.values() if v[0] > tol)
    to_check = sum(1 for ln in lines if ln.get("status") in ("Not matched", "Part matched")) + \
        sum(1 for v in inv_state.values() if v[1] in ("Paid twice?", "Overpaid"))
    kpis = [
        ("B", "Money in, matched", '=SUM(MatchList[Cash])/(SUM(BankLines[In])-SUMIFS(BankLines[In],'
         'BankLines[Category],"Bank interest"))', cash_matched / money_in if money_in else 0, "0%"),
        ("D", "Invoices paid", '=COUNTIF(InvoiceList[Status],"Paid*")&" of "&ROWS(InvoiceList[Invoice])',
         f"{paid_n} of {len(invoices)}", None),
        ("F", "Still to collect", '=SUMIFS(InvoiceList[Still owed],InvoiceList[Still owed],">"&Tolerance)', owed,
         MILLIONS),
        ("H", "Needs a decision", '=COUNTIF(BankLines[Status],"Not matched")+COUNTIF(BankLines[Status],"Part matched")'
         '+COUNTIF(InvoiceList[Status],"Paid twice?")+COUNTIF(InvoiceList[Status],"Overpaid")', to_check, X.INT),
    ]
    for col, label, f, v, fmt in kpis:
        nxt = chr(ord(col) + 1)
        ws.write(f"{col}5", label, st.get("kpi_label"))
        ws.write_blank(f"{nxt}5", None, st.get("kpi_label"))
        warn = col == "H"
        ws.write_formula(f"{col}6", f, st.get("kpi_warn" if warn and v else "kpi_value",
                                               **({"num_format": fmt} if fmt else {}), align="left"), v)

    # how the money was matched
    r = 8
    ws.write(r, 1, "How each line was matched", st.get("section"))
    r += 1
    for j, h in enumerate(["Rule", "Lines", "Cash"]):
        ws.write(r, 1 + j, h, st.get("header" if j == 0 else "header_num"))
    rules = ["Invoice number", "Client and amount", "Several invoices", "Part payment", "Amount only",
             "Already paid"]
    r0 = r + 1
    for rule in rules:
        rl = [m for m in matches if m["rule"] == rule]
        if not rl and rule not in ("Invoice number", "Client and amount"):
            continue
        r += 1
        ws.write(r, 1, rule)
        ws.write_formula(r, 2, f'=SUMPRODUCT((MatchList[Rule]="{rule}")/COUNTIFS(MatchList[Line],MatchList[Line],'
                               f'MatchList[Rule],MatchList[Rule]))', st.get("body", num_format=X.INT),
                         len({m["line"] for m in rl}))
        ws.write_formula(r, 3, f'=SUMIFS(MatchList[Cash],MatchList[Rule],"{rule}")', st.get("body", num_format=RP),
                         sum(m["cash"] for m in rl))
    unid = [ln for ln in lines if ln.get("status") == "Not matched"]
    r += 1
    ws.write(r, 1, "Not matched", st.get("body", font_color=X.WARN, bold=True))
    ws.write_formula(r, 2, '=COUNTIF(BankLines[Status],"Not matched")', st.get("body", num_format=X.INT), len(unid))
    ws.write_formula(r, 3, '=SUMIFS(BankLines[In],BankLines[Status],"Not matched")', st.get("body", num_format=RP),
                     sum(ln["in"] for ln in unid))
    X.band_rows(ws, r0, r, 1, 3, wb)
    pph_total = sum(m["pph"] for m in matches)
    r += 2
    ws.write(r, 1, "PPh 23 withheld by clients", st.get("body"))
    ws.write_formula(r, 3, "=SUM(MatchList[PPh 23])", st.get("body", num_format=RP), pph_total)
    ws.write(r + 1, 1, "Transfer fees taken off", st.get("body"))
    ws.write_formula(r + 1, 3, "=SUM(MatchList[Difference])", st.get("body", num_format=RP),
                     sum(m["diff"] for m in matches))

    # still to collect, by age
    r = 8
    ws.write(r, 5, "Still to collect, by age", st.get("section"))
    r += 1
    for j, h in enumerate(["Age", "Invoices", "Still owed"]):
        ws.write(r, 5 + j, h, st.get("header" if j == 0 else "header_num"))
    a0 = r + 1
    for label, lo, hi in AGE:
        r += 1
        if lo is None:
            cond = '"=0"'
            vals = [v for v in inv_state.values() if v[0] > tol and v[2] == 0]
        elif hi is None:
            cond = f'">={lo}"'
            vals = [v for v in inv_state.values() if v[0] > tol and v[2] >= lo]
        else:
            cond = None
            vals = [v for v in inv_state.values() if v[0] > tol and lo <= v[2] <= hi]
        crit = (f'InvoiceList[Days late],{cond}' if cond else
                f'InvoiceList[Days late],">={lo}",InvoiceList[Days late],"<={hi}"')
        ws.write(r, 5, label, st.get("body", **({"font_color": X.WARN} if lo and lo > 30 else {})))
        ws.write_formula(r, 6, f'=COUNTIFS(InvoiceList[Still owed],">"&Tolerance,{crit})',
                         st.get("body", num_format=X.INT), len(vals))
        ws.write_formula(r, 7, f'=SUMIFS(InvoiceList[Still owed],InvoiceList[Still owed],">"&Tolerance,{crit})',
                         st.get("body", num_format=RP), sum(v[0] for v in vals))
    r += 1
    ws.write(r, 5, "Total", st.get("total"))
    ws.write_formula(r, 6, f"=SUM(G{a0 + 1}:G{r})", st.get("total", num_format=X.INT),
                     sum(1 for v in inv_state.values() if v[0] > tol))
    ws.write_formula(r, 7, f"=SUM(H{a0 + 1}:H{r})", st.get("total", num_format=RP), owed)
    X.band_rows(ws, a0, r - 1, 5, 7, wb)

    ch = wb.add_chart({"type": "bar"})
    ch.add_series({"name": "Still owed", "categories": ["Summary", a0, 5, a0 + len(AGE) - 1, 5],
                   "values": ["Summary", a0, 7, a0 + len(AGE) - 1, 7],
                   "points": [{"fill": {"color": X.ACCENT}}, {"fill": {"color": X.ACCENT}},
                              {"fill": {"color": X.WARN}}, {"fill": {"color": X.WARN}}, {"fill": {"color": X.WARN}}],
                   "gap": 50, "data_labels": {"value": True, "num_format": MILLIONS,
                                              "font": {"size": 9, "color": X.TEXT}}})
    ch.set_title({"none": True})
    ch.set_legend({"none": True})
    ch.set_x_axis({"num_format": '"Rp" #,##0,," m"', "major_gridlines": {"visible": True, "line": {"color": X.LINE}},
                   "line": {"none": True}, "num_font": {"size": 9, "color": X.MUTED}})
    ch.set_y_axis({"reverse": True, "num_font": {"size": 9, "color": X.TEXT}, "line": {"color": X.LINE}})
    ch.set_chartarea({"border": {"none": True}})
    ch.set_size({"width": 520, "height": 260})
    ws.insert_chart(r + 2, 5, ch, {"y_offset": 6})
    ws.protect("", {"format_columns": True})

    # ---- Tutorial ----
    ws = sh["Tutorial"]
    ws.set_column("B:B", 4)
    ws.set_column("C:C", 96)
    ws.write("B2", "How to use", st.get("title"))
    r = 3
    blocks = [
        ("Read it", [
            "Summary: how much of the money in was matched, what is still to collect and how late it is.",
            "Review: bank lines a person should look at, and the clients to ask for a PPh 23 slip.",
            "Invoices: every invoice with what was paid, PPh 23, what is still owed and its status.",
            "Bank: every statement line, what it was matched to and by which rule.",
        ]),
        ("Fix a line by hand", [
            "Matches: add a row with the bank line number, the invoice and the cash it paid.",
            "Invoices, Bank and Summary update. Status words in red still need a look.",
            "Settings: change the status date, the small difference allowed or the PPh 23 rate.",
        ]),
        ("How lines are matched, in this order", [
            "Invoice number in the description (INV-2026-1043, INV 1043, inv 1043).",
            "Client name in the description (or a bank name from the Clients sheet) and an amount that fits.",
            "One transfer for several open invoices of the same client.",
            "A smaller amount on an open invoice: part payment.",
            "An amount fits when it is what is owed, or that minus 2% PPh 23 of the DPP.",
            "Short by no more than the small difference in Settings counts as a transfer fee.",
        ]),
        ("Next month", [
            "Put the bank statement and the invoice list (with a Clients sheet) in one folder.",
            "Run: python bank-reconciliation/build.py \"<folder>\"",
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
    if sample:
        ws.write(r + 1, 1, "All names and numbers in this file are made up.", st.get("muted"))
    sh["Summary"].activate()
    wb.close()


# ---------- run ----------

def run(folder, out, progress=None, sample=False):
    """Read the statement and invoice list in `folder`, write the reconciliation to `out`, return a summary."""
    folder, out = Path(folder), Path(out)
    paths = sorted(p for p in folder.iterdir() if p.suffix.lower() in (".xlsx", ".xlsm", ".csv")
                   and not p.name.startswith("~$"))
    statement = inv_file = None
    lines = totals = invoices = aliases = None
    files = []
    for k, p in enumerate(paths):
        try:
            sheets = rows_of(p)
        except Exception:
            continue
        is_inv = any(find_header(rows, ["inv", "client", "total"], ["inv", "client", "total"])[0] is not None
                     for _, rows in sheets)
        if is_inv and inv_file is None:
            invoices, aliases = read_invoices(p)
            inv_file = p
            files.append({"file": p.name, "kind": "Invoices", "rows": len(invoices)})
        elif statement is None:
            try:
                lines, totals = read_statement(p)
                statement = p
                files.append({"file": p.name, "kind": "Bank statement", "rows": len(lines)})
            except InputError:
                pass
        if progress:
            progress(k + 1, len(paths), p.name)
    if not inv_file:
        raise InputError("No invoice list found: a workbook with invoice number, client and total columns.")
    if not statement:
        raise InputError("No bank statement found: a CSV or Excel file with date, description and amount.")
    if not invoices:
        raise InputError("The invoice list has no invoices.")
    for n, ln in enumerate(lines, start=1):
        ln["id"] = n
    settings = {"asof": max(ln["date"] for ln in lines), "tol": TOLERANCE, "rate": PPH23}
    matches, review, rem = reconcile(lines, invoices, aliases)
    out.parent.mkdir(parents=True, exist_ok=True)
    write_report(out, lines, invoices, matches, review, totals, settings, files, sample)
    return summarise(lines, invoices, matches, review, totals, settings)


def summarise(lines, invoices, matches, review, totals, settings):
    tol, asof = settings["tol"], settings["asof"]
    by_inv = defaultdict(list)
    for m in matches:
        by_inv[m["invoice"]].append(m)
    inv = []
    for i in invoices:
        cash, pph, diff, settled, remaining, s, days = status_of(i, by_inv[i["no"]], asof, tol)
        inv.append({"no": i["no"], "client": i["client"], "total": i["total"], "still_owed": remaining,
                    "status": s, "days_late": days, "pph": pph})
    credits = [ln for ln in lines if ln["in"]]
    rule_lines = Counter()
    for ln in credits:
        rule_lines[ln["rule"] or ("Not matched" if ln["category"] == "Money in" else ln["category"])] += 1
    return {
        "from": min(ln["date"] for ln in lines).isoformat(), "to": max(ln["date"] for ln in lines).isoformat(),
        "lines": len(lines), "credits": len(credits), "invoices": len(invoices),
        "money_in": sum(ln["in"] for ln in credits if ln["category"] != "Bank interest"),
        "matched": sum(m["cash"] for m in matches),
        "paid": sum(1 for x in inv if x["status"].startswith("Paid")),
        "still_owed": sum(x["still_owed"] for x in inv if x["still_owed"] > tol),
        "overdue": sum(1 for x in inv if x["days_late"] > 0),
        "pph": sum(m["pph"] for m in matches),
        "fees": sum(m["diff"] for m in matches),
        "by_rule": dict(rule_lines),
        "statement_ok": bool(totals) and abs((totals.get("credit") or 0) - sum(ln["in"] for ln in lines)) < 1
        and abs((totals.get("debit") or 0) - sum(ln["out"] for ln in lines)) < 1,
        "review": [{"line": ln["id"], "date": ln["date"].isoformat(), "desc": ln["desc"], "amount": ln["in"],
                    "why": why, "todo": todo} for ln, why, todo in review],
        "bank": [{"line": ln["id"], "date": ln["date"].isoformat(), "desc": ln["desc"], "in": ln["in"],
                  "out": ln["out"], "category": ln["category"], "invoices": ln["invoices"], "rule": ln["rule"]}
                 for ln in lines],
        "invoice_status": inv,
        "matches": [{"line": m["line"], "invoice": m["invoice"], "cash": m["cash"], "pph": m["pph"], "diff": m["diff"],
                     "rule": m["rule"]} for m in matches],
    }


def main():
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("folder", type=Path)
    ap.add_argument("-o", "--out", type=Path, default=Path("Bank reconciliation.xlsx"))
    ap.add_argument("--sample", action="store_true", help="label the workbook as made from sample files")
    a = ap.parse_args()
    try:
        s = run(a.folder, a.out, sample=a.sample)
    except InputError as e:
        sys.exit(str(e))
    print(f"{s['credits']} lines in, {s['invoices']} invoices -> {a.out}")
    print(f"  matched {s['matched'] / s['money_in']:.0%} of Rp {s['money_in']:,.0f}; paid {s['paid']} invoices;"
          f" still owed Rp {s['still_owed']:,.0f}; {len(s['review'])} lines to review; statement ok: {s['statement_ok']}")
    print("  by rule:", s["by_rule"])


if __name__ == "__main__":
    main()
