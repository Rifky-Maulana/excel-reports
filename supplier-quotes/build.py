"""Compare supplier quotes line by line and recommend who to buy each item from.

    python supplier-quotes/build.py <folder> [-o "Supplier comparison.xlsx"]

The folder holds request.xlsx (sheets Request, Settings, Suppliers, Aliases) and the suppliers' quotes
(.xlsx or .csv) in any layout the reader recognises. Every price is brought to the same basis before it
is compared: price per base unit, after discount, without PPN. See ../DESIGN.md for the look.
"""
import argparse
import csv
import io
import itertools
import math
import re
import statistics
import sys
from collections import Counter, defaultdict
from datetime import date, datetime
from difflib import SequenceMatcher
from pathlib import Path

from openpyxl import load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import xlsxwriter  # noqa: E402
from xlsxwriter.utility import xl_col_to_name  # noqa: E402

from common import xlstyle as X  # noqa: E402

DEFAULT_PPN = 0.11       # PMK 131/2024: 12% x DPP 11/12 for non-luxury goods
DEFAULT_NEEDED = 7       # days
LOW, HIGH = 0.6, 1.8     # price per unit vs the median of the others: outside this is "Check price"
SURE, UNSURE = 0.75, 0.55  # name match scores

HEAD = {  # role -> header words (lowercase, brackets, dots, slashes and underscores removed)
    "code": {"kode", "kode barang", "kode brg", "code", "item code", "sku", "item", "part no", "no item"},
    "name": {"nama", "nama barang", "description", "deskripsi", "product", "produk", "item name", "uraian"},
    "unit": {"satuan", "uom", "unit", "kemasan", "packing", "pack"},
    "pack": {"isi", "pack size", "content", "isi per kemasan", "qty per unit"},
    "price": {"harga", "harga satuan", "unit price", "price", "harga kemasan", "harga per kemasan", "harga unit"},
    "disc": {"disc", "diskon", "discount", "potongan"},
    "vat": {"ppn", "vat", "tax"},
    "lead": {"lead time", "lead days", "estimasi kirim", "waktu kirim", "delivery days", "lead"},
    "moq": {"moq", "min order", "minimum order", "min qty", "minimal order"},
}
DELIVERY_WORDS = re.compile(r"ongkir|ongkos kirim|biaya kirim|delivery|shipping|freight|pengiriman")
STOP = {"for", "of", "the", "and", "with", "untuk", "dan", "isi", "pcs", "a"}
WORD_SYN = {"gr": "g", "gram": "g", "liter": "l", "litre": "l", "ltr": "l", "lt": "l", "lrg": "large",
            "sml": "small", "med": "medium", "nondairy": "non dairy"}
MASS = {"kg": 1.0, "g": 0.001, "gr": 0.001, "gram": 0.001}
VOL = {"l": 1.0, "lt": 1.0, "ltr": 1.0, "liter": 1.0, "litre": 1.0, "ml": 0.001}
MONTHS_ID = {"januari": "jan", "februari": "feb", "maret": "mar", "mei": "may", "juni": "jun", "juli": "jul",
             "agustus": "aug", "agu": "aug", "oktober": "oct", "okt": "oct", "nopember": "nov", "desember": "dec",
             "des": "dec"}
NUM = r"\d+(?:[.,]\d+)*"

FIX = {  # what the program found -> what it did
    "Price includes PPN": "PPN taken out",
    "Price per pack or carton": "Divided by the pack size",
    "Size in grams or ml": "Converted to kg or L",
    "Discount": "Taken off the price",
    "Number typed as text": "Read as a number",
    "Matched by name": "Matched to the request",
    "Matched by another name": "Matched with the Aliases list",
    "Needs whole packs": "Quantity rounded up",
    "Minimum order above need": "Quantity raised to the minimum",
    "Delivery fee line": "Counted once per supplier",
    "PPN not stated": "Read as without PPN",
    "Price far from the others": "Not used",
    "Too slow for the date needed": "Not used",
    "Unit not clear": "Not used",
    "Item not on the request": "Left out",
    "Same item twice": "Left out (cheaper line kept)",
}
NOT_USED = {"Price far from the others", "Too slow for the date needed", "Unit not clear", "Item not on the request",
            "Same item twice"}


class InputError(Exception):
    """A problem with the input folder, worded for the person who made it."""


# ---------- small readers ----------

def norm(v):
    return re.sub(r"\s+", " ", str(v).strip().lower()) if v is not None else ""


def head_key(v):
    s = re.sub(r"\(.*?\)", " ", norm(v))
    return re.sub(r"\s+", " ", re.sub(r"[._/:-]", " ", s)).strip()


def parse_num(s):
    s = s.replace(" ", "")
    if re.fullmatch(r"\d{1,3}([.,]\d{3})+", s):
        return float(re.sub(r"[.,]", "", s))
    return float(s.replace(",", "."))


def to_num(v):
    """-> (number or None, typed_as_text)"""
    if v is None or (isinstance(v, str) and not v.strip()):
        return None, False
    if isinstance(v, (int, float)):
        return float(v), False
    s = re.sub(r"(?i)rp\.?|idr|%", "", str(v)).strip().replace(" ", "")
    if re.fullmatch(r"-?\d{1,3}(\.\d{3})+(,\d+)?", s):
        s = s.replace(".", "").replace(",", ".")
    elif re.fullmatch(r"-?\d{1,3}(,\d{3})+(\.\d+)?", s):
        s = s.replace(",", "")
    else:
        s = s.replace(",", ".")
    try:
        return float(s), True
    except ValueError:
        return None, True


def to_date(v):
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    s = norm(v)
    for k, en in MONTHS_ID.items():
        s = re.sub(rf"\b{k}\b", en, s)
    for fmt in ("%d/%m/%Y", "%d-%m-%Y", "%Y-%m-%d", "%d %b %Y", "%d %B %Y", "%d/%m/%y"):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            pass
    return None


def tokens(text):
    s = norm(text).replace("-", " ").replace("/", " ")
    s = re.sub(r"(\d)([a-z])", r"\1 \2", re.sub(r"([a-z])(\d)", r"\1 \2", s))
    s = re.sub(r"[^a-z0-9 ]", " ", s)
    out = []
    for w in s.split():
        w = WORD_SYN.get(w, w)
        out += [x for x in w.split() if x not in STOP]
    return out


def token_eq(a, b):
    if a == b:
        return True
    if a.isdigit() or b.isdigit() or min(len(a), len(b)) < 4:
        return False
    return SequenceMatcher(None, a, b).ratio() >= 0.85


def name_score(req_name, their_name):
    """0..1: how well a supplier's description fits a requested item. Every number in the request must be
    there too (8 oz is not 12 oz)."""
    r, c = set(tokens(req_name)), set(tokens(their_name))
    if not r or not c:
        return 0.0
    if any(x.isdigit() and x not in c for x in r):
        return 0.0
    hit = sum(1 for x in r if any(token_eq(x, y) for y in c))
    return 0.7 * hit / len(r) + 0.3 * hit / len(c)


def pack_content(unit_text, their_name, base):
    """How many base units one quoted unit holds, e.g. 'carton 12 x 1 L' -> 12 (L).
    -> (content or None, size_converted)"""
    t = norm(unit_text)
    measure = MASS if base == "kg" else VOL if base == "l" else {**MASS, **VOL}
    words = "|".join(sorted(measure, key=len, reverse=True))
    pat = re.compile(rf"(?<![a-z])({NUM})?\s*({words})(?![a-z])")
    size, conv = None, False
    found = list(pat.finditer(t))
    rest = pat.sub(" ", t)
    if base in ("kg", "l"):
        m = found[-1] if found else (list(pat.finditer(norm(their_name))) or [None])[-1]
        if m is None:
            return None, False
        size = (parse_num(m.group(1)) if m.group(1) else 1.0) * measure[m.group(2)]
        conv = measure[m.group(2)] != 1.0
    count = 1.0
    for n in re.findall(NUM, rest):
        count *= parse_num(n)
    return count * (size if size is not None else 1.0), conv


# ---------- request ----------

def is_request(path):
    try:
        return path.suffix.lower() in (".xlsx", ".xlsm") and "Request" in load_workbook(path, read_only=True).sheetnames
    except Exception:
        return False


def read_request(path):
    wb = load_workbook(path, data_only=True, read_only=True)

    def table(name):
        if name not in wb.sheetnames:
            return []
        rows = list(wb[name].iter_rows(values_only=True))
        if not rows:
            return []
        head = [norm(h) for h in rows[0]]
        return [dict(zip(head, r)) for r in rows[1:] if any(v not in (None, "") for v in r)]

    items = []
    for r in table("Request"):
        code = str(r.get("code") or "").strip().upper()
        qty = to_num(r.get("qty"))[0]
        if not code or not qty:
            continue
        items.append({"code": code, "name": str(r.get("item") or code).strip(), "unit": str(r.get("unit") or "pcs"),
                      "qty": qty, "last": to_num(r.get("last price"))[0]})
    if not items:
        raise InputError("The Request sheet has no items: it needs the columns Code, Item, Unit and Qty.")
    settings = {"date": None, "needed": DEFAULT_NEEDED, "ppn": DEFAULT_PPN}
    for r in table("Settings"):
        k, v = norm(r.get("setting")), r.get("value")
        if k.startswith("comparison date"):
            settings["date"] = to_date(v)
        elif k.startswith("needed within"):
            settings["needed"] = int(to_num(v)[0] or DEFAULT_NEEDED)
        elif k.startswith("ppn"):
            x = to_num(v)[0]
            settings["ppn"] = x / 100 if x and x > 1 else (x if x is not None else DEFAULT_PPN)
    suppliers = [(str(r["supplier"]).strip(), str(r.get("file name contains") or r["supplier"]))
                 for r in table("Suppliers") if r.get("supplier")]
    aliases = defaultdict(list)
    for r in table("Aliases"):
        a, c = r.get("name used by a supplier"), str(r.get("code") or "").strip().upper()
        if a and c:
            aliases[c].append(str(a))
    return items, settings, suppliers, aliases


def which_supplier(path, suppliers):
    stem = re.sub(r"[^a-z0-9]", "", path.stem.lower())
    for name, pattern in suppliers:
        if re.sub(r"[^a-z0-9]", "", pattern.lower()) in stem:
            return name
    return None if suppliers else path.stem


# ---------- one quote file ----------

def sheets_of(path):
    """-> list of (sheet name, rows)"""
    if path.suffix.lower() == ".csv":
        raw = path.read_bytes()
        try:
            text = raw.decode("utf-8-sig")
        except UnicodeDecodeError:
            text = raw.decode("latin-1")
        delim = ";" if text.split("\n", 1)[0].count(";") > text.split("\n", 1)[0].count(",") else ","
        return [(path.stem, [list(r) for r in csv.reader(io.StringIO(text), delimiter=delim)])]
    wb = load_workbook(path, data_only=True, read_only=True)
    return [(ws.title, [list(r) for r in ws.iter_rows(values_only=True)]) for ws in wb.worksheets]


def find_header(rows):
    for i, r in enumerate(rows[:25]):
        cols = {}
        for j, v in enumerate(r):
            k = head_key(v)
            for role, words in HEAD.items():
                if k in words and role not in cols:
                    cols[role] = j
                    break
        if "price" in cols and ("code" in cols or "name" in cols):
            return i, cols
    return None, None


def read_terms(notes, has_vat_column):
    """Terms written around the table: PPN, delivery fee, payment, lead time, validity."""
    t = {"vat_in": None, "fee": None, "free_from": None, "payment": None, "lead": None, "valid": None,
         "valid_stated": False}
    parts = []
    for n in notes:
        parts += [p for p in re.split(r"\.\s+(?=[A-Z])|\n", n) if p.strip()]
    for p in parts:
        s = norm(p)
        if re.search(r"belum\s+(termasuk\s+)?(ppn|pajak)|tidak termasuk ppn|exclud\w*\s+(vat|ppn|tax)"
                     r"|excl\.?\s+(vat|ppn)|before (vat|tax)|\bnett?\b.*\bppn\b", s):
            t["vat_in"] = False
        elif re.search(r"(sudah\s+)?termasuk\s+(ppn|pajak)|includ\w*\s+(vat|ppn|tax)|incl\.?\s+(vat|ppn)", s):
            t["vat_in"] = True
        amounts = [parse_num(a) for a in re.findall(rf"rp\.?\s*({NUM})", s)]
        if DELIVERY_WORDS.search(s) and (amounts or re.search(r"free|gratis", s)):
            m = re.search(rf"(?:free|gratis)\b.*?(?:from|above|over|di atas|minimal|min\.?)\s*rp\.?\s*({NUM})", s)
            if m:
                t["free_from"] = parse_num(m.group(1))
                t["fee"] = amounts[0] if amounts and amounts[0] != t["free_from"] else 0.0
            else:
                t["fee"] = amounts[0] if amounts else 0.0
        days = re.search(r"(\d+)\s*(hari|days?)", s)
        if re.search(r"pembayaran|payment|\btop\b|termin", s):
            t["payment"] = 0 if re.search(r"cash|\bcod\b|tunai", s) else (int(days.group(1)) if days else None)
        if re.search(r"lead time|waktu (pengiriman|kirim)|delivery time|estimasi kirim", s) and days:
            t["lead"] = int(days.group(1))
        m = re.search(r"(?:valid until|valid till|berlaku (?:sampai|hingga|s/d)|validity)\s*:?\s*(.+)$", s)
        if m:
            t["valid_stated"] = True
            t["valid"] = to_date(m.group(1).strip(" .")) or to_date(m.group(1).strip(" .").title())
    if has_vat_column:
        t["vat_in"] = False
    return t


def read_quote(path, supplier):
    lines, notes, header_rows, vat_col = [], [], [], False
    for sheet, rows in sheets_of(path):
        h, cols = find_header(rows)
        if h is None:
            notes += [str(v) for r in rows for v in r if isinstance(v, str) and v.strip()]
            continue
        header_rows.append(h + 1)
        vat_col = vat_col or "vat" in cols
        notes += [str(v) for r in rows[:h] for v in r if isinstance(v, str) and v.strip()]
        for i in range(h + 1, len(rows)):
            r = rows[i]
            cell = lambda role: r[cols[role]] if role in cols and cols[role] < len(r) else None  # noqa: E731
            if all(v is None or (isinstance(v, str) and not v.strip()) for v in r):
                continue
            price, p_text = to_num(cell("price"))
            code, name = str(cell("code") or "").strip(), str(cell("name") or "").strip()
            if price is None or not (code or name):
                notes += [str(v) for v in r if isinstance(v, str) and v.strip()]
                continue
            lines.append({"supplier": supplier, "file": path.name, "sheet": sheet, "row": i + 1,
                          "their_code": code, "their_name": name, "their_unit": str(cell("unit") or "").strip(),
                          "pack_col": to_num(cell("pack"))[0], "price": price, "text_num": p_text,
                          "disc": (to_num(cell("disc"))[0] or 0.0), "lead_col": to_num(cell("lead"))[0],
                          "moq_raw": cell("moq")})
    return lines, read_terms(notes, vat_col), header_rows


# ---------- levelling ----------

def match_line(line, items, by_code, aliases):
    """-> (code, how, score) or (None, None, best score)"""
    c = re.sub(r"\s+", "", line["their_code"].upper())
    if c in by_code:
        return c, "Code", 1.0
    text = line["their_name"] or line["their_code"]
    best = (None, None, 0.0)
    for it in items:
        s = name_score(it["name"], text)
        if s > best[2]:
            best = (it["code"], "Name", s)
        for a in aliases.get(it["code"], []):
            s = name_score(a, text)
            if s >= SURE and s > best[2] - 0.05:
                best = (it["code"], "Alias", max(s, best[2]))
    return best if best[2] >= UNSURE else (None, None, best[2])


def moq_packs(raw, pack, base):
    n, _ = to_num(raw)
    if n is not None:
        return n
    s = norm(raw)
    m = re.search(NUM, s)
    if not m:
        return 0.0
    q = parse_num(m.group(0))
    if re.search(rf"\b({re.escape(base)}|pcs|pc|lembar|sheets?|kg|l)\b", s) and pack:
        return math.ceil(round(q / pack, 9))
    return q


def level(lines, items, terms, settings, aliases, counts, checks):
    """Bring every line to price per base unit; returns the usable quote lines (one per item and supplier)."""
    by_code = {it["code"]: it for it in items}
    got = {}
    for ln in lines:
        sup, t = ln["supplier"], terms[ln["supplier"]]
        if DELIVERY_WORDS.search(norm(ln["their_code"] + " " + ln["their_name"])):
            counts[(sup, "Delivery fee line")] += 1
            if t["fee"] is None:
                t["fee"] = ln["price"]
            continue
        code, how, score = match_line(ln, items, by_code, aliases)
        if code is None:
            counts[(sup, "Item not on the request")] += 1
            checks.append((sup, ln["file"], ln["row"], ln["their_name"] or ln["their_code"], "", "Item not on the request"))
            continue
        it = by_code[code]
        base = it["unit"].lower()
        base = "l" if base in VOL else base
        if ln["pack_col"]:
            pack, conv = ln["pack_col"], False
        else:
            pack, conv = pack_content(ln["their_unit"], ln["their_name"], base)
        q = dict(ln, code=code, how=how, score=score, pack=pack, check="", hint="")
        if how == "Name":
            counts[(sup, "Matched by name")] += 1
            if score < SURE:
                checks.append((sup, ln["file"], ln["row"], ln["their_name"], f"{code} {it['name']}",
                               f"Matched by name, {score:.0%} sure"))
        elif how == "Alias":
            counts[(sup, "Matched by another name")] += 1
        if ln["text_num"]:
            counts[(sup, "Number typed as text")] += 1
        if ln["disc"]:
            q["disc"] = ln["disc"] / 100 if ln["disc"] > 1 else ln["disc"]
            counts[(sup, "Discount")] += 1
        q["vat_in"] = bool(t["vat_in"])
        if t["vat_in"]:
            counts[(sup, "Price includes PPN")] += 1
        if t["vat_in"] is None:
            counts[(sup, "PPN not stated")] += 1
        if not pack:
            q["check"] = "Unit not clear"
            counts[(sup, "Unit not clear")] += 1
            checks.append((sup, ln["file"], ln["row"], ln["their_name"], f"{code} {it['name']}",
                           f"Unit not clear: '{ln['their_unit']}'"))
            q["pack"] = 1.0
        else:
            if pack != 1:
                counts[(sup, "Price per pack or carton")] += 1
            if conv:
                counts[(sup, "Size in grams or ml")] += 1
        q["lead"] = ln["lead_col"] if ln["lead_col"] is not None else t["lead"]
        q["moq"] = moq_packs(ln["moq_raw"], q["pack"], base)
        q["qty"] = it["qty"]
        price_units(q, settings["ppn"])
        if t["expired"]:
            q["check"] = "Quote expired"
        key = (sup, code)
        if key in got:
            counts[(sup, "Same item twice")] += 1
            keep, drop = sorted([got[key], q], key=lambda x: x["unit_price"])
            checks.append((sup, drop["file"], drop["row"], drop["their_name"], f"{code} {it['name']}", "Same item twice"))
            got[key] = keep
        else:
            got[key] = q

    # prices far from the others
    per_item = defaultdict(list)
    for q in got.values():
        if not q["check"]:
            per_item[q["code"]].append(q)
    for code, qs in per_item.items():
        it = by_code[code]
        # the middle price of all quotes is not pulled off by one wrong price; with fewer than 3, use the last price
        ref_all = statistics.median(q["unit_price"] for q in qs) if len(qs) >= 3 else None
        for q in qs:
            others = [o["unit_price"] for o in qs if o is not q]
            ref = ref_all or it["last"] or (others[0] if others else None)
            if not ref:
                continue
            ratio = q["unit_price"] / ref
            if ratio < LOW or ratio > HIGH:
                q["check"] = "Check price"
                counts[(q["supplier"], "Price far from the others")] += 1
                hint = f"{ratio:.0%} of the usual price"
                if q["pack"] > 1 and 0.7 <= ratio * q["pack"] <= 1.4:
                    hint += f": looks like a price per {it['unit']}, not per {q['their_unit']}"
                q["hint"] = hint
                checks.append((q["supplier"], q["file"], q["row"], q["their_name"], f"{code} {it['name']}", hint))
    for q in got.values():
        if not q["check"] and q["lead"] is not None and q["lead"] > settings["needed"]:
            counts[(q["supplier"], "Too slow for the date needed")] += 1
        need_packs = math.ceil(round(q["qty"] / q["pack"], 9))
        if q["moq"] > need_packs:
            counts[(q["supplier"], "Minimum order above need")] += 1
        elif need_packs * q["pack"] > q["qty"] + 1e-9:
            counts[(q["supplier"], "Needs whole packs")] += 1
    return got


def price_units(q, ppn):
    """Same arithmetic as the Prices sheet formulas."""
    q["unit_price"] = q["price"] * (1 - q.get("disc", 0.0)) / ((1 + ppn) if q["vat_in"] else 1) / q["pack"]
    q["buy"] = max(math.ceil(round(q["qty"] / q["pack"], 9)), q["moq"]) * q["pack"]
    q["cost"] = q["buy"] * q["unit_price"]


def status(q, needed):
    if q["check"]:
        return q["check"]
    if q["lead"] is not None and q["lead"] > needed:
        return "Too slow"
    return "OK"


def delivery(goods, t):
    if goods <= 0:
        return 0.0
    if t["free_from"] and goods >= t["free_from"]:
        return 0.0
    return t["fee"] or 0.0


def total_of(assign, got, terms):
    goods = defaultdict(float)
    for code, sup in assign.items():
        goods[sup] += got[(sup, code)]["cost"]
    return sum(goods.values()) + sum(delivery(g, terms[s]) for s, g in goods.items())


def recommend(items, got, terms, needed, suppliers):
    """Cheapest total (goods + delivery fees) that still covers every item someone quoted usably.
    Tries every set of suppliers, then moves single items while that lowers the total."""
    ok = defaultdict(dict)   # code -> supplier -> cost
    for (sup, code), q in got.items():
        if status(q, needed) == "OK":
            ok[code][sup] = q["cost"]
    coverable = [it["code"] for it in items if ok[it["code"]]]
    best = None
    for k in range(1, len(suppliers) + 1):
        for subset in itertools.combinations(suppliers, k):
            if any(not (set(ok[c]) & set(subset)) for c in coverable):
                continue
            assign = {c: min((s for s in subset if s in ok[c]), key=lambda s: ok[c][s]) for c in coverable}
            total = total_of(assign, got, terms)
            improved = True
            while improved:
                improved = False
                for c in coverable:
                    for s in ok[c]:
                        if s == assign[c]:
                            continue
                        trial = dict(assign, **{c: s})
                        t2 = total_of(trial, got, terms)
                        if t2 < total - 0.5:
                            assign, total, improved = trial, t2, True
            used = len(set(assign.values()))
            if best is None or (total, used) < (best[0] - 0.5, best[2]):
                best = (total, assign, used)
    singles = []
    for s in suppliers:
        if all(s in ok[c] for c in coverable):
            singles.append((total_of({c: s for c in coverable}, got, terms), s))
    return (best[1] if best else {}), (min(singles) if singles else None), ok


# ---------- writing ----------

UNIT_PRICE = '#,##0.0'
TICK = '"✓ "#,##0.0'
PACK = '[<1]0.0##;#,##0'
FEE = '"Rp" #,##0;-"Rp" #,##0;"Free"'
RP_DASH = '"Rp" #,##0;-"Rp" #,##0;"–"'
MILLIONS = '"Rp" #,##0.0,," m"'
PCT_SIGNED = '+0%;-0%;0%'
PCT_DASH = '0%;-0%;"–"'


def write_report(out, items, got, terms, sup_names, files, award, single, settings, counts, checks, sample=False):
    wb = xlsxwriter.Workbook(out)
    st = X.Styles(wb)
    names = ["Summary", "Award", "Compare", "Suppliers", "Checks", "Prices", "Tutorial"]
    sh = {n: wb.add_worksheet(n) for n in names}
    for ws in sh.values():
        X.setup_sheet(ws)
    ppn, needed = settings["ppn"], settings["needed"]
    nS = len(sup_names)
    when = settings["date"]

    # ---- Suppliers (settings live here) ----
    ws = sh["Suppliers"]
    ws.write("B2", "Suppliers", st.get("title"))
    ws.write("B4", "Needed within", st.get("body"))
    ws.write("C4", needed, st.get("input", num_format='0 "days"', align="left"))
    ws.data_validation("C4", {"validate": "integer", "criteria": "between", "minimum": 0, "maximum": 365,
                              "error_message": "Enter whole days, 0 to 365."})
    ws.write("B5", "PPN rate", st.get("body"))
    ws.write("C5", ppn, st.get("input", num_format="0%", align="left"))
    ws.data_validation("C5", {"validate": "decimal", "criteria": "between", "minimum": 0, "maximum": 0.5,
                              "error_message": "Enter a rate between 0% and 50%."})
    wb.define_name("NeededWithin", "=Suppliers!$C$4")
    wb.define_name("PPNRate", "=Suppliers!$C$5")
    s_cols = [("Supplier", 14, None), ("File", 34, None), ("Prices", 13, None), ("Delivery fee", 13, X.RUPIAH),
              ("Free from", 14, RP_DASH), ("Payment", 11, None), ("Lead days", 10, X.INT), ("Valid until", 13, X.DATE),
              ("Quote", 12, None), ("Items quoted", 10, X.INT)]
    right_text = {"Payment", "Lead days"}
    s0 = 7
    for j, (h, w, fmt) in enumerate(s_cols):
        ws.set_column(1 + j, 1 + j, w)
        ws.write(s0, 1 + j, h, st.get("header_num" if h in right_text or fmt not in (None, X.DATE) else "header",
                                      **({"indent": 1} if h == "Quote" else {})))
    ws.set_row(s0, 32)
    sup_row = {}
    for i, s in enumerate(sup_names):
        r = s0 + 1 + i
        sup_row[s] = r + 1
        t = terms[s]
        f = next((x for x in files if x["supplier"] == s), None)
        ws.write(r, 1, s)
        ws.write(r, 2, f["file"] if f else "No file")
        ws.write(r, 3, {True: "Incl. PPN", False: "Excl. PPN", None: "Not stated"}[t["vat_in"]])
        ws.write(r, 4, t["fee"] or 0, st.get("input", num_format=FEE))
        ws.write(r, 5, t["free_from"] or 0, st.get("input", num_format=RP_DASH))
        pay = t["payment"]
        ws.write(r, 6, "Not stated" if pay is None else "Cash" if pay == 0 else f"{pay} days",
                 st.get("body", align="right"))
        if t["lead"] is not None:
            ws.write(r, 7, t["lead"], st.get("body", num_format=X.INT))
        else:
            ws.write(r, 7, "Per item" if any(q["lead"] is not None for (s2, _), q in got.items() if s2 == s) else "–",
                     st.get("body", align="right"))
        if t["valid"]:
            ws.write_datetime(r, 8, datetime.combine(t["valid"], datetime.min.time()), st.get("body", num_format=X.DATE))
        else:
            ws.write(r, 8, "Not stated", st.get("body", align="right"))
        word = "Expired" if t["expired"] else "Valid" if t["valid"] else "Check date"
        ws.write(r, 9, word, st.get("body", indent=1, **({"font_color": X.WARN, "bold": True} if word != "Valid" else {})))
        ws.write(r, 10, sum(1 for (s2, _) in got if s2 == s), st.get("body", num_format=X.INT))
    sl = s0 + nS
    X.band_rows(ws, s0 + 1, sl, 1, len(s_cols), wb)
    ws.data_validation(s0 + 1, 4, sl, 5, {"validate": "decimal", "criteria": ">=", "value": 0,
                                         "error_message": "Enter an amount of 0 or more."})
    wb.define_name("SupName", f"=Suppliers!$B${s0 + 2}:$B${sl + 1}")
    ws.protect("", {"format_columns": True})

    # ---- Prices (long table, the data every other sheet looks up) ----
    ws = sh["Prices"]
    p_cols = [("Code", 8, None), ("Item", 24, None), ("Supplier", 11, None), ("Their name", 26, None),
              ("Their unit", 15, None), ("Quoted price", 12, X.RUPIAH), ("Disc", 7, PCT_DASH), ("PPN in price", 8, None),
              ("Units per pack", 9, PACK), ("Price per unit", 11, UNIT_PRICE), ("Qty needed", 10, X.INT),
              ("Min. packs", 8, X.INT_DASH), ("Buy qty", 10, X.INT), ("Cost", 14, X.RUPIAH),
              ("Lead days", 8, X.INT), ("Matched by", 10, None), ("Check", 13, None), ("Status", 13, None),
              ("File", 30, None), ("Row", 6, X.INT), ("Key", 18, None)]
    L = {h: xl_col_to_name(1 + j) for j, (h, _, _) in enumerate(p_cols)}
    ws.write("B2", "Prices", st.get("title"))
    ws.write("B3", "Every quote line, as quoted and per unit", st.get("subtitle"))
    h0 = 4
    order = {it["code"]: k for k, it in enumerate(items)}
    rows = sorted(got.values(), key=lambda q: (order[q["code"]], q["supplier"]))
    first, last = h0 + 1, h0 + len(rows)
    for j, (h, w, fmt) in enumerate(p_cols):
        ws.set_column(1 + j, 1 + j, w)
    fm = {h: st.get("body", num_format=fmt) if fmt else st.get("body") for h, _, fmt in p_cols}
    by_code = {it["code"]: it for it in items}
    for i, q in enumerate(rows):
        r, n = first + i, first + i + 1
        c = lambda h: f"{L[h]}{n}"  # noqa: E731
        ws.write(r, 1, q["code"])
        ws.write(r, 2, by_code[q["code"]]["name"])
        ws.write(r, 3, q["supplier"])
        ws.write(r, 4, q["their_name"] or q["their_code"])
        ws.write(r, 5, q["their_unit"])
        ws.write(r, 6, q["price"], fm["Quoted price"])
        ws.write(r, 7, q.get("disc", 0.0), fm["Disc"])
        ws.write(r, 8, "Yes" if q["vat_in"] else "No", st.get("body", align="center"))
        ws.write(r, 9, q["pack"], fm["Units per pack"])
        ws.write_formula(r, 10, f'={c("Quoted price")}*(1-{c("Disc")})/IF({c("PPN in price")}="Yes",1+PPNRate,1)'
                                f'/{c("Units per pack")}', fm["Price per unit"], q["unit_price"])
        ws.write(r, 11, q["qty"], fm["Qty needed"])
        ws.write(r, 12, q["moq"], fm["Min. packs"])
        ws.write_formula(r, 13, f'=MAX(ROUNDUP(ROUND({c("Qty needed")}/{c("Units per pack")},9),0),{c("Min. packs")})'
                                f'*{c("Units per pack")}', fm["Buy qty"], q["buy"])
        ws.write_formula(r, 14, f'={c("Buy qty")}*{c("Price per unit")}', fm["Cost"], q["cost"])
        if q["lead"] is not None:
            ws.write(r, 15, q["lead"], fm["Lead days"])
        ws.write(r, 16, q["how"] if q["how"] != "Name" else f"Name {q['score']:.0%}")
        ws.write(r, 17, q["check"])
        ws.write_formula(r, 18, f'=IF({c("Check")}<>"",{c("Check")},IF(AND(ISNUMBER({c("Lead days")}),'
                                f'{c("Lead days")}>NeededWithin),"Too slow","OK"))',
                         st.get("body"), status(q, needed))
        ws.write(r, 19, q["file"])
        ws.write(r, 20, q["row"], fm["Row"])
        ws.write_formula(r, 21, f'={c("Code")}&"|"&{c("Supplier")}', fm["Key"], f"{q['code']}|{q['supplier']}")
    ws.add_table(h0, 1, last, len(p_cols), {"name": "Prices", "style": None,
                                            "columns": [{"header": h} for h, _, _ in p_cols]})
    for j, (h, _, fmt) in enumerate(p_cols):
        ws.write(h0, 1 + j, h, st.get("header" if fmt is None else "header_num"))
    ws.set_row(h0, 32)
    stc = f"{L['Status']}{first + 1}:{L['Status']}{last + 1}"
    ws.conditional_format(stc, {"type": "cell", "criteria": "!=", "value": '"OK"',
                                "format": wb.add_format({"font_color": X.WARN, "bold": True})})
    X.band_rows(ws, first, last, 1, len(p_cols), wb)
    ws.freeze_panes(h0 + 1, 3)
    ws.repeat_rows(h0)
    for nm, h in [("PrKey", "Key"), ("PrUnit", "Price per unit"), ("PrBuy", "Buy qty"), ("PrCost", "Cost"),
                  ("PrStatus", "Status"), ("PrSupplier", "Supplier")]:
        wb.define_name(nm, f"=Prices!${L[h]}${first + 1}:${L[h]}${last + 1}")

    # ---- Award (one row per item; the supplier is a blue dropdown) ----
    ws = sh["Award"]
    a_cols = [("Code", 8, None), ("Item", 26, None), ("Unit", 7, None), ("Qty", 9, X.INT), ("Supplier", 13, None),
              ("Buy qty", 10, X.INT), ("Price per unit", 11, UNIT_PRICE), ("Cost", 14, RP_DASH),
              ("Last price", 11, UNIT_PRICE), ("vs last", 8, PCT_SIGNED), ("Status", 13, None)]
    indented = {"Supplier", "Status"}
    A = {h: xl_col_to_name(1 + j) for j, (h, _, _) in enumerate(a_cols)}
    ws.write("B2", "Award", st.get("title"))
    ws.write("B3", "Recommended supplier per item · prices without PPN", st.get("subtitle"))
    a0 = 4
    af, al = a0 + 1, a0 + len(items)
    for j, (h, w, fmt) in enumerate(a_cols):
        ws.set_column(1 + j, 1 + j, w)
    aw = {h: st.get("body", num_format=fmt) if fmt else st.get("body") for h, _, fmt in a_cols}
    for i, it in enumerate(items):
        r, n = af + i, af + i + 1
        c = lambda h: f"{A[h]}{n}"  # noqa: E731
        sup = award.get(it["code"], "")
        q = got.get((sup, it["code"])) if sup else None
        m = f'MATCH({c("Code")}&"|"&{c("Supplier")},PrKey,0)'
        ws.write(r, 1, it["code"])
        ws.write(r, 2, it["name"])
        ws.write(r, 3, it["unit"])
        ws.write(r, 4, it["qty"], aw["Qty"])
        ws.write(r, 5, sup, st.get("input", indent=1))
        ws.write_formula(r, 6, f'=IFERROR(INDEX(PrBuy,{m}),"")', aw["Buy qty"], q["buy"] if q else "")
        ws.write_formula(r, 7, f'=IFERROR(INDEX(PrUnit,{m}),"")', aw["Price per unit"], q["unit_price"] if q else "")
        ws.write_formula(r, 8, f'=IFERROR(INDEX(PrCost,{m}),0)', aw["Cost"], q["cost"] if q else 0)
        if it["last"]:
            ws.write(r, 9, it["last"], aw["Last price"])
        ws.write_formula(r, 10, f'=IF(AND(ISNUMBER({c("Price per unit")}),N({c("Last price")})>0),'
                                f'{c("Price per unit")}/{c("Last price")}-1,"")', aw["vs last"],
                         (q["unit_price"] / it["last"] - 1) if q and it["last"] else "")
        ws.write_formula(r, 11, f'=IF({c("Supplier")}="","No supplier",IFERROR(INDEX(PrStatus,{m}),"Not quoted"))',
                         st.get("body", indent=1), status(q, needed) if q else ("Not quoted" if sup else "No supplier"))
    ws.data_validation(af, 5, al, 5, {"validate": "list", "source": "=SupName",
                                      "error_message": "Pick a supplier from the list."})
    ws.add_table(a0, 1, al, len(a_cols), {"name": "Award", "style": None,
                                          "columns": [{"header": h} for h, _, _ in a_cols]})
    for j, (h, _, fmt) in enumerate(a_cols):
        ws.write(a0, 1 + j, h, st.get("header" if fmt is None else "header_num", **({"indent": 1} if h in indented else {})))
    ws.set_row(a0, 32)
    ac = f"{A['Status']}{af + 1}:{A['Status']}{al + 1}"
    ws.conditional_format(ac, {"type": "cell", "criteria": "!=", "value": '"OK"',
                               "format": wb.add_format({"bg_color": X.WARN_SOFT, "font_color": X.WARN, "bold": True})})
    vc = f"{A['vs last']}{af + 1}:{A['vs last']}{al + 1}"
    ws.conditional_format(vc, {"type": "cell", "criteria": ">", "value": 0.0049,
                               "format": wb.add_format({"font_color": X.WARN})})
    X.band_rows(ws, af, al, 1, len(a_cols), wb)
    tr = al + 1
    goods_total = sum(got[(s, cd)]["cost"] for cd, s in award.items())
    ws.write(tr, 1, "Total", st.get("total"))
    for j in range(2, len(a_cols) + 1):
        ws.write_blank(tr, j, None, st.get("total"))
    ws.write_formula(tr, 8, f"=SUBTOTAL(109,{A['Cost']}{af + 1}:{A['Cost']}{al + 1})",
                     st.get("total", num_format=X.RUPIAH), goods_total)
    ws.freeze_panes(a0 + 1, 3)
    ws.repeat_rows(a0)
    for nm, h in [("AwSupplier", "Supplier"), ("AwCost", "Cost"), ("AwQty", "Qty"), ("AwLast", "Last price"),
                  ("AwStatus", "Status")]:
        wb.define_name(nm, f"=Award!${A[h]}${af + 1}:${A[h]}${al + 1}")
    ws.protect("", {"format_columns": True, "autofilter": True, "sort": True})

    # ---- Compare (item x supplier, price per unit) ----
    ws = sh["Compare"]
    ws.write("B2", "Compare", st.get("title"))
    ws.write("B3", "Price per unit in Rp, after discount, without PPN · ✓ lowest", st.get("subtitle"))
    c0 = 4
    ws.set_column("B:B", 8)
    ws.set_column("C:C", 26)
    ws.set_column("D:D", 7)
    ws.set_column("E:E", 9)
    ws.set_column(5, 4 + nS, 12)
    ws.set_column(5 + nS, 5 + nS, 13)
    heads = ["Code", "Item", "Unit", "Qty"] + sup_names + ["Lowest"]
    for j, h in enumerate(heads):
        lowest = j == len(heads) - 1
        ws.write(c0, 1 + j, h, st.get("header" if j in (0, 1, 2) or lowest else "header_num",
                                      **({"indent": 1} if lowest else {})))
    ws.set_row(c0, 32)
    cf, cl = c0 + 1, c0 + len(items)
    s_first, s_last = xl_col_to_name(5), xl_col_to_name(4 + nS)
    for i, it in enumerate(items):
        r, n = cf + i, cf + i + 1
        ws.write(r, 1, it["code"])
        ws.write(r, 2, it["name"])
        ws.write(r, 3, it["unit"])
        ws.write(r, 4, it["qty"], st.get("body", num_format=X.INT))
        vals = []
        for k, s in enumerate(sup_names):
            col = xl_col_to_name(5 + k)
            q = got.get((s, it["code"]))
            m = f'MATCH($B{n}&"|"&{col}${c0 + 1},PrKey,0)'
            if q is None:
                v = "–"
            else:
                stt = status(q, needed)
                v = q["unit_price"] if stt == "OK" else stt
            if isinstance(v, float):
                vals.append(v)
            ws.write_formula(r, 5 + k, f'=IFERROR(IF(INDEX(PrStatus,{m})="OK",INDEX(PrUnit,{m}),INDEX(PrStatus,{m})),"–")',
                             st.get("body", num_format=UNIT_PRICE, align="right"), v)
        low = ""
        if vals:
            low = sup_names[[got.get((s, it["code"])) and status(got[(s, it["code"])], needed) == "OK"
                             and got[(s, it["code"])]["unit_price"] == min(vals) for s in sup_names].index(True)]
        rng = f"${s_first}{n}:${s_last}{n}"
        ws.write_formula(r, 5 + nS, f'=IF(COUNT({rng})=0,"–",INDEX(${s_first}${c0 + 1}:${s_last}${c0 + 1},'
                                    f'MATCH(MIN({rng}),{rng},0)))', st.get("body", indent=1), low or "–")
    body_rng = f"{s_first}{cf + 1}:{s_last}{cl + 1}"
    ws.conditional_format(body_rng, {"type": "formula",
                                     "criteria": f"=AND(ISNUMBER({s_first}{cf + 1}),{s_first}{cf + 1}="
                                                 f"MIN(${s_first}{cf + 1}:${s_last}{cf + 1}))",
                                     "format": wb.add_format({"bg_color": "#DCFCE7", "font_color": "#166534",
                                                              "bold": True, "num_format": TICK})})
    ws.conditional_format(body_rng, {"type": "formula", "criteria": f'=ISTEXT({s_first}{cf + 1})*'
                                                                    f'({s_first}{cf + 1}<>"–")',
                                     "format": wb.add_format({"font_color": X.WARN})})
    X.band_rows(ws, cf, cl, 1, 5 + nS, wb)
    ws.freeze_panes(c0 + 1, 3)
    ws.repeat_rows(c0)
    ws.protect("", {"format_columns": True})

    # ---- Summary ----
    ws = sh["Summary"]
    ws.set_column("B:B", 16)
    ws.set_column("C:H", 16)
    ws.write("B2", "Supplier quote comparison", st.get("title"))
    ws.fit_to_pages(1, 1)
    ws.write("B3", f"{len(items)} items · {nS} suppliers · compared on {when:%d %b %Y}"
             + (" · sample data" if sample else ""), st.get("subtitle"))
    t0 = 10
    th = ["Supplier", "Items", "Goods", "Delivery", "Total", "Payment", "Lead days"]
    for j, h in enumerate(th):
        ws.write(t0 - 1, 1 + j, h, st.get("header" if j == 0 else "header_num"))
    ws.set_row(t0 - 1, 20)
    goods_by = defaultdict(float)
    for cd, s in award.items():
        goods_by[s] += got[(s, cd)]["cost"]
    tot_items = tot_goods = tot_del = 0
    for i, s in enumerate(sup_names):
        r, n = t0 + i, t0 + i + 1
        sr = sup_row[s]
        g = goods_by[s]
        d = delivery(g, terms[s])
        cnt = sum(1 for v in award.values() if v == s)
        tot_items, tot_goods, tot_del = tot_items + cnt, tot_goods + g, tot_del + d
        ws.write(r, 1, s)
        ws.write_formula(r, 2, f"=COUNTIF(AwSupplier,$B{n})", st.get("body", num_format=X.INT_DASH), cnt)
        ws.write_formula(r, 3, f"=SUMIFS(AwCost,AwSupplier,$B{n})", st.get("body", num_format=RP_DASH), g)
        ws.write_formula(r, 4, f"=IF(D{n}<=0,0,IF(AND(Suppliers!$F${sr}>0,D{n}>=Suppliers!$F${sr}),0,"
                               f"Suppliers!$E${sr}))", st.get("body", num_format=RP_DASH), d)
        ws.write_formula(r, 5, f"=D{n}+E{n}", st.get("body", num_format=RP_DASH), g + d)
        ws.write_formula(r, 6, f"=Suppliers!$G${sr}", st.get("body", align="right"),
                         "Not stated" if terms[s]["payment"] is None else "Cash" if terms[s]["payment"] == 0
                         else f"{terms[s]['payment']} days")
        lead = terms[s]["lead"]
        ws.write_formula(r, 7, f"=Suppliers!$H${sr}", st.get("body", num_format=X.INT, align="right"),
                         lead if lead is not None else ("Per item" if any(q["lead"] is not None for (s2, _), q in
                                                                          got.items() if s2 == s) else "–"))
    tl = t0 + nS
    X.band_rows(ws, t0, tl - 1, 1, 7, wb)
    ws.write(tl, 1, "Total", st.get("total"))
    for j, (v, fmt) in enumerate([(tot_items, X.INT), (tot_goods, X.RUPIAH), (tot_del, RP_DASH),
                                  (tot_goods + tot_del, X.RUPIAH)]):
        col = xl_col_to_name(2 + j)
        ws.write_formula(tl, 2 + j, f"=SUM({col}{t0 + 1}:{col}{tl})", st.get("total", num_format=fmt), v)
    ws.write_blank(tl, 6, None, st.get("total"))
    ws.write_blank(tl, 7, None, st.get("total"))
    rec_total = tot_goods + tot_del
    ws.write(tl + 1, 1, "PPN")
    ws.write_formula(tl + 1, 5, f"=F{tl + 1}*PPNRate", st.get("body", num_format=X.RUPIAH), rec_total * ppn)
    ws.write(tl + 2, 1, "Total incl. PPN", st.get("body", bold=True))
    ws.write_formula(tl + 2, 5, f"=F{tl + 1}+F{tl + 2}", st.get("body", num_format=X.RUPIAH, bold=True),
                     rec_total * (1 + ppn))

    # options compared (feeds the chart)
    o0 = tl + 5
    ws.write(o0 - 1, 1, "Compared", st.get("section"))
    ws.write(o0, 1, "Option", st.get("header"))
    ws.write(o0, 2, "", st.get("header"))
    ws.write(o0, 3, "Total", st.get("header_num"))
    last_total = sum(it["qty"] * it["last"] for it in items if it["last"] and it["code"] in award)
    opts = [("Recommended split", f"=F{tl + 1}", rec_total)]
    if single:
        s_tot, s_name = single
        sr = sup_row[s_name]
        g_formula = f'SUMIFS(PrCost,PrSupplier,"{s_name}",PrStatus,"OK")'
        opts.append((f"All from {s_name}",
                     f"={g_formula}+IF(AND(Suppliers!$F${sr}>0,{g_formula}>=Suppliers!$F${sr}),0,Suppliers!$E${sr})",
                     s_tot))
    opts.append(("At last prices paid", "=SUMPRODUCT(AwQty*AwLast*(AwCost>0))", last_total))
    for k, (label, formula, val) in enumerate(opts):
        r = o0 + 1 + k
        ws.write(r, 1, label, st.get("body", bold=(k == 0)))
        ws.write_formula(r, 3, formula, st.get("body", num_format=X.RUPIAH, bold=(k == 0)), val)
    X.band_rows(ws, o0 + 1, o0 + len(opts), 1, 3, wb)
    opt_row = {label: o0 + 2 + k for k, (label, _, _) in enumerate(opts)}

    # KPI tiles
    rec_ref = f"D{opt_row['Recommended split']}"
    tiles = [("Recommended total", f"={rec_ref}", rec_total, "kpi_value", MILLIONS)]
    if single:
        s_ref = f"D{opt_row[f'All from {single[1]}']}"
        tiles += [(f"All from {single[1]}", f"={s_ref}", single[0], "kpi_value", MILLIONS),
                  ("Saving", f"={s_ref}-{rec_ref}", single[0] - rec_total, "kpi_value", MILLIONS)]
    last_ref = f"D{opt_row['At last prices paid']}"
    tiles.append(("vs last prices", f"=IF({last_ref}>0,{rec_ref}/{last_ref}-1,0)",
                  (rec_total / last_total - 1) if last_total else 0, "kpi_value", PCT_SIGNED))
    for j, (label, formula, val, sty, fmt) in enumerate(tiles):
        col = 1 + j * 2
        ws.write(4, col, label, st.get("kpi_label"))
        ws.write(4, col + 1, "", st.get("kpi_label"))
        ws.write_formula(5, col, formula, st.get(sty, num_format=fmt, align="left"), val)
    ws.set_row(5, 30)
    ws.write(6, 1, "Without PPN, delivery included", st.get("muted"))

    chart = wb.add_chart({"type": "bar"})
    pts = [{"fill": {"color": X.ACCENT}}] + [{"fill": {"color": "#CBD5E1"}}] * (len(opts) - 1)
    chart.add_series({"categories": ["Summary", o0 + 1, 1, o0 + len(opts), 1],
                      "values": ["Summary", o0 + 1, 3, o0 + len(opts), 3], "points": pts, "gap": 50,
                      "border": {"none": True},
                      "data_labels": {"value": True, "num_format": MILLIONS, "font": {"color": X.TEXT, "size": 10}}})
    chart.set_title({"name": "Total cost by option", "name_font": {"size": 12, "bold": True, "color": X.TEXT}})
    chart.set_x_axis({"major_gridlines": {"visible": False}, "visible": False, "min": 0})
    chart.set_y_axis({"reverse": True, "num_font": {"color": X.TEXT}, "line": {"none": True}})
    chart.set_legend({"none": True})
    chart.set_chartarea({"border": {"none": True}})
    chart.set_size({"width": (16 * 7 + 5) * 7, "height": 200})
    ws.insert_chart(o0 + len(opts) + 2, 1, chart, {"x_offset": 0, "y_offset": 4})
    ws.activate()
    ws.protect("", {"format_columns": True})

    # ---- Checks ----
    ws = sh["Checks"]
    ws.set_column("B:B", 32)
    ws.set_column("C:C", 28)
    ws.set_column("D:D", 26)
    ws.set_column("E:E", 9)
    ws.set_column("F:F", 66)
    ws.write("B2", "Checks", st.get("title"))
    ws.write("B3", f"{len(files)} supplier files read", st.get("subtitle"))
    ws.write("B5", "Files", st.get("section"))
    for j, h in enumerate(["File", "Supplier", "Lines read", "Used"]):
        ws.write(5, 1 + j, h, st.get("header_num" if j >= 2 else "header"))
    for i, fi in enumerate(files):
        r = 6 + i
        ws.write(r, 1, fi["file"])
        ws.write(r, 2, fi["supplier"] or "Not recognised", st.get("body", **({} if fi["supplier"] else
                                                                              {"font_color": X.WARN, "bold": True})))
        ws.write(r, 3, fi["lines"], st.get("body", num_format=X.INT_DASH))
        ws.write(r, 4, fi["used"], st.get("body", num_format=X.INT_DASH))
    X.band_rows(ws, 6, 5 + len(files), 1, 4, wb)
    r = 7 + len(files)
    ws.write(r, 1, "What the program did", st.get("section"))
    r += 1
    for j, h in enumerate(["Found", "What was done", "Suppliers", "Lines"]):
        ws.write(r, 1 + j, h, st.get("header_num" if j == 3 else "header"))
    by_kind, sups_by_kind = Counter(), defaultdict(set)
    for (s, kind), n in counts.items():
        by_kind[kind] += n
        sups_by_kind[kind].add(s.replace("Supplier ", ""))
    k0 = r + 1
    for kind in FIX:
        if by_kind[kind]:
            r += 1
            warn = kind in NOT_USED
            ws.write(r, 1, kind)
            ws.write(r, 2, FIX[kind], st.get("body", **({"font_color": X.WARN} if warn else {})))
            ws.write(r, 3, ", ".join(sorted(sups_by_kind[kind])))
            ws.write(r, 4, by_kind[kind], st.get("body", num_format=X.INT))
    X.band_rows(ws, k0, r, 1, 4, wb)
    r += 2
    ws.write(r, 1, "Lines to look at", st.get("section"))
    r += 1
    for j, h in enumerate(["Supplier", "Their name", "Matched to", "Row", "Why"]):
        ws.write(r, 1 + j, h, st.get("header_num" if h == "Row" else "header", **({"indent": 1} if h == "Why" else {})))
    d0 = r + 1
    for sup, fname, row, their, matched, why in sorted(checks, key=lambda x: (x[0], x[2])):
        r += 1
        ws.write(r, 1, sup)
        ws.write(r, 2, their)
        ws.write(r, 3, matched or "–")
        ws.write(r, 4, row, st.get("body", num_format=X.INT))
        ws.write(r, 5, why, st.get("body", indent=1))
    if not checks:
        r += 1
        ws.write(r, 1, "None", st.get("muted"))
    X.band_rows(ws, d0, r, 1, 5, wb)

    # ---- Tutorial ----
    ws = sh["Tutorial"]
    ws.set_column("B:B", 4)
    ws.set_column("C:C", 92)
    ws.write("B2", "How to use", st.get("title"))
    r = 3
    blocks = [
        ("Read the result", [
            "Summary: the recommended split and what one supplier for everything would cost.",
            "Award: who to buy each item from. Status shows anything that needs a look.",
            "Compare: every supplier's price per unit side by side. ✓ marks the lowest.",
            "Award can differ from the ✓: whole packs, minimum orders and delivery fees count too.",
            "Checks: what the program changed, and quote lines to look at before you order.",
        ]),
        ("Change the decision", [
            "Award: pick another supplier in a blue cell. Totals and Summary update.",
            "Suppliers: change Needed within, the PPN rate, a delivery fee or a free-delivery amount.",
            "Prices that look wrong are not used. Ask the supplier, then run the program again.",
        ]),
        ("Run it on new quotes", [
            "Put request.xlsx and every supplier's quote (.xlsx or .csv) in one folder.",
            "request.xlsx: items in Request, file names in Suppliers, other names for an item in Aliases.",
            "Run: python supplier-quotes/build.py \"<folder>\"",
        ]),
        ("How prices are made comparable", [
            "Price per unit = quoted price × (1 − discount) ÷ (1 + PPN if included) ÷ units per pack",
            "Units per pack is read from the unit text: pack of 50, 20 x 50 pcs, carton 12 x 1 L, 500 gr.",
            "Buy qty = qty needed rounded up to whole packs, and at least the minimum order.",
            "Delivery is counted once per supplier used, and is free above a supplier's free-from amount.",
            f"Check price = more than {HIGH:.0%} or less than {LOW:.0%} of the other suppliers' middle price.",
            "Recommended split = lowest total of goods and delivery that still covers every item.",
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
    wb.close()


# ---------- run ----------

def run(folder, out, progress=None, sample=False):
    """Read every file in `folder`, write the comparison to `out` and return a short summary.
    `progress(done, total, name)` is called after each file (used by the web version).
    `sample` marks the workbook as made from the made-up sample files."""
    folder, out = Path(folder), Path(out)
    paths = sorted(p for p in folder.iterdir() if p.suffix.lower() in (".xlsx", ".xlsm", ".csv")
                   and not p.name.startswith("~$"))
    reqs = [p for p in paths if is_request(p)]
    if not reqs:
        raise InputError("No request file found: a workbook with a 'Request' sheet.")
    items, settings, suppliers, aliases = read_request(reqs[0])
    todo = [p for p in paths if p not in reqs]
    if not todo:
        raise InputError("No supplier quotes found next to the request file.")

    lines, terms, files = [], {}, []
    for k, p in enumerate(todo):
        s = which_supplier(p, suppliers)
        if s is None:
            files.append({"file": p.name, "supplier": None, "lines": 0, "header": None, "used": 0})
        else:
            try:
                got_lines, t, hdr = read_quote(p, s)
            except Exception:
                got_lines, t, hdr = [], read_terms([], False), []
            terms[s] = t
            lines += got_lines
            files.append({"file": p.name, "supplier": s, "lines": len(got_lines),
                          "header": hdr[0] if hdr else None, "used": 0})
        if progress:
            progress(k + 1, len(todo), p.name)
    sup_names = [s for s, _ in suppliers if s in terms] or sorted(terms)
    if not lines:
        raise InputError("No price lines found in the supplier files.")
    if settings["date"] is None:
        settings["date"] = date.today()
    for s, t in terms.items():
        t["expired"] = bool(t["valid"] and t["valid"] < settings["date"])

    counts, checks = Counter(), []
    got = level(lines, items, terms, settings, aliases, counts, checks)
    if not got:
        raise InputError("No quote line matched an item on the request.")
    for f in files:
        f["used"] = sum(1 for q in got.values() if q["file"] == f["file"] and status(q, settings["needed"]) == "OK")
    award, single, ok = recommend(items, got, terms, settings["needed"], sup_names)
    out.parent.mkdir(parents=True, exist_ok=True)
    write_report(out, items, got, terms, sup_names, files, award, single, settings, counts, checks, sample)
    return summarise(items, got, terms, sup_names, files, award, single, settings, counts, checks)


def summarise(items, got, terms, sup_names, files, award, single, settings, counts, checks):
    goods = defaultdict(float)
    for cd, s in award.items():
        goods[s] += got[(s, cd)]["cost"]
    dl = {s: delivery(goods[s], terms[s]) for s in sup_names}
    total = sum(goods.values()) + sum(dl.values())
    last_total = sum(it["qty"] * it["last"] for it in items if it["last"] and it["code"] in award)
    by_kind = Counter()
    for (_, kind), n in counts.items():
        by_kind[kind] += n
    by_code = {it["code"]: it for it in items}
    return {
        "date": settings["date"].isoformat(),
        "items": len(items),
        "files": len(files),
        "lines": len(got),
        "suppliers": [{
            "name": s, "quoted": sum(1 for (s2, _) in got if s2 == s),
            "won": sum(1 for v in award.values() if v == s), "goods": goods[s], "delivery": dl[s],
            "vat_in": terms[s]["vat_in"], "payment": terms[s]["payment"], "lead": terms[s]["lead"],
            "valid": terms[s]["valid"].isoformat() if terms[s]["valid"] else None,
        } for s in sup_names],
        "total": total,
        "single": {"name": single[1], "total": single[0]} if single else None,
        "saving": (single[0] - total) if single else None,
        "last_total": last_total,
        "no_quote": [it["code"] for it in items if it["code"] not in award],
        "award": [{
            "code": cd, "name": by_code[cd]["name"], "supplier": s, "unit": by_code[cd]["unit"],
            "unit_price": got[(s, cd)]["unit_price"], "cost": got[(s, cd)]["cost"], "last": by_code[cd]["last"],
        } for cd, s in award.items()],
        "not_lowest": not_lowest(items, got, award, settings["needed"]),
        "checks": [{"supplier": c[0], "their_name": c[3], "matched": c[4], "why": c[5]} for c in checks],
        "fixes": [{"issue": k, "done": FIX[k], "lines": by_kind[k]} for k in FIX if by_kind[k]],
    }


def not_lowest(items, got, award, needed):
    """Items where the lowest price per unit did not win, and why."""
    out = []
    for it in items:
        sup = award.get(it["code"])
        usable = [q for (s, c), q in got.items() if c == it["code"] and status(q, needed) == "OK"]
        if not sup or not usable:
            continue
        low = min(usable, key=lambda q: q["unit_price"])
        if low["supplier"] == sup:
            continue
        win = got[(sup, it["code"])]
        side = lambda q: {"supplier": q["supplier"], "unit_price": q["unit_price"], "buy": q["buy"],  # noqa: E731
                          "cost": q["cost"], "pack": q["pack"], "moq": q["moq"]}
        why = "minimum order" if low["moq"] * low["pack"] > it["qty"] else \
            "whole packs" if low["buy"] > it["qty"] else "delivery fee"
        out.append({"code": it["code"], "name": it["name"], "unit": it["unit"], "qty": it["qty"],
                    "lowest": side(low), "award": side(win), "why": why})
    return out


def main():
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("folder", type=Path)
    ap.add_argument("-o", "--out", type=Path, default=Path("Supplier comparison.xlsx"))
    ap.add_argument("--sample", action="store_true", help="label the workbook as made from sample files")
    a = ap.parse_args()
    try:
        s = run(a.folder, a.out, sample=a.sample)
    except InputError as e:
        sys.exit(str(e))
    print(f"{s['lines']} quote lines from {s['files']} files -> {a.out}")
    print(f"  recommended Rp {s['total']:,.0f}", f"| one supplier ({s['single']['name']}) Rp {s['single']['total']:,.0f}"
          if s["single"] else "", f"| last prices Rp {s['last_total']:,.0f}")


if __name__ == "__main__":
    main()
