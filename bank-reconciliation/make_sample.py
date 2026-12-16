"""Make the fictional sample input: one month of a bank statement (CSV) and the open invoices (Excel).

A small company services office air conditioners and printers for business clients. Its clients pay by bank
transfer, each in its own way: with or without the invoice number, several invoices at once, in instalments,
minus the 2% PPh 23 they withhold on services, minus a transfer fee, twice by mistake... Everything here is made up.
The true answer for every bank line and invoice is written to a separate truth file, used only to test build.py.

    python bank-reconciliation/make_sample.py
"""
import json
from datetime import date, timedelta
from pathlib import Path

import numpy as np
from openpyxl import Workbook
from openpyxl.styles import Font

HERE = Path(__file__).resolve().parent
OUT = HERE / "sample" / "input"
rng = np.random.default_rng(23)
START, END = date(2026, 11, 1), date(2026, 11, 30)
TERMS = 30
PPN = 0.11          # 12% on 11/12 of the price
PPH23 = 0.02        # withheld by clients on services, on the price before PPN

CLIENTS = [f"Client {c}" for c in "ABCDEFGHIJKLMNOPQRST"]
WITHHOLD = {"Client A", "Client C", "Client D", "Client G", "Client J", "Client M", "Client P", "Client S"}
# how a client's name shows up on the bank statement
BANK_NAME = {c: c.upper() for c in CLIENTS}
BANK_NAME.update({"Client F": "CLIENT-F JKT", "Client K": "BUDI SANTOSO", "Client N": "CV CLIENT N",
                  "Client R": "CLIENT R SBY", "Client H": "CLNT H"})
ALIASES = {"Client K": "Budi Santoso", "Client H": "CLNT H"}  # what the clients list already knows


def inv_no(k):
    return f"INV-2026-{1000 + k:04d}"


def make_invoices():
    out = []
    d = date(2026, 9, 1)
    k = 1
    while d <= date(2026, 11, 26):
        for _ in range(int(rng.integers(1, 3))):
            c = CLIENTS[int(rng.integers(0, len(CLIENTS)))]
            dpp = int(rng.choice([1_250_000, 1_800_000, 2_400_000, 3_150_000, 4_500_000, 6_750_000, 8_200_000,
                                  12_500_000, 18_400_000]) + int(rng.integers(0, 40)) * 25_000)
            ppn = round(dpp * PPN)
            out.append({"no": inv_no(k), "date": d, "client": c, "dpp": dpp, "ppn": ppn, "total": dpp + ppn,
                        "due": d + timedelta(days=TERMS)})
            k += 1
        d += timedelta(days=int(rng.integers(1, 3)))
    return out


def main():
    invoices = make_invoices()
    by_no = {i["no"]: i for i in invoices}
    lines, truth_lines = [], []   # (date, description, amount, CR/DB), truth per line
    paid = {}                     # invoice -> expected status

    def credit(d, desc, amount, invs, rule, status=None):
        lines.append((d, desc, amount, "CR"))
        truth_lines.append({"desc": desc, "amount": amount, "invoices": invs, "rule": rule})
        for n in invs:
            if status:
                paid[n] = status

    def due_in_nov(i):
        return START - timedelta(days=16) <= i["due"] <= END + timedelta(days=5)

    pool = [i for i in invoices if due_in_nov(i)]
    rng.shuffle(pool)
    used = set()

    def take(pred=lambda i: True, src=None):
        for i in (pool if src is None else src):
            if i["no"] not in used and pred(i):
                used.add(i["no"])
                return i
        raise RuntimeError("sample pool ran out")

    def pay_day(i):
        d = i["due"] + timedelta(days=int(rng.integers(-6, 4)))
        if d < START:
            d = START + timedelta(days=int(rng.integers(0, 9)))
        return min(END, d)

    def net(i):  # what a client that withholds PPh 23 transfers
        return i["total"] - round(i["dpp"] * PPH23)

    def ref():
        return f"{int(rng.integers(1000, 9999))}/FTSCY/WS{int(rng.integers(10000, 99999))}"

    # 4. one transfer for several invoices of one client (no numbers)
    done = set()
    for c in CLIENTS:
        own = [i for i in invoices if i["client"] == c and i["no"] not in used and date(2026, 10, 1) <= i["date"] < date(2026, 11, 5)][:3]
        if len(own) < 2 or (c in WITHHOLD) in done:
            continue
        done.add(c in WITHHOLD)
        for i in own:
            used.add(i["no"])
        amt = sum(net(i) if c in WITHHOLD else i["total"] for i in own)
        d = date(2026, 11, 20)
        credit(d, f"TRSF E-BANKING CR {d:%d%m}/{ref()} {BANK_NAME[c]} PEMBAYARAN {len(own)} TAGIHAN", amt,
               [i["no"] for i in own], "Several invoices", "Paid, PPh 23 cut" if c in WITHHOLD else "Paid")
    # 1. plain payments with the invoice number in the description
    for _ in range(14):
        i = take(lambda i: i["client"] not in WITHHOLD)
        d = pay_day(i)
        style = int(rng.integers(0, 3))
        no = i["no"] if style == 0 else i["no"].replace("INV-2026-", "INV ") if style == 1 else i["no"][-4:]
        desc = (f"TRSF E-BANKING CR {d:%d%m}/{ref()} {BANK_NAME[i['client']]} {no}" if style != 2
                else f"BI-FAST CR TRANSFER DR {int(rng.integers(2, 999)):03d} {BANK_NAME[i['client']]} pembayaran inv {no}")
        credit(d, desc, i["total"], [i["no"]], "Invoice number", "Paid")
    # 2. withheld PPh 23, invoice number given
    for _ in range(9):
        i = take(lambda i: i["client"] in WITHHOLD)
        d = pay_day(i)
        credit(d, f"TRSF E-BANKING CR {d:%d%m}/{ref()} {BANK_NAME[i['client']]} {i['no']}", net(i), [i["no"]],
               "PPh 23", "Paid, PPh 23 cut")
    # 3. no invoice number: matched on client and amount
    for _ in range(6):
        i = take(lambda i: i["client"] not in WITHHOLD)
        d = pay_day(i)
        credit(d, f"KR OTOMATIS LLG-{int(rng.integers(100000, 999999))} {BANK_NAME[i['client']]}", i["total"],
               [i["no"]], "Client and amount", "Paid")
    for _ in range(3):
        i = take(lambda i: i["client"] in WITHHOLD)
        d = pay_day(i)
        credit(d, f"TRSF E-BANKING CR {d:%d%m}/{ref()} {BANK_NAME[i['client']]}", net(i), [i["no"]],
               "Client and amount", "Paid, PPh 23 cut")
    # 5. instalments: two payments for one big invoice, the second still to come
    i = take(lambda i: i["total"] > 13_000_000 and i["client"] not in WITHHOLD and i["date"] >= date(2026, 10, 1), invoices)
    half = round(i["total"] / 2, -3)
    credit(date(2026, 11, 10), f"TRSF E-BANKING CR 1011/{ref()} {BANK_NAME[i['client']]} {i['no']} CICILAN 1",
           half, [i["no"]], "Instalment", "Partly paid")
    # 6. transfer fee taken off the amount
    for fee in (2_500, 6_500):
        i = take(lambda i: i["client"] not in WITHHOLD)
        d = pay_day(i)
        credit(d, f"BI-FAST CR TRANSFER DR 451 {BANK_NAME[i['client']]} {i['no']}", i["total"] - fee, [i["no"]],
               "Transfer fee", "Paid")
    # 7. typo in the invoice number: the amount points to the real one
    i = take(lambda i: i["client"] not in WITHHOLD)
    wrong = i["no"][:-2] + f"{(int(i['no'][-2:]) + 7) % 100:02d}"
    d = pay_day(i)
    credit(d, f"TRSF E-BANKING CR {d:%d%m}/{ref()} {BANK_NAME[i['client']]} {wrong}", i["total"], [i["no"]],
           "Client and amount", "Paid")
    # 8. paid twice by mistake
    i = take(lambda i: i["client"] not in WITHHOLD)
    for d in (date(2026, 11, 6), date(2026, 11, 7)):
        credit(d, f"TRSF E-BANKING CR {d:%d%m}/{ref()} {BANK_NAME[i['client']]} {i['no']}", i["total"], [i["no"]],
               "Invoice number", "Paid twice?")
    # 9. money nobody can place, and bank interest
    credit(date(2026, 11, 14), "SETORAN TUNAI", 3_750_000, [], "Unidentified")
    credit(date(2026, 11, 26), "TRSF E-BANKING CR 2611/FTSCY/WS40213 ANDI WIJAYA", 1_450_000, [], "Unidentified")
    credit(END, "BUNGA", 18_342, [], "Bank interest")

    # outgoing lines
    for d, desc, amt in [
        (date(2026, 11, 1), "BIAYA ADM", 15_000), (date(2026, 11, 5), "TRSF E-BANKING DB 0511/FTSCY/WS11871 SEWA KANTOR", 9_500_000),
        (date(2026, 11, 12), "TRSF E-BANKING DB 1211/FTSCY/WS30014 SUKU CADANG", 14_250_000),
        (date(2026, 11, 25), "TRSF E-BANKING DB 2511/FTSCY/WS52190 GAJI NOVEMBER", 48_600_000),
        (date(2026, 11, 28), "PAJAK BUNGA", 3_668), (date(2026, 11, 30), "BIAYA ADM", 15_000),
    ]:
        lines.append((d, desc, amt, "DB"))
        truth_lines.append({"desc": desc, "amount": amt, "invoices": [], "rule": "Outgoing"})

    order = sorted(range(len(lines)), key=lambda k: (lines[k][0], k))
    lines = [lines[k] for k in order]
    truth_lines = [truth_lines[k] for k in order]
    opening = 214_385_220
    bal = opening
    OUT.mkdir(parents=True, exist_ok=True)

    def idn(v):  # 1234567.5 -> 1.234.567,50
        s = f"{v:,.2f}"
        return s.replace(",", "X").replace(".", ",").replace("X", ".")

    rows = []
    for d, desc, amt, side in lines:
        bal += amt if side == "CR" else -amt
        rows.append(f"'{d:%d/%m}';\"{desc}\";'0000';{idn(amt)} {side};{idn(bal)}")
    cr = sum(a for _, _, a, s in lines if s == "CR")
    db = sum(a for _, _, a, s in lines if s == "DB")
    with open(OUT / "mutasi_rekening_nov2026.csv", "w", encoding="utf-8", newline="\r\n") as f:
        f.write("Informasi Rekening - Mutasi Rekening\n")
        f.write("No. rekening : '0123456789\n")
        f.write(f"Periode : {START:%d/%m/%Y} - {END:%d/%m/%Y}\n")
        f.write("Kode Mata Uang : IDR\n\n")
        f.write("Tanggal Transaksi;Keterangan;Cabang;Jumlah;Saldo\n")
        for r in rows:
            f.write(r + "\n")
        f.write(f"\nSaldo Awal : {idn(opening)}\nMutasi Kredit : {idn(cr)}\nMutasi Debet : {idn(db)}\n"
                f"Saldo Akhir : {idn(bal)}\n")

    wb = Workbook()
    ws = wb.active
    ws.title = "Invoices"
    ws.append(["No. Invoice", "Tanggal", "Pelanggan", "DPP", "PPN", "Total", "Jatuh Tempo"])
    for i in invoices:
        ws.append([i["no"], i["date"], i["client"], i["dpp"], i["ppn"], i["total"], i["due"]])
        for c in (2, 7):
            ws.cell(ws.max_row, c).number_format = "dd/mm/yyyy"
    for c in ws[1]:
        c.font = Font(bold=True)
    ws = wb.create_sheet("Clients")
    ws.append(["Pelanggan", "Nama di bank"])
    for c in CLIENTS:
        ws.append([c, ALIASES.get(c, "")])
    for c in ws[1]:
        c.font = Font(bold=True)
    wb.save(OUT / "invoices.xlsx")

    for i in invoices:
        paid.setdefault(i["no"], "Overdue" if i["due"] < END else "Open")
    truth = {"lines": truth_lines, "invoices": paid, "opening": opening, "closing": bal}
    (HERE / "sample" / "truth.json").write_text(json.dumps(truth, indent=1, default=str), encoding="utf-8")
    print(f"{len(invoices)} invoices, {len(lines)} bank lines ({sum(1 for l in lines if l[3] == 'CR')} in)")


if __name__ == "__main__":
    main()
