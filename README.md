# Excel reports

Small programs that turn the messy Excel files a business already has into clean, ready-to-use workbooks.
Every workbook follows the same design rules: see [DESIGN.md](DESIGN.md).

| Project | What it does |
|---|---|
| [stock-reorder](stock-reorder/) | Combines each warehouse's monthly stock file into one report and flags what to reorder, how much, and what another warehouse can spare. |

All names and numbers in the sample files are made up.

## Run

```bash
python -m venv .venv
.venv/Scripts/pip install -r requirements.txt      # macOS/Linux: .venv/bin/pip
.venv/Scripts/python stock-reorder/build.py stock-reorder/sample/input -o "Stock reorder report.xlsx"
```

## Stock reorder

**Input:** one folder with
- `master.xlsx`: sheets *Products* (SKU, product, unit, pack size, unit cost, lead days, longest lead days),
  *Branches* (branch, code) and *Opening stock* (date, branch, SKU, qty);
- each warehouse's stock files, in whatever layout the warehouse uses. The warehouse is read from the file name
  (name or code). The header row is found automatically, also below a title block, and column names are matched
  in Indonesian or English (Tanggal/Date, Kode/SKU, Masuk/In, Keluar/Out, or Qty + Tipe).

**What it fixes:** dates and numbers typed as text (incl. `1.200`), codes in lowercase or with spaces, title and
total rows, blank rows, duplicate rows, negative quantities (counted as returns), unknown codes and dates outside
the file's month (left out). Every change is listed in the *Checks* sheet.

**Output:** one workbook.

| Sheet | Content |
|---|---|
| Summary | Items to order, out of stock, order value and stock above max; one row per warehouse; chart |
| Reorder | Every item in every warehouse: on hand, days left, min, max, status, order qty, spare elsewhere |
| Settings | Order cycle and per-product pack size, cost and lead times. Blue cells can be changed; the report recalculates |
| Checks | Files read, what was fixed, each row left out |
| Movements | All cleaned rows from all files |
| Tutorial | How to use the file |

**Method** (same as the Min-Max tool on rifkymaulana.com):

- Avg per day = units out in the last 90 days ÷ 90; peak per day = busiest 7 days ÷ 7
- Safety = peak × longest lead − avg × lead days
- Min = avg × lead days + safety; Max = min + avg × order cycle
- Order qty = max − on hand, rounded up to the pack size, when on hand is below min
- Spare elsewhere = stock other warehouses hold above their own max

**Limits:** usage comes from what went out, so days with no stock hide real demand and the min can come out low
for items that ran out often. Identical rows in one file are treated as copy-paste duplicates.

`make_sample.py` rebuilds the fictional sample input.

## Licence

Code: MIT.
