# Excel reports

Small programs that turn the messy Excel files a business already has into clean, ready-to-use workbooks.
Every workbook follows the same design rules: see [DESIGN.md](DESIGN.md).

| Project | What it does |
|---|---|
| [stock-reorder](stock-reorder/) | Combines each warehouse's monthly stock file into one report and flags what to reorder, how much, and what another warehouse can spare. |
| [supplier-quotes](supplier-quotes/) | Puts every supplier's quote on the same basis and builds the buying plan: who to buy each item from, and what the order costs. |
| [product-costing](product-costing/) | Builds an Excel costing system that keeps itself up to date: HPP per product, margin against the target, and the price needed to get back on it. |
| [bank-reconciliation](bank-reconciliation/) | Matches a month of bank transfers to the open invoices, including PPh 23 cuts, transfer fees and one transfer for several invoices, and lists what is still to collect. |
| [production-log](production-log/) | Two Excel VBA files on one shared data file: operators send their counts from a form, PPIC sees them on a dashboard within 10 seconds and can search, issue work orders (SPK) and make the monthly recap. |

All names and numbers in the sample files are made up.

## Run

```bash
python -m venv .venv
.venv/Scripts/pip install -r requirements.txt      # macOS/Linux: .venv/bin/pip
.venv/Scripts/python stock-reorder/build.py stock-reorder/sample/input -o "Stock reorder report.xlsx"
.venv/Scripts/python supplier-quotes/build.py supplier-quotes/sample/input -o "Supplier comparison.xlsx"
.venv/Scripts/python product-costing/build.py product-costing/sample/input -o "Product costing.xlsx"
.venv/Scripts/python bank-reconciliation/build.py bank-reconciliation/sample/input -o "Bank reconciliation.xlsx"
```

Add `--sample` to label the workbook as made from the sample files.

The production log is VBA, not Python. It is built by Excel itself (Windows, Excel 2016 or newer, with
*Trust access to the VBA project object model* switched on under Trust Center > Macro Settings):

```powershell
powershell -ExecutionPolicy Bypass -File production-log/build.ps1
```

This writes `Operator.xlsm`, `PPIC.xlsm` and `Production data.accdb` (45 days of made-up production) to
`production-log/dist`.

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

## Supplier quotes

**Input:** one folder with
- `request.xlsx`: sheets *Request* (code, item, unit, qty, last price), *Settings* (comparison date, needed within
  days, PPN rate), *Suppliers* (supplier, text its file names contain) and *Aliases* (other names suppliers use for
  an item, and its code);
- each supplier's quote, `.xlsx` (any sheet, any layout) or `.csv` (`;` or `,`). The table is found on its own and
  column names are matched in Indonesian or English (Kode/Code, Nama/Description, Satuan/UOM, Isi, Harga/Price,
  Disc, PPN, Lead time, MOQ). Terms written around the table are read too: PPN included or not, delivery fee and
  free-delivery amount, payment, lead time, valid until.

**What it levels:** prices with PPN (taken out), per pack or carton (`pack of 50`, `20 x 50 pcs`, `carton 12 x 1 L`),
sizes in grams or ml (to kg or L), discounts, numbers typed as text (`1.250,00`), item names instead of codes
(matched by name, or through *Aliases*), whole packs and minimum orders, and a delivery fee written as a quote line.
Lines it cannot trust are set aside and listed: a price far from the other suppliers' (e.g. a price per piece next
to a pack unit), a lead time longer than needed, a unit it cannot read, an item not on the request.

**Output:** one workbook.

| Sheet | Content |
|---|---|
| Summary | The buying plan's total against everything from one supplier and against the last prices paid; per supplier; chart |
| Award | Who to buy each item from. The supplier is a dropdown: change it and every total updates |
| Compare | Every supplier's price per unit side by side, lowest marked ✓, the reason when a price is not used |
| Suppliers | Each supplier's terms. Needed within, PPN rate, delivery fees and free-delivery amounts are blue cells |
| Checks | Files read, what was changed, quote lines to look at |
| Prices | Every quote line, as quoted and per unit, with file and row |
| Tutorial | How to use the file |

**Method:**

- Price per unit = quoted price × (1 − discount) ÷ (1 + PPN, when included) ÷ units per pack
- Buy qty = qty needed rounded up to whole packs, and at least the minimum order; cost = buy qty × price per unit
- Delivery fee counted once per supplier used, unless the order reaches its free-delivery amount
- Price check: below 60% or above 180% of the middle price for the item (or of the last price with fewer than 3 quotes)
- Buying plan: the lowest total of goods and delivery that covers every item with a usable quote. Every set of
  suppliers is tried, then single items are moved while the total drops.
- PPN default 11%: 12% on a tax base of 11/12 of the price (PMK 131/2024, non-luxury goods)

**Limits:** name matching can miss; unsure matches are listed. Payment terms and validity are shown, not scored;
quality is not judged. With free-delivery amounts, a slightly cheaper split can exist in rare cases.

`make_sample.py` rebuilds the fictional sample input and `sample/truth.json`, the true price per unit of every
line, used to test the levelling.

## Product costing

Unlike the other two, the result is not a one-off report but a workbook that keeps calculating by itself:
every number is an Excel formula (Excel 2016 or newer, no macros), so a new price, product or cost is one new row.

**Input:** one workbook with sheets *Products* (code, product, selling price, labour hours), *Recipes* (product,
material, qty per unit, waste), *Materials* (code, material, group, unit), *Prices* (date, material, price, note),
*Costs* (cost, type Labour or Overhead, per month) and optionally *Settings* (productive hours per month, target
margin, compare date). Column names may be in Indonesian; numbers like `Rp 1.234.567` and waste as `30%` are read.

**Output:** one workbook.

| Sheet | Content |
|---|---|
| Summary | Products under the target margin, average margin, material cost change, the five biggest price rises, chart of margin against the target |
| Cost card | Pick a product: every material, labour, overhead, HPP, margin and the price for target. Prints on one page |
| Products | Selling price, labour hours and target per product; HPP, margin, status and HPP change are formulas |
| Recipes | Materials per product, with waste |
| Materials | Price now (latest in Prices), price on the compare date, change |
| Prices | Every purchase price with its date. New prices go at the bottom |
| Costs | Monthly wages and overhead, productive hours, target margin, compare date |
| Tutorial | How to use the file |

**Method:**

- Material cost = qty per unit × (1 + waste) × latest price
- Labour = labour hours × labour costs per month ÷ productive hours per month; overhead the same way
- HPP = materials + labour + overhead; margin % = (selling price − HPP) ÷ selling price
- Price for target = HPP ÷ (1 − target margin), rounded up to Rp 1,000

**Limits:** one overhead rate per labour hour for the whole workshop; HPP uses the latest purchase price (for
pricing), not the average or FIFO cost used in the books; recipes have one level.

## Bank reconciliation

**Input:** one folder with the bank statement and the invoice list.

- *Bank statement:* CSV or Excel as the bank exports it. The table is found under any header lines; columns may be
  one amount with `CR`/`DB` (`3.690.750,00 CR`), or separate debit and credit columns; dates without a year
  (`'01/11`) take the year from the period line. Totals printed under the table are checked.
- *Invoice list:* a workbook with invoice number, date, client, DPP, PPN, total and due date (Indonesian or
  English headers), and optionally a *Clients* sheet with the names a client uses at the bank (`Nama di bank`).

**Output:** one workbook.

| Sheet | Content |
|---|---|
| Summary | Share of money in matched, invoices paid, still to collect, lines that need a decision; how each line was matched; still to collect by age, with a chart |
| Review | Lines that need a decision (not matched, paid twice), lines worth a look, and the clients to ask for a PPh 23 slip |
| Invoices | Every invoice with cash received, PPh 23, difference, still owed, status and days late (formulas) |
| Bank | Every statement line with its category, the invoices it paid and the rule used |
| Matches | Which line paid which invoice. Add a row to match one by hand; every sheet updates |
| Settings | Status date, small difference allowed, PPh 23 rate, files read, statement check |
| Tutorial | How to use the file |

**Method:** money in is matched in date order, in this order of rules:

1. An invoice number in the description (`INV-2026-1043`, `INV 1043`, `inv 1043`).
2. The client's name (or a bank name from the Clients sheet) and an amount that fits one open invoice.
3. One transfer for up to four open invoices of the same client.
4. A smaller amount from a known client: part payment on the oldest open invoice.
5. No name or number: an amount that fits exactly one open invoice, flagged.

An amount fits when it is what is owed, or that minus PPh 23 (2% of DPP), or is short by no more than the
small difference (Rp 10,000 by default, a transfer fee). Bank interest and money out are put in categories by keyword.

**Limits:** only money in is matched to invoices; a client whose bank name differs from the invoice name needs a
line in the Clients sheet; PPh 23 at one rate; PDF statements are not read.

## Production log

Two macro workbooks and one Access data file in the same shared folder. Excel only reads and writes the data file
through ADO (the Access engine ships with Office, Access itself is not needed), so several operators can send at the
same time and nobody opens a shared workbook.

**Operator.xlsm**, one per line PC:

| Sheet | Content |
|---|---|
| Entry | *New entry* opens the form: line, name, shift (from the clock), SPK with how much is left, good, reject and reason, downtime and reason, note. The last 12 entries sent from this PC, and *Undo last* (within 5 minutes) |
| Tutorial | How to use the file |

**PPIC.xlsm**:

| Sheet | Content |
|---|---|
| Dashboard | Today per line: SPK, good, reject %, downtime, SPK progress, last entry and a status (▲ High reject above 3%, ▲ SPK late, ▼ No entry 2 h+). The latest 15 entries, new ones marked. Checks the data file every 10 seconds and only redraws when something changed; *Pause* and *Refresh* |
| SPK | Work orders with target, done, left, progress and due date. *New SPK* (numbered SPK-yymm-nnn), *Print SPK* (a one-page PDF to hand to the line), *Close SPK*. An SPK turns Done by itself at its target |
| Search | Filter by date, shift, line, operator, SPK, product and reason; totals line; export to PDF or a new workbook |
| Monthly | Pick a month: totals, per line, per product, top reject and downtime reasons, a daily chart. PDF, and an Outlook draft with the PDF attached (never sent automatically) |
| Tutorial | How to use the file |

**Data file:** tables Lines, Products, Operators, Reasons, WorkOrders and Entries. Every query uses parameters.
The night shift (23:00 to 07:00) counts for the day it started.

**Source:** `src/` holds the VBA modules and form code as text, `build/` the modules that lay out the sheets and
forms and make the sample data; `build.ps1` puts them together.

**Limits:** for a shared folder on a local network, not OneDrive or SharePoint sync (the Access engine needs a
normal file share); "near-real-time" means within 10 seconds; corrections older than 5 minutes are made in the
data file by whoever looks after it; one Access file holds up to 2 GB, many years of entries at this rate.

## Licence

Code: MIT.
