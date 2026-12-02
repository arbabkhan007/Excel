# School Sports Uniform Sales & Payment Management System — generator

> **This repository holds twelve spreadsheet products** built on the same
> engine, with the same conventions, the same author (Novality Store)
> and the same `premium` sheet protection:
>
> * **Pet Sitting & Dog Walking Business Spreadsheet** —
>   [README.md](README.md), `build_pet_sitting_workbook.py`, 27 tabs.
> * **Social Media Content Calendar & Analytics Planner** —
>   [README_SOCIAL.md](README_SOCIAL.md),
>   `build_social_media_workbook.py`, 43 tabs.
> * **Automated Meal Planner & Grocery List Spreadsheet** —
>   [README_MEAL.md](README_MEAL.md),
>   `build_meal_planner_workbook.py`, 36 tabs.
> * **Cleaning Business CRM & Pricing Calculator** —
>   [README_CLEANING.md](README_CLEANING.md),
>   `build_cleaning_workbook.py`, 37 tabs.
> * **Handmade Product Pricing & Profit Calculator** —
>   [README_HANDMADE.md](README_HANDMADE.md),
>   `build_handmade_workbook.py`, 40 tabs.
> * **Salon Business Management Spreadsheet** —
>   [README_SALON.md](README_SALON.md), `build_salon_workbook.py`,
>   20 tabs.
> * **Daycare & Childcare Business Management Spreadsheet** —
>   [README_DAYCARE.md](README_DAYCARE.md),
>   `build_daycare_workbook.py`, 23 tabs.
> * **Ultimate Airbnb & Short-Term Rental Management Spreadsheet** —
>   [README_AIRBNB.md](README_AIRBNB.md),
>   `build_airbnb_workbook.py`, 20 tabs.
> * **Wedding Photographer Business Manager** —
>   [README_WEDDING.md](README_WEDDING.md),
>   `build_wedding_workbook.py`, 23 tabs.
> * **Ultimate Inventory & Wholesale Order Manager** —
>   [README_INVENTORY.md](README_INVENTORY.md),
>   `build_inventory_workbook.py`, 23 tabs.
> * **Ultimate Landscaping & Lawn Care Business Manager** —
>   [README_LANDSCAPING.md](README_LANDSCAPING.md),
>   `build_landscaping_workbook.py`, 23 tabs.
> * **School Sports Uniform Sales & Payment Management System** —
>   this README, `build_uniform_workbook.py`, 17 tabs.
>
> Every download is listed in one place in
> [DOWNLOADS.md](DOWNLOADS.md).

Python code that builds a finished, ready-to-sell Excel workbook for
the teacher, clerk or shop in charge of selling sports uniforms at a
school: the sale at the counter, the part payment a parent asks for,
the receipt they take home, the chase list for what is still owed, the
cash that has to reach the bank, and the sizes that have run out while
sales are still going through.

Amounts are in **Rs.** Every sale is joined to its payments by one
generated **Sale ID**, so three instalments against one uniform set
stay one honest balance instead of three arguments in November.

> **Listing title:** School Uniform Sales Spreadsheet | Student Sales
> Entry, Size-Wise Price List, Cash & Online Payment Tracking, Deposit
> Register, Stock Control & Dashboard
> **Author / creator of every generated file:** Novality Store
> **Sheet protection password:** `premium` (every formula cell is locked)

```bash
python build_uniform_workbook.py
# -> output/School Sports Uniform Sales & Payment Management System.xlsx
#    (17 tabs, 75,907 formulas, ~0.94 MB)
```

The repository also contains the XlsxWriter library itself
(`xlsxwriter/`), so the command above runs with **no installation and
no dependencies** from the repository root. Outside this repo,
`pip install xlsxwriter` first — the generator is tested against the
bundled 0.3.0 and against XlsxWriter 3.2.

---

## 1. What gets built

17 tabs, in this order. Eleven are **pages** — designed screens you
read and print. Six are **registers** — a title, a frozen header row,
and hundreds of rows of typed columns and locked formulas.

| # | Tab | Kind | Formulas | What it is for |
|---|-----|------|---------:|----------------|
| 1 | **Dashboard** | page | 287 | The centrepiece. Money taken today, cash in hand against cash banked, what is still owed and by which class, sizes that have run out, and a matrix that counts every alert on six registers. |
| 2 | **Getting Started** | page | 0 | The one thing to understand (the Sale ID), the first hour in six steps, what to do at the counter, when a family comes back, at closing and once a week - and an honest list of what this is *not*. |
| 3 | **Settings & Lists** | page | 4 | Your school, the session, the person in charge, the cash limit before banking, the chase window, the alert thresholds — and the 21 drop-down lists everything else reads. |
| 4 | **Sales Entry** | register | 48,000 | The spine. One row per sale: student, class, section, size, quantity, the price fetched from the Price List, what was handed over at the counter and what is still owed. |
| 5 | **Payment History** | register | 16,800 | Every later instalment, concession, correction and refund, each against the original Sale ID — never an edit to the sale. |
| 6 | **Price List** | register | 280 | The single place a size has a price. Sale price, cost price, margin, what it fits, how many have gone this term and what is left. |
| 7 | **Daily Summary** | page | 407 | Pick a date: every sale that day, cash against online, what was collected against what was billed, and the figure to hand over at closing. |
| 8 | **Print Receipt** | page | 64 | Pick a Sale ID and an instalment number: the slip the parent takes home, with the balance in words you can read across a counter. |
| 9 | **Student Search** | page | 423 | Find every sale for a name, a class or a section — the question a parent actually asks at the counter. |
| 10 | **Student Statement** | page | 168 | One student's full history on one printable page: what was bought, what was paid, when, and what is left. |
| 11 | **Pending Payments** | page | 341 | The chase list, oldest unpaid first, with a class teacher's copy at the bottom to send to the staff room. |
| 12 | **Deposit Register** | register | 4,500 | What actually went to the bank: cash, online, the slip reference, who banked it and whether a human has verified it. |
| 13 | **Cash Reconciliation** | page | 146 | Count the drawer, type the figure, and see the gap against what the registers say should be there. |
| 14 | **Inventory** | register | 440 | Stock on hand per size — derived from opening, receipts, write-offs and sales, never typed — with reorder levels and weeks of cover. |
| 15 | **Stock Receipts** | register | 3,400 | Deliveries, damage write-offs, free issues and corrections, each with a reason, a supplier and a purchase order reference. |
| 16 | **Sales Reports** | page | 367 | Twelve months of sales, collections and outstanding money, with the size-by-size and class-by-class breakdown underneath. |
| 17 | **Audit Trail** | page | 280 | Every concession, correction, refund, duplicate and unverified deposit the registers contain, with who recorded it and why. |

**75,907 formulas** in total, every one of them locked, on a 0.94 MB
file that opens in Excel 2010.

### The five workflows it was built around

1. **Size → price → sale.** The Price List is the one place a size has
   a price. The sale picks the size from a drop-down and fetches the
   price; nobody types an amount at the counter.
2. **Sale → part payment → receipt.** A parent pays Rs. 1,500 of a
   Rs. 4,200 set today. The sale keeps its original amount, the
   payment is a new row against the Sale ID, the balance moves, and
   the receipt prints for *that* instalment.
3. **Balance → chase list → statement.** What is still owed sorts
   itself oldest first on Pending Payments, splits by class for the
   staff room, and prints as a per-student statement when a parent
   asks for one.
4. **Cash taken → deposit → reconciliation.** Collections minus
   deposits is cash in hand; the drawer count is compared against it,
   and the difference is shown rather than absorbed.
5. **Opening stock → receipts → sales → reorder.** Stock on hand is
   worked out per size at every point, and the Dashboard says which
   size has run out while the sales are still coming in.

### The Sale ID

One decision holds the whole product together: **the Sale ID is
generated by the workbook and never typed.** It is minted once, on
Sales Entry (`SAL-0001`), and chosen from a drop-down on Payment
History. `tools/validate_uniform_workbook.py` checks that join in both
directions on every build, because the moment a Sale ID can be
mistyped, a parent's second instalment stops belonging to their first
one.

The same rule applies to the size: it is minted on the Price List, and
every register that mentions a size picks it from `SizeList`. A sale
can never name a size that has no price.

### The seven things this product is not allowed to get wrong

Each of these is a way a school sales sheet quietly starts lying to
its owner, and each one is checked against the real formulas on every
build:

1. **The sale price is fetched, not typed.** It comes from the Price
   List, by size. Change a price once and every new sale follows.
2. **Part payments go against the original sale.** A new row on
   Payment History, never an edit to the sale, so the history of who
   paid what and when survives.
3. **Overpayment is shown, not clipped.** Rs. 500 too much is a
   negative balance and a credit on the student's statement — not a
   zero that quietly swallows the difference.
4. **Deposits are never joined to sales.** In either direction. A bank
   slip covers whatever was in the bag that morning, and pretending it
   maps to individual receipts is how a shortfall gets hidden.
5. **Stock is derived.** Opening, plus receipts, minus write-offs,
   minus everything sold — every term a row somebody entered.
6. **Duplicates are flagged.** The same student, class, size and date
   twice, or the same online transaction reference twice, is a
   question on the Audit Trail rather than a silent double count.
7. **The audit trail reads the registers.** It is a view of what was
   recorded, not a second log that can disagree with the first.

---

## 1b. Download it

You do not have to run anything. The finished workbooks are in
[`download/`](download/) and indexed in [DOWNLOADS.md](DOWNLOADS.md):

| File | What it is |
|------|------------|
| `school-uniform-sales-payment-manager.xlsx` | Filled in with a worked example — one school, six months in, mid-mess. |
| `school-uniform-sales-payment-manager-blank.xlsx` | Empty, ready for your own session. |
| `school-uniform-sales-payment-manager-source.zip` | The generator source. |

### The example school

The sample file is **Al-Hikmah Public School**, Gulberg III, Lahore,
session 2026-27: Mrs. Sadia Qureshi as head, Mr. Imran Shah on the
counter, nine sizes from 26 to 42, and six months of selling — **500
sales to 498 students across 13 classes**, Rs. 887,550 billed,
Rs. 738,800 taken at the counter, 56 further payment rows worth
Rs. 59,750, 28 bank deposits totalling Rs. 570,850 and 21 stock
movements. The term it is having is deliberately not a tidy one:

* **53 sales part paid and 31 with nothing against them** —
  Rs. 94,900 still owed, 77 of those sales older than the chase
  window and on the Pending Payments list;
* **22 sales overpaid**, one of them by Rs. 500, showing as a credit
  rather than being rounded away;
* **size 42 at exactly zero stock** with a 40-unit order outstanding,
  while sales in that size are still being recorded — the reason the
  Inventory tab and the Dashboard both shout;
* sizes 38 and 40 **in single figures**, under their reorder level;
* **11 online sales with no transaction reference** recorded, and
  **2 bank deposits nobody has verified**, both sitting on the Audit
  Trail;
* a **duplicate sale** — same student, same size, same day — flagged
  but not deleted, because only a human knows whether the parent
  really bought two;
* four adjustments with reasons: a **concession** for a hardship
  case, a **correction** to a wrongly keyed amount, a **refund** for a
  returned set and a **discount**;
* a **damaged write-off**, a **stock correction**, a **free issue**
  to a student on a scholarship and one delivery that arrived
  **8 units short** of the purchase order;
* cash banked **late** one Thursday, and one deposit that covers two
  days instead of one.

A sample school where everything reconciles teaches nobody anything.
This one teaches you what each alert column is for.

---

## 2. Command line

```bash
python build_uniform_workbook.py --help
```

| Option | Default | What it does |
|--------|---------|--------------|
| `-o, --output PATH` | `output/School Sports Uniform Sales & Payment Management System.xlsx` | Where to write the file. |
| `--blank` | off | No example data — just the empty workbook. |
| `--rows N` | scaled | Rows of capacity in the big registers. |
| `--today YYYY-MM-DD` | today | Pretend it is this date, for the example. |
| `--quiet` | off | No progress output. |

```bash
# the empty workbook, ready to sell
python build_uniform_workbook.py --blank \
  -o "download/school-uniform-sales-payment-manager-blank.xlsx"

# a small file for testing - every register scaled down
python build_uniform_workbook.py --rows 20 -o /tmp/small.xlsx
```

At the default scale the registers carry 1,200 sales, 600 payments,
300 deposits, 200 stock receipts and 20 sizes — a year of selling for
a school of a few hundred students. `--rows` scales all of them
together.

Everything else is a setting *inside* the workbook, not a command line
flag: the school and its session, the head and the person in charge,
the size table with its own cost and sale price per size, the classes,
the sections, the payment methods, the online channels, the cash limit
before banking, the chase window, the low-stock and reorder levels,
the rounding tolerance and all 21 drop-down lists are on **Settings &
Lists**. You should not need to edit the Python to make this fit a
school.

---

## 3. How the code is organised

```
build_uniform_workbook.py            the one-liner entry point
uniform_spreadsheet/
    cli.py           argument parsing, the summary it prints
    config.py        the school, the sizes, every threshold and disclaimer
    layout.py        Col / SheetSpec / the {token} template engine
    formats.py       every cell format, locked and unlocked
    writer.py        SheetWriter: banners, KPIs, grids, protection
    names.py         the dynamic named ranges that grow with the data
    sample_data.py   the worked example, checked twice before it ships
    build.py         the 17 tab order and the eleven page builders
    sheets/
        common.py        the column factories every register shares
        prices.py        ... and the six registers
        sales.py
        payments.py
        deposits.py
        inventory.py
        receipts.py
        dashboard.py     ... and the eleven pages
        getting_started.py
        settings.py
        daily.py
        receipt.py
        students.py
        statement.py
        pending.py
        reconcile.py
        reports.py
        audit.py
```

A **register** module is a `NAME`, a `spec(cfg)` returning a
`SheetSpec`, and optionally a `decorate(...)`. A **page** module is a
`build(book, fmts, cfg, reg)`. Nothing else — the engine does the rest.

### Two rules the engine enforces

* **Formula cells are locked, input cells are not.** A column with a
  `formula=` is written with the locked format; a column without one is
  written unlocked. There is no third case, and the validator fails the
  build if a formula cell is ever writable — including the boxes on the
  printable receipt, which a buyer must not be able to overtype.
* **Cross-sheet references go through `[[Sheet.column]]`.** No formula
  anywhere names a cell range by hand. Adding a column in the middle of
  a register cannot break another tab, because the reference is
  resolved from the specs at build time — and a reference to a column
  that does not exist is a build error, not a `#REF!` a buyer finds.

---

## 4. Quality checks

Nothing ships until all six pass:

```bash
pyflakes uniform_spreadsheet/ tools/
python tools/check_uniform_specs.py         # before a workbook exists
python tools/check_uniform_sample.py        # the worked example
python build_uniform_workbook.py -o /tmp/uni.xlsx
python tools/check_parens.py /tmp/uni.xlsx
python tools/validate_uniform_workbook.py /tmp/uni.xlsx
python tools/recalc_check.py /tmp/uni-small.xlsx   # really evaluates it
```

**`check_uniform_specs.py`** reads the 6 register specifications
without building anything and catches, in under a second, the mistakes
that are expensive to find later: brackets that do not balance, a
`{token}` naming no column on that sheet, a `[[Sheet.column]]`
pointing at a column that does not exist, `a+b/c` where `(a+b)/c` was
meant, and a COUNTIFS criteria range carrying its own test. It reports
191 columns, 136 formula columns and 61 cross-sheet references.

**`check_uniform_sample.py`** checks the worked example against the
specs: every key is an *input* column (a value written into a formula
column is dropped silently and takes the formula with it), every
drop-down value exists in its list, every Sale ID on Payment History
resolves to a real sale, every size sold exists on the Price List —
and then it replays the story the data tells. Stock never goes
negative at any point in the timeline, no sale is paid for more than
it was raised for unless it is one of the deliberate overpayments,
cash banked never exceeds cash taken, and the duplicate, the
concession, the refund, the short delivery, the unverified deposit and
the size that ran out are all really there.

**`validate_uniform_workbook.py`** opens the finished file and checks
64 links in the automation chain, the Sale ID and size joins in both
directions, the seven technical decisions above, sheet protection and
cell locking, every defined name a drop-down reads, and that no cell
anywhere claims a bank connection, a payment gateway, an SMS reminder
or a figure that updates itself.

**`recalc_check.py`** really evaluates every formula with the
`formulas` engine and fails on any `#VALUE!`, `#REF!` or `#DIV/0!`. It
runs on the sample *and* the blank file, because a formula that works
with data in it and breaks without is still broken.

---

## 5. What a spreadsheet cannot do

Said plainly on the Getting Started tab, and enforced by the validator:

* **It does not talk to a bank, a card machine or a payment gateway.**
  Not JazzCash, not Easypaisa, not a school fee portal. You type the
  transaction reference off the parent's screen, and a deposit is
  marked verified when a human has seen the slip — not before.
* **It does not sync with school management software.** No student
  roll import, no fee module, no attendance. You enter what happened
  and the formulas do the arithmetic.
* **It cannot send an SMS or an email reminder.** It produces the
  chase list and the class teacher's copy; the sending is yours.
* **Nothing updates itself overnight.** The figures move when somebody
  types a row, and the dates only advance when the file is opened.
* **It is not multi-user in real time.** One person has the file open
  at a time, or it lives on a drive that syncs. Two counters selling
  at once need two files and a merge at closing.
* **Stock is only as good as what was recorded.** Every uniform that
  leaves the room has to be a row — including the free issues and the
  damaged pieces, which is exactly why those movement types exist.
* **It is not accounting or tax advice.** It records sales,
  collections and deposits for the school office; what the accounts
  and the auditor need is a different document.

---

## 6. What is deliberately *not* in version 1

* **A student roll.** Names are typed on the sale, and Student Search
  joins on name + class + section. A real admissions register belongs
  to the school's own software, and importing it into a spreadsheet
  that then goes out of date helps nobody.
* **Barcodes or a scanner.** The counter runs on a size drop-down and
  a quantity; a barcode workflow needs a scanner profile and stock
  labelling the school does not have.
* **Per-item serial tracking.** Stock is per size, not per garment.
* **A fee ledger.** Uniform money is not school fees, and merging the
  two is how a parent's balance stops meaning anything.
* **Automatic bank statement matching.** The Deposit Register is where
  a human writes down what they banked, and the reconciliation shows
  the gap. Reading a bank statement is not a spreadsheet feature.

---

## 7. The other school products

The same engine, re-pointed, gives a family of closely related
products that share this one's spine: a **School Fee Collection &
Defaulter Tracker**, a **School Canteen Sales & Stock Manager**, a
**Book & Stationery Shop Manager** for the school store, a **Hostel
Mess Billing Sheet** and a **Transport Fee & Route Manager**. Each is
the registers in `sheets/` with different emphasis, not a rewrite.
