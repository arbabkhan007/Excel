"""Pack a generator into a single zip people can download and run.

    python tools/make_download_zip.py
    python tools/make_download_zip.py --product social
    python tools/make_download_zip.py --product meal

Writes `download/<product>-source.zip` containing the generator, the
quality tools, the documentation and a `requirements.txt`, all under one
folder so it unpacks tidily.

The vendored copy of XlsxWriter in this repository is deliberately left
out: the zip is meant to be unpacked anywhere and run against a normal
`pip install XlsxWriter`.  Timestamps are fixed so rebuilding the zip
without changing any source produces exactly the same bytes.
"""

from __future__ import annotations

import argparse
import os
import sys
import zipfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

#: Same date for every entry, so the zip only changes when the code does.
STAMP = (2026, 1, 1, 0, 0, 0)

SHARED_TOOLS = ["tools/recalc_check.py", "tools/export_source_md.py",
                "tools/make_download_zip.py"]

REQUIREMENTS = """\
# The generator needs one package.
XlsxWriter>=3.0

# Only for the optional checks in tools/
# openpyxl>=3.1     the validator and the sample data check
# formulas>=1.3     recalc_check.py
"""

PET_HOW_TO_RUN = """\
Pet Sitting & Dog Walking Business Spreadsheet
==============================================

    pip install XlsxWriter
    python build_pet_sitting_workbook.py

The workbook appears in:

    output/Pet Sitting Business Spreadsheet.xlsx

Useful options
--------------
    --blank                 empty workbook, no example data
    --business "My Name"    your business name on the cover and invoices
    --currency EUR-symbol   e.g. --currency "\u20ac" --currency-code EUR
    --unit miles            mileage in miles instead of km
    --password secret       change the sheet protection password
    --author "Your Name"    change the document author
    --rows 1000             more rows of capacity in the big registers

Every formula cell is locked and every sheet is protected with the
password `premium` so the maths cannot be typed over by accident; the
cream coloured cells are the ones meant for typing in.

README.md explains how it is built, what is on each of the 27 tabs and
how to change things.  SOURCE_CODE.md is the whole program in one
readable document.
"""

SOCIAL_HOW_TO_RUN = """\
Social Media Content Calendar & Analytics Planner
=================================================

    pip install XlsxWriter
    python build_social_media_workbook.py

The workbook appears in:

    output/Social Media Content Planner.xlsx

Useful options
--------------
    --blank                 empty workbook, no example data
    --brand "My Brand"      your brand name on the cover and dashboards
    --year 2027             the year the 12 month calendar is built for
    --currency EUR-symbol   e.g. --currency "\u20ac" --currency-code EUR
    --password secret       change the sheet protection password
    --author "Your Name"    change the document author
    --rows 600              more rows of capacity in the big registers

Every formula cell is locked and every sheet is protected with the
password `premium` so the maths cannot be typed over by accident; the
cream coloured cells are the ones meant for typing in.

Start on the "Start Here" tab inside the workbook.  README_SOCIAL.md
explains how it is built and what is on each of the 43 tabs;
SOURCE_CODE_SOCIAL.md is the whole program in one readable document.
"""

MEAL_HOW_TO_RUN = """\
Automated Meal Planner & Grocery List Spreadsheet
==================================================

    pip install XlsxWriter
    python build_meal_planner_workbook.py

The workbook appears in:

    output/Meal Planner & Grocery List.xlsx

Useful options
--------------
    --blank                 empty workbook, no example data
    --household "Our House" your household name on the cover and prints
    --cook "Your Name"      the main cook / planner
    --servings 6            how many people a meal is normally cooked for
    --budget 200            the weekly food budget
    --units Imperial        lead with cups, ounces and pounds
    --year 2027             the year the planner is built for
    --week-start Sunday     weeks run Sunday to Saturday
    --currency EUR-symbol   e.g. --currency "\u20ac" --currency-code EUR
    --password secret       change the sheet protection password
    --author "Your Name"    change the document author
    --rows 200              more rows of capacity in the big registers

Every formula cell is locked and every sheet is protected with the
password `premium` so the maths cannot be typed over by accident; the
cream coloured cells are the ones meant for typing in.

Fill in Settings and Household first, then Ingredients and Recipes, then
plan some meals - the Grocery List builds itself from the plan and takes
off whatever the Pantry says you already have.  README_MEAL.md explains
how it is built and what is on each of the 36 tabs; SOURCE_CODE_MEAL.md
is the whole program in one readable document.
"""


CLEANING_HOW_TO_RUN = """\
Cleaning Business CRM & Pricing Calculator
============================================

    pip install XlsxWriter
    python build_cleaning_workbook.py

The workbook appears in:

    output/Cleaning Business CRM & Pricing Calculator.xlsx

Useful options
--------------
    --blank                 empty workbook, no example data
    --business "Name Ltd"   your business name on the cover and prints
    --owner "Your Name"     the owner / manager
    --rate 45               hourly rate charged to the client
    --pay 18                hourly pay rate of a cleaner
    --minimum 90            minimum charge for any job
    --tax 20                sales tax / VAT rate, 0 if you are not registered
    --terms 14              payment terms in days
    --units "sq m"          price area work in square metres
    --distance km           log mileage in kilometres
    --year 2027             the year the planner and reports open on
    --week-start Sunday     weeks run Sunday to Saturday
    --currency EUR-symbol   e.g. --currency "\u20ac" --currency-code EUR
    --password secret       change the sheet protection password
    --author "Your Name"    change the document author
    --rows 1200             more rows of capacity in the big registers

Every formula cell is locked and every sheet is protected with the
password `premium` so the maths cannot be typed over by accident; the
cream coloured cells are the ones meant for typing in.

Fill in Settings, then Clients and their Properties, then the Service
Catalog - after that the Pricing & Quote Calculator will price a job
from the property, the Job Scheduler will cost it and the Invoices tab
will bill it.  README_CLEANING.md explains how it is built and what is
on each of the 37 tabs; SOURCE_CODE_CLEANING.md is the whole program in
one readable document.
"""


HANDMADE_HOW_TO_RUN = """\
Handmade Product Pricing & Profit Calculator
============================================

    pip install XlsxWriter
    python build_handmade_workbook.py

The workbook appears in:

    output/Handmade Product Pricing & Profit Calculator.xlsx

Useful options
--------------
    --blank                 empty workbook, no example shop
    --shop "My Shop"        shop name on the cover and the printables
    --owner "Your Name"     the maker
    --currency EUR-symbol   e.g. --currency "\u20ac" --currency-code EUR
    --rate 22               what you pay yourself an hour
    --margin 60             target retail margin, percent
    --wholesale-discount 50 the discount a stockist gets off retail
    --rounding "Nearest 0.95"   how a calculated price is rounded
    --tax 20                sales tax / VAT rate, percent
    --password secret       change the sheet protection password
    --author "Your Name"    change the document author
    --rows 400              more rows of capacity in the big registers

Every formula cell is locked and every sheet is protected with the
password `premium`; the cream coloured cells are the ones meant for
typing in.

Fill in Settings, then Materials, then Products - after that the Retail
Calculator prices anything in the catalog and the Dashboard tells you
which products are quietly losing money.  README_HANDMADE.md explains
how it is built and what is on each of the 40 tabs; SOURCE_CODE_HANDMADE.md
is the whole program in one readable document.
"""


SALON_HOW_TO_RUN = """\
Salon Business Management Spreadsheet
=====================================

    pip install XlsxWriter
    python build_salon_workbook.py

The workbook appears in:

    output/Salon Business Management Spreadsheet.xlsx

Useful options
--------------
    --blank                 empty workbook, no example salon
    --salon "My Salon"      your salon name on the cover and reports
    --owner "Your Name"     the owner
    --currency EUR-symbol   e.g. --currency "\u20ac" --currency-code EUR
    --tax 20 --tax-on both  sales tax rate, and what it applies to
                            (both | retail | services | neither)
    --commission 45         default service commission percentage
    --commission-method ... the method new stylists start on
    --hourly 15             default hourly rate
    --burden 12             employer costs on wages, percent
    --deposit 25            deposit as a percentage of the price
    --chairs 6 --open-days 6   capacity, for the utilisation figures
    --target 24000          monthly revenue target
    --password secret       change the sheet protection password
    --author "Your Name"    change the document author
    --rows 2000             more rows of capacity in the big registers

Every formula cell is locked and every sheet is protected with the
password `premium` so the maths cannot be typed over by accident; the
white cells are the ones meant for typing in.

Fill in Settings first - tax, deposits, commission defaults, targets -
then the Services menu, then the team on Staff.  After that the diary
feeds the till, the till feeds the commissions, the commissions feed
the payroll and the payroll lands in the Profit & Loss.
README_SALON.md explains how it is built and what is on each of the 20
tabs; SOURCE_CODE_SALON.md is the whole program in one readable
document.

It does not send confirmations, texts or emails, it does not sync with
any booking platform, and it is not accounting, payroll or tax advice.
"""


DAYCARE_HOW_TO_RUN = """\
Daycare & Childcare Business Management Spreadsheet
===================================================

    pip install XlsxWriter
    python build_daycare_workbook.py

The workbook appears in:

    output/Daycare Business Management Spreadsheet.xlsx

Useful options
--------------
    --blank                 empty workbook, no example nursery
    --centre "Little Acorns"  your setting's name on the cover
    --owner "Your Name"     the owner or director
    --currency EUR-symbol   e.g. --currency "\u20ac" --currency-code EUR
    --tax 20 --tax-on both  tax rate, and what it applies to
                            (both | tuition | extras | neither)
    --capacity 42           licensed places for the whole setting
    --open-days 5           days open a week
    --open-hour 7 --close-hour 18   the day your doors are open
    --weeks-open 51         trading weeks a year
    --full-time-week 285    the standard full-time weekly fee
    --sibling-discount 10   sibling discount, percent
    --hourly 16 --burden 14 default staff rate, employer costs percent
    --overtime-after 40     hours a week before overtime starts
    --target 30000          monthly revenue target
    --password secret       change the sheet protection password
    --author "Your Name"    change the document author
    --rows 4000             more rows of capacity in the big registers

Every formula cell is locked and every sheet is protected with the
password `premium` so the maths cannot be typed over by accident; the
coloured cells are the ones meant for typing in.

Fill in Settings first - your setting's name, hours, fees, and the age
band table that holds your own staff-to-child ratios - then the rooms
on Classroom Management, the families on Parent Database and the
children on Child Enrollment.  After that the register feeds the
billing, the billing feeds the invoices, the invoices feed the family
balances, and the rota feeds the payroll and the ratio alerts.
README_DAYCARE.md explains how it is built and what is on each of the
23 tabs; SOURCE_CODE_DAYCARE.md is the whole program in one readable
document.

The ratio table is a setting, not a rule: type in the bands and the
adults per child your own licensing requires.  This is a business
management workbook, not a child development record, a medical record
or a licensing compliance system, and it is not accounting, payroll,
legal or tax advice.
"""

WEDDING_HOW_TO_RUN = """\
Wedding Photographer Business Manager
=====================================

    pip install XlsxWriter
    python build_wedding_workbook.py

The workbook appears in:

    output/Wedding Photographer Business Manager.xlsx

Useful options
--------------
    --blank                 empty workbook, no example studio
    --studio "Your Studio"  your studio name on the cover
    --owner "Your Name"     the photographer
    --currency GBP-symbol   e.g. --currency "\u00a3" --currency-code GBP
    --deposit 30            the deposit percentage that holds a date
    --final-days 14         days before the wedding the balance is due
    --extra-hour 250        the charge for an extra hour on the day
    --second-shooter 350    what a second shooter costs you
    --mileage 0.67          the mileage rate per mile
    --delivery-days 42      the gallery turnaround you promise
    --editing-hours 18      honest editing hours per wedding
    --tax 20                sales tax or VAT on packages
    --weddings-target 24    how many weddings a year you want
    --revenue-target 72000  revenue target for the year
    --margin-target 55      the profit margin you are aiming at
    --rows 400              rows of capacity in the big registers
    --no-protect            leave the sheets unlocked while you edit

Everything else - prices, turnaround promises, targets, alert
windows and all 48 drop-down lists - is on the Settings & Lists tab
inside the workbook. You should not need to edit the Python to make
this fit your studio.

The one thing to understand
---------------------------
Every wedding gets a unique Booking ID (WED-0001) on the Wedding
Bookings tab. Eleven other tabs join back to it through a drop-down,
which is what makes the payment, the timeline, the shot list, the
editing job and the gallery all the same wedding. Never type a
Booking ID by hand; always pick it from the list.

What this is not
----------------
This is a business organisation tool. It does not connect to any
booking platform, calendar or payment processor - you type what
happened and the formulas do the arithmetic. It tracks documents;
it does not generate or execute legally binding contracts, and
nothing it produces is a legal instrument or legal, accounting or
tax advice.
"""

LANDSCAPING_HOW_TO_RUN = """\
Ultimate Landscaping & Lawn Care Business Manager
=================================================

    pip install XlsxWriter
    python build_landscaping_workbook.py

The workbook appears in:

    output/Ultimate Landscaping & Lawn Care Business Manager.xlsx

Useful options
--------------
    --blank                 empty workbook, no example business
    --rows 600              rows of capacity in the big registers
    --today 2026-04-01      pretend it is this date (example data)
    --quiet                 no progress output
    -o PATH                 write the file somewhere else

Everything else - the labour and charge-out rates, overhead per
crew hour, target and minimum margins, the minimum visit charge,
the material markup, the travel rate, the service intervals, the
season months, every alert threshold and all 44 drop-down lists -
is on the Settings & Lists tab inside the workbook. You should not
need to edit the Python to make this fit your business.

The one thing to understand
---------------------------
Four IDs hold the file together: Customer ID, Property ID, Job ID
and Invoice ID. The workbook generates each of them; you never type
one. Every other tab picks them from a drop-down, which is what
makes the quote, the work order, the timesheet, the materials used
and the invoice all the same piece of work. A property belongs to a
customer, a job belongs to a property, an invoice belongs to a job -
and the customer's lifetime revenue falls out of that on its own.

A quote is built, not guessed
-----------------------------
The quote calculator starts from the lawn area on the property
record and the minutes in the service catalogue, costs the labour
at your rate and crew size, adds materials at your markup, the
equipment, two-way travel and overhead per crew hour, then works
the price back off the margin you asked for - never going under
your minimum visit charge. Change a rate on Settings & Lists and
every open quote reprices.

Every job is costed twice
-------------------------
Estimated, from the catalogue minutes and the property's difficulty
factor. Actual, from the hours the crew logged on the timesheets and
the fuel, materials and disposal booked against that Job ID. The gap
between them, visit by visit, is the number that tells you what to
reprice.

What it will not do
-------------------
The route planner organises the stops YOU have chosen onto a
printable sheet. It is not GPS navigation and it does not optimise
a route. Nothing in the file syncs with accounting, payroll or
booking software, and it cannot take a card payment. Timesheet
totals are gross labour cost for pricing work, not a payroll
filing - give them to whoever runs your payroll.
"""


INVENTORY_HOW_TO_RUN = """\
Ultimate Inventory & Wholesale Order Manager
============================================

    pip install XlsxWriter
    python build_inventory_workbook.py

The workbook appears in:

    output/Ultimate Inventory & Wholesale Order Manager.xlsx

Useful options
--------------
    --blank                 empty workbook, no example business
    --business "Your Shop"  your business name on the cover
    --owner "Your Name"     the owner
    --currency GBP-symbol   e.g. --currency "\u00a3" --currency-code GBP
    --markup 2.5            the markup a new product starts at
    --min-margin 25         the margin you refuse to go under
    --lead-time 14          lead time when a supplier has none set
    --safety-days 10        days of safety stock in the reorder point
    --sales-window 90       days the sales rate averages over
    --marketplace-fee 6.5   marketplace commission percentage
    --payment-fee 2.9       payment processing percentage
    --tax 20                sales tax or VAT on sales
    --revenue-target 216000 revenue target for the year
    --margin-target 55      the gross margin you are aiming at
    --rows 400              rows of capacity in the big registers
    --no-protect            leave the sheets unlocked while you edit

Everything else - price breaks, customer tiers, alert thresholds,
targets and all 40 drop-down lists - is on the Settings & Lists tab
inside the workbook. You should not need to edit the Python to make
this fit your business.

The one thing to understand
---------------------------
Every separately stocked variant gets its own SKU on the Product &
SKU Database tab. Sixteen other tabs join back to it through a
drop-down, which is what makes the purchase order, the stock
figure, the wholesale line and the profit ranking all the same
product. Never type a SKU by hand; always pick it from the list.

Stock is worked out, not typed
------------------------------
The Inventory Tracker has no cells you can type in. What you have
is opening stock, plus receipts, minus sales, plus returns, minus
damage, plus or minus adjustments - each of them a row on another
tab. To correct a count, post an adjustment on the Stock Movement
Log. That way the number always has a reason behind it.

Reserved is not the same as shipped
-----------------------------------
Confirming a wholesale order reserves those units: they come out of
available stock without being treated as gone. That is what stops
the same stock being promised to two customers.

What this is not
----------------
This is a workbook. It does not connect to Etsy, Shopify, Amazon,
eBay or any other marketplace - you enter or paste your orders and
the formulas do the arithmetic. Costing is weighted average
throughout, and nothing here is accounting or tax advice; check
your figures with an accountant.
"""


AIRBNB_HOW_TO_RUN = """\
Ultimate Airbnb & Short-Term Rental Management Spreadsheet
==========================================================

    pip install XlsxWriter
    python build_airbnb_workbook.py

The workbook appears in:

    output/Airbnb & Short-Term Rental Management Spreadsheet.xlsx

Useful options
--------------
    --blank                 empty workbook, no example portfolio
    --business "Your Lets"  your business name on the cover
    --owner "Your Name"     the host or owner
    --currency EUR-symbol   e.g. --currency "\u20ac" --currency-code EUR
    --nightly 185           the default nightly rate
    --cleaning-fee 95       the cleaning fee charged to a guest
    --cleaning-cost 65      what a turnover actually costs you
    --deposit 300           the security deposit
    --min-nights 2          the default minimum stay
    --tax 12 --tax-self     lodging tax rate, and that you remit it
    --occupancy-target 72   the occupancy you are aiming at
    --adr-target 195        the average daily rate you are aiming at
    --revenue-target 14000  monthly revenue target
    --properties 4          properties the targets are scaled for
    --password secret       change the sheet protection password
    --author "Your Name"    change the document author
    --rows 2000             more rows of capacity in the big registers

Every formula cell is locked and every sheet is protected with the
password `premium` so the maths cannot be typed over by accident; the
coloured cells are the ones meant for typing in.

Fill in Settings first - your business name, the pricing defaults, and
above all the PLATFORM FEE TABLE, because commission varies by
platform, by market and by account and the whole workbook reads those
cells.  Then add your properties on Property Database and start typing
bookings.  Everything else follows from the Property ID and the
Booking ID: the calendar draws itself, a cleaning job comes from each
check-out, the payout tab compares what a platform paid against what
it should have, and the dashboard tells you which property is actually
making anything.

Two things this workbook does not do, on purpose.  It does not
synchronise with Airbnb, Vrbo or Booking.com - there is no iCal, no
API and no live feed, and bookings are typed or pasted in.  And ADR
and RevPAR exclude the cleaning fee, because including it flatters
both numbers.

README_AIRBNB.md explains how it is built and what is on each of the
20 tabs; SOURCE_CODE_AIRBNB.md is the whole program in one readable
document.
"""


UNIFORM_HOW_TO_RUN = """\
School Sports Uniform Sales & Payment Management System
=======================================================

    pip install XlsxWriter
    python build_uniform_workbook.py

The workbook appears in:

    output/School Sports Uniform Sales & Payment Management System.xlsx

Useful options
--------------
    --blank                 empty workbook, no example school
    --rows 2000             rows of capacity in the big registers
    --today 2026-04-01      pretend it is this date (example data)
    --quiet                 no progress output
    -o PATH                 write the file somewhere else

Everything else - the school and the session, the person in charge,
the size table with its cost and sale price per size, the classes,
the sections, the payment methods, the cash limit before banking,
the chase window, every alert threshold and all 21 drop-down lists -
is on the Settings & Lists tab inside the workbook. You should not
need to edit the Python to make this fit your school.

The one thing to understand
---------------------------
Every sale gets a unique Sale ID (SAL-0001) on the Sales Entry tab,
generated by the workbook. A part payment is a new row on Payment
History against that Sale ID - never an edit to the sale. That is
what lets a parent pay Rs. 1,500 today and the rest in two
instalments and still have one honest balance, one printable
receipt per instalment and one statement at the end of it.

Money taken is not money banked
-------------------------------
The Deposit Register records what actually went to the bank. Cash
in hand is what you collected minus what you banked, and Cash
Reconciliation asks you to count the drawer and shows the gap.
Deposits are deliberately never joined to individual sales: a bank
slip covers whatever was in the bag that morning.

Stock is worked out, never typed
--------------------------------
Opening stock, plus everything on Stock Receipts, minus write-offs,
minus everything sold - size by size. If size 42 has run out while
sales are still going through, the Inventory tab and the Dashboard
both say so.

What it will not do
-------------------
It does not talk to a bank, a card machine or any payment gateway.
A deposit is verified when a human has seen the slip, and not
before. It does not sync with school management software and it
does not send SMS reminders: you enter what happened and the
formulas do the arithmetic.
"""


PRODUCTS = {
    "pet": {
        "folder": "pet-sitting-spreadsheet",
        "output": os.path.join("download",
                               "pet-sitting-spreadsheet-source.zip"),
        "files": ["build_pet_sitting_workbook.py", "README.md",
                  "SOURCE_CODE.md"],
        "trees": ["pet_sitting_spreadsheet"],
        "tools": ["tools/validate_workbook.py", "tools/check_sample_data.py"]
                 + SHARED_TOOLS,
        "how_to_run": PET_HOW_TO_RUN,
    },
    "social": {
        "folder": "social-media-content-planner",
        "output": os.path.join(
            "download", "social-media-content-planner-source.zip"),
        "files": ["build_social_media_workbook.py", "README_SOCIAL.md",
                  "SOURCE_CODE_SOCIAL.md"],
        "trees": ["social_media_spreadsheet"],
        "tools": ["tools/validate_social_workbook.py",
                  "tools/check_social_sample.py"] + SHARED_TOOLS,
        "how_to_run": SOCIAL_HOW_TO_RUN,
    },
    "meal": {
        "folder": "meal-planner-grocery-list",
        "output": os.path.join(
            "download", "meal-planner-grocery-list-source.zip"),
        "files": ["build_meal_planner_workbook.py", "README_MEAL.md",
                  "SOURCE_CODE_MEAL.md"],
        "trees": ["meal_planner_spreadsheet"],
        "tools": ["tools/validate_meal_workbook.py",
                  "tools/check_meal_sample.py"] + SHARED_TOOLS,
        "how_to_run": MEAL_HOW_TO_RUN,
    },
    "cleaning": {
        "folder": "cleaning-business-crm",
        "output": os.path.join(
            "download", "cleaning-business-crm-source.zip"),
        "files": ["build_cleaning_workbook.py", "README_CLEANING.md",
                  "SOURCE_CODE_CLEANING.md"],
        "trees": ["cleaning_business_spreadsheet"],
        "tools": ["tools/validate_cleaning_workbook.py",
                  "tools/check_cleaning_sample.py"] + SHARED_TOOLS,
        "how_to_run": CLEANING_HOW_TO_RUN,
    },
    "handmade": {
        "folder": "handmade-pricing-calculator",
        "output": os.path.join(
            "download", "handmade-pricing-calculator-source.zip"),
        "files": ["build_handmade_workbook.py", "README_HANDMADE.md",
                  "SOURCE_CODE_HANDMADE.md"],
        "trees": ["handmade_pricing_spreadsheet"],
        "tools": ["tools/validate_handmade_workbook.py",
                  "tools/check_handmade_sample.py"] + SHARED_TOOLS,
        "how_to_run": HANDMADE_HOW_TO_RUN,
    },
    "salon": {
        "folder": "salon-business-spreadsheet",
        "output": os.path.join(
            "download", "salon-business-spreadsheet-source.zip"),
        "files": ["build_salon_workbook.py", "README_SALON.md",
                  "SOURCE_CODE_SALON.md"],
        "trees": ["salon_business_spreadsheet"],
        "tools": ["tools/validate_salon_workbook.py",
                  "tools/check_salon_sample.py",
                  "tools/check_parens.py"] + SHARED_TOOLS,
        "how_to_run": SALON_HOW_TO_RUN,
    },
    "daycare": {
        "folder": "daycare-business-spreadsheet",
        "output": os.path.join(
            "download", "daycare-business-spreadsheet-source.zip"),
        "files": ["build_daycare_workbook.py", "README_DAYCARE.md",
                  "SOURCE_CODE_DAYCARE.md"],
        "trees": ["daycare_business_spreadsheet"],
        "tools": ["tools/validate_daycare_workbook.py",
                  "tools/check_daycare_sample.py",
                  "tools/check_parens.py"] + SHARED_TOOLS,
        "how_to_run": DAYCARE_HOW_TO_RUN,
    },
    "airbnb": {
        "folder": "airbnb-rental-spreadsheet",
        "output": os.path.join(
            "download", "airbnb-rental-spreadsheet-source.zip"),
        "files": ["build_airbnb_workbook.py", "README_AIRBNB.md",
                  "SOURCE_CODE_AIRBNB.md"],
        "trees": ["airbnb_rental_spreadsheet"],
        "tools": ["tools/validate_airbnb_workbook.py",
                  "tools/check_airbnb_sample.py",
                  "tools/check_parens.py"] + SHARED_TOOLS,
        "how_to_run": AIRBNB_HOW_TO_RUN,
    },
    "wedding": {
        "folder": "wedding-photographer-business-manager",
        "output": os.path.join(
            "download",
            "wedding-photographer-business-manager-source.zip"),
        "files": ["build_wedding_workbook.py", "README_WEDDING.md",
                  "SOURCE_CODE_WEDDING.md"],
        "trees": ["wedding_photography_spreadsheet"],
        "tools": ["tools/validate_wedding_workbook.py",
                  "tools/check_wedding_sample.py",
                  "tools/check_wedding_specs.py",
                  "tools/check_parens.py"] + SHARED_TOOLS,
        "how_to_run": WEDDING_HOW_TO_RUN,
    },
    "inventory": {
        "folder": "ultimate-inventory-wholesale-order-manager",
        "output": os.path.join(
            "download",
            "inventory-wholesale-order-manager-source.zip"),
        "files": ["build_inventory_workbook.py", "README_INVENTORY.md",
                  "SOURCE_CODE_INVENTORY.md"],
        "trees": ["inventory_wholesale_spreadsheet"],
        "tools": ["tools/validate_inventory_workbook.py",
                  "tools/check_inventory_sample.py",
                  "tools/check_inventory_specs.py",
                  "tools/check_parens.py"] + SHARED_TOOLS,
        "how_to_run": INVENTORY_HOW_TO_RUN,
    },
    "landscaping": {
        "folder": "ultimate-landscaping-lawn-care-business-manager",
        "output": os.path.join(
            "download",
            "landscaping-lawn-care-business-manager-source.zip"),
        "files": ["build_landscaping_workbook.py",
                  "README_LANDSCAPING.md",
                  "SOURCE_CODE_LANDSCAPING.md"],
        "trees": ["landscaping_spreadsheet"],
        "tools": ["tools/validate_landscaping_workbook.py",
                  "tools/check_landscaping_sample.py",
                  "tools/check_landscaping_specs.py",
                  "tools/check_parens.py"] + SHARED_TOOLS,
        "how_to_run": LANDSCAPING_HOW_TO_RUN,
    },
    "uniform": {
        "folder": "school-sports-uniform-sales-payment-manager",
        "output": os.path.join(
            "download",
            "school-uniform-sales-payment-manager-source.zip"),
        "files": ["build_uniform_workbook.py",
                  "README_UNIFORM.md",
                  "SOURCE_CODE_UNIFORM.md"],
        "trees": ["uniform_spreadsheet"],
        "tools": ["tools/validate_uniform_workbook.py",
                  "tools/check_uniform_sample.py",
                  "tools/check_uniform_specs.py",
                  "tools/check_parens.py"] + SHARED_TOOLS,
        "how_to_run": UNIFORM_HOW_TO_RUN,
    },
}


def gather(product: dict) -> list:
    """`[(archive name, text)]` for everything that goes in the zip."""
    items = []
    for name in product["files"]:
        with open(os.path.join(ROOT, name), encoding="utf-8") as handle:
            items.append((name, handle.read()))
    for tree in product["trees"]:
        for folder, dirs, names in os.walk(os.path.join(ROOT, tree)):
            dirs[:] = sorted(d for d in dirs if d != "__pycache__")
            for name in sorted(names):
                if not name.endswith(".py"):
                    continue
                full = os.path.join(folder, name)
                rel = os.path.relpath(full, ROOT).replace(os.sep, "/")
                with open(full, encoding="utf-8") as handle:
                    items.append((rel, handle.read()))
    for name in product["tools"]:
        with open(os.path.join(ROOT, name), encoding="utf-8") as handle:
            items.append((name, handle.read()))
    items.append(("requirements.txt", REQUIREMENTS))
    items.append(("HOW TO RUN.txt", product["how_to_run"]))
    return items


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--product", choices=sorted(PRODUCTS),
                        default="pet",
                        help="which generator to pack (default: pet)")
    parser.add_argument("-o", "--output", default=None)
    args = parser.parse_args(argv)

    product = PRODUCTS[args.product]
    out = args.output or product["output"]
    folder = os.path.dirname(os.path.abspath(out))
    if folder and not os.path.isdir(folder):
        os.makedirs(folder)

    items = gather(product)
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zf:
        for name, text in items:
            info = zipfile.ZipInfo(f"{product['folder']}/{name}",
                                   date_time=STAMP)
            info.compress_type = zipfile.ZIP_DEFLATED
            info.external_attr = 0o644 << 16
            zf.writestr(info, text)

    size = os.path.getsize(out)
    lines = sum(len(text.splitlines()) for name, text in items
                if name.endswith(".py"))
    print(f"{out}  ({len(items)} files, {lines:,} lines of Python, "
          f"{size / 1024:.0f} KB)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
