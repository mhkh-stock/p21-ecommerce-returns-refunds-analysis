# P21 — E-commerce Returns & Refunds Analysis: Full Documentation

I am Muhammad Hashir. I built this project as a sample delivery for a service I offer online store owners: take their orders file, measure how much comes back, why it comes back, and what the returns cost, then name the fixes in the order the money says.

This document explains the whole project in order. It covers the problem, the data, the build, the calculations, the checks, and the limits. Every number in this document comes from the code or the sample data in this repo. I checked each number before writing it.

One warning first. The store in this sample, "PakBazaar", is fictional. All 1,200 orders are SAMPLE data. I generated them with a script in this repo. No real store, product, or customer is involved. The analysis method is the real product here. The numbers only prove that the method works.

## 1. Overview

This project turns one orders file into a returns and refunds report.

The input is one CSV file. Each row is one order, with its date, category, channel, product, quantity, order value, return status, return reason, resolution, refund amount, and return shipping cost. The outputs are:

- A 2-page PDF report with the headline, category and channel tables, reasons ranked by money lost, the refund vs replacement split, top problem products, a monthly trend, two charts, and 4 recommendations.
- An Excel workbook with 8 sheets and live formulas, so the owner can inspect every group total back to the order rows.
- A markdown findings report and a machine-readable JSON summary with every figure.
- Six processed CSV files: all orders with derived columns attached, plus summaries by category, channel, reason, product, and month.

The sample covers 6 months, Thursday 1 January to Tuesday 30 June 2026, which is 181 days. There are 1,200 orders across 20 products, 5 categories, and 4 channels. Orders fall on all 181 days of the window.

Two definitions carry the whole project, and I state them up front because everything else is arithmetic on top of them:

- **Return rate = 100 × returned orders / total orders**, in every group shown.
- **Money lost = refunded revenue + return shipping cost.** A refunded order gives the full order value back. A replaced order costs only the return shipping in this model.

From those, gross revenue − refunded revenue = net revenue, and gross revenue − money lost = revenue kept after all return costs. Section 7 explains the logic in full, including what "money lost" does not count.

The key design choice is that the same logic exists two ways, and the two must agree. The Python in `src/analyze.py` and the workbook's live formulas both compute the same totals from the same raw file. `src/checks.py` runs 368 checks across both, plus the JSON, the processed CSV files, a LibreOffice recalculation of the workbook, and the PDF. A mistake in either path shows up as a failure.

Every number in the outputs is recomputed from the raw CSV by the scripts. Nothing is typed into the report by hand. The store name "PakBazaar" and some recommendation wording are written into the scripts for the sample, and section 12 states that plainly.

The tools are plain on purpose:

- Python 3.12 with openpyxl 3.1.2 for the workbook, reportlab 5.0.1 for the PDF, and matplotlib 3.8.4 for the charts, pinned in `requirements.txt`.
- CSV data from a store's orders export. The scripts never log in to any store, marketplace, or courier account.
- No database. This is an Excel-led project: the raw and processed files are plain CSVs and the workbook is the working report. Section 6 explains that choice.

There is no server, no paid service, and no external API in this project.

## 2. Business problem

A store owner watches total sales. Total sales cannot tell them whether returns are a sizing problem, a quality problem, a listing problem, or a channel problem — or how much money each one is eating.

So the owner guesses. The guess usually fixes the wrong thing: a discount on a category whose real problem is wrong sizes, or new packaging for a channel whose listings do not match what ships. Meanwhile the answer sits in the orders file nobody has totalled by reason.

Returns also hide inside revenue. A store can grow gross sales every month while refunds quietly take a fixed share back. In this sample, refunds take PKR 564,528 of PKR 4,203,195 gross, which is 13.43%. An owner watching only gross never sees that number.

The business question behind this project is:

> "Why are customers sending it back — and what is it costing us?"

That gave me five requirements for the build:

1. **Price the returns, not just count them.** A return rate without rupees does not rank fixes. Every group shows returns, rate, refunded revenue, return shipping, and money lost together.
2. **Show where the returns sit.** By category, channel, product, and month, because "fix what" is a product and channel decision before it is anything else.
3. **Rank the reasons two ways.** By count and by money lost, because the most common reason and the most expensive reason are not always the same one.
4. **Split refunds from replacements.** A refund gives the full order value back; a replacement costs only the return shipping in this model. The split decides where the money actually goes.
5. **End with fixes in priority order.** Four recommendations, each with its number attached. A data dump with no order is not advice.

One more requirement sits under all five: every group total must reconcile to the same headline. Category, channel, reason, product, and month totals all sum to 217 returns and PKR 616,028 money lost in the sample. If they did not, the owner could not trust any of them.

## 3. What it delivers

The deliverables are a 2-page PDF report and a live Excel workbook, backed by a markdown report, a JSON summary, and six processed CSV files.

An honest note on where the files live. The PDF, the workbook, and the two chart images are binary files. They are built by the scripts and they exist in my local copy, but they are not committed to this GitHub repo. The repo carries the raw data, the processed CSV files, the markdown report, the JSON summary, and every script needed to rebuild the rest. Section 10 gives the rebuild steps, and section 13 lists exactly what is in the repo and what is local-only.

**The PDF report** (`outputs/returns_report.pdf`, built locally, 2 pages, A4) carries, in order:

- **Headline.** 1,200 orders, 217 returned (18.08%). Gross revenue PKR 4,203,195, refunded PKR 564,528, return shipping PKR 51,500, so returns cost PKR 616,028, which is 14.66% of gross. 150 returns were refunded (69.12%) and 67 replaced (30.88%).
- **Return rate by category table**, ranked. Fashion is worst at 30.17% with PKR 317,659 lost. Beauty is best at 6.92%.
- **Return rate by channel table**, ranked. Daraz is worst at 21.30%. Facebook is best at 14.67%.
- **Refund vs replacement split**, with the reason refunds carry the money.
- **Reasons table ranked by money lost**, with a bar chart. Wrong size leads with 47 returns and PKR 157,156 lost.
- **Top 5 problem products by return rate.** Women's Lawn 3pc Suit leads at 33.33%. Running Sneakers lost the most money, PKR 105,378.
- **Month-by-month table and chart.** March 2026 is worst by rate at 23.73%. April lost the most money, PKR 156,761.
- **4 recommendations**, each built from the computed numbers.
- **Method note.** The definitions and limits, stated in the report itself.

**The Excel workbook** (`outputs/returns_report_SAMPLE.xlsx`, built locally) has 8 sheets: Dashboard, Returns, By Category, By Channel, By Reason, Products, Monthly Trend, and Method. Every KPI and summary number is a live formula over the Returns sheet. The Dashboard also has worst/best lookups and a monthly return-rate chart. Section 8 describes each sheet.

**The markdown report** (`outputs/returns_report.md`, in this repo) holds the same findings as text tables, in 8 numbered sections.

**The JSON summary** (`outputs/summary.json`, in this repo) holds every figure in machine-readable form: the headline KPIs, categories, channels, reasons, products, months, worst/best names, and the 4 actions. The PDF is built from this file.

**The processed CSV files** (`data/processed/`, in this repo) hold all 1,200 orders with two derived columns attached, plus one summary file each for category, channel, reason, product, and month.

**Checks.** `src/checks.py` runs 368 checks over the raw data, the JSON, the processed CSV files, the workbook formulas, a LibreOffice recalculation of the workbook, the PDF, and the markdown report. All 368 pass on the sample. Section 9 lists what they cover.

**Package note.** `PACKAGE-NOTE.md` describes how I sell this as a service, with three tiers. That file is about the offer, not the build, so I only mention it here and in the file list.

What this project does not deliver is just as clear. It does not handle returns or talk to customers. It does not change listings or product photos. It is not a live dashboard that updates itself. Section 12 covers these limits in full.

## 4. Data

The data file is `data/raw/orders_SAMPLE.csv`. It is in this repo. It holds 1,200 SAMPLE orders for the fictional store PakBazaar, dated 1 January to 30 June 2026. Of the 1,200 orders, 983 were kept and 217 were returned.

I generated the file with `src/generate_data.py`. The script uses random seed 20261117. Re-running it reproduces the identical CSV. I verified this in a clean copy: the regenerated file is byte-identical to the one in the repo. Anyone can regenerate the data and get the same numbers I report here.

The generator is built to behave the way a real store's orders usually behave, so the analysis has a realistic shape to find. The design, stated openly:

- **20 products in 5 categories**, 4 products each. Fashion: Men's Kurta — Navy, Women's Lawn 3pc Suit, Running Sneakers, Kids Frock — Pink. Electronics: Wireless Earbuds, Power Bank 10000mAh, Smart Watch, LED Bulb Pack (4 pcs). Home & Kitchen: Dinner Set (32 pcs), Bedsheet Set — King, Non-stick Cookware Set, Wall Clock — Wooden. Beauty: Face Serum 30ml, Lipstick Set (6 pcs), Shampoo 500ml, Perfume 50ml. Sports: Cricket Bat — Kashmir Willow, Gym Gloves, Football — Size 5, Yoga Mat 6mm. Each product has one fixed price, from PKR 899 to PKR 6,999.
- **Categories return at different base rates.** Fashion 22%, Sports 14%, Electronics 12%, Home & Kitchen 10%, Beauty 8%, before product, channel, and month effects. Volume weights differ too: Fashion carries 30% of orders, Beauty 13%.
- **Each product has its own return propensity**, a multiplier from 0.60 to 1.60 on its category rate. Men's Kurta — Navy is highest at 1.60. LED Bulb Pack and Shampoo are lowest at 0.60.
- **4 channels** with different effects. Website carries 45% of orders at the base rate. Daraz carries 30% at 1.25 times the rate, because marketplace orders return more. Facebook carries 15% at 1.15 times. WhatsApp carries 10% at 0.90 times.
- **Months differ.** March carries a sale spike: 19% of orders at 1.35 times the return rate. June is calmest at 0.85 times.
- **Quantity is 1 or 2.** Two units are drawn with 15% probability. In the sample, 205 of 1,200 orders (17.08%) have quantity 2. Order value is always product price × quantity. There are no discounts, taxes, or delivery charges in the file.
- **A return's reason is drawn from a per-category mix** of 6 reasons. Fashion returns are 38% wrong size by weight. Electronics returns are 34% defective/damaged. Beauty returns lean to quality not as expected.
- **Resolution follows the reason.** Changed-mind returns are refunded with 90% probability. Wrong-size returns 80%. Quality 75%. Late delivery 70%. Defective/damaged and wrong item sent only 45% each, so those are usually replaced.
- **Money rules are fixed.** A refund is the full order value. A replacement refunds 0. Return shipping is a fixed per-channel courier cost on every return: Website PKR 250, Daraz PKR 200, Facebook PKR 300, WhatsApp PKR 250. Kept orders have no reason, no resolution, no refund, and no shipping cost.
- **The return probability is capped** between 2% and 45% per order, so no product returns almost always or almost never.

I state the generator's shape openly for a reason. The sample is designed so Fashion, Daraz, wrong size, and March come out worst. The analysis then finds that pattern. On a real client's export, the pattern will be whatever their data says, and the same code will report it. The method is the product. The pattern in the sample is illustrative, not evidence about any real store.

The CSV has 14 columns:

| Column | Meaning |
|---|---|
| `order_id` | Order key, ORD-0001 to ORD-1200, in date order. Unique. |
| `order_date` | Order date, `YYYY-MM-DD`. |
| `month` | Month key, `YYYY-MM`. Always matches the date prefix. |
| `category` | One of Fashion, Electronics, Home & Kitchen, Beauty, Sports. |
| `channel` | Website, Daraz, Facebook, or WhatsApp. |
| `product_name` | One of the 20 products. Each maps to exactly one category. |
| `product_sku` | Product key, FAS-001 to SPO-004. |
| `quantity` | 1 or 2. |
| `order_value_pkr` | Product price × quantity, in PKR. |
| `return_status` | Kept or Returned. |
| `return_reason` | Empty for kept orders. One of 6 reasons for returns. |
| `resolution` | Empty for kept orders. Refunded or Replaced for returns. |
| `refund_amount_pkr` | Full order value when refunded, 0 otherwise. |
| `return_shipping_cost_pkr` | Fixed per-channel cost on returns, 0 for kept orders. |

Totals across the 1,200 orders, recomputed from the CSV: gross revenue PKR 4,203,195, average order value PKR 3,502.66, refunded PKR 564,528, return shipping PKR 51,500, money lost PKR 616,028, net revenue PKR 3,638,667, revenue kept PKR 3,587,167. Every category has at least 158 orders, every channel at least 123, every month at least 165, and every product at least 31, so no headline rate rests on a tiny base. The smallest product base is Lipstick Set (6 pcs) at 31 orders.

The processed files in `data/processed/` are derived from this file by `src/analyze.py`: `orders_enriched.csv` with all 1,200 orders plus `is_returned` and `money_lost_pkr`, and five summary files with 5 category rows, 4 channel rows, 6 reason rows, 20 product rows, and 6 month rows.

`data/README.md` in this repo holds the data dictionary and the known quirks. This section repeats the essentials so the document stands alone.

For a real client, I replace this CSV with their orders export in the same 14 columns and skip the generator. The analysis scripts append any new category, channel, reason, product, or month they find instead of dropping it, which section 7 explains. The store name, the checks' expected values, and some wording still need updating, and sections 10 and 12 explain that plainly.

## 5. Architecture / pipeline

The pipeline has four small scripts. Each script does one job.

```text
src/generate_data.py ──▶ data/raw/orders_SAMPLE.csv
        (seed 20261117)             │
                                    ▼
                            src/analyze.py ──▶ data/processed/*.csv (6 files)
                                    │          outputs/summary.json
                                    │          outputs/returns_report.md
                                    ▼
                            src/build_workbook.py ──▶ outputs/returns_report_
                                    │                 SAMPLE.xlsx
                                    │                 (local-only, 8 sheets)
                                    ▼
                            src/build_report.py ──▶ outputs/monthly_return_rate.png
                                                    outputs/reason_money_lost.png
                                                    outputs/returns_report.pdf
                                                    (local-only, 2 pages)
src/checks.py ──▶ 368 checks over the data, JSON, CSVs, workbook,
                  LibreOffice recalc, PDF, and markdown
```

**Step 1: generate.** `src/generate_data.py` writes the SAMPLE CSV and prints the order count, date range, returns, gross, refunded, shipping, and money lost. It is only needed to reproduce the sample. A real client's export takes its place, and this step is skipped. This matters: the generator overwrites `data/raw/orders_SAMPLE.csv`, so running it after placing a client file there would destroy the client file. Section 12 states this as a limit.

**Step 2: analyse.** `src/analyze.py` reads the raw CSV, derives `is_returned` and `money_lost_pkr` per order, and recomputes every figure: the headline, breakdowns by category, channel, reason, product, and month, the refund vs replacement split, worst/best names, and the 4 recommendations. It writes the six processed CSV files, `outputs/summary.json`, and `outputs/returns_report.md`. It prints the headline as a quick sanity check. If the orders file is missing or empty, it stops with a plain message instead of writing empty outputs.

**Step 3: build the workbook.** `src/build_workbook.py` reads the raw CSV itself, not the JSON, and builds the 8-sheet workbook. The Returns sheet holds the data. Every other sheet is live formulas over it. Section 8 describes the sheets. Because it reads the raw file directly, the workbook is an independent second path, not a copy of the analysis.

**Step 4: build the report.** `src/build_report.py` reads `outputs/summary.json`, draws the two charts with matplotlib, and assembles the 2-page PDF with reportlab. It does not read the raw CSV itself. The JSON is its single source, so the PDF can never disagree with the analysis — but it also means the PDF is only as fresh as the last `analyze.py` run.

**Step 5: check.** `src/checks.py` recomputes everything from the raw CSV and compares the JSON, the processed CSV files, the workbook formulas, a LibreOffice recalculation, the PDF, and the markdown against that recompute. It exits with a failure code if any check fails. Section 9 gives the details.

One design point runs through the build. The report text is assembled from computed values, not typed around them. The headline figures, the tables, the worst/best names, and the numbers inside the recommendations all come from variables the scripts calculated from the CSV. The checks even scan the three build scripts for hardcoded sample facts, like the phrase "sale spike", and fail if any appear. If the data changes, the report changes with it.

There are honest exceptions, and I name them here rather than bury them. The store name "PakBazaar (SAMPLE)" is written into `src/analyze.py`, `src/build_workbook.py`, and `src/build_report.py`. Some recommendation advice is templated around computed names, for example "a one-minute check before sealing the box removes most of it". Section 12 repeats this.

## 6. Database design

There is no database in this project, and that is a deliberate choice, not a missing piece.

The data is one flat file at one grain: one row per order, 14 columns. Every question the report asks is a group-by over that file — by category, channel, reason, product, or month. A database would add a load step and a schema to maintain without answering any question the CSV and workbook cannot. The `.gitignore` even excludes `*.db` files, and `data/README.md` states it plainly: "No .db is shipped. This is an Excel-led project."

So the storage design is the file layout itself:

- **Raw layer:** `data/raw/orders_SAMPLE.csv` — 1,200 rows, the single source. Nothing edits it except the generator, which only runs to reproduce the sample.
- **Processed layer:** `data/processed/` — the enriched orders file with the two derived columns, plus the five summary files. All six are written by `src/analyze.py` and can be deleted and rebuilt at any time.
- **Summary layer:** `outputs/summary.json` — every figure in one machine-readable file. The PDF is built from it.
- **Working layer:** the workbook's Returns sheet — the same 1,200 orders with live derived columns, so the owner can filter, sort, and trace any total back to its rows.

The keys still exist, just not as database constraints. `order_id` is the order key and is unique. `product_sku` is the product key; each SKU maps to exactly one product name and category. `month` is the month key and always matches the order-date prefix. The checks verify all three properties on the data itself, since no schema enforces them. Section 9 lists those checks.

The honest cost of no database: nothing stops a bad client file from loading. There is no constraint that a refund cannot exceed the order value, or that a kept order cannot carry a shipping cost. The analysis trusts the columns it is given, with the gaps section 12 names. For a one-file report at this size, I accept that trade. If a client later wants returns joined to customers, stock, or courier data across months, that is when a database earns its place, and it would be a bigger engagement.

## 7. Transformation & analysis logic

This section lists every calculation the scripts make, so the logic can be checked against the CSV.

### Derived columns

Two columns are derived per order, in `src/analyze.py`, in the enriched CSV, and as live formulas on the workbook's Returns sheet:

- `is_returned` = 1 if `return_status` is exactly "Returned", else 0. Workbook formula: `=IF(J2="Returned",1,0)`.
- `money_lost_pkr` = `refund_amount_pkr + return_shipping_cost_pkr` for returned orders, else 0. Workbook formula: `=IF(O2=1,M2+N2,0)`.

Note the second rule: for a kept order, money lost is forced to 0 even if the file carried a refund or shipping value on that row. On the sample that never happens, and the checks confirm kept orders carry zeros. On a real file it would hide a data error instead of surfacing it. Section 12 states this.

### Group statistics

One shared function computes the same set for every group — overall, each category, each channel, each product, each month — so no group is calculated differently from another:

- orders, returns, and return rate = 100 × returns / orders, rounded to 2 decimals
- gross revenue = sum of order values
- refunded revenue = sum of refund amounts
- return shipping cost = sum of shipping costs
- money lost = refunded + shipping
- net revenue = gross − refunded
- revenue kept = gross − money lost
- average order value = gross / orders, rounded to 2 decimals

A group with zero orders returns a rate of 0 rather than dividing by zero. Percentages are rounded to 2 decimals at calculation time, so a rate like Daraz at 21.30% is stored as 21.3 and displayed with its trailing zero only where the format adds it.

Reasons get a smaller set, because a reason only exists on returned orders: returns, share of returns, refunded, shipping, money lost, and share of money lost. Reason rows are sorted by returns, highest first. In the sample, Quality not as expected and Changed mind tie at 40 returns each; the tie keeps the order of the fixed reason list, so Quality is listed first.

### Grouping and ordering

Groups are discovered from the data, not assumed. The scripts hold a preferred display order for the sample's categories, channels, reasons, and SKUs. Any value found in the file that is not in the preferred list is appended in sorted order, never dropped. A real export with a new category or channel still sums to the headline. Months are sorted as text, which works because the format is `YYYY-MM`.

The summary CSV files keep display order: categories as Fashion, Electronics, Home & Kitchen, Beauty, Sports; channels as Website, Daraz, Facebook, WhatsApp; products in SKU order; months in calendar order. The report tables sort by return rate instead, worst first, so the reader sees the ranking. The workbook's Products sheet lists products alphabetically by name. Same numbers, three orderings, each labelled.

Each product also carries its top return reason: the reason with the highest count among that product's returns. Ties break by the fixed reason-list order, first reason wins, and both the Python and the workbook builder use the same tie-break so the two paths agree. A product with no returns would show "—". Every sample product has at least 1 return, so no dash appears. The product's name and category are taken from its first row in the file, grouped by SKU.

### Worst, best, and the monthly change

Worst and best are picked by return rate alone: worst category Fashion at 30.17%, best Beauty at 6.92%; worst channel Daraz at 21.30%, best Facebook at 14.67%; worst product by rate Women's Lawn 3pc Suit at 33.33%; worst month March 2026 at 23.73%, best month February at 14.46%. Two money picks sit beside the rate picks: worst product by money lost, Running Sneakers at PKR 105,378, and worst month by money, April at PKR 156,761. Top reason is picked by count, Wrong size at 47, and separately by money, also Wrong size at PKR 157,156. The report says when count and money point at the same reason and when they do not.

Months also carry the month-on-month change in return rate, in points: this month's rounded rate minus last month's rounded rate. January has no previous month, so its change is blank in the CSV, an em-dash in the workbook, and a dash in the report. March shows +9.27 points, from 14.46% in February to 23.73%. The months are shown as measured, never smoothed.

Ranking by rate alone has a known weakness, and the workbook guards it in one place: the Dashboard's MAXIFS / MINIFS rows rank only categories with 50 or more orders. In the sample every category has at least 158 orders, so the guard changes nothing and the guarded worst and best match the plain worst and best. Product ranking has no such guard. Bedsheet Set — King is the lowest-rate product at 1.82%, but that is 1 return in 55 orders. Order counts sit beside every rate so the owner can weigh volume.

### Refund vs replacement

The split is counted from the `resolution` column on returned orders: 150 refunded (69.12%), 67 replaced (30.88%). The report also measures the pattern behind it instead of assuming it. Store-caused returns — defective/damaged plus wrong item sent, 57 returns — were replaced 36 times, which is 63.16%. Changed-mind returns, 40 of them, were refunded 39 times, which is 97.5%. Only when both patterns hold does the report say "usually replaced" and "usually refunded". Otherwise it prints the measured percentages.

### The four recommendations

The recommendations are built from the computed numbers, in this order:

1. **Top reason first.** The reason with the most returns, with its count, share, and money lost, plus the worst category and worst product by rate. In the sample: "Fix sizing first — it is the biggest leak." Wrong size, 47 of 217 returns (21.66%), PKR 157,156 lost (25.51% of all money lost), Fashion worst at 30.17%, Women's Lawn 3pc Suit worst by rate at 33.33%. The title says "sizing" only when the top reason is Wrong size; otherwise the title names the actual top reason.
2. **Worst channel.** The channel with the highest return rate, against the best channel, with its money lost. In the sample: Daraz at 21.30% (82 of 385 orders), against Facebook at 14.67%, PKR 212,039 lost. The comparison channel named in the advice is the busiest channel, unless that is the worst channel itself, in which case it is the best-rate channel. The advice never compares a channel to itself.
3. **Quality-check before dispatch.** Defective/damaged plus wrong item sent, the returns the store itself caused, with their combined money lost. In the sample: 32 plus 25 returns, PKR 50,337 plus PKR 38,590, which is PKR 88,927 together. The category named is the one with the most store-caused returns, Electronics in the sample, computed from the data. The worst product by money is named beside it.
4. **Plan for the worst month.** The month with the highest return rate and the month that lost the most money. In the sample: March 2026 at 23.73% and April at PKR 156,761.

The titles and numbers are computed. Some advice wording around them is written for the sample's story, as sections 5 and 12 state.

### The same logic in the workbook

The workbook computes the same totals with live formulas over the Returns sheet: `COUNTA` for total orders, `SUM` over the `is_returned` flags for returns, `COUNTIFS` and `SUMIFS` by category, channel, reason, SKU, and month for the group sheets, `INDEX`/`MATCH` with `MAX`/`MIN` for the worst/best lookups, and `MAXIFS`/`MINIFS` for the guarded category rates. The MAXIFS and MINIFS formulas are written with the `_xlfn.` prefix so both Excel and LibreOffice calculate them. The plain form shows an error in LibreOffice.

One column is not a formula: each product's top reason on the Products sheet is a value written by the builder, counted from the raw file with the same tie-break as the Python. Everything else on that sheet is a formula. Section 12 states what that means when data changes.

## 8. Outputs

The project produces ten output files. Two are in this repo. The rest are built locally by the scripts and are not committed, because they are binary or rebuildable. I state which is which for every file, so nobody clones the repo and wonders where the PDF is.

**In this repo:**

- **`outputs/returns_report.md`** — the findings report as markdown, 82 lines. Headline, category, channel, reason, refund-split, product, and monthly tables, then the 4 recommendations. Every number is written by `src/analyze.py` from the data.
- **`outputs/summary.json`** — the machine-readable summary, 647 lines. The headline KPIs, categories, channels, reasons, products, months, worst/best names, and actions. The PDF is built from this file.
- **Six processed CSV files** in `data/processed/` — `orders_enriched.csv` (1,200 orders with derived columns), `category_summary.csv` (5 rows), `channel_summary.csv` (4 rows), `reason_summary.csv` (6 rows), `product_summary.csv` (20 rows), and `monthly_summary.csv` (6 rows). These sit under `data/`, but they are outputs of the analysis, so I list them here as well as in the file structure.

**Built locally, not in this repo:**

- **`outputs/returns_report.pdf`** — the deliverable. 2 pages, A4, about 116 KB in my local copy. It carries the SAMPLE warning, headline, category and channel tables, refund split, reason table and chart, top-5 products, monthly table and chart, 4 recommendations, and method note. I confirmed the page count from the file itself.
- **`outputs/returns_report_SAMPLE.xlsx`** — the working report, about 113 KB in my local copy. Eight sheets:
  - *Dashboard* — 15 KPI formulas (orders, returns, return rate, gross, refunded, shipping, money lost, net, kept, refunded count, replaced count, refund share, average order value, refunded share of gross, money-lost share of gross), 8 worst/best/top lookups, the two guarded MAXIFS/MINIFS category rates, a monthly trend table with total row, and a return-rate-by-month bar chart.
  - *Returns* — all 1,200 orders in 16 columns: the 14 input columns as values, plus live `is_returned` and `money_lost_pkr` formulas. Header row frozen.
  - *By Category* — 5 categories, live `COUNTIFS`/`SUMIFS` over Returns, with a total row.
  - *By Channel* — 4 channels, same shape.
  - *By Reason* — 6 reasons with returns, share of returns, refunded, shipping, money lost, and share of money lost, with a total row.
  - *Products* — 20 products with orders, returns, rate, gross, refunded, shipping, money lost, net, kept, and top reason, with a total row.
  - *Monthly Trend* — 6 months, same shape as By Category plus the month-on-month rate change.
  - *Method* — how to read the workbook, the return-rate and money-lost rules, their limits, and how to re-verify.
- **`outputs/monthly_return_rate.png`** — the monthly return-rate bar chart on its own, 1200 × 480 pixels. The same chart is embedded in the PDF.
- **`outputs/reason_money_lost.png`** — money lost by return reason, ranked, 1200 × 540 pixels. Red for the biggest leak, amber for the next two, green for the smallest three. Also embedded in the PDF.
- **`outputs/.recalc/returns_report_SAMPLE.xlsx`** — a LibreOffice-recalculated copy of the workbook. It exists only so the checks can read the calculated formula values. The `.gitignore` excludes it. It is a verification artefact, not a deliverable.

## 9. Data-quality checks

`src/checks.py` holds 368 checks. I ran it on the sample and all 368 pass. The expected values are recomputed from the raw CSV at the top of the script, and every other artefact is compared against that recompute. If the data changes, the checks fail loudly instead of silently disagreeing with the report.

The checks fall into seven groups.

**Raw file shape and integrity (23 checks).** 1,200 orders. Dates span 2026-01-01 to 2026-06-30. Exactly 6 months, 5 categories, 4 channels, and 20 products, matching the expected lists. Order IDs unique and in ORD-#### form. Month matches the date prefix on every row. Quantity is 1 or 2 throughout. Order value equals the product's fixed price × quantity on every row. Return status is Kept or Returned only. Kept orders have no reason, no resolution, no refund, and no shipping. Returned orders have a reason from the 6, a resolution of Refunded or Replaced, a full-value refund when refunded, zero refund when replaced, and shipping equal to the channel's fixed cost. Money lost equals refund plus shipping on every return. Every category has at least 100 orders, every channel at least 100, every month at least 150, and every product at least 30.

**Recomputed headline money (37 checks).** Returns are 217, return rate 18.08%, and the rate recomputes from the counts. Gross PKR 4,203,195, refunded PKR 564,528, shipping PKR 51,500, money lost PKR 616,028, net PKR 3,638,667, kept PKR 3,587,167, average order value PKR 3,502.66. Refunded share of gross 13.43%, money-lost share 14.66%. Refunded returns 150, replaced 67, summing to 217, at 69.12% and 30.88%. Then reconciliation: category, channel, month, and product orders, returns, and money lost each sum to the headline, and reason returns, money lost, refunded, and shipping sum to the headline too.

**Worst and best (34 checks).** Worst category Fashion at 30.17%, best Beauty at 6.92%, Fashion money lost PKR 317,659. Worst channel Daraz at 21.30%, best Facebook at 14.67%. Worst month 2026-03 at 23.73%, best 2026-02 at 14.46%, worst month by money 2026-04 at PKR 156,761. Top reason Wrong size at 47 returns and PKR 157,156, and top by money is Wrong size too. Worst product by rate Women's Lawn 3pc Suit at 33.33%, worst by money Running Sneakers at PKR 105,378, Smart Watch money lost PKR 89,036, Bedsheet Set lowest-rate at 1.82%. Each category and channel rate recomputes from its counts.

**JSON and processed CSV files (53 checks).** The JSON headline, worst/best names, top reason, and top-reason-by-money match the recompute. JSON categories, channels, reasons, products, and months match row by row on rate and money lost. The JSON holds 4 actions: the first names the top reason and worst category, the second names the worst channel and does not compare it to itself, the third names Electronics, the fourth names the worst month in title and detail. The enriched CSV has 1,200 rows, its flags and money-lost values match the rules throughout, and its first row is ORD-0001. Each summary CSV has the right row count and matching rates and money. The reason CSV's first row is Wrong size. The monthly CSV's January change is blank and March's is +9.27.

**Workbook formulas (77 checks).** The 8 sheet names in order. Returns has 1,201 rows including the header and 16 columns, first order ORD-0001, and the two derived-column formulas in row 2. Dashboard KPI cells are the expected `COUNTA`, `SUM`, rate, money, and `COUNTIFS` formulas. Worst/best/top lookups are `INDEX`/`MATCH` over the right ranges. The guarded cells use `_xlfn.MAXIFS` and `_xlfn.MINIFS`. The monthly trend table and its total row are formulas, and the Dashboard has a chart. Each group sheet's first row uses `COUNTIFS` over the right Returns column, money-lost cells are refunded plus shipping, and total rows sum their groups. All 20 products' top-reason labels match the recompute. The Method sheet mentions `_xlfn.` and states both formulas. No formula anywhere contains an unexpanded placeholder.

**LibreOffice recalculated values (112 checks).** A recalculated copy of the workbook is read with values, not formulas. Dashboard totals are 1,200 orders, 217 returns, 18.08% rate, gross PKR 4,203,195, refunded PKR 564,528, shipping PKR 51,500, money lost PKR 616,028, net PKR 3,638,667, kept PKR 3,587,167, 150 refunded, 67 replaced. Worst and best category, channel, top reason, worst products, and worst month all match, including the guarded 50+ category rates at 30.17% and 6.92%. Every category, channel, reason, and product rate and money-lost value matches the recompute. Every total row reconciles. The Returns flags sum to 217 and its money-lost column sums to PKR 616,028. No cell in any sheet holds an error value.

**PDF, markdown, and no hardcoded facts (32 checks).** The PDF exists, has exactly 2 pages, and its text contains 1,200, 18.08, 616,028, Fashion, Daraz, Wrong size, Women's Lawn, and Running Sneakers. The markdown exists, contains the rate, the money lost, and the top reason, holds all 4 recommendations, and its channel and reason narratives name the measured worst channel and top reason. Finally, the three build scripts are scanned for 5 hardcoded sample phrases each — 15 checks — so sample facts cannot creep back into the code as typed text.

Beyond the script, I verified a few things by hand for this document. I rebuilt the whole project from a clean copy holding only the files in this repo: generate, analyse, build the workbook, build the report, recalculate in LibreOffice. The regenerated raw CSV and all six processed CSV files, the JSON, and the markdown report came out byte-identical to the copies in the repo. All 368 checks passed in the clean copy too.

What the checks do not cover, I should state. They pin the SAMPLE's expected values — exact counts, exact rupees, exact product prices, exact shipping costs, the exact category, channel, month, and reason lists — so on a real client's file they fail by design until the expected values are updated. They need the local-only files: without the workbook built first, the script stops with a failure message; without the LibreOffice recalc copy, 112 checks are skipped with a printed note and 256 run. They check that the PDF exists, has 2 pages, and contains 8 key strings. They do not read every number in the PDF.

## 10. How to run / reproduce

From a fresh clone of this repo, five steps reproduce the sample:

1. Clone the repo and move into its folder: `git clone https://github.com/mhkh-stock/p21-ecommerce-returns-refunds-analysis` then `cd p21-ecommerce-returns-refunds-analysis`. The clone already contains the raw SAMPLE CSV, the processed CSV files, the JSON, and the markdown report. It does not contain the PDF, workbook, or charts. Those are built in step 3.
2. Install the pinned dependencies: `python3 -m pip install -r requirements.txt` (openpyxl 3.1.2, reportlab 5.0.1, matplotlib 3.8.4, verified with Python 3.12).
3. Run the pipeline: `python3 src/generate_data.py`, then `python3 src/analyze.py`, then `python3 src/build_workbook.py`, then `python3 src/build_report.py`. This regenerates the SAMPLE data (seed 20261117 makes the CSV identical to the one in the repo), rebuilds the processed files, the 8-sheet workbook, the two charts, and the 2-page PDF.
4. Recalculate the workbook in LibreOffice, so the checks can read formula values: `soffice --headless --calc --convert-to xlsx --outdir outputs/.recalc outputs/returns_report_SAMPLE.xlsx`. Without this step the checks still pass, but they run 256 checks and skip the 112 recalc checks with a printed note.
5. Run the checks: `python3 src/checks.py`. Expect "368/368 checks passed". Then open `outputs/returns_report.pdf`. The headline shows 1,200 orders, 217 returned (18.08%), and PKR 616,028 money lost. The checks also use the `pdfinfo` and `pdftotext` command-line tools to inspect the PDF, so those must be installed.

For a real client, replace `data/raw/orders_SAMPLE.csv` with their orders export in the same 14 columns and skip `generate_data.py` — running it would overwrite the client file with sample data. The analysis and workbook builders append any new category, channel, reason, product, or month they find, so the totals still reconcile. Then update the written-in sample values before trusting the outputs: the store name in the three build scripts, the recommendation advice wording, and the expected values, prices, and shipping costs in the checks. Until the checks' expected values are updated, they will fail on client data by design. That failure is the reminder to update them, not a sign the analysis is wrong.

## 11. Results

These results describe the SAMPLE data. They show what the analysis surfaces. They are not claims about any real store, and the generator was shaped so these patterns could appear, as section 4 states openly.

**Nearly one order in five comes back, and returns cost 14.66% of gross.** 217 of 1,200 orders were returned (18.08%). Refunds took PKR 564,528 off gross revenue of PKR 4,203,195, leaving net revenue of PKR 3,638,667. Return shipping added PKR 51,500, so money lost is PKR 616,028 and revenue kept after all return costs is PKR 3,587,167. That is about PKR 513 lost per order placed, and about PKR 2,839 per return. The average refunded order gave back PKR 3,763.52.

**Fashion is the story.** Fashion returns at 30.17% (108 of 358 orders), far above Electronics at 17.28%, Home & Kitchen at 12.05%, Sports at 12.03%, and Beauty at 6.92%. Fashion holds 108 of the 217 returns, just under half, and PKR 317,659 of the money lost, which is 51.57% — more than half in one category. Beauty barely returns at all: 11 of 159 orders, PKR 23,587 lost. A store-wide returns programme would waste most of its effort. The fix belongs in Fashion first.

**Wrong size is the top reason by count and by money.** It accounts for 47 returns (21.66% of returns) and PKR 157,156 lost (25.51% of all money lost). Quality not as expected is close behind on money: 40 returns, PKR 154,513 (25.08%). Changed mind is third: 40 returns, PKR 137,206 (22.27%). Then late delivery at 33 returns and PKR 78,226, defective/damaged at 32 and PKR 50,337, and wrong item sent at 25 and PKR 38,590. Inside Fashion, 36 of its 108 returns are wrong size. That is recommendation 1: publish real measurements and a size chart on the Fashion listings before spending on anything else.

**Daraz has the worst rate; Website lost the most money.** Daraz returns at 21.30% (82 of 385 orders) and lost PKR 212,039. WhatsApp is next at 17.89%, then Website at 16.93%, then Facebook at 14.67%. Website lost the most rupees, PKR 272,427, because it carries the most orders, 508 — its rate is the second lowest. The channel problem is Daraz, not Website, and the report says so in those words so the owner does not chase the wrong channel. That is recommendation 2.

**The worst product by rate is not the worst by money.** Women's Lawn 3pc Suit returns most often: 33.33%, 32 of 96 orders, PKR 99,677 lost. Running Sneakers returns slightly less often, 32.53% (27 of 83), but lost the most money, PKR 105,378, because it is pricier. Men's Kurta — Navy is third by rate at 29.55%, Smart Watch fourth at 27.27% with PKR 89,036 lost, and Kids Frock — Pink fifth at 25.27%. Four of the top five are Fashion, and four of the top five come back for wrong size. Smart Watch is the exception: its top reason is defective/damaged. At the other end, Bedsheet Set — King returned once in 55 orders (1.82%).

**Refunds are where the money goes.** 150 of 217 returns were refunded (69.12%) and 67 were replaced (30.88%). Every refund gives the full order value back; a replacement costs only the return shipping, about PKR 237 per return on average. The pattern follows the reason: defective and wrong-item returns, 57 of them, were replaced 63.16% of the time, while changed-mind returns were refunded 97.5% of the time. The store-caused returns together cost PKR 88,927. That is recommendation 3: a quality check before dispatch, starting with Electronics, where 19 of 52 returns are defective/damaged.

**March spiked by rate; April cost the most.** The monthly return rate moved from 17.65% in January to 14.46% in February, jumped +9.27 points to 23.73% in March (56 returns, the worst month), then eased through April at 20.40%, May at 15.15%, and June at 15.35%. But April lost the most money, PKR 156,761, when pricier orders came back, against March's PKR 127,907. Rate and money point at different months, and the report shows both. That is recommendation 4: staff the returns desk and tighten checks before the next peak month, not after it.

**The analysis held up two ways.** All 368 checks pass. The Python and the workbook formulas agree on every total, including after a LibreOffice recalculation. A clean rebuild from the repo files reproduced the data and every text output byte-identically.

If this were a real client's report, my reading would be: fix Fashion sizing first, tighten the Daraz listings second, quality-check Electronics dispatch third, and prepare for the next sale month fourth. The next question would be whether the March spike was a sale, a courier change, or a listing change. Orders data alone cannot answer that, and I would not pretend it can.

## 12. Limitations & honest notes

I keep this section blunt. A client should know the edges before paying, not after.

- **SAMPLE data only.** PakBazaar is fictional. The 1,200 orders are generated, seed 20261117, with category, product, channel, month, reason, and resolution effects built into the generator. The findings show the method working. They are not evidence about any real store.
- **"Money lost" is a revenue measure, not a profit measure.** It counts refunded revenue plus return shipping. It does not count product cost, outbound shipping, payment fees, restocking, staff time, or lost margin. A replaced order counts only its return shipping; the replacement item and its delivery are not counted at all. A refunded order counts its full value even if the returned item can be resold. Net revenue and revenue kept inherit the same limits. This report ranks leaks. It does not state profit.
- **Return rate is per order, not per unit.** An order for 2 units counts once, kept or returned. Partial returns — one unit back, one kept — cannot be represented. Each order also holds exactly one product, so multi-item baskets are outside the model.
- **Returns are attributed to the order month.** The file has no return date, so there is no time-to-return, no cohort view, and no way to see returns arriving after the period ends. A June order returned in July is invisible here.
- **One stated reason per return.** Reasons are the customer's stated reason, from a fixed list of 6. A "quality not as expected" return can hide a sizing problem underneath. There is no free text, no second reason, and no check that the stated reason is the real one.
- **Prices and shipping are fixed in the sample.** One price per product, one shipping cost per channel, no discounts, taxes, delivery charges, or partial refunds. A real export with any of those needs the columns to carry them; the formulas then work on the values given.
- **The generator can destroy a client file.** `src/generate_data.py` overwrites `data/raw/orders_SAMPLE.csv` without asking. The README's reproduce list runs it first, which is right for the sample and wrong after a client file is placed there. On client work it must be skipped, as section 10 states.
- **Sample values are written into the scripts.** The store name "PakBazaar (SAMPLE)" is a constant in the analysis, workbook, and report scripts, so a client run still says PakBazaar until it is edited. Recommendation advice is templated around computed names: it assumes the worst channel's gap is a listing problem, that a one-minute dispatch check removes most store-caused returns, and that the worst month was a peak to prepare for. Those readings fit this sample and must be checked against a real client's facts. The actions rank where the money is lost; they do not promise how much comes back.
- **Pasting new data into the workbook only goes so far.** The workbook's formulas cover exactly the rows the builder wrote, 1,200 orders in the sample, and the group label rows are fixed at build time. Pasting next month's orders below the data falls outside every formula range, and a new category, channel, reason, product, or month gets no row until the workbook is rebuilt with `src/build_workbook.py`. Each product's top-reason label is a value, not a formula, so it goes stale when data changes. The honest route is to rebuild, not to paste.
- **The analysis trusts the file.** Any `return_status` that is not exactly "Returned" counts as kept. Money lost on a kept order is forced to 0, hiding any stray refund or shipping value. The `month` column is trusted instead of derived from the date. A product's name and category come from its first row for that SKU. Money and quantity columns must be whole numbers; a decimal refund or a blank value stops the script with an error. There is no cleaning step, because the sample needs none. A messy client export needs one first.
- **Ranking is by return rate alone.** Small-base products can rank high or low on a handful of orders. Lipstick Set (6 pcs) has 31 orders; Bedsheet Set — King's 1.82% is a single return. Counts sit beside every rate so the owner can weigh volume, and the Dashboard guards category ranking at 50+ orders, but the product ranking itself does not.
- **Rates are estimates, not a census.** 1,200 orders estimate the store's behaviour. A product with 31 orders has a wider margin of error than one with 96. The report shows counts beside rates and does not attach confidence intervals.
- **Checks pin the sample and need local files.** Expected values are the sample's numbers, prices, and shipping costs. The workbook and PDF must be built before the checks can pass, and the full 368 need the LibreOffice recalc copy; without it, 256 checks run and the rest are skipped with a printed note. The PDF checks also need `pdfinfo` and `pdftotext` installed.
- **The PDF is only as fresh as the JSON.** `src/build_report.py` reads `outputs/summary.json`, not the raw CSV. Rebuilding the PDF without re-running `src/analyze.py` after a data change produces a polished report of old numbers. The pipeline order in section 10 prevents this; nothing in the code enforces it.
- **Binary outputs are not in the repo, and `.gitignore` does not exclude them.** The PDF, workbook, and charts stay out because they are rebuildable, but the ignore rules cover only `__pycache__/`, `*.pyc`, `*.db`, and `outputs/.recalc/`. A careless `git add .` would commit them. I state it here so the file list in section 13 is not a surprise.
- **No returns handling.** The client runs their own returns desk and exports their orders. If the export is incomplete, the report is incomplete. Changing listings, photos, or size charts is the client's work; this report says which ones to change first.
- **Pinned chart library.** `requirements.txt` pins matplotlib 3.8.4, the oldest 3.x release with a Python 3.12 wheel. Older pins fail to install on Python 3.12. The pin is deliberate and the file says why.

None of these limits break the core promise. The owner learns why customers send items back, where the returns sit, what they cost, and what to fix first, with every total reconciled two ways. The limits mark where this project ends and a bigger engagement would begin.

## 13. File structure

The repo on GitHub holds 20 files, plus this document. I checked the repo contents directly before writing this list. Five more files exist in my local copy only: the PDF, the workbook, the two chart images, and the LibreOffice recalc copy. They are binary or rebuildable, so they stay out of the repo, and the scripts rebuild them. I mark them local-only below so the list is honest about both places.

```text
p21-ecommerce-returns-refunds-analysis/
├── README.md                  Project summary, headline numbers,
│                              and reproduce steps
├── DOCUMENTATION.md           This document
├── PACKAGE-NOTE.md            Service tiers and what is not included
├── LICENSE                    Licence file
├── requirements.txt           openpyxl, reportlab, matplotlib, pinned
├── .gitignore                 Python, database, and recalc-copy rules
├── data/
│   ├── README.md              Data dictionary and known quirks
│   ├── raw/
│   │   └── orders_SAMPLE.csv  1,200 SAMPLE orders, Jan–Jun 2026
│   └── processed/
│       ├── orders_enriched.csv    All 1,200 orders with derived
│       │                          columns attached
│       ├── category_summary.csv   5 category rows
│       ├── channel_summary.csv    4 channel rows
│       ├── reason_summary.csv     6 return-reason rows
│       ├── product_summary.csv    20 product rows with top reason
│       └── monthly_summary.csv    6 month rows
├── outputs/
│   ├── returns_report.md      Findings report, all tables
│   ├── summary.json           Machine-readable summary
│   ├── returns_report.pdf     The deliverable: 2-page report
│   │                          (local-only, rebuilt by script)
│   ├── returns_report_SAMPLE.xlsx
│   │                          8-sheet live-formula workbook
│   │                          (local-only, rebuilt by script)
│   ├── monthly_return_rate.png
│   │                          Monthly return-rate chart
│   │                          (local-only, rebuilt by script)
│   ├── reason_money_lost.png  Money lost by reason chart
│   │                          (local-only, rebuilt by script)
│   └── .recalc/
│       └── returns_report_SAMPLE.xlsx
│                              LibreOffice recalculated copy for
│                              the checks (local-only)
└── src/
    ├── generate_data.py       Writes the SAMPLE CSV, seed 20261117
    ├── analyze.py             Recomputes every number; writes the
    │                          processed CSVs, JSON, and markdown
    ├── build_workbook.py      Builds the 8-sheet workbook with
    │                          live formulas
    ├── build_report.py        Builds the charts and 2-page PDF
    │                          from summary.json
    └── checks.py              368 checks over data, JSON, CSVs,
                               workbook, recalc, PDF, and markdown
```
