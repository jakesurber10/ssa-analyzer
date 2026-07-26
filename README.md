# SSA Analyzer

![Python](https://img.shields.io/badge/Python-3.12-3776AB?logo=python&logoColor=white)
![pandas](https://img.shields.io/badge/pandas-data-150458?logo=pandas&logoColor=white)
![License: MIT](https://img.shields.io/badge/License-MIT-green)

> **Built with Python 3.12** using pandas + openpyxl.

A Python command-line tool that reads a grocery retailer's **Store Space
Allocation (SSA)** workbook and produces a clean summary comparing the
**recommended (Target) layout** against **what is currently set in the
store**.

Retail merchandisers use SSA files to decide how much shelf space each
category of product should get. The raw file has ~750 rows across several
tabs and is awkward to read by hand. This tool turns it into an at-a-glance
report in seconds.

> Built as a hands-on Python learning project by someone who works with this
> exact data in retail merchandising / planogram design.

---

## What it does

Given an SSA `.xlsx`, it prints:

- **Overview** — number of planograms, commodity groups, total space (capacity),
  total unit movement, and total current-year sales.
- **Space & sales by commodity group** — capacity, movement, and average
  inventory turns for each group, sorted by how much space it uses.
- **Top 10 planograms by movement** — the fastest-selling sections by units.
- **Biggest space gaps vs. the recommended layout** — where the store gives a
  category noticeably more or less space than the recommendation.

It can also export the cleaned data and the group summary to a new Excel file.

## Example output

```
================================================================
  STORE SPACE ALLOCATION SUMMARY
  Division XXX  |  Store XX
================================================================

  Planograms (POGs):          400
  Commodity groups:            28
  Total store capacity:   400,000
  Total store movement:    50,000
  Total CY sales:      $ 10,000,000

  SPACE & SALES BY COMMODITY GROUP
  Group                        POGs  Capacity   Movement   Turns
  ------------------------------------------------------------
  Example Group A                40    70,000      9,000     7.5
  Example Group B                20    25,000      9,000    50.0
  Example Group C                10     3,000      2,000    50.0
  ...

  BIGGEST SPACE GAPS vs. RECOMMENDED (store - target)
  Group                           Store   Target     Diff
  --------------------------------------------------------
  Example Group D                10,000   55,000  -45,000
  Example Group E                35,000   65,000  -30,000
```

*(All numbers, group names, and store IDs above are fabricated for
illustration. Real store data is never committed to this repo — see
"Data privacy" below.)*

## How to run it

1. Install Python 3.12+ (already done if you followed setup).
2. Install the two libraries this uses:

   ```
   pip install -r requirements.txt
   ```

3. Run it against an SSA file:

   ```
   python ssa_analyzer.py "Store SSA.xlsx"
   ```

4. To also save an Excel summary:

   ```
   python ssa_analyzer.py "Store SSA.xlsx" --out summary.xlsx
   ```

## Tool 2: per-line space recommendations

`space_recommender.py` goes line-by-line and suggests where to add or remove a
little space, in real fixture increments (**+/- 4 ft** for regular sections,
**+/- 1 door** for frozen/refrigerated). It reads the feet-vs-doors unit and the
current size straight from each POG name (e.g. `..._F012_...` = 12 ft,
`..._D004_...` = 4 doors).

```
python space_recommender.py "Store SSA.xlsx" --out recommendations.xlsx
```

**How it decides (and why it's *relative*):** it compares each line's Days of
Supply (DOS) to the recommended Target DOS in the file, then **ranks every line
against the others**. This matters: a typical store runs a higher DOS than the
recommended target on almost every line, so a naive "is DOS above target?" test would
say "shrink everything" -- which is useless, because space is a *reallocation*.
Instead the tool flags the **loosest** lines (give space back) and the
**tightest** lines (need more), leaving the balanced middle on Hold.

Each recommendation is **weighed by sales** (`Opportunity` score = how far the
line sits from balanced x how much it sells), so the changes that move real
dollars rise to the top. Decreases are capped so a line is never shrunk below
one increment.

The output Excel has two tabs:
- **Top Opportunities** -- the highest-impact increases/decreases storewide.
- **All Lines by Section** -- every line with its recommendation, for working
  through an aisle at a time.

All the business rules (the hold band, increment sizes, minimum sales) are
tuning knobs at the top of the file -- change a number, re-run.

## How it works (the short version)

The SSA tab has no clean header row that pandas can read automatically, so the
script maps each piece of data by **column position** (see the `COLUMNS`
dictionary near the top of `ssa_analyzer.py`). It then:

1. Reads the `SSA` sheet with `pandas`.
2. Keeps only the real planogram rows (those with a POG id like `NNN_NNNNN_NNN`).
3. Converts the metric columns to numbers.
4. Groups by commodity group and adds up space, movement, and average turns.
5. Prints the report (and optionally writes an Excel file).

The code is heavily commented specifically so it doubles as a learning
reference.

## Data privacy

Real SSA files contain proprietary store sales data. The included `.gitignore`
blocks all `.xlsx` / `.csv` files so that **only the code**, never the data, is
ever pushed to GitHub.

## Ideas for next versions

- Compare **two stores** side by side to spot layout differences.
- Roll the per-line recommendations up to an **aisle/section budget** ("this
  aisle needs +8 ft net -- here's where it comes from").
- Turn the reports into an interactive dashboard with **Streamlit**.

## Built with

- [pandas](https://pandas.pydata.org/) — data handling
- [openpyxl](https://openpyxl.readthedocs.io/) — reading/writing Excel files
