"""
SSA Analyzer
============
Reads a grocery retailer's "Store Space Allocation" (SSA) workbook and prints a
clean summary comparing the recommended (Target) planogram layout against
what is currently set in the store.

This is a beginner-friendly project. Almost every block below has a comment
explaining WHAT it does and WHY, so you can learn pandas as you read.

Run it from a terminal like this:

    python ssa_analyzer.py "Store SSA.xlsx"

Or, to also save the summary to an Excel file:

    python ssa_analyzer.py "Store SSA.xlsx" --out summary.xlsx

Note: example IDs and POG codes in the comments below are fabricated
placeholders -- no real store data lives in this file.
"""

# ---------------------------------------------------------------------------
# 1. IMPORTS
#    "import" pulls in code other people wrote so we don't reinvent it.
#    - argparse: reads the options the user types after the filename.
#    - re:       "regular expressions" for pulling numbers out of text.
#    - pathlib:  a modern, tidy way to work with file paths.
#    - pandas:   the star of the show. It gives us the "DataFrame", which is
#                basically a spreadsheet you can control with code.
# ---------------------------------------------------------------------------
import argparse
import re
from pathlib import Path

import pandas as pd


# ---------------------------------------------------------------------------
# 2. COLUMN MAP
#    The SSA sheet has NO clean header row that pandas can use automatically
#    (the headers are split across rows and some names repeat, like "Turns"
#    appearing twice). So instead we tell the program exactly which column
#    NUMBER holds which piece of data. Column numbers start at 0.
#
#    We discovered these positions by exploring the file. Keeping them in one
#    place (a "dictionary") means if the layout ever changes, you edit here
#    and nowhere else.
# ---------------------------------------------------------------------------
COLUMNS = {
    "pog_id":       0,    # e.g. "NNN_NNNNN_NNN"
    "group":        5,    # commodity group, e.g. "Meal Basics Group"
    "fixture":      6,    # fixture type, e.g. "Multi-Deck"
    "description":  15,   # sub-category, e.g. "Package Lettuce"

    # --- Target block (the RECOMMENDED planogram) ---
    "target_pog":       21,   # full POG name, e.g. "DNNN_LNNNNN_..._F012_MX ..."
    "target_sku":       22,
    "target_turns":     23,
    "target_dos":       24,
    "target_capacity":  25,
    "target_mvt":       26,

    # --- Store block (what is CURRENTLY set in the store) ---
    "store_pog":       29,   # full POG name for the CURRENT store set
    "store_sku":       30,
    "store_turns":     31,
    "store_dos":       32,
    "store_capacity":  33,
    "store_mvt":       34,
    "store_sales":     35,

    "category_role":   39,  # e.g. "Fresh Meal Makers"
}

# The real product rows start here (row numbers also start at 0). Everything
# above this is title/logo/header clutter that we skip.
FIRST_DATA_ROW = 100

# The name of the tab (worksheet) inside the Excel file that holds the data.
SHEET_NAME = "SSA"


# ---------------------------------------------------------------------------
# 3. LOADING THE DATA
#    This function opens the workbook and hands back a clean table.
#    A "function" is a reusable named block of steps. We "call" it later.
# ---------------------------------------------------------------------------
def load_ssa(path):
    """Open the SSA workbook and return a tidy pandas DataFrame."""

    # Read the whole sheet with NO assumed header row (header=None), because
    # we are going to pick columns by number ourselves.
    raw = pd.read_excel(path, sheet_name=SHEET_NAME, header=None, engine="openpyxl")

    # Build a new, clean table. For each friendly name in COLUMNS, grab that
    # numbered column out of the raw sheet. raw.iloc[:, N] means "all rows,
    # column number N".
    data = {}
    for name, col_number in COLUMNS.items():
        data[name] = raw.iloc[:, col_number]
    df = pd.DataFrame(data)

    # Keep only the real product rows (skip the header clutter at the top).
    df = df.iloc[FIRST_DATA_ROW:]

    # A valid data row always has a POG id like "NNN_NNNNN_NNN". We keep only
    # rows where pog_id is text starting with digits + "_". This throws away
    # blank spacer rows and any stray subtotal rows.
    is_real = df["pog_id"].astype(str).str.match(r"^\d+_\d+_")
    df = df[is_real]

    # Convert the number columns from text to actual numbers so we can do math.
    # "errors='coerce'" means "if a cell isn't a number, make it blank (NaN)"
    # instead of crashing.
    numeric_cols = [
        "target_sku", "target_turns", "target_dos", "target_capacity", "target_mvt",
        "store_sku", "store_turns", "store_dos", "store_capacity", "store_mvt",
        "store_sales",
    ]
    for col in numeric_cols:
        df[col] = pd.to_numeric(df[col], errors="coerce")

    # Tidy up text columns (strip stray spaces).
    for col in ["group", "fixture", "description", "category_role"]:
        df[col] = df[col].astype(str).str.strip()

    # reset_index just renumbers the rows 0,1,2,... after all our filtering.
    return df.reset_index(drop=True)


# ---------------------------------------------------------------------------
# 4. BUILDING THE GROUP SUMMARY
#    This rolls up the per-POG rows into one row per commodity group.
# ---------------------------------------------------------------------------
def summarize_by_group(df):
    """Return a per-group summary table sorted by store capacity (space)."""

    # groupby("group") splits the table into one mini-table per group, then
    # .agg(...) says how to combine the rows in each group. For example, sum
    # up all the capacity, average the turns, and count the planograms.
    summary = df.groupby("group").agg(
        pogs=("pog_id", "count"),
        store_capacity=("store_capacity", "sum"),
        store_mvt=("store_mvt", "sum"),
        store_sales=("store_sales", "sum"),
        avg_turns=("store_turns", "mean"),
        avg_dos=("store_dos", "mean"),
        target_capacity=("target_capacity", "sum"),
    )

    # How much does the store's space differ from the recommended target?
    # A positive number = store gives this group MORE space than recommended.
    summary["capacity_vs_target"] = summary["store_capacity"] - summary["target_capacity"]

    # Sort so the biggest space users are on top.
    summary = summary.sort_values("store_capacity", ascending=False)

    return summary


# ---------------------------------------------------------------------------
# 5. PRINTING A READABLE REPORT
# ---------------------------------------------------------------------------
def print_report(df, summary, source_path):
    """Print a friendly text report to the terminal."""

    # Try to pull "Div NNN / Store NN" out of the file name for a nice title.
    name = Path(source_path).name
    div_match = re.search(r"Div\s*(\d+)", name)
    store_match = re.search(r"Store\s*(\d+)", name)
    division = div_match.group(1) if div_match else "?"
    store = store_match.group(1) if store_match else "?"

    line = "=" * 64
    print(line)
    print(f"  STORE SPACE ALLOCATION SUMMARY")
    print(f"  Division {division}  |  Store {store}")
    print(f"  Source: {name}")
    print(line)

    # --- Overview numbers ---
    print(f"\n  Planograms (POGs):     {len(df):>8,}")
    print(f"  Commodity groups:      {df['group'].nunique():>8,}")
    print(f"  Total store capacity:  {df['store_capacity'].sum():>8,.0f}")
    print(f"  Total store movement:  {df['store_mvt'].sum():>8,.0f}")
    print(f"  Total CY sales:      $ {df['store_sales'].sum():>8,.0f}")

    # --- Space & sales by group ---
    print(f"\n{line}\n  SPACE & SALES BY COMMODITY GROUP\n{line}")
    print(f"  {'Group':<28}{'POGs':>5}{'Capacity':>10}{'Movement':>11}{'Turns':>8}")
    print("  " + "-" * 60)
    for group, row in summary.iterrows():
        print(f"  {group[:27]:<28}{row['pogs']:>5.0f}{row['store_capacity']:>10,.0f}"
              f"{row['store_mvt']:>11,.0f}{row['avg_turns']:>8,.1f}")

    # --- Top 10 planograms by movement (best sellers by units) ---
    print(f"\n{line}\n  TOP 10 PLANOGRAMS BY MOVEMENT\n{line}")
    top = df.sort_values("store_mvt", ascending=False).head(10)
    print(f"  {'Description':<32}{'Group':<22}{'Movement':>10}")
    print("  " + "-" * 62)
    for _, row in top.iterrows():
        print(f"  {row['description'][:31]:<32}{row['group'][:21]:<22}{row['store_mvt']:>10,.0f}")

    # --- Biggest space differences vs the recommended layout ---
    # These are the groups where the store deviates most from the recommended target.
    print(f"\n{line}\n  BIGGEST SPACE GAPS vs. RECOMMENDED (store - target)\n{line}")
    gaps = summary.reindex(summary["capacity_vs_target"].abs().sort_values(ascending=False).index)
    print(f"  {'Group':<28}{'Store':>9}{'Target':>9}{'Diff':>9}")
    print("  " + "-" * 56)
    for group, row in gaps.head(8).iterrows():
        print(f"  {group[:27]:<28}{row['store_capacity']:>9,.0f}"
              f"{row['target_capacity']:>9,.0f}{row['capacity_vs_target']:>+9,.0f}")

    print(f"\n{line}\n")


# ---------------------------------------------------------------------------
# 6. SAVING THE SUMMARY TO EXCEL (optional)
# ---------------------------------------------------------------------------
def export(df, summary, out_path):
    """Write the cleaned data and the group summary to an Excel file."""
    # ExcelWriter lets us put several tables (sheets) in one file.
    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        summary.to_excel(writer, sheet_name="Group Summary")
        df.to_excel(writer, sheet_name="All Planograms", index=False)
    print(f"  Saved summary to: {out_path}\n")


# ---------------------------------------------------------------------------
# 7. THE MAIN ENTRY POINT
#    This runs when you launch the script from a terminal.
# ---------------------------------------------------------------------------
def main():
    # argparse reads what the user typed after the script name.
    parser = argparse.ArgumentParser(description="Summarize a grocery retailer's SSA workbook.")
    parser.add_argument("ssa_file", help="Path to the SSA .xlsx file")
    parser.add_argument("--out", help="Optional path to save an Excel summary", default=None)
    args = parser.parse_args()

    # Step 1: load. Step 2: summarize. Step 3: print. Step 4: (maybe) save.
    df = load_ssa(args.ssa_file)
    summary = summarize_by_group(df)
    print_report(df, summary, args.ssa_file)

    if args.out:
        export(df, summary, args.out)


# This line means "only run main() if this file was launched directly"
# (not if it was imported by another script). It's a standard Python habit.
if __name__ == "__main__":
    main()
