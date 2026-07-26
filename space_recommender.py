"""
Space Recommender
=================
Goes line-by-line through an SSA and recommends where to add or remove a little
shelf space, based on each planogram's Days of Supply (DOS) weighed against how
much it sells.

The idea in plain English
-------------------------
- DOS ("days on shelf") = how many days the current shelf holds before it sells
  out. A LOW DOS means it sells through fast and may be starved for space.
  A HIGH DOS means product sits too long and is probably over-spaced.
- We compare each line's store DOS to the recommended "Target DOS" already in
  the file (so the benchmark is fair for each category -- produce naturally
  turns faster than beauty).
- We then WEIGH that gap by sales, so the changes that matter to the business
  float to the top.

Space is adjusted in fixed increments:
- Regular sections: +/- 4 FEET  (the POG name ends in F###, e.g. F012 = 12 ft)
- Frozen / refrigerated: +/- 1 DOOR  (the POG name ends in D###, e.g. D004 = 4 doors)
The tool reads the F/D size straight out of each POG name, so it knows which is
which automatically.

Run it:
    python space_recommender.py "Store SSA.xlsx" --out recommendations.xlsx

Note: example POG codes in the comments below are fabricated placeholders --
no real store data lives in this file.
"""

import argparse
import re

import pandas as pd

# We reuse the loader we already wrote in the summary tool. This is how Python
# lets one file borrow code from another ("importing a module").
from ssa_analyzer import load_ssa


# ---------------------------------------------------------------------------
# TUNING KNOBS
#   These are the business rules. They live here at the top so you can adjust
#   them without hunting through the code. Change a number, re-run, done.
# ---------------------------------------------------------------------------

# Space is a REALLOCATION, not an absolute call. This store (like many) runs a
# higher DOS than the recommended target on almost every line, so a raw "is DOS above
# target?" test would say "shrink everything" -- useless. Instead we RANK every
# line's DOS-vs-target gap against all the other lines and act on the extremes:
#   - the loosest 25% (most overspaced relative to target) -> Decrease
#   - the tightest 25% (least overspaced / under target)   -> Increase
#   - the middle 50%                                        -> Hold
DECREASE_PCTL = 0.75    # at/above this rank -> give space back
INCREASE_PCTL = 0.25    # at/below this rank -> needs more space

# The most extreme 10% on either end get a double move (2 increments).
STRONG_HI = 0.90
STRONG_LO = 0.10

# The size of one adjustment.
FEET_STEP = 4     # 4-foot sections
DOOR_STEP = 1     # 1 door at a time

# Ignore tiny sections with almost no sales -- not worth moving space for.
MIN_SALES = 500   # dollars of current-year sales


# ---------------------------------------------------------------------------
# READING THE FIXTURE SIZE OUT OF A POG NAME
#   A POG name looks like:  DNNN_LNNNNN_D07_CNNN_VNNN_F004_MX  SAMPLE ITEM
#   Split by "_", the 6th piece (index 5) is the size: F004 = 4 feet, D004 = 4 doors.
# ---------------------------------------------------------------------------
def parse_size(pog_name):
    """Return (unit, size) from a POG name, e.g. ('Feet', 4) or ('Doors', 8).

    Returns (None, None) if the line has no store planogram or can't be read.
    """
    if pd.isna(pog_name):
        return None, None

    # Take just the coded part (before the first space) and split on "_".
    code = str(pog_name).split(" ", 1)[0]
    parts = code.split("_")
    if len(parts) < 6:
        return None, None

    token = parts[5]                       # the size chunk, e.g. "F004"
    match = re.match(r"([A-Za-z])(\d+)", token)
    if not match:
        return None, None

    letter = match.group(1).upper()
    size = int(match.group(2))
    if letter == "F":
        return "Feet", size
    if letter == "D":
        return "Doors", size
    # Anything else (rare island/inch fixtures) -- treat as feet by default.
    return "Feet", size


# ---------------------------------------------------------------------------
# BUILDING THE RECOMMENDATION FOR EVERY LINE
# ---------------------------------------------------------------------------
def build_recommendations(df):
    """Add recommendation columns to the per-line table and return it."""

    # Read the current fixture unit + size from each line's store POG name.
    units = df["store_pog"].apply(parse_size)
    df["unit"] = [u for u, s in units]        # "Feet" or "Doors"
    df["current_size"] = [s for u, s in units]

    # Also read the recommended target size (nice context to show).
    tgt = df["target_pog"].apply(parse_size)
    df["target_size"] = [s for u, s in tgt]

    # --- The DOS gap: how far is store DOS from the recommended target DOS? ---
    # (store - target) / target.  Negative = store has FEWER days (too tight).
    # We guard against dividing by zero or missing targets.
    def dos_gap(row):
        st, tg = row["store_dos"], row["target_dos"]
        if pd.isna(st) or pd.isna(tg) or tg == 0:
            return None
        return (st - tg) / tg

    df["dos_gap"] = df.apply(dos_gap, axis=1)

    # --- Rank each line's gap against all the others (0..1) -------------------
    # pct=True turns the ranking into a percentile: 0.0 = lowest gap (tightest,
    # under-spaced), 1.0 = highest gap (loosest, most overspaced). Lines with no
    # gap (missing data) stay blank and are simply not ranked.
    df["gap_pctl"] = df["dos_gap"].rank(pct=True)

    # --- Opportunity score: weigh the ranking by sales -----------------------
    # "severity" = how far the line sits from the balanced middle (0.5). Both a
    # very-overspaced and a very-tight line score high. Multiply by sales so the
    # changes that move real dollars rise to the top -- this is the "weigh DOS
    # with sales" step you asked for.
    max_sales = df["store_sales"].max()
    sales_weight = df["store_sales"].fillna(0) / (max_sales if max_sales else 1)
    severity = (df["gap_pctl"] - 0.5).abs() * 2      # 0 in the middle, 1 at the ends
    raw_score = sales_weight * severity.fillna(0)
    top = raw_score.max()
    df["opportunity"] = (100 * raw_score / (top if top else 1)).round(0)

    # --- Turn all of that into a plain-English recommendation ---------------
    df["recommendation"] = df.apply(_recommend_row, axis=1)
    df["why"] = df.apply(_explain_row, axis=1)

    return df


def _step_for(row):
    """How big is one move for this line, and what do we call it?"""
    if row["unit"] == "Doors":
        return DOOR_STEP, "door", "doors"
    return FEET_STEP, "ft", "ft"


def _format_move(row, direction, count):
    """Build a label like 'Increase +4ft' or 'Decrease -2 doors'."""
    step, short, plural = _step_for(row)
    amount = step * count
    if short == "ft":
        return f"{direction} {'+' if direction=='Increase' else '-'}{amount}ft"
    unit_word = short if amount == 1 else plural
    return f"{direction} {'+' if direction=='Increase' else '-'}{amount} {unit_word}"


def _recommend_row(row):
    """Return a short recommendation string like 'Increase +4ft' or 'Hold'."""
    pctl = row["gap_pctl"]

    # No data to judge? Say so instead of guessing.
    if row["unit"] is None:
        return "Not set in store"
    if pd.isna(pctl):
        return "Review (no target DOS)"
    if pd.isna(row["store_sales"]):
        return "Review (no sales data)"
    if row["store_sales"] < MIN_SALES:
        return "Hold (low sales)"

    # Tightest lines (low percentile) need more space; loosest need less.
    if pctl <= INCREASE_PCTL:
        count = 2 if pctl <= STRONG_LO else 1
        return _format_move(row, "Increase", count)

    if pctl >= DECREASE_PCTL:
        count = 2 if pctl >= STRONG_HI else 1
        # Don't shrink a line below one increment. If it's already at the
        # smallest size (e.g. 1 door / 4 ft), there's nothing to give back.
        step, _, _ = _step_for(row)
        cur = row["current_size"]
        if cur is not None and not pd.isna(cur):
            removable = int((cur - step) // step)   # steps we can drop, keeping >=1 step
            if removable <= 0:
                return "Hold (already minimal)"
            count = min(count, removable)
        return _format_move(row, "Decrease", count)

    return "Hold"


def _explain_row(row):
    """A one-line 'why' the merchandiser can sanity-check."""
    gap = row["dos_gap"]
    if row["unit"] is None or gap is None or pd.isna(gap):
        return ""
    # Where does this line rank vs the rest of the store? (100 = loosest)
    rank = "" if pd.isna(row["gap_pctl"]) else f"rank {row['gap_pctl']*100:.0f}/100"
    sales = "" if pd.isna(row["store_sales"]) else f"CY sales ${row['store_sales']:,.0f}"
    return (f"Store DOS {row['store_dos']:.1f} vs target {row['target_dos']:.1f} "
            f"({gap:+.0%}); {rank}; {sales}")


# ---------------------------------------------------------------------------
# SAVING THE RESULT
# ---------------------------------------------------------------------------
# The tidy set of columns we want in the output, in a sensible order.
OUTPUT_COLS = [
    "group", "description", "fixture", "unit",
    "current_size", "target_size",
    "store_dos", "target_dos", "dos_gap",
    "store_sales", "store_mvt",
    "opportunity", "recommendation", "why",
]

# Friendlier column titles for the spreadsheet.
NICE_NAMES = {
    "group": "Section", "description": "Line", "fixture": "Fixture",
    "unit": "Unit", "current_size": "Current Size", "target_size": "Target Size",
    "store_dos": "Store DOS", "target_dos": "Target DOS", "dos_gap": "DOS vs Target",
    "store_sales": "CY Sales", "store_mvt": "Movement",
    "opportunity": "Opportunity", "recommendation": "Recommendation", "why": "Why",
}


def export(df, out_path):
    """Write two sheets: top storewide opportunities, and every line by section."""
    tidy = df[OUTPUT_COLS].copy()

    # Sheet 1: the biggest opportunities storewide (the changes that matter most),
    # only lines we actually recommend changing.
    changes = tidy[tidy["recommendation"].str.startswith(("Increase", "Decrease"))]
    top = changes.sort_values("opportunity", ascending=False)

    # Sheet 2: every line, grouped by section then by opportunity within it.
    by_section = tidy.sort_values(["group", "opportunity"], ascending=[True, False])

    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        top.rename(columns=NICE_NAMES).to_excel(writer, sheet_name="Top Opportunities", index=False)
        by_section.rename(columns=NICE_NAMES).to_excel(writer, sheet_name="All Lines by Section", index=False)

    return top


def print_preview(top):
    """Show the top 15 opportunities in the terminal so you get instant feedback."""
    line = "=" * 78
    print(f"\n{line}\n  TOP SPACE OPPORTUNITIES (biggest sales x DOS gap)\n{line}")
    print(f"  {'Section':<20}{'Line':<24}{'Rec':<16}{'DOS gap':>9}{'Score':>6}")
    print("  " + "-" * 74)
    for _, r in top.head(15).iterrows():
        gap = "" if pd.isna(r["dos_gap"]) else f"{r['dos_gap']:+.0%}"
        print(f"  {str(r['group'])[:19]:<20}{str(r['description'])[:23]:<24}"
              f"{str(r['recommendation'])[:15]:<16}{gap:>9}{r['opportunity']:>6.0f}")
    print(line)


# ---------------------------------------------------------------------------
# MAIN ENTRY POINT
# ---------------------------------------------------------------------------
def main():
    parser = argparse.ArgumentParser(description="Recommend per-line space changes from an SSA.")
    parser.add_argument("ssa_file", help="Path to the SSA .xlsx file")
    parser.add_argument("--out", default="recommendations.xlsx",
                        help="Where to save the Excel recommendations (default: recommendations.xlsx)")
    args = parser.parse_args()

    df = load_ssa(args.ssa_file)          # reuse the summary tool's loader
    df = build_recommendations(df)        # add the recommendation columns
    top = export(df, args.out)            # save the spreadsheet
    print_preview(top)                    # show a quick preview
    print(f"  Saved full recommendations to: {args.out}\n")


if __name__ == "__main__":
    main()
