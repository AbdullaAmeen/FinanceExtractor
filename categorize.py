"""
Suggest categorization (Item, Type, Category/Term) for new transactions by
matching against a historical, already-categorized export from the Google Sheet.

Usage:
    python categorize.py <new_transactions.csv> <historical_export.csv> <output.csv> [--threshold 85]

<new_transactions.csv>   Output of Extract.py (Date, Bank, Amount, tid, details)
<historical_export.csv>  CSV export of your Google Sheet with columns:
                          Date, Bank, Expenses, Item, Type, Category, Weekend, Transaction Notes
<output.csv>              Suggested rows in sheet layout, plus Match_Type/Match_Score/Matched_Notes
                          for you to review before pasting into the sheet.

This script only ever runs locally against your files — none of the data in
either CSV is sent anywhere.
"""

import csv
import re
import sys
from datetime import datetime

from rapidfuzz import fuzz, process

# Generic transaction-boilerplate tokens that show up across nearly every
# statement line regardless of merchant, so they dilute the fuzzy-match
# signal (e.g. a POS "PAY*SWIGGY" note and a UPI "SWIGGY ... PAY FOR INTENT"
# note only truly share "SWIGGY" - the rest is noise). Stripping them raises
# the relative weight of the actual merchant token in what's left.
STOPWORDS = {
    "POS", "UPI", "PAY", "PAID", "INTENT", "LIMITED", "LTD", "LIMTED", "PRIVATE",
    "PRI", "PVT", "SENT", "USING", "TRANSFER", "FROM", "TO", "FOR", "VIA",
    "COLLECT", "UPIINTENT", "UPICOLLECT", "PAYMENT", "IN", "THE", "AND",
    "BANGALORE", "BENGALURU", "GURGAON", "NOIDA", "MUMBAI", "DELHI",
    # Month abbreviations that survive digit-stripping (e.g. "01MAY26" -> "MAY")
    # and are identical across every transaction in that month regardless of merchant.
    "JAN", "FEB", "MAR", "APR", "MAY", "JUN", "JUL", "AUG", "SEP", "SEPT", "OCT", "NOV", "DEC",
}


def normalize(text: str) -> str:
    """Strip digits/punctuation, keep letters+spaces, drop boilerplate stopwords
    and masked-card placeholders, collapse whitespace, uppercase."""
    text = re.sub(r"[^a-zA-Z\s]+", " ", text or "")
    # Masked card numbers (e.g. "435584XXXXXX6291") leave behind runs of "X"
    # once digits are stripped - these are placeholders, not real words.
    text = re.sub(r"\bX{3,}\b", " ", text, flags=re.IGNORECASE)
    tokens = [t for t in text.upper().split() if t not in STOPWORDS]
    return " ".join(tokens)


def is_weekend(date_str: str) -> bool:
    d = datetime.strptime(date_str, "%m/%d/%Y")
    return d.weekday() >= 5  # 5=Sat, 6=Sun


def load_history(history_csv: str):
    """Return (exact_lookup dict, list of (norm, Item, Type, Category) for fuzzy search)."""
    exact_lookup = {}
    fuzzy_pool = []

    with open(history_csv, newline="", encoding="utf-8-sig") as f:
        reader = csv.DictReader(f)
        for row in reader:
            notes = (row.get("Transaction Notes") or "").strip()
            if not notes:
                continue

            item = (row.get("Item") or "").strip()
            typ = (row.get("Type") or "").strip()
            category = (row.get("Category") or "").strip()
            if not (item or typ or category):
                continue

            norm = normalize(notes)
            if not norm:
                continue

            exact_lookup[norm] = (item, typ, category)
            fuzzy_pool.append((norm, item, typ, category))

    return exact_lookup, fuzzy_pool


def categorize(new_csv: str, history_csv: str, output_csv: str, threshold: int = 85):
    exact_lookup, fuzzy_pool = load_history(history_csv)
    fuzzy_choices = [entry[0] for entry in fuzzy_pool]

    stats = {"exact": 0, "fuzzy": 0, "none": 0}

    with open(new_csv, newline="", encoding="utf-8-sig") as f_in, \
         open(output_csv, "w", newline="", encoding="utf-8") as f_out:

        reader = csv.DictReader(f_in)
        writer = csv.writer(f_out)
        writer.writerow([
            "Date", "Bank", "Expenses", "Item", "Type", "Category", "Weekend",
            "Transaction Notes", "Match_Type", "Match_Score", "Matched_Notes"
        ])

        for row in reader:
            date = row["Date"]
            bank = row["Bank"]
            amount = row["Amount"]
            notes = row["details"]
            norm = normalize(notes)
            weekend = is_weekend(date)

            item = typ = category = ""
            match_type = "none"
            score = ""
            matched_notes = ""

            if norm in exact_lookup:
                item, typ, category = exact_lookup[norm]
                match_type = "exact"
                score = 100
                matched_notes = notes
                stats["exact"] += 1
            elif fuzzy_choices:
                result = process.extractOne(norm, fuzzy_choices, scorer=fuzz.token_set_ratio)
                if result and result[1] >= threshold:
                    matched_norm, best_score, idx = result
                    _, item, typ, category = fuzzy_pool[idx]
                    match_type = "fuzzy"
                    score = round(best_score, 1)
                    matched_notes = matched_norm
                    stats["fuzzy"] += 1
                else:
                    stats["none"] += 1
            else:
                stats["none"] += 1

            writer.writerow([
                date, bank, amount, item, typ, category, weekend, notes,
                match_type, score, matched_notes
            ])

    total = sum(stats.values())
    print(f"[STATS] {total} rows processed")
    print(f"  exact matches : {stats['exact']}")
    print(f"  fuzzy matches : {stats['fuzzy']}  (threshold={threshold})")
    print(f"  unmatched     : {stats['none']}")
    print(f"[DONE] Wrote {output_csv}")


if __name__ == "__main__":
    args = sys.argv[1:]
    if len(args) < 3:
        print("Usage: python categorize.py <new_transactions.csv> <historical_export.csv> <output.csv> [--threshold 85]")
        sys.exit(1)

    new_csv, history_csv, output_csv = args[0], args[1], args[2]
    threshold = 85
    if "--threshold" in args:
        threshold = int(args[args.index("--threshold") + 1])

    categorize(new_csv, history_csv, output_csv, threshold)
