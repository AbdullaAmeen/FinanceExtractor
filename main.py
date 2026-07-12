"""
End-to-end pipeline: extract transactions from bank statements, categorize them
against the existing Google Sheet history, and write new rows back to the sheet
via the Apps Script Web App (AppsScript.gs).

Usage:
    python main.py            # extract, categorize, push to sheet
    python main.py --dry-run  # extract, categorize, print stats + write IO/output/preview.csv (no write to sheet)

Required in .env:
    GAS_WEB_APP_URL   The deployed Apps Script Web App URL
    GAS_TOKEN         The token set in the Apps Script's Script Properties
    MATCH_THRESHOLD   (optional) fuzzy match score cutoff, default 85
"""

import csv
import os
import sys
from collections import Counter
from datetime import datetime

import requests
from dotenv import load_dotenv
from rapidfuzz import fuzz, process

from categorize import normalize
from rules import apply_rules, paycheck_refile_date, paycheck_categorization_rule, is_cab_candidate, CAB_RESULT
from Extract import (
    HDFC_PATH,
    IO_OUTPUT_DIR,
    PDF_PASSWORD,
    SBI_PDF_PATH,
    SBI_XLSX_PASSWORD,
    SBI_XLSX_PATH,
    parse_hdfc_excel,
    parse_sbi_pdf,
    parse_sbi_xlsx,
)

load_dotenv()

GAS_URL = os.getenv("GAS_WEB_APP_URL")
GAS_TOKEN = os.getenv("GAS_TOKEN")
THRESHOLD = int(os.getenv("MATCH_THRESHOLD", "85"))


def gather_transactions() -> list[tuple]:
    """Extract from whichever statement files are present. Each txn = (date, bank, amount, tid, notes)."""
    sbi_txns, hdfc_txns = [], []

    if os.path.exists(SBI_PDF_PATH):
        print("[INFO] Parsing SBI PDF...")
        sbi_txns = parse_sbi_pdf(SBI_PDF_PATH, PDF_PASSWORD)
    elif os.path.exists(SBI_XLSX_PATH):
        print("[INFO] Parsing SBI XLSX...")
        sbi_txns = parse_sbi_xlsx(SBI_XLSX_PATH, SBI_XLSX_PASSWORD)

    if os.path.exists(HDFC_PATH):
        print("[INFO] Parsing HDFC...")
        hdfc_txns = parse_hdfc_excel(HDFC_PATH)

    return sbi_txns + hdfc_txns


def apply_date_adjustments(transactions: list[tuple]) -> list[tuple]:
    """
    Re-file paycheck deposits (see rules.py: paycheck_refile_date) under the
    1st of next month. Runs before categorization since the date affects the
    Weekend flag, the dedup key, and the sheet's sort/month-separator logic.

    Paycheck detection depends on the ORIGINAL date being near month-end, so
    the categorization must be decided here too (while that original date is
    still available) rather than re-derived later from the already-shifted
    date - categorize_transaction would otherwise see e.g. "the 1st of the
    month" and correctly conclude that's NOT month-end, silently losing the
    categorization. Each transaction becomes a 6-tuple with a `forced_category`
    slot: (item, type, category) if this rule applied, else None.
    """
    adjusted = []
    for date_str, bank, amount, tid, notes in transactions:
        new_date = paycheck_refile_date(date_str, bank, notes)
        forced_category = None
        if new_date:
            forced_category = paycheck_categorization_rule(date_str, bank, amount, notes)
            date_str = new_date
        adjusted.append((date_str, bank, amount, tid, notes, forced_category))
    return adjusted


def apply_cab_commute_rule(transactions: list[tuple]) -> list[tuple]:
    """
    Group cab candidates (see rules.is_cab_candidate: weekday debit, Rs
    60-120) by date, and only tag them as a commute cab ride when a day has
    EXACTLY 2 candidates - the to-office and from-office legs. A single
    candidate that day is probably something else that happened to land in
    the same price range; 3+ means the range is too loose to trust blindly
    for that day. Skips transactions that already got a forced_category
    from an earlier pass (e.g. the paycheck rule).
    """
    candidate_indices_by_date: dict[str, list[int]] = {}

    for i, (date_str, bank, amount, tid, notes, forced_category) in enumerate(transactions):
        if forced_category is not None:
            continue
        if is_cab_candidate(date_str, bank, amount):
            candidate_indices_by_date.setdefault(date_str, []).append(i)

    updated = list(transactions)
    for date_str, indices in candidate_indices_by_date.items():
        if len(indices) != 2:
            continue
        for i in indices:
            d, bank, amount, tid, notes, _ = updated[i]
            updated[i] = (d, bank, amount, tid, notes, CAB_RESULT)

    return updated


def fetch_sheet_history() -> list[dict]:
    resp = requests.get(GAS_URL, params={"token": GAS_TOKEN}, timeout=30)
    resp.raise_for_status()
    data = resp.json()
    if data.get("status") != "ok":
        raise RuntimeError(f"Sheet fetch failed: {data.get('message')}")
    return data["rows"]


def build_lookup(history_rows: list[dict]):
    """
    Group historical rows by normalized notes text, then take a majority vote
    per key instead of blindly trusting whichever row happened to be last.

    A single normalized key (e.g. "SWIGGY") can appear across many rows -
    most may still be blank/uncategorized, and if only one row happens to
    have a (possibly mistaken) categorization, a naive "last write wins" dict
    would silently treat that one outlier as ground truth for every future
    match. Majority vote is more robust, and conflicts (>1 distinct
    categorization for the same key) get reported back so you can go fix the
    sheet at the source rather than have this script quietly propagate bad data.

    Returns (exact dict mapping norm -> (item, type, category, support_count),
    fuzzy pool list, conflicts list). `support_count` is how many historical
    rows agreed on that categorization - a match backed by 1 row is much
    less trustworthy than one backed by 5, even though both are "exact"
    string matches, so this gets threaded through to the output as the
    match score instead of a flat 100.
    """
    grouped: dict[str, list[tuple]] = {}

    for r in history_rows:
        notes = str(r.get("notes") or "").strip()
        if not notes:
            continue

        item, typ, category = r.get("item", ""), r.get("type", ""), r.get("category", "")
        if not (item or typ or category):
            continue

        norm = normalize(notes)
        if not norm:
            continue

        grouped.setdefault(norm, []).append((item, typ, category))

    exact = {}
    pool = []
    conflicts = []

    for norm, entries in grouped.items():
        counts = Counter(entries)
        top_entry, top_count = counts.most_common(1)[0]

        if len(counts) > 1:
            conflicts.append((norm, dict(counts)))

        exact[norm] = (*top_entry, top_count)
        for distinct_entry in counts:
            pool.append((norm, *distinct_entry))

    return exact, pool, conflicts


def categorize_transaction(
    date_str: str, bank: str, amount: float, notes: str,
    exact: dict, pool: list, choices: list, threshold: int,
):
    norm = normalize(notes)

    if norm in exact:
        # exact[norm] is already the majority-voted categorization for this
        # normalized key (see build_lookup) - with only 1 historical row
        # there's nothing to vote on, so it's just used directly. `support`
        # is carried through as the score so you can still see how many
        # historical rows backed this pick.
        item, typ, category, support = exact[norm]
        return item, typ, category, "exact", support

    if choices:
        result = process.extractOne(norm, choices, scorer=fuzz.token_set_ratio)
        if result and result[1] >= threshold:
            _, score, idx = result
            _, item, typ, category = pool[idx]
            return item, typ, category, "fuzzy", round(score, 1)

    # No history match - try hand-written fallback rules (see rules.py).
    rule_result = apply_rules(date_str, bank, amount, notes)
    if rule_result is not None:
        item, typ, category = rule_result
        return item, typ, category, "rule", None

    return "", "", "", "none", None


def build_payload(transactions: list[tuple], exact: dict, pool: list, choices: list):
    stats = {"exact": 0, "fuzzy": 0, "rule": 0, "none": 0}
    payload = []

    for date_str, bank, amount, tid, notes, forced_category in transactions:
        if forced_category is not None:
            item, typ, category = forced_category
            match_type, score = "rule", None
        else:
            item, typ, category, match_type, score = categorize_transaction(
                date_str, bank, amount, notes, exact, pool, choices, THRESHOLD
            )
        stats[match_type] += 1

        d = datetime.strptime(date_str, "%m/%d/%Y")

        payload.append({
            "date": d.isoformat(),
            "bank": bank,
            "expenses": amount,
            "item": item,
            "type": typ,
            "category": category,
            "notes": notes,
            "_match_type": match_type,
            "_match_score": score,
        })

    return payload, stats


def write_preview_csv(payload: list[dict], path: str = None):
    if path is None:
        path = os.path.join(IO_OUTPUT_DIR, "preview.csv")
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow([
            "Date", "Bank", "Expenses", "Item", "Type", "Category",
            "Transaction Notes", "Match_Type", "Match_Score"
        ])
        for txn in payload:
            writer.writerow([
                txn["date"][:10], txn["bank"], txn["expenses"], txn["item"],
                txn["type"], txn["category"], txn["notes"],
                txn["_match_type"], txn["_match_score"]
            ])
    print(f"[DONE] Wrote {path}")


def push_to_sheet(payload: list[dict]):
    # Strip internal debug fields before sending
    clean_payload = [
        {k: v for k, v in txn.items() if not k.startswith("_")}
        for txn in payload
    ]

    resp = requests.post(
        GAS_URL,
        json={"token": GAS_TOKEN, "transactions": clean_payload},
        timeout=60,
    )
    resp.raise_for_status()
    result = resp.json()
    if result.get("status") != "ok":
        raise RuntimeError(f"Sheet write failed: {result.get('message')}")
    return result


def main():
    dry_run = "--dry-run" in sys.argv[1:]

    if not GAS_URL or not GAS_TOKEN:
        print("[ERROR] Set GAS_WEB_APP_URL and GAS_TOKEN in .env")
        sys.exit(1)

    transactions = gather_transactions()
    if not transactions:
        print("[ERROR] No statement files found (sbi.pdf/sbi.xlsx/hdfc.xls).")
        sys.exit(1)
    print(f"[INFO] Extracted {len(transactions)} transactions")

    transactions = apply_date_adjustments(transactions)
    transactions = apply_cab_commute_rule(transactions)

    print("[INFO] Fetching existing sheet history for categorization...")
    history_rows = fetch_sheet_history()
    exact, pool, conflicts = build_lookup(history_rows)
    choices = [entry[0] for entry in pool]
    print(f"[INFO] Loaded {len(pool)} categorized history rows")

    if conflicts:
        print(f"[WARN] {len(conflicts)} normalized note(s) have conflicting historical categorizations "
              f"(majority vote used, but the sheet likely has a typo/mistake worth fixing):")
        for norm, counts in conflicts[:10]:
            print(f"         '{norm}': {counts}")
        if len(conflicts) > 10:
            print(f"         ...and {len(conflicts) - 10} more")

    payload, stats = build_payload(transactions, exact, pool, choices)
    print(f"[STATS] exact={stats['exact']} fuzzy={stats['fuzzy']} rule={stats['rule']} none={stats['none']}")

    if dry_run:
        write_preview_csv(payload)
        return

    print(f"[INFO] Sending {len(payload)} transactions to sheet...")
    result = push_to_sheet(payload)
    print(f"[DONE] Added {result['added']} rows, skipped {result['skipped']} duplicates")


if __name__ == "__main__":
    main()
