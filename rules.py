"""
Hand-written categorization rules that don't depend on historical sheet data.

These run only as a FALLBACK, after history-based exact/fuzzy matching has
already been tried and found nothing (see main.py: categorize_transaction).
The idea is that a specific match against your own past categorizations is
always more trustworthy than a blind heuristic on amount/date, so rules here
only get a chance to fire on transactions that would otherwise be left blank.

Each rule is a function (date_str, bank, amount, notes) -> (item, type, category) | None.
Return None if the rule doesn't apply. Rules are tried in order in RULES below;
the first match wins.
"""

from datetime import datetime, timedelta

# =====================================================================
# COMMUTE CAB RULE
#
# Daily commute cab guess: a debit (positive amount, since debits are
# positive under this project's sign convention) between Rs 60-120 on a
# weekday is assumed to be a to/from-office cab ride - but ONLY when
# there are exactly 2 such candidates on the same day (the to-office leg
# and the from-office leg). 1 match that day is probably something else
# that happened to land in the same price range; 3+ means the range is
# too loose for that particular day to trust blindly.
#
# This can't be a normal single-transaction RULES entry like the others
# below, because "exactly 2 on the same day" requires seeing every
# transaction for that day at once. That day-grouping logic lives in
# main.py's apply_cab_commute_rule(), which calls is_cab_candidate() below
# to find candidates and only applies CAB_RESULT when a day has exactly 2.
# =====================================================================

CAB_WEEKDAY_MIN_AMOUNT = 60
CAB_WEEKDAY_MAX_AMOUNT = 120
CAB_RESULT = ("auto", "Travel", "Short Term")


def is_cab_candidate(date_str: str, bank: str, amount: float) -> bool:
    """Deliberately does NOT look at the transaction notes/merchant text -
    it's a pure amount+date heuristic, since cab aggregator UPI handles
    vary too much to pattern-match reliably."""
    if amount is None or amount < CAB_WEEKDAY_MIN_AMOUNT or amount > CAB_WEEKDAY_MAX_AMOUNT:
        return False

    date_obj = datetime.strptime(date_str, "%m/%d/%Y")
    return date_obj.weekday() < 5  # Mon=0 ... Fri=4


# =====================================================================
# PAYCHECK RE-FILING RULE
#
# Salary lands within the last few working days of the month (usually the
# last working day, but can land a day or two earlier around a holiday) as
# an HDFC transaction whose note is nothing but a 10-digit reference number
# - no merchant text, so normalize() strips it down to an empty string and
# it can never exact/fuzzy-match against history. For bookkeeping simplicity
# these get filed under the 1st of the FOLLOWING month rather than their
# actual deposit date, and auto-categorized as a paycheck.
#
# This rule has two effects, both gated on the same detection logic
# (is_paycheck_deposit_note + is_within_last_working_days):
#   1. paycheck_refile_date()       -> shifts the transaction's date
#   2. paycheck_categorization_rule -> fills in Item/Type/Category
# main.py calls (1) on every transaction BEFORE categorization (since the
# date affects the Weekend flag, dedup key, and sheet sort order), and (2)
# is registered in RULES below like any other fallback categorization rule.
# =====================================================================

def is_paycheck_deposit_note(bank: str, notes: str) -> bool:
    """HDFC transaction whose note is purely a 10-digit reference number."""
    stripped = (notes or "").strip()
    return bank == "HDFC" and stripped.isdigit() and len(stripped) == 10


PAYCHECK_LOOKBACK_WORKING_DAYS = 3  # W (last working day), W-1, W-2


def last_working_days_of_month(year: int, month: int, count: int) -> list:
    """The last `count` weekdays (Mon-Fri) on or before the last calendar day
    of the given month, i.e. W, W-1, W-2, ... - skipping weekends. This
    doesn't know about bank holidays specifically, but salary can land a
    couple of working days early around a holiday, so checking a small
    trailing window is more robust than requiring an exact date match."""
    if month == 12:
        next_month_first = datetime(year + 1, 1, 1)
    else:
        next_month_first = datetime(year, month + 1, 1)

    days = []
    cursor = next_month_first - timedelta(days=1)
    while len(days) < count:
        if cursor.weekday() < 5:  # Mon-Fri
            days.append(cursor)
        cursor -= timedelta(days=1)
    return days


def is_within_last_working_days(date_obj: datetime, count: int = PAYCHECK_LOOKBACK_WORKING_DAYS) -> bool:
    window = last_working_days_of_month(date_obj.year, date_obj.month, count)
    return date_obj.date() in {d.date() for d in window}


def first_of_next_month(date_obj: datetime) -> datetime:
    if date_obj.month == 12:
        return datetime(date_obj.year + 1, 1, 1)
    return datetime(date_obj.year, date_obj.month + 1, 1)


def paycheck_refile_date(date_str: str, bank: str, notes: str):
    """Return the shifted (%m/%d/%Y) date string if this transaction should
    be re-filed under next month's 1st, else None."""
    if not is_paycheck_deposit_note(bank, notes):
        return None

    date_obj = datetime.strptime(date_str, "%m/%d/%Y")
    if not is_within_last_working_days(date_obj):
        return None

    return first_of_next_month(date_obj).strftime("%m/%d/%Y")


def paycheck_categorization_rule(date_str: str, bank: str, amount: float, notes: str):
    """Same detection as paycheck_refile_date, exposed as a normal RULES entry."""
    if not is_paycheck_deposit_note(bank, notes):
        return None

    date_obj = datetime.strptime(date_str, "%m/%d/%Y")
    if not is_within_last_working_days(date_obj):
        return None

    return ("paycheck", "Paycheck", "Mid Term")


# =====================================================================
# MERCHANT KEYWORD RULES
#
# Some merchants show up under wildly different note formats depending on
# the transaction channel (UPI intent vs POS card swipe vs aggregator
# payout) - e.g. "PAY*SWIGGY", "SWIGGY LIMITED", "WWW SWIGGY IN", or
# routed through "BUNDL TECHNOLOGIES" (Swiggy's registered payment
# entity). Even fuzzy history matching can miss these when history doesn't
# happen to contain a similar-enough note. For merchants you know by heart,
# a plain case-insensitive substring check on the raw note is simpler and
# more reliable than fuzzy matching. Runs BEFORE cab_weekday_rule so a
# Swiggy order that happens to land in the Rs 60-120 range doesn't get
# mis-tagged as a cab ride.
# =====================================================================

MERCHANT_KEYWORDS = {
    "SWIGGY": ("food", "Food", "Short Term"),
    "BUNDL": ("food", "Food", "Short Term"),  # Bundl Technologies = Swiggy's payment entity
}


def merchant_keyword_rule(date_str: str, bank: str, amount: float, notes: str):
    notes_upper = (notes or "").upper()
    for keyword, result in MERCHANT_KEYWORDS.items():
        if keyword in notes_upper:
            return result
    return None


# Ordered list of fallback rules. Add new rules here; first match wins.
# Note: the cab commute rule is NOT here - it needs day-level context
# (see is_cab_candidate above), so it's applied separately in main.py.
RULES = [
    paycheck_categorization_rule,
    merchant_keyword_rule,
]


def apply_rules(date_str: str, bank: str, amount: float, notes: str):
    """Try each rule in order, return (item, type, category) from the first match, else None."""
    for rule in RULES:
        result = rule(date_str, bank, amount, notes)
        if result is not None:
            return result
    return None
