from dotenv import load_dotenv
import os
import pdfplumber
import re
import hashlib
from datetime import datetime
import csv
import openpyxl
import sys
import xlrd


load_dotenv()

# ===== CONFIG =====
IO_INPUT_DIR = "IO/input"
IO_OUTPUT_DIR = "IO/output"

SBI_PDF_PATH = os.path.join(IO_INPUT_DIR, "sbi.pdf")      # Path to your SBI statement
SBI_XLSX_PATH = os.path.join(IO_INPUT_DIR, "sbi.xlsx")
PDF_PASSWORD = os.getenv("PASSWORD")      # set this in .env
SBI_XLSX_PASSWORD = os.getenv("SBI_XLSX_PASSWORD")  # set this in .env
HDFC_PATH = os.path.join(IO_INPUT_DIR, "hdfc.xls")        # Path to HDFC Excel statement
OUTPUT_FILE = os.path.join(IO_OUTPUT_DIR, "transactions_output.csv")   # Output file path
# ==================

def string_to_numeric_hash(s: str) -> int:
    """Generate a fixed numeric hash from a string (used for tid)."""
    hash_obj = hashlib.sha256(s.encode('utf-8')).digest()
    return int.from_bytes(hash_obj[:8], 'big')


def parse_hdfc_date(raw_date):
    for fmt in ("%d/%m/%y", "%d/%m/%Y", "%d-%m-%y", "%d-%m-%Y"):
        try:
            return datetime.strptime(raw_date, fmt)
        except:
            pass
    raise ValueError(f"Unknown HDFC date format: {raw_date}")


from datetime import datetime
import re
import io
import msoffcrypto
from openpyxl import load_workbook


def parse_sbi_xlsx(xlsx_path: str, password: str = None) -> list[tuple]:
    """
    Parse SBI XLSX statement and return list of transactions.
    Each transaction = (Date, Bank, Amount, tid, details)

    Format:
    Row 18 -> Header
    Rows 19+ -> Transactions
    Stop when a completely empty row is found
    """
    transactions = []

    try:
        wb = load_workbook(xlsx_path, data_only=True)
    except Exception:
        # File is likely password-protected (encrypted OLE container, not a plain zip)
        if not password:
            raise ValueError(f"'{xlsx_path}' appears to be password-protected; set PASSWORD in .env")

        with open(xlsx_path, "rb") as f:
            office_file = msoffcrypto.OfficeFile(f)
            office_file.load_key(password=password)
            decrypted = io.BytesIO()
            office_file.decrypt(decrypted)

        wb = load_workbook(decrypted, data_only=True)

    ws = wb.active

    START_ROW = 19  # transactions start below header

    for row in ws.iter_rows(min_row=START_ROW, values_only=True):
        date_cell, details, ref_no, debit, credit, balance = row

        # Stop when fully empty row encountered
        if not any(row):
            break

        if not date_cell:
            continue

        # ---- Date parsing ----
        try:
            if isinstance(date_cell, datetime):
                txn_date = f"{date_cell.month}/{date_cell.day}/{date_cell.year}"
            else:
                parsed_date = datetime.strptime(str(date_cell).strip(), "%d/%m/%Y")
                txn_date = f"{parsed_date.month}/{parsed_date.day}/{parsed_date.year}"
        except Exception:
            print(f"[SBI XLSX SKIP] Invalid date: {date_cell}")
            continue

        # ---- Description cleaning ----
        description = " ".join(str(details or "").split())

        desc_match = re.search(
            r"TRANSFER (?:FROM|TO) \d+ -\s*(.*)",
            description,
            flags=re.IGNORECASE
        )
        cleaned_desc = desc_match.group(1).strip() if desc_match else description

        hash_input = re.sub(r'[^a-zA-Z]+', '', cleaned_desc).lower()
        tid = string_to_numeric_hash(hash_input)

        # ---- Debit / Credit ----
        amount = None

        if debit:
            amount = float(str(debit).replace(",", ""))

        elif credit:
            amount = -float(str(credit).replace(",", ""))

        if amount is None:
            print(f"[SBI XLSX SKIP] No debit or credit found")
            continue

        transactions.append((txn_date, "SBI", amount, tid, cleaned_desc))

    return transactions


# ================= SBI PARSER =================
def parse_sbi_pdf(pdf_path: str, pdf_password: str) -> list[tuple]:
    """
    Parse SBI PDF statement and return list of transactions.
    Each transaction = (Date, Bank, Amount, tid, details)
    """
    transactions = []

    with pdfplumber.open(pdf_path, password=pdf_password) as pdf:
        for page_num, page in enumerate(pdf.pages, start=1):
            tables = page.extract_tables()
            for table in tables:
                for row_num, row in enumerate(table, start=1):
                    # Skip empty or malformed rows
                    if not row or len(row) < 6:
                        continue

                    # Skip header rows
                    if row[0].strip().lower().startswith("date"):
                        continue

                    # Extract date (first line only, ignore time)
                    raw_date_cell = row[0].strip()
                    date_only = raw_date_cell.split("\n")[0]
                    try:
                        parsed_date = datetime.strptime(date_only, "%d %b %Y")
                        txn_date = f"{parsed_date.month}/{parsed_date.day}/{parsed_date.year}"
                    except ValueError:
                        print(f"  [SBI SKIP] Could not parse date: '{date_only}'")
                        continue

                    # Extract description
                    description = " ".join(row[1].split())

                    # Clean description for hashing
                    desc_match = re.search(r"TRANSFER (?:FROM|TO) \d+ -\s*(.*)", description, flags=re.IGNORECASE)
                    cleaned_desc = desc_match.group(1).strip() if desc_match else description
                    hash_input = re.sub(r'[^a-zA-Z]+', '', cleaned_desc).lower()

                    tid = string_to_numeric_hash(hash_input)

                    # Extract debit/credit
                    debit_str = row[3].strip() if row[3] else ""
                    credit_str = row[4].strip() if row[4] else ""

                    amount = None
                    if debit_str and debit_str != "-":
                        amount = float(debit_str.replace(",", ""))
                    elif credit_str and credit_str != "-":
                        amount = -float(credit_str.replace(",", ""))

                    if amount is None:
                        print(f"  [SBI SKIP] No debit or credit found in row")
                        continue

                    transactions.append((txn_date, "SBI", amount, tid, cleaned_desc))

    return transactions


def parse_hdfc_excel(path: str) -> list[tuple]:
    """
    Parse HDFC statement from .xlsx (openpyxl) or .xls (xlrd 1.2.0)
    """
    ext = os.path.splitext(path)[1].lower()
    transactions = []

    rows = []

    # ---------- XLS (old Excel) ----------
    if ext == ".xls":
        book = xlrd.open_workbook(path)
        sheet = book.sheet_by_index(0)

        for r in range(sheet.nrows):
            rows.append(sheet.row_values(r))

    # ---------- XLSX (new Excel) ----------
    else:
        wb = openpyxl.load_workbook(path, data_only=True)
        sheet = wb.active
        for row in sheet.iter_rows(values_only=True):
            rows.append(row)

    # ---------- Process rows ----------
    for row in rows:
        if not row or not row[0]:
            continue

        raw_date = str(row[0]).strip()
        narration = str(row[1]).strip() if row[1] else ""
        withdrawal = row[4]
        deposit = row[5]

        # --- Date parsing ---
        try:
            parsed_date = parse_hdfc_date(raw_date)
            txn_date = f"{parsed_date.month}/{parsed_date.day}/{parsed_date.year}"
        except:
            continue

        # --- Normalize amounts ---
        amount = None
        if withdrawal not in (None, "", 0):
            amount = float(str(withdrawal).replace(",", "").replace("Dr","").strip())
        elif deposit not in (None, "", 0):
            amount = -float(str(deposit).replace(",", "").replace("Cr","").strip())

        if amount is None:
            continue

        cleaned_desc = " ".join(narration.split())
        hash_input = re.sub(r'[^a-zA-Z]+', '', cleaned_desc).lower()
        tid = string_to_numeric_hash(hash_input)

        transactions.append((txn_date, "HDFC", amount, tid, cleaned_desc))

    return transactions





# ================= WRITER =================
def write_transactions_to_csv(transactions: list[tuple], output_csv: str):
    """Write parsed transactions to a CSV file."""
    os.makedirs(os.path.dirname(output_csv), exist_ok=True)
    with open(output_csv, "w", newline="") as csvfile:
        writer = csv.writer(csvfile)
        writer.writerow(["Date", "Bank", "Amount", "tid", "details"])
        writer.writerows(transactions)

def merge_transactions(sbi_txns: list[tuple], hdfc_txns: list[tuple]) -> list[tuple]:
    """
    Merge and sort SBI + HDFC transactions.
    Sort by Date ascending, then Amount descending (higher first if same date).
    """
    def sort_key(txn):
        date_obj = datetime.strptime(txn[0], "%m/%d/%Y")
        return (date_obj, -abs(txn[2]))  # date asc, amount desc by absolute value

    merged = sbi_txns + hdfc_txns
    merged.sort(key=sort_key)
    return merged



if __name__ == "__main__":
    args = sys.argv[1:]  # get extra args

    sbi_txns, hdfc_txns = [], []

    # ---- SBI handling (PDF or XLSX, only one expected) ----
    if os.path.exists(SBI_PDF_PATH):
        print("[INFO] Parsing SBI PDF...")
        sbi_txns = parse_sbi_pdf(SBI_PDF_PATH, PDF_PASSWORD)

    elif os.path.exists(SBI_XLSX_PATH):
        print("[INFO] Parsing SBI XLSX...")
        sbi_txns = parse_sbi_xlsx(SBI_XLSX_PATH, SBI_XLSX_PASSWORD)

    # ---- HDFC handling ----
    if os.path.exists(HDFC_PATH):
        print("[INFO] Parsing HDFC XLSX...")
        hdfc_txns = parse_hdfc_excel(HDFC_PATH)

    # ---- CLI filtering ----
    if args:
        bank_arg = args[0].lower()

        if bank_arg == "sbi" and sbi_txns:
            out_path = os.path.join(IO_OUTPUT_DIR, "sbi_output.csv")
            write_transactions_to_csv(sbi_txns, out_path)
            print(f"=== SBI CSV file generated: {out_path} ===")

        elif bank_arg == "hdfc" and hdfc_txns:
            out_path = os.path.join(IO_OUTPUT_DIR, "hdfc_output.csv")
            write_transactions_to_csv(hdfc_txns, out_path)
            print(f"=== HDFC CSV file generated: {out_path} ===")

        else:
            print(f"[ERROR] Invalid argument or file not found: {bank_arg}")

    else:
        # ---- Default merge logic ----
        if sbi_txns and hdfc_txns:
            merged_txns = merge_transactions(sbi_txns, hdfc_txns)
            out_path = os.path.join(IO_OUTPUT_DIR, "merged_output.csv")
            write_transactions_to_csv(merged_txns, out_path)
            print(f"=== Merged CSV file generated: {out_path} ===")

        elif sbi_txns:
            out_path = os.path.join(IO_OUTPUT_DIR, "sbi_output.csv")
            write_transactions_to_csv(sbi_txns, out_path)
            print(f"=== SBI CSV file generated: {out_path} ===")

        elif hdfc_txns:
            out_path = os.path.join(IO_OUTPUT_DIR, "hdfc_output.csv")
            write_transactions_to_csv(hdfc_txns, out_path)
            print(f"=== HDFC CSV file generated: {out_path} ===")

        else:
            print("[ERROR] No statement files found.")

