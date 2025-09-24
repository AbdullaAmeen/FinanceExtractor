import pdfplumber
import csv
import re
import hashlib
from datetime import datetime

# ===== CONFIG =====
PDF_PATH = "sbi.pdf"        # Path to your SBI statement
PDF_PASSWORD = ""      # PDF password
OUTPUT_FILE = "transactions_output.csv"  # Output file path
# ==================

def string_to_numeric_hash(s: str) -> int:
    # Generate SHA-256 hash
    hash_obj = hashlib.sha256(s.encode('utf-8')).digest()
    # Take first 8 bytes (64 bits) for a fixed-size integer
    return int.from_bytes(hash_obj[:8], 'big')

def parse_sbi_pdf(pdf_path, pdf_password, output_csv):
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
                        print(f"  [SKIP] Could not parse date: '{date_only}'")
                        continue

                    # Extract description string
                    description = " ".join(row[1].split())

                    # Extract everything after "TRANSFER FROM/TO ###### -"
                    desc_match = re.search(r"TRANSFER (?:FROM|TO) \d+ -\s*(.*)", description, flags=re.IGNORECASE)
                    cleaned_desc = desc_match.group(1).strip() if desc_match else description

                    # Further clean for hashing: remove all digits/special chars, keep alphabets only, to lowercase
                    hash_input = re.sub(r'[^a-zA-Z]+', '', cleaned_desc).lower()

                    # Convert the cleaned hash_input to a unique numeric hash id
                    tid = string_to_numeric_hash(hash_input)

                    # Get debit/credit directly by column index
                    debit_str = row[3].strip() if row[3] else ""
                    credit_str = row[4].strip() if row[4] else ""

                    amount = None
                    if debit_str and debit_str != "-":
                        amount = float(debit_str.replace(",", ""))
                    elif credit_str and credit_str != "-":
                        amount = -float(credit_str.replace(",", ""))

                    if amount is None:
                        print(f"  [SKIP] No debit or credit found in row")
                        continue

                    transactions.append((txn_date, amount, tid, cleaned_desc))

    # Save to CSV
    with open(output_csv, "w", newline="") as csvfile:
        writer = csv.writer(csvfile)
        writer.writerow(["Date", "Amount", "tid", "details"])
        writer.writerows(transactions)

    print(f"\n=== CSV file generated: {output_csv} ===")

if __name__ == "__main__":
    parse_sbi_pdf(PDF_PATH, PDF_PASSWORD, OUTPUT_FILE)
