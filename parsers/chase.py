import argparse
import re
from pathlib import Path

import pandas as pd
import pdfplumber

from parsers.common import (
    DEFAULT_OUTPUT,
    add_validation_to_rows,
    categorize_transaction,
    full_transaction_date,
    money_to_float,
    save_transactions,
    validation_result,
)

DEFAULT_PDF = "/Users/sandeepmalkanoor/Downloads/6F713309-A518-4C81-8ADB-D20394B51B24-list.pdf"

CHASE_TRANSACTION_RE = re.compile(
    r"^(?P<date>\d{2}/\d{2})\s+(?P<description>.+?)\s+\$?(?P<amount>-?\d{1,3}(?:,\d{3})*\.\d{2})$"
)


def clean_desc(text):
    text = re.sub(r"\b(?=[A-Z0-9]*\d)[A-Z0-9]{8,}\b", "", text)
    text = re.sub(r"\s+", " ", text).strip()
    return text


def normalized(text):
    return re.sub(r"\s+", "", text).upper()


def is_purchase_header(line):
    compact = normalized(line)
    return "TRANSACTIONMERCHANTNAMEORTRANSACTIONDESCRIPTION$AMOUNT" in compact


def is_purchase_section_end(line):
    compact = normalized(line)
    return any(
        marker in compact
        for marker in [
            "TOTALSCHARGEDIN",
            "TOTALSYEAR-TO-DATE",
            "TOTALFEESCHARGED",
            "TOTALINTERESTCHARGED",
            "YEAR-TO-DATETOTALS",
            "YOURANNUALPERCENTAGERATE",
            "ANNUALBALANCE",
            "BALANCETYPE",
        ]
    )


def parse_transaction_line(line, page_num, source_file, statement_text):
    match = CHASE_TRANSACTION_RE.match(line)
    if not match:
        return None

    amount = match.group("amount").replace(",", "")

    description = clean_desc(match.group("description"))

    return {
        "Card": "Chase",
        "Transaction Date": full_transaction_date(match.group("date"), statement_text),
        "Merchant / Description": description,
        "Merchant Category": categorize_transaction(description),
        "Amount": float(amount),
        "Source File": source_file,
        "Page": page_num,
    }


def extract_transactions(pdf_path, debug=False):
    transactions = []
    source_file = Path(pdf_path).name

    with pdfplumber.open(pdf_path) as pdf:
        statement_text = "\n".join(page.extract_text() or "" for page in pdf.pages[:2])

        for page_num, page in enumerate(pdf.pages, start=1):
            text = page.extract_text() or ""
            lines = [line.strip() for line in text.split("\n") if line.strip()]
            in_purchases = False

            for index, line in enumerate(lines):
                if line == "Date of" and index + 1 < len(lines) and is_purchase_header(lines[index + 1]):
                    in_purchases = True
                    if debug:
                        print(f"\n--- Page {page_num}: Chase purchase section found ---")
                        print(line)
                        print(lines[index + 1])
                    continue

                if is_purchase_header(line):
                    if in_purchases:
                        continue
                    in_purchases = True
                    if debug:
                        print(f"\n--- Page {page_num}: Chase purchase section found ---")
                        print(line)
                    continue

                if in_purchases and is_purchase_section_end(line):
                    if debug:
                        print(f"--- Page {page_num}: Chase purchase section ended at: {line} ---")
                    in_purchases = False
                    continue

                if not in_purchases or line == "Date of":
                    continue

                if debug:
                    print(line)

                row = parse_transaction_line(line, page_num, source_file, statement_text)
                if row:
                    transactions.append(row)
                    if debug:
                        print(f"PARSED: {row}")

    return transactions


def get_statement_purchase_total(pdf_path):
    with pdfplumber.open(pdf_path) as pdf:
        text = "\n".join(page.extract_text() or "" for page in pdf.pages[:2])

    match = re.search(r"Purchases\s+\+?\$?([\d,]+\.\d{2})", text, re.IGNORECASE)
    if not match:
        return None
    return money_to_float(match.group(1))


def validate_transactions(pdf_path, transactions):
    return validation_result(get_statement_purchase_total(pdf_path), transactions)


def main():
    parser = argparse.ArgumentParser(description="Extract Chase credit card transactions from a PDF.")
    parser.add_argument("--pdf", default=DEFAULT_PDF, help="Path to the Chase statement PDF.")
    parser.add_argument("--output", default=DEFAULT_OUTPUT, help="Path to save the Excel file.")
    parser.add_argument("--debug", action="store_true", help="Print extracted PDF lines and parsed rows.")
    args = parser.parse_args()

    transactions = extract_transactions(args.pdf, debug=args.debug)
    validation = validate_transactions(args.pdf, transactions)
    add_validation_to_rows(transactions, validation)
    df = save_transactions(transactions, args.output)

    print(f"Extracted {len(df)} Chase purchase transactions")
    print(
        f"Validation: {validation['Validation']} "
        f"(statement={validation['Statement Total']}, extracted={validation['Extracted Total']})"
    )
    print(f"Saved to {args.output}")
    print(df.to_string(index=False))


if __name__ == "__main__":
    main()
