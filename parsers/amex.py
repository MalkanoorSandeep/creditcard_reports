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

DEFAULT_PDF = "/Users/sandeepmalkanoor/Downloads/Apr_7_-_May_7_2026.pdf"

DATE_RE = re.compile(r"^\d{2}/\d{2}/\d{2}\b")
AMOUNT_RE = re.compile(r"\$?-?\d{1,3}(?:,\d{3})*\.\d{2}$")
TRANSACTION_RE = re.compile(
    r"^(?P<date>\d{2}/\d{2}/\d{2})\s+(?P<description>.+?)\s+\$?(?P<amount>-?\d{1,3}(?:,\d{3})*\.\d{2})$"
)


def normalized(text):
    return re.sub(r"\s+", "", text).upper()


def clean_desc(text):
    text = re.sub(r"\s+", " ", text).strip()
    return text


def is_new_charges_header(line):
    return normalized(line) in {"NEWCHARGES", "NEWCHARGESDETAILS"}


def is_transaction_table_header(line):
    return normalized(line) in {"DATEDESCRIPTIONAMOUNT", "AMOUNT"}


def is_continued_marker(line):
    compact = normalized(line)
    return compact in {"CONTINUEDONREVERSE", "CONTINUEDONNEXTPAGE"}


def is_new_charges_end(line):
    compact = normalized(line)
    return any(
        marker in compact
        for marker in [
            "FEES",
            "INTERESTCHARGED",
            "INTERESTCHARGECALCULATION",
            "TOTALFEESFORTHISPERIOD",
        ]
    )


def parse_transaction_block(block, page_num, source_file, statement_text):
    if not block:
        return None

    first_line = block[0]
    match = TRANSACTION_RE.match(first_line)
    if not match:
        return None

    description_parts = [match.group("description"), *block[1:]]
    amount = match.group("amount").replace(",", "")

    description = clean_desc(" ".join(description_parts))

    return {
        "Card": "Amex",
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
        statement_text = "\n".join(page.extract_text() or "" for page in pdf.pages[:4])

        for page_num, page in enumerate(pdf.pages, start=1):
            text = page.extract_text() or ""
            lines = [line.strip() for line in text.split("\n") if line.strip()]

            saw_new_charges = False
            in_new_charges = False
            current_block = []

            for line in lines:
                if is_new_charges_header(line):
                    saw_new_charges = True
                    if debug:
                        print(f"\n--- Page {page_num}: Amex new charges section found ---")
                        print(line)
                    continue

                if normalized(line) == "DETAILCONTINUED":
                    saw_new_charges = True
                    if debug:
                        print(f"\n--- Page {page_num}: Amex continued new charges section found ---")
                        print(line)
                    continue

                if saw_new_charges and is_transaction_table_header(line):
                    in_new_charges = True
                    if debug:
                        print(line)
                    continue

                if in_new_charges and is_new_charges_end(line):
                    if current_block:
                        row = parse_transaction_block(current_block, page_num, source_file, statement_text)
                        if row:
                            transactions.append(row)
                            if debug:
                                print(f"PARSED: {row}")
                        current_block = []
                    if debug:
                        print(f"--- Page {page_num}: Amex new charges section ended at: {line} ---")
                    in_new_charges = False
                    saw_new_charges = False
                    continue

                if not in_new_charges:
                    continue

                if is_continued_marker(line):
                    continue

                if debug:
                    print(line)

                if DATE_RE.match(line) and AMOUNT_RE.search(line):
                    if current_block:
                        row = parse_transaction_block(current_block, page_num, source_file, statement_text)
                        if row:
                            transactions.append(row)
                            if debug:
                                print(f"PARSED: {row}")
                    current_block = [line]
                elif current_block:
                    current_block.append(line)

            if current_block:
                row = parse_transaction_block(current_block, page_num, source_file, statement_text)
                if row:
                    transactions.append(row)
                    if debug:
                        print(f"PARSED: {row}")

    return transactions


def get_statement_purchase_total(pdf_path):
    with pdfplumber.open(pdf_path) as pdf:
        text = "\n".join(page.extract_text() or "" for page in pdf.pages[:4])

    match = re.search(r"Total\s+New\s+Charges\s+\$?([\d,]+\.\d{2})", text, re.IGNORECASE)
    if not match:
        return None
    return money_to_float(match.group(1))


def validate_transactions(pdf_path, transactions):
    return validation_result(get_statement_purchase_total(pdf_path), transactions)


def main():
    parser = argparse.ArgumentParser(description="Extract Amex credit card transactions from a PDF.")
    parser.add_argument("--pdf", default=DEFAULT_PDF, help="Path to the Amex statement PDF.")
    parser.add_argument("--output", default=DEFAULT_OUTPUT, help="Path to save the Excel file.")
    parser.add_argument("--debug", action="store_true", help="Print extracted PDF lines and parsed rows.")
    args = parser.parse_args()

    transactions = extract_transactions(args.pdf, debug=args.debug)
    validation = validate_transactions(args.pdf, transactions)
    add_validation_to_rows(transactions, validation)
    df = save_transactions(transactions, args.output)

    print(f"Extracted {len(df)} Amex purchase transactions")
    print(
        f"Validation: {validation['Validation']} "
        f"(statement={validation['Statement Total']}, extracted={validation['Extracted Total']})"
    )
    print(f"Saved to {args.output}")
    print(df.to_string(index=False))


if __name__ == "__main__":
    main()
