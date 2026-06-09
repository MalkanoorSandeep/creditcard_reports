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

DEFAULT_PDF = "/Users/sandeepmalkanoor/Downloads/April-2026.pdf"
TRANSACTION_COLUMN_RIGHT = 405

DATE_RE = re.compile(r"^\d{2}/\d{2}\b")
AMOUNT_RE = re.compile(r"\$?-?\d{1,3}(?:,\d{3})*\.\d{2}")

CATEGORIES = [
    "Merchandise",
    "Supermarkets",
    "Restaurants",
    "Services",
    "Travel",
    "Gasoline",
    "Automotive",
    "Medical",
    "Entertainment",
]


def clean_desc(text):
    text = re.sub(r"APPLE PAY ENDING IN \d+", "", text)
    text = re.sub(r"\b(?=[A-Z0-9]*\d)[A-Z0-9]{8,}\b", "", text)
    text = re.sub(r"\s+", " ", text).strip()
    return text


def normalized(text):
    return re.sub(r"\s+", "", text).upper()


def is_purchase_header(line):
    compact = normalized(line)
    return "DATEPURCHASES" in compact and "MERCHANTCATEGORY" in compact and "AMOUNT" in compact


def is_purchase_section_end(line):
    compact = normalized(line)
    return any(
        marker in compact
        for marker in [
            "FEESANDINTERESTCHARGED",
            "INTERESTCHARGED",
            "PREVIOUSBALANCE",
            "TOTALFEES",
            "INTERESTCHARGECALCULATION",
            "CONTINUEDONNEXTPAGE",
        ]
    )


def parse_block(block, page_num, source_file, statement_text):
    full = " ".join(block)
    date = full[:5]

    amounts = AMOUNT_RE.findall(full)
    if not amounts:
        return None

    amount = amounts[-1].replace("$", "").replace(",", "")
    body = full[5:].replace(amounts[-1], "").strip()

    category = ""
    for cat in CATEGORIES:
        if cat in body:
            category = cat
            body = body.replace(cat, "").strip()
            break

    description = clean_desc(body)

    return {
        "Card": "Discover",
        "Transaction Date": full_transaction_date(date, statement_text),
        "Merchant / Description": description,
        "Merchant Category": categorize_transaction(description, category),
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
            transaction_column = page.crop((0, 0, TRANSACTION_COLUMN_RIGHT, page.height))
            text = transaction_column.extract_text() or ""
            lines = [line.strip() for line in text.split("\n") if line.strip()]

            in_purchases = False
            current_block = []

            for line in lines:
                if is_purchase_header(line):
                    in_purchases = True
                    if debug:
                        print(f"\n--- Page {page_num}: Discover purchase section found ---")
                        print(line)
                    continue

                if in_purchases and is_purchase_section_end(line):
                    if current_block:
                        row = parse_block(current_block, page_num, source_file, statement_text)
                        if row:
                            transactions.append(row)
                            if debug:
                                print(f"PARSED: {row}")
                        current_block = []
                    if debug:
                        print(f"--- Page {page_num}: Discover purchase section ended at: {line} ---")
                    in_purchases = False
                    continue

                if not in_purchases:
                    continue

                if debug:
                    print(line)

                if DATE_RE.match(line):
                    if current_block:
                        row = parse_block(current_block, page_num, source_file, statement_text)
                        if row:
                            transactions.append(row)
                            if debug:
                                print(f"PARSED: {row}")
                    current_block = [line]
                elif current_block:
                    current_block.append(line)

            if current_block:
                row = parse_block(current_block, page_num, source_file, statement_text)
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
    parser = argparse.ArgumentParser(description="Extract Discover credit card transactions from a PDF.")
    parser.add_argument("--pdf", default=DEFAULT_PDF, help="Path to the Discover statement PDF.")
    parser.add_argument("--output", default=DEFAULT_OUTPUT, help="Path to save the Excel file.")
    parser.add_argument("--debug", action="store_true", help="Print extracted PDF lines and parsed rows.")
    args = parser.parse_args()

    transactions = extract_transactions(args.pdf, debug=args.debug)
    validation = validate_transactions(args.pdf, transactions)
    add_validation_to_rows(transactions, validation)
    df = save_transactions(transactions, args.output)

    print(f"Extracted {len(df)} Discover purchase transactions")
    print(
        f"Validation: {validation['Validation']} "
        f"(statement={validation['Statement Total']}, extracted={validation['Extracted Total']})"
    )
    print(f"Saved to {args.output}")
    print(df.to_string(index=False))


if __name__ == "__main__":
    main()
