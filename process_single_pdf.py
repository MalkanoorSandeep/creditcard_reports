import argparse
import importlib
import re

import pdfplumber

from parsers.common import DEFAULT_OUTPUT, add_validation_to_rows

CARD_MODULES = {
    "amex": "parsers.amex",
    "chase": "parsers.chase",
    "discover": "parsers.discover",
}


def normalized(text):
    return re.sub(r"\s+", "", text).upper()


def read_pdf_sample(pdf_path, max_pages=3):
    text_parts = []
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages[:max_pages]:
            text_parts.append(page.extract_text() or "")
    return "\n".join(text_parts)


def detect_card(pdf_path):
    sample = read_pdf_sample(pdf_path)
    compact = normalized(sample)

    if "AMERICANEXPRESS" in compact or "NEWCHARGESDETAILS" in compact:
        return "amex"

    if "DISCOVERIT" in compact or "DATEPURCHASESMERCHANTCATEGORYAMOUNT" in compact:
        return "discover"

    if "TRANSACTIONMERCHANTNAMEORTRANSACTIONDESCRIPTION$AMOUNT" in compact:
        return "chase"

    return None


def load_card_module(card_name):
    module_name = CARD_MODULES.get(card_name)
    if not module_name:
        available = ", ".join(sorted(CARD_MODULES))
        raise ValueError(f"No parser exists yet for '{card_name}'. Available cards: {available}")
    return importlib.import_module(module_name)


def main():
    parser = argparse.ArgumentParser(description="Run the correct credit card parser for a statement PDF.")
    parser.add_argument("pdf", help="Path to the credit card statement PDF.")
    parser.add_argument(
        "--card",
        choices=sorted(CARD_MODULES),
        help="Force a card parser. If omitted, the script auto-detects the card.",
    )
    parser.add_argument("--output", help="Path to save the Excel file.")
    parser.add_argument("--debug", action="store_true", help="Print extracted PDF lines and parsed rows.")
    args = parser.parse_args()

    card_name = args.card or detect_card(args.pdf)
    if not card_name:
        available = ", ".join(sorted(CARD_MODULES))
        raise SystemExit(f"Could not detect card type. Try --card with one of: {available}")

    card_module = load_card_module(card_name)
    output_path = args.output or DEFAULT_OUTPUT

    transactions = card_module.extract_transactions(args.pdf, debug=args.debug)
    validation = card_module.validate_transactions(args.pdf, transactions)
    add_validation_to_rows(transactions, validation)
    df = card_module.save_transactions(transactions, output_path)

    print(f"Detected card: {card_name}")
    print(f"Extracted {len(df)} transactions")
    print(
        f"Validation: {validation['Validation']} "
        f"(statement={validation['Statement Total']}, extracted={validation['Extracted Total']})"
    )
    print(f"Saved to {output_path}")
    print(df.to_string(index=False))


if __name__ == "__main__":
    main()
