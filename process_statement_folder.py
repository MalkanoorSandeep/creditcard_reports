import argparse
from pathlib import Path

import pandas as pd

from parsers.common import DEFAULT_INPUT_DIR, DEFAULT_OUTPUT, add_validation_to_rows
from process_single_pdf import detect_card, load_card_module


COLUMNS = [
    "Card",
    "Transaction Date",
    "Merchant / Description",
    "Merchant Category",
    "Amount",
    "Source File",
    "Page",
    "Statement Total",
    "Extracted Total",
    "Validation",
]


def existing_source_files(output_path):
    if not Path(output_path).exists():
        return set()

    existing_df = pd.read_excel(output_path)
    if "Source File" not in existing_df.columns:
        return set()

    return set(existing_df["Source File"].dropna().astype(str))


def append_transactions(transactions, output_path):
    Path(output_path).parent.mkdir(parents=True, exist_ok=True)
    new_df = pd.DataFrame(transactions, columns=COLUMNS)

    if Path(output_path).exists():
        existing_df = pd.read_excel(output_path)
        final_df = pd.concat([existing_df, new_df], ignore_index=True)
    else:
        final_df = new_df

    final_df.to_excel(output_path, index=False)
    return new_df


def process_folder(input_dir, output_path, debug=False, force=False):
    input_path = Path(input_dir)
    input_path.mkdir(parents=True, exist_ok=True)

    pdf_files = sorted(input_path.glob("*.pdf"))
    processed_files = existing_source_files(output_path)
    all_transactions = []
    skipped_files = []
    failed_files = []

    for pdf_file in pdf_files:
        if not force and pdf_file.name in processed_files:
            skipped_files.append(pdf_file.name)
            continue

        try:
            card_name = detect_card(str(pdf_file))
            if not card_name:
                failed_files.append((pdf_file.name, "Could not detect card type"))
                continue

            card_module = load_card_module(card_name)
            transactions = card_module.extract_transactions(str(pdf_file), debug=debug)
            validation = card_module.validate_transactions(str(pdf_file), transactions)
            add_validation_to_rows(transactions, validation)
            all_transactions.extend(transactions)
            print(
                f"{pdf_file.name}: {card_name} - extracted {len(transactions)} transactions - "
                f"validation {validation['Validation']} "
                f"(statement={validation['Statement Total']}, extracted={validation['Extracted Total']})"
            )
        except Exception as exc:
            failed_files.append((pdf_file.name, str(exc)))

    if all_transactions:
        new_df = append_transactions(all_transactions, output_path)
    else:
        new_df = pd.DataFrame(columns=COLUMNS)

    return {
        "found": len(pdf_files),
        "appended": len(new_df),
        "skipped": skipped_files,
        "failed": failed_files,
    }


def main():
    parser = argparse.ArgumentParser(description="Process every credit card PDF in a folder.")
    parser.add_argument("--input", default=DEFAULT_INPUT_DIR, help="Folder containing credit card PDFs.")
    parser.add_argument("--output", default=DEFAULT_OUTPUT, help="Excel file to append transactions into.")
    parser.add_argument("--debug", action="store_true", help="Print extracted PDF lines and parsed rows.")
    parser.add_argument("--force", action="store_true", help="Reprocess PDFs even if their Source File is already in Excel.")
    args = parser.parse_args()

    result = process_folder(args.input, args.output, debug=args.debug, force=args.force)

    print(f"Input folder: {args.input}")
    print(f"Output file: {args.output}")
    print(f"PDF files found: {result['found']}")
    print(f"New transactions appended: {result['appended']}")

    if result["skipped"]:
        print("Skipped already processed files:")
        for file_name in result["skipped"]:
            print(f"- {file_name}")

    if result["failed"]:
        print("Files not processed:")
        for file_name, reason in result["failed"]:
            print(f"- {file_name}: {reason}")


if __name__ == "__main__":
    main()
