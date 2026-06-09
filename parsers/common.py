from pathlib import Path
import csv
import fnmatch
import re
from functools import lru_cache
from datetime import date

import pandas as pd


PROJECT_ROOT = Path(__file__).resolve().parents[1]
DEFAULT_INPUT_DIR = PROJECT_ROOT / "input_pdfs"
DEFAULT_OUTPUT = PROJECT_ROOT / "output" / "credit_card_transactions.xlsx"
DEFAULT_CATEGORY_RULES = PROJECT_ROOT / "default_category_rules.csv"
USER_CATEGORY_RULES = PROJECT_ROOT / "category_rules.csv"

VALIDATION_COLUMNS = [
    "Statement Total",
    "Extracted Total",
    "Validation",
]


def money_to_float(value):
    return float(str(value).replace("$", "").replace(",", "").replace("+", "").strip())


def normalize_year(year):
    year = int(year)
    return 2000 + year if year < 100 else year


def make_date(month, day, year):
    return date(normalize_year(year), int(month), int(day))


def parse_statement_period(statement_text):
    patterns = [
        r"(\d{2})/(\d{2})/(\d{4})\s*-\s*(\d{2})/(\d{2})/(\d{4})",
        r"(\d{2})/(\d{2})/(\d{2})\s*-\s*(\d{2})/(\d{2})/(\d{2})",
    ]

    for pattern in patterns:
        match = re.search(pattern, statement_text)
        if match:
            start_month, start_day, start_year, end_month, end_day, end_year = match.groups()
            return (
                make_date(start_month, start_day, start_year),
                make_date(end_month, end_day, end_year),
            )

    closing_match = re.search(r"Closing\s*Date\s*(\d{2})/(\d{2})/(\d{2,4})", statement_text, re.IGNORECASE)
    if closing_match:
        month, day, year = closing_match.groups()
        closing_date = make_date(month, day, year)
        return None, closing_date

    return None, None


def full_transaction_date(transaction_date, statement_text):
    date_parts = transaction_date.split("/")

    if len(date_parts) == 3:
        month, day, year = date_parts
        return make_date(month, day, year).isoformat()

    if len(date_parts) != 2:
        return transaction_date

    month, day = date_parts
    start_date, end_date = parse_statement_period(statement_text)

    candidate_years = []
    if start_date:
        candidate_years.append(start_date.year)
    if end_date:
        candidate_years.append(end_date.year)

    for year in candidate_years:
        candidate = make_date(month, day, year)
        if start_date and end_date and start_date <= candidate <= end_date:
            return candidate.isoformat()

    if end_date:
        return make_date(month, day, end_date.year).isoformat()

    return transaction_date


def normalized_text(text):
    return re.sub(r"\s+", " ", str(text).upper()).strip()


@lru_cache(maxsize=1)
def load_category_rules():
    rules = []
    for rules_path in [DEFAULT_CATEGORY_RULES, USER_CATEGORY_RULES]:
        if not rules_path.exists():
            continue

        with rules_path.open(newline="") as file:
            reader = csv.DictReader(file)
            for row in reader:
                keyword = normalized_text(row.get("keyword", ""))
                category = str(row.get("category", "")).strip()
                if keyword and category:
                    rules.append((keyword, category))

    return sorted(rules, key=lambda item: len(item[0].replace("*", "")), reverse=True)


def rule_matches(description, keyword):
    description = normalized_text(description)
    keyword = normalized_text(keyword)

    if "*" in keyword:
        return fnmatch.fnmatch(description, f"*{keyword}*")

    if len(keyword) <= 3 and keyword.isalnum():
        return bool(re.search(rf"\b{re.escape(keyword)}\b", description))

    return keyword in description


DISCOVER_CATEGORY_MAP = {
    "MERCHANDISE": "Shopping",
    "SUPERMARKETS": "Groceries",
    "RESTAURANTS": "Restaurants",
    "SERVICES": "Services",
    "TRAVEL": "Travel",
    "GASOLINE": "Gas",
    "AUTOMOTIVE": "Auto",
    "MEDICAL": "Medical",
    "ENTERTAINMENT": "Entertainment",
}


def categorize_transaction(description, existing_category=""):
    for keyword, category in load_category_rules():
        if rule_matches(description, keyword):
            return category

    existing = normalized_text(existing_category)
    if existing in DISCOVER_CATEGORY_MAP:
        return DISCOVER_CATEGORY_MAP[existing]

    return "Uncategorized"


def extracted_total(transactions):
    return round(sum(float(row["Amount"]) for row in transactions), 2)


def validation_result(statement_total, transactions):
    total = extracted_total(transactions)
    if statement_total is None:
        status = "FAIL"
    else:
        status = "PASS" if round(statement_total, 2) == total else "FAIL"

    return {
        "Statement Total": statement_total,
        "Extracted Total": total,
        "Validation": status,
    }


def add_validation_to_rows(transactions, validation):
    for row in transactions:
        row.update(validation)
    return transactions


def save_transactions(transactions, output_path):
    Path(output_path).parent.mkdir(parents=True, exist_ok=True)
    new_df = pd.DataFrame(transactions)

    if Path(output_path).exists():
        existing_df = pd.read_excel(output_path)
        final_df = pd.concat([existing_df, new_df], ignore_index=True)
    else:
        final_df = new_df

    final_df.to_excel(output_path, index=False)
    return new_df
