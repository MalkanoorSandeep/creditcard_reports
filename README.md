# Credit Card Reports

Extract transactions from credit card statement PDFs into one Excel file.

## Folder Structure

```text
creditcard_reports/
├── parsers/
│   ├── chase.py
│   ├── discover.py
│   └── amex.py
├── input_pdfs/
│   └── statements go here
├── output/
│   └── excel files generated here
├── process_single_pdf.py
├── process_statement_folder.py
├── requirements.txt
└── README.md
```

## Setup

```bash
cd "/Users/sandeepmalkanoor/Documents/Python/creditcard_reports"
python3 -m pip install -r requirements.txt
```

## Process All PDFs

Put statement PDFs into:

```text
creditcard_reports/input_pdfs
```

Then run:

```bash
python3 process_statement_folder.py
```

Output is appended to:

```text
creditcard_reports/output/credit_card_transactions.xlsx
```

Already processed PDF file names are skipped to avoid duplicate rows. To reprocess all PDFs:

```bash
python3 process_statement_folder.py --force
```

## Process One PDF

```bash
python3 process_single_pdf.py "input_pdfs/statement.pdf"
```

Force a parser when needed:

```bash
python3 process_single_pdf.py "input_pdfs/statement.pdf" --card chase
python3 process_single_pdf.py "input_pdfs/statement.pdf" --card discover
python3 process_single_pdf.py "input_pdfs/statement.pdf" --card amex
```

## Validation

Each parser compares:

```text
Extracted total = Statement purchase total
```

The Excel output includes:

```text
Statement Total
Extracted Total
Validation
```

`Validation` is `PASS` when totals match and `FAIL` when they do not.

## Categories

Categories are shared across all cards.

The app checks:

```text
default_category_rules.csv
category_rules.csv
Discover PDF category fallback
Uncategorized
```

Add your own rules to `category_rules.csv`:

```csv
keyword,category
STARBUCKS,Restaurants
MCDONALD,Restaurants
```

## UI App

Run the browser UI:

```bash
streamlit run app.py
```

The UI flow is:

```text
Upload PDF
Detect card type
Extract transactions
Show transactions table
Show validation result
Download Excel
```
