from io import BytesIO
from pathlib import Path
import re

import pandas as pd
import streamlit as st

from parsers.common import DEFAULT_INPUT_DIR, PROJECT_ROOT, add_validation_to_rows
from process_single_pdf import CARD_MODULES, detect_card, load_card_module


OUTPUT_DIR = PROJECT_ROOT / "output"
CACHE_VERSION = "full-transaction-date-v2"
DISPLAY_COLUMNS = [
    "Card",
    "Transaction Date",
    "Year",
    "Month",
    "Merchant / Description",
    "Merchant Category",
    "Amount",
    "Source File",
]


def dataframe_to_excel_bytes(df):
    buffer = BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Transactions")
    buffer.seek(0)
    return buffer.getvalue()


@st.cache_data(show_spinner=False)
def cached_dataframe_to_excel_bytes(df):
    return dataframe_to_excel_bytes(df)


def save_uploaded_pdf(uploaded_file):
    DEFAULT_INPUT_DIR.mkdir(parents=True, exist_ok=True)
    pdf_path = DEFAULT_INPUT_DIR / uploaded_file.name
    if pdf_path.exists():
        return pdf_path, False

    pdf_path.write_bytes(uploaded_file.getbuffer())
    return pdf_path, True


def uploaded_pdf_files():
    DEFAULT_INPUT_DIR.mkdir(parents=True, exist_ok=True)
    return sorted(DEFAULT_INPUT_DIR.glob("*.pdf"), key=lambda path: path.name.lower())


def delete_uploaded_pdf(file_name):
    pdf_path = DEFAULT_INPUT_DIR / file_name
    if pdf_path.exists():
        pdf_path.unlink()
        return True
    return False


def output_path_for(pdf_path):
    safe_name = "".join(
        char if char.isalnum() or char in {"-", "_"} else "_"
        for char in Path(pdf_path).stem
    ).strip("_")
    return OUTPUT_DIR / f"{safe_name}_transactions.xlsx"


def combined_output_path():
    return OUTPUT_DIR / "combined_transactions.xlsx"


STATEMENT_MONTHS = {
    "JANUARY": 1,
    "FEBRUARY": 2,
    "MARCH": 3,
    "APRIL": 4,
    "MAY": 5,
    "JUNE": 6,
    "JULY": 7,
    "AUGUST": 8,
    "SEPTEMBER": 9,
    "OCTOBER": 10,
    "NOVEMBER": 11,
    "DECEMBER": 12,
}


def statement_month_year(source_file):
    text = str(source_file).upper()
    year_match = re.search(r"\b(20\d{2})\b", text)
    if not year_match:
        return None, None

    statement_year = int(year_match.group(1))
    for month_name, month_number in STATEMENT_MONTHS.items():
        if month_name in text:
            return month_number, statement_year

    return None, statement_year


def normalize_display_date(row):
    raw_date = str(row.get("Transaction Date", "")).strip()

    if re.match(r"^\d{4}-\d{2}-\d{2}$", raw_date):
        return raw_date

    match = re.match(r"^(\d{2})/(\d{2})(?:/(\d{2,4}))?$", raw_date)
    if not match:
        return raw_date

    month = int(match.group(1))
    day = int(match.group(2))
    raw_year = match.group(3)

    if raw_year:
        year = int(raw_year)
        if year < 100:
            year += 2000
    else:
        statement_month, statement_year = statement_month_year(row.get("Source File", ""))
        if not statement_year:
            return raw_date

        year = statement_year
        if statement_month == 1 and month == 12:
            year -= 1

    return f"{year:04d}-{month:02d}-{day:02d}"


def prepare_display_df(df):
    working_df = df.copy()
    if "Transaction Date" in working_df.columns:
        working_df["Transaction Date"] = working_df.apply(normalize_display_date, axis=1)
        parsed_dates = pd.to_datetime(working_df["Transaction Date"], errors="coerce", format="%Y-%m-%d")
        working_df["Year"] = parsed_dates.dt.year
        working_df["Month"] = parsed_dates.dt.strftime("%Y-%m")

    display_df = working_df[[column for column in DISPLAY_COLUMNS if column in working_df.columns]].copy()
    if "Merchant Category" in display_df.columns:
        display_df["Merchant Category"] = display_df["Merchant Category"].fillna("Uncategorized")
    return display_df


def merchant_summary_name(description):
    text = str(description).upper()
    text = re.sub(r"\bAPLPAY\b", "", text)
    text = re.sub(r"\bTST\*\s*", "", text)
    text = re.sub(r"\bPAR\*\s*", "", text)
    text = re.sub(r"\bSQ \*\s*", "", text)
    text = re.sub(r"\b\d{3}[- ]?\d{3}[- ]?\d{4}\b", "", text)
    text = re.sub(r"\b\+?\d{10,}\b", "", text)
    text = re.sub(r"\b\d{6,}\b", "", text)
    text = re.sub(r"\b(NJ|NY|CA|CO|MD|DC|FL|AR|WA|PA|CT|TX)\b", "", text)
    text = re.sub(r"\b(PARSIPPANY|HOBOKEN|WASHINGTON|NEW YORK|JERSEY CITY|LANHAM|TAMPA|BOCA RATON)\b", "", text)
    text = re.sub(r"\b(AMZN\.COM/BILLWA|SQUAREUP\.COM/RECEIPTS|RESTAURANT)\b", "", text)
    text = re.sub(r"[^A-Z0-9&' -]+", " ", text)
    text = re.sub(r"\s+", " ", text).strip(" -")

    replacements = {
        "YSI TROY HILLS VILLAGE": "YSI Troy Hills Village",
        "VILLAGERS FARMERS MARKET": "Villagers Farmers Market",
        "DUNKIN": "Dunkin",
        "BIRCH BAR - NZ0": "Birch Bar",
        "230 FIFTH": "230 Fifth",
        "OPENAI CHATGPT SUBSCR": "OpenAI ChatGPT",
    }

    for keyword, merchant in replacements.items():
        if keyword in text:
            return merchant

    return text.title() if text else "Unknown Merchant"


def extract_pdf_result(pdf_path):
    card_name = detect_card(str(pdf_path))
    if not card_name:
        available_cards = ", ".join(sorted(CARD_MODULES))
        raise ValueError(f"Could not detect card type. Available parsers: {available_cards}")

    card_module = load_card_module(card_name)
    transactions = card_module.extract_transactions(str(pdf_path))
    validation = card_module.validate_transactions(str(pdf_path), transactions)
    add_validation_to_rows(transactions, validation)

    df = pd.DataFrame(transactions)
    return card_name, validation, df


@st.cache_data(show_spinner=False)
def extract_pdf_result_cached(pdf_path_text, modified_time, cache_version):
    return extract_pdf_result(Path(pdf_path_text))


def display_transactions_dashboard(selected_paths):
    results = []
    errors = []

    for pdf_path in selected_paths:
        try:
            card_name, validation, df = extract_pdf_result_cached(
                str(pdf_path),
                pdf_path.stat().st_mtime,
                CACHE_VERSION,
            )
            results.append(
                {
                    "path": pdf_path,
                    "card": card_name,
                    "validation": validation,
                    "df": df,
                }
            )
        except Exception as exc:
            errors.append((pdf_path.name, str(exc)))

    for file_name, error in errors:
        st.error(f"{file_name}: {error}")

    if not results:
        st.info("No transactions to show for the selected PDFs.")
        return

    combined_df = pd.concat([result["df"] for result in results], ignore_index=True)
    display_df = prepare_display_df(combined_df)

    total_spend = float(display_df["Amount"].sum()) if "Amount" in display_df.columns else 0.0
    total_transactions = len(display_df)
    cards_detected = sorted(set(display_df["Card"].dropna())) if "Card" in display_df.columns else []
    validation_passed = sum(1 for result in results if result["validation"]["Validation"] == "PASS")
    validation_failed = sum(1 for result in results if result["validation"]["Validation"] != "PASS")

    st.subheader("Summary Cards")
    col1, col2, col3, col4 = st.columns(4)
    col1.metric("Total Spend", f"${total_spend:,.2f}")
    col2.metric("Total Transactions", f"{total_transactions:,}")
    col3.metric("Cards Detected", ", ".join(cards_detected) if cards_detected else "None")
    col4.metric("Validation Passed / Failed", f"{validation_passed} / {validation_failed}")

    st.subheader("Validation Result")
    validation_rows = [
        {
            "Source File": result["path"].name,
            "Card": result["card"].title(),
            "Statement Total": result["validation"]["Statement Total"],
            "Extracted Total": result["validation"]["Extracted Total"],
            "Validation": result["validation"]["Validation"],
        }
        for result in results
    ]
    validation_df = pd.DataFrame(validation_rows)
    if validation_failed:
        st.error(f"{validation_failed} file(s) failed validation.")
    else:
        st.success("All selected files passed validation.")
    st.dataframe(validation_df, use_container_width=True, hide_index=True)

    st.subheader("Charts")
    chart_col1, chart_col2 = st.columns(2)
    if "Merchant Category" in display_df.columns and "Amount" in display_df.columns:
        category_totals = display_df.groupby("Merchant Category", dropna=False)["Amount"].sum().sort_values(ascending=False)
        chart_col1.write("Spend by Category")
        chart_col1.bar_chart(category_totals)
    if "Card" in display_df.columns and "Amount" in display_df.columns:
        card_totals = display_df.groupby("Card", dropna=False)["Amount"].sum().sort_values(ascending=False)
        chart_col2.write("Spend by Card")
        chart_col2.bar_chart(card_totals)

    if "Month" in display_df.columns and "Amount" in display_df.columns:
        st.write("Spend by Month")
        monthly_totals = display_df.groupby("Month", dropna=False)["Amount"].sum().sort_index()
        st.line_chart(monthly_totals)

    st.subheader("Merchant Summary")
    merchant_df = display_df.copy()
    merchant_df["Merchant"] = merchant_df["Merchant / Description"].apply(merchant_summary_name)
    merchant_summary = (
        merchant_df.groupby("Merchant", dropna=False)
        .agg(
            Total_Spend=("Amount", "sum"),
            Transactions=("Amount", "count"),
            Category=("Merchant Category", lambda values: values.mode().iloc[0] if not values.mode().empty else "Uncategorized"),
        )
        .reset_index()
        .sort_values("Total_Spend", ascending=False)
    )
    merchant_summary = merchant_summary.rename(columns={"Total_Spend": "Total Spend"})
    st.dataframe(merchant_summary, use_container_width=True, hide_index=True)
    st.write("Top Merchants by Spend")
    st.bar_chart(merchant_summary.set_index("Merchant")["Total Spend"].head(15))

    st.subheader("All Transactions")
    st.dataframe(display_df, use_container_width=True, hide_index=True)

    excel_bytes = cached_dataframe_to_excel_bytes(display_df)
    output_path = combined_output_path()
    st.download_button(
        "Download Combined Excel",
        data=excel_bytes,
        file_name=output_path.name,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

    if st.button("Save Combined Excel to output folder"):
        OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
        output_path.write_bytes(excel_bytes)
        st.success(f"Saved to {output_path}")


st.set_page_config(page_title="Credit Card Reports", layout="wide")

st.title("Credit Card Reports")

if "uploader_key" not in st.session_state:
    st.session_state["uploader_key"] = 0

uploaded_files = st.file_uploader(
    "Upload credit card statement PDFs",
    type=["pdf"],
    accept_multiple_files=True,
    key=f"pdf_uploader_{st.session_state['uploader_key']}",
)
existing_files = uploaded_pdf_files()
pending_selection = st.session_state.pop("pending_selection", None)
upload_summary = st.session_state.pop("upload_summary", None)
delete_summary = st.session_state.pop("delete_summary", None)
last_handled_uploads = st.session_state.get("last_handled_uploads", [])

if upload_summary:
    if upload_summary["saved"]:
        st.success(
            f"Uploaded {len(upload_summary['saved'])} file(s): "
            f"{', '.join(upload_summary['saved'])}"
        )
    if upload_summary["duplicates"]:
        st.warning(f"Skipped duplicate file(s): {', '.join(upload_summary['duplicates'])}")

if delete_summary:
    st.success(f"Deleted {delete_summary}")

st.subheader("Uploaded Files")
if existing_files:
    file_names = [path.name for path in existing_files]
    if isinstance(pending_selection, str):
        pending_selection = [pending_selection]
    if pending_selection:
        default_selection = [file_name for file_name in pending_selection if file_name in file_names]
    else:
        default_selection = []

    selected_names = st.multiselect(
        "Select PDFs to process",
        file_names,
        default=default_selection,
        placeholder="Choose uploaded statements",
    )

    if st.button("Select all PDFs"):
        st.session_state["pending_selection"] = file_names
        st.rerun()

    if selected_names:
        if st.button("Delete selected PDF(s)", type="secondary"):
            deleted_names = []
            for selected_name in selected_names:
                if delete_uploaded_pdf(selected_name):
                    deleted_names.append(selected_name)

            if deleted_names:
                st.session_state["last_handled_uploads"] = [
                    file_name
                    for file_name in st.session_state.get("last_handled_uploads", [])
                    if file_name not in deleted_names
                ]
                st.session_state["delete_summary"] = ", ".join(deleted_names)
                st.rerun()
            else:
                st.warning("Selected file(s) were not found in the input folder.")
else:
    selected_names = []
    st.info("No PDFs uploaded yet.")

current_upload_names = [uploaded_file.name for uploaded_file in uploaded_files]
new_uploads = [
    uploaded_file
    for uploaded_file in uploaded_files
    if uploaded_file.name not in last_handled_uploads
]

if new_uploads:
    saved_names = []
    duplicate_names = []

    for uploaded_file in new_uploads:
        pdf_path, was_saved = save_uploaded_pdf(uploaded_file)
        if was_saved:
            saved_names.append(pdf_path.name)
        else:
            duplicate_names.append(pdf_path.name)

    st.session_state["last_handled_uploads"] = current_upload_names

    if saved_names:
        st.session_state["pending_selection"] = saved_names
        st.session_state["upload_summary"] = {
            "saved": saved_names,
            "duplicates": duplicate_names,
        }
        st.session_state["uploader_key"] += 1
        st.session_state["last_handled_uploads"] = []
        st.rerun()

    if duplicate_names:
        st.warning(f"Skipped duplicate file(s): {', '.join(duplicate_names)}")
elif selected_names:
    selected_paths = [DEFAULT_INPUT_DIR / selected_name for selected_name in selected_names]
    display_transactions_dashboard(selected_paths)
else:
    st.info("Upload new PDFs or select uploaded files to view transactions.")
