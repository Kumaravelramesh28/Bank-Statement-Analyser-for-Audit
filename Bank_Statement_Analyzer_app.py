import re
from io import BytesIO
from pathlib import Path

import pandas as pd
import streamlit as st

# ---------------------------
# SETTINGS
# ---------------------------

DESCRIPTION_NAMES = ["Description", "Narration", "Particulars", "Remarks"]
CREDIT_NAMES = ["Credits", "Credit", "CR Amount"]
DEBIT_NAMES = ["Debits", "Debit", "DR Amount"]

STOP_WORDS = {
    "NEFT", "RTGS", "IMPS", "UPI", "CR", "DR", "ATTN", "INB", "TRANSFER",
    "DEBIT", "CREDIT", "FUNDS", "IFT", "BY", "TO", "FROM",
}

IGNORE_WORDS = {
    "PAYMENT", "PAYMENTS", "RECEIPT", "RECEIPTS", "RECEIVED", "PAID",
    "JAN", "JANUARY", "FEB", "FEBRUARY", "MAR", "MARCH", "APR", "APRIL",
    "MAY", "JUN", "JUNE", "JUL", "JULY", "AUG", "AUGUST", "SEP", "SEPT",
    "SEPTEMBER", "OCT", "OCTOBER", "NOV", "NOVEMBER", "DEC", "DECEMBER",
}

# Summary lines that must not be counted as transactions
SUMMARY_ROW = r"^\s*(?:GRAND\s+TOTAL|TOTAL|OPENING\s+BALANCE|CLOSING\s+BALANCE)\s*:?\s*$"

XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

# Date, Description, Debits, Credits  (fictitious sample data)
SAMPLE_ROWS = [
    ("01-12-2026", "NEFT CR-HDFC0001234-SHARMA TRADERS", 0, 85000),
    ("02-12-2026", "UPI/DR/633612345678/RAVI KUMAR/SBIN/rent", 12000, 0),
    ("03-12-2026", "RTGS-ICIC0004321-APEX STEELS PVT LTD", 250000, 0),
    ("05-12-2026", "IMPS/633912345679/MEENA STORES", 0, 4500),
    ("08-12-2026", "NEFT CR-HDFC0001234-SHARMA TRADERS", 0, 40000),
    ("10-12-2026", "BY TRANSFER SALARY DEC", 65000, 0),
    ("12-12-2026", "UPI/DR/634612345680/RAVI KUMAR/SBIN/advance", 3000, 0),
    ("15-12-2026", "CASH DEPOSIT", 0, 50000),
    ("18-12-2026", "BANK CHARGES", 590, 0),
    ("22-12-2026", "IMPS/635612345681/MEENA STORES", 0, 3000),
    ("26-12-2026", "RTGS-ICIC0004321-APEX STEELS PVT LTD", 100000, 0),
    ("30-12-2026", "INTEREST CREDIT", 0, 1250),
]


# ---------------------------
# NARRATION EXTRACTION
# ---------------------------

def is_bank_code(token):
    token = str(token).strip().upper()

    if re.fullmatch(r"\d+", token):
        return True

    if re.fullmatch(r"[A-Z]{4}\d{4,}", token):
        return True

    return bool(
        len(token) >= 10
        and re.search(r"[A-Z]", token)
        and re.search(r"\d", token)
    )


def extract_narration(description):
    if pd.isna(description) or not str(description).strip():
        return "UNKNOWN"

    desc = str(description).strip()

    # UPI: the party name is usually the 4th part
    if desc.upper().startswith("UPI/"):
        parts = desc.split("/")

        if len(parts) > 3 and parts[3].strip():
            return parts[3].strip().upper()

        upi_match = re.search(r"([A-Za-z0-9._-]+@[A-Za-z0-9._-]+)", desc)
        if upi_match:
            return upi_match.group(1).upper()

    # Generic extraction
    cleaned = re.sub(r"\bOTH[- ]?[A-Z]*\b", " ", desc.upper())
    cleaned = re.sub(r"[-_/]+", " ", cleaned)
    cleaned = re.sub(r"\s+", " ", cleaned).strip()

    meaningful = [
        token for token in cleaned.split()
        if token not in STOP_WORDS
        and token not in IGNORE_WORDS
        and not is_bank_code(token)
    ]

    return (" ".join(meaningful) or cleaned)[:100]


# ---------------------------
# FILE READING
# ---------------------------

def normalise(value):
    return str(value).strip().lower()


def has_any(values, names):
    return any(name.lower() in values for name in names)


def read_statement(file):
    """Read the first worksheet, finding the header row within the first 40 rows."""
    excel_file = pd.ExcelFile(file)
    sheet = excel_file.sheet_names[0]
    preview = excel_file.parse(sheet, header=None, nrows=40)

    for row_number, row in preview.iterrows():
        values = {normalise(v) for v in row.dropna()}

        if all(has_any(values, names)
               for names in (DESCRIPTION_NAMES, CREDIT_NAMES, DEBIT_NAMES)):
            return excel_file.parse(sheet, header=row_number), sheet

    raise ValueError(
        "Header row not found. The first worksheet needs a Description, "
        "a Credits and a Debits column. See the sample template."
    )


def find_column(df, names):
    mapping = {normalise(c): c for c in df.columns}

    for name in names:
        if name.lower() in mapping:
            return mapping[name.lower()]

    return None


def to_amount(series):
    """Convert values such as 1,25,000.00, ₹500 or 750 Cr to numbers.
    Returns the numbers and a flag for cells that could not be read."""
    text = (
        series.astype("string")
        .str.replace(r"(?i)₹|INR|Rs\.?|,|\s|(?:CR|DR)\.?$", "", regex=True)
        .fillna("")
    )
    numbers = pd.to_numeric(text, errors="coerce")
    unreadable = numbers.isna() & ~text.isin(["", "-"])

    return numbers.fillna(0).astype(float), unreadable


# ---------------------------
# ANALYSIS
# ---------------------------

def analyze(df, bank_name, preferred_value):
    desc_col = find_column(df, DESCRIPTION_NAMES)
    credit_col = find_column(df, CREDIT_NAMES)
    debit_col = find_column(df, DEBIT_NAMES)

    is_summary = (
        df[desc_col].astype("string")
        .str.contains(SUMMARY_ROW, case=False, regex=True, na=False)
    )
    work = df[~is_summary].dropna(subset=[desc_col, credit_col, debit_col], how="all")

    credits, bad_credits = to_amount(work[credit_col])
    debits, bad_debits = to_amount(work[debit_col])

    data = pd.DataFrame({
        "Narration": work[desc_col].apply(extract_narration),
        "Credits": credits,
        "Debits": debits,
    })

    result = (
        data.groupby("Narration")
        .agg(
            Credits=("Credits", "sum"),
            Debits=("Debits", "sum"),
            Count=("Narration", "size"),
        )
        .reset_index()
    )

    qualified = result[
        (result["Credits"] >= preferred_value)
        | (result["Debits"] >= preferred_value)
    ].copy()

    qualified.insert(0, "Bank", bank_name)
    qualified["Explanation from Client"] = ""

    return qualified, int((bad_credits | bad_debits).sum())


# ---------------------------
# EXCEL OUTPUT
# ---------------------------

def write_excel(df, sheet_name, widths, amount_columns):
    output = BytesIO()

    # Keep text from a statement as text, never as an Excel formula
    options = {"options": {"strings_to_formulas": False}}

    with pd.ExcelWriter(output, engine="xlsxwriter", engine_kwargs=options) as writer:
        df.to_excel(writer, sheet_name=sheet_name, index=False)

        wb = writer.book
        ws = writer.sheets[sheet_name]

        header = wb.add_format(
            {"bold": True, "bg_color": "#1F4E78", "font_color": "white", "border": 1}
        )
        amount = wb.add_format({"num_format": "#,##0.00"})

        for index, name in enumerate(df.columns):
            ws.write(0, index, name, header)
            ws.set_column(index, index, widths[index],
                          amount if name in amount_columns else None)

        ws.freeze_panes(1, 0)
        ws.autofilter(0, 0, len(df), len(df.columns) - 1)

    return output.getvalue()


@st.cache_data
def make_template():
    df = pd.DataFrame(SAMPLE_ROWS, columns=["Date", "Description", "Debits", "Credits"])
    return write_excel(df, "Statement", [14, 52, 16, 16], {"Debits", "Credits"})


def make_query_sheet(df):
    return write_excel(df, "Client Query Sheet", [25, 50, 18, 18, 10, 35],
                       {"Credits", "Debits"})


# ---------------------------
# APP PAGE
# ---------------------------

def main():
    st.set_page_config(page_title="Bank Statement Analyzer", page_icon="🏦", layout="wide")

    st.markdown(
        """
        <style>
        .stButton button, .stDownloadButton button {width:100%;}
        </style>
        """,
        unsafe_allow_html=True,
    )

    st.title("🏦 Bank Statement Analyzer")
    st.caption("Generate Client Query Sheet from Bank Statements")

    # Sample format
    st.subheader("1. Excel Format")
    st.write(
        "Your first worksheet needs **Description**, **Debits** and **Credits** "
        "columns. Name the file after the bank, for example `HDFC Bank.xlsx`."
    )
    st.download_button(
        "📄 Download Sample Excel Format",
        data=make_template(),
        file_name="Sample_Bank_Statement.xlsx",
        mime=XLSX_MIME,
    )
    with st.expander("View sample data and sample output", expanded=True):
        sample = pd.DataFrame(
            SAMPLE_ROWS, columns=["Date", "Description", "Debits", "Credits"]
        )
        sample_output, _ = analyze(sample, "HDFC Bank", 10000)

        input_tab, output_tab = st.tabs(["Sample Data (Input)", "Sample Output"])

        with input_tab:
            st.dataframe(sample, hide_index=True)

        with output_tab:
            st.caption(
                "Client Query Sheet for the sample data, with a limit of ₹10,000 "
                "and a file named HDFC Bank.xlsx"
            )
            st.dataframe(sample_output, hide_index=True)

    # Settings
    st.subheader("2. Analysis Settings")
    preferred_value = st.number_input(
        "Preferred Value (Minimum Individual/Cumulative Amount)",
        min_value=0,
        value=10000,
        step=1000,
        help="Narrations with total Credits or Debits at or above this value are included.",
    )

    # Upload
    st.subheader("3. Upload Statement")
    uploaded_file = st.file_uploader("Upload Excel File", type=["xlsx", "xls"])

    if not uploaded_file:
        return

    try:
        bank_name = Path(uploaded_file.name).stem
        df, sheet = read_statement(uploaded_file)
        output_df, unreadable = analyze(df, bank_name, preferred_value)
    except Exception as error:
        st.error(f"Could not analyze the file: {error}")
        return

    st.success(f"Bank: {bank_name} | Worksheet: {sheet}")

    if unreadable:
        st.warning(
            f"{unreadable} row(s) have an amount that could not be read and was "
            "counted as 0. Please check the statement."
        )

    if output_df.empty:
        st.info(f"No narration reaches ₹{preferred_value:,.0f}. Try a lower value.")
        return

    c1, c2, c3 = st.columns(3)
    c1.metric("Qualified Narrations", len(output_df))
    c2.metric("Qualified Credits", f"₹{output_df['Credits'].sum():,.2f}")
    c3.metric("Qualified Debits", f"₹{output_df['Debits'].sum():,.2f}")

    st.subheader("Output Preview")
    st.dataframe(output_df, hide_index=True)

    st.download_button(
        "📥 Download Client Query Sheet",
        data=make_query_sheet(output_df),
        file_name=f"{bank_name}_Client_Query_Sheet.xlsx",
        mime=XLSX_MIME,
    )


if __name__ == "__main__":
    main()
