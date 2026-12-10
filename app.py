import io
import re
from decimal import Decimal, InvalidOperation

import pandas as pd
import pdfplumber
import streamlit as st
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.workbook import Workbook


NOT_FOUND = "Not Found"
COLUMNS = [
    "Filename",
    "Vendor Name",
    "Invoice Number",
    "Invoice Date",
    "Total Amount",
]


def clean_line(line: str) -> str:
    return re.sub(r"\s+", " ", line).strip()


def extract_vendor(text: str) -> str:
    for line in text.splitlines():
        line = clean_line(line)
        if line:
            return line
    return NOT_FOUND


def extract_invoice_number(text: str) -> str:
    patterns = [
        r"(?im)^\s*invoice\s*(?:number|no\.?|#)\s*[:\-]?\s*([A-Z0-9][A-Z0-9._/-]*)",
        r"(?im)^\s*(?:invoice|bill)\s*#\s*[:\-]?\s*([A-Z0-9][A-Z0-9._/-]*)",
    ]
    for pattern in patterns:
        match = re.search(pattern, text)
        if match:
            return clean_line(match.group(1))
    return NOT_FOUND


def extract_invoice_date(text: str) -> str:
    patterns = [
        r"(?im)^\s*invoice\s+date\s*[:\-]?\s*"
        r"([A-Za-z]{3,9}\s+\d{1,2},?\s+\d{4}|\d{1,4}[\s./-]\d{1,2}[\s./-]\d{1,4})",
        r"(?im)^\s*(?:issue|issued)\s+date\s*[:\-]?\s*"
        r"([A-Za-z]{3,9}\s+\d{1,2},?\s+\d{4}|\d{1,4}[\s./-]\d{1,2}[\s./-]\d{1,4})",
        r"(?im)^\s*date\s*[:\-]?\s*"
        r"([A-Za-z]{3,9}\s+\d{1,2},?\s+\d{4}|\d{1,4}[\s./-]\d{1,2}[\s./-]\d{1,4})",
    ]
    for pattern in patterns:
        match = re.search(pattern, text)
        if match:
            return clean_line(match.group(1))
    return NOT_FOUND


def extract_total_amount(text: str) -> str:
    pattern = re.compile(
        r"(?im)^\s*(?:"
        r"total\s+amount\s+due"
        r"|grand\s+total"
        r"|amount\s+due"
        r"|balance\s+due"
        r"|total"
        r")\s*[:\-]?\s*"
        r"(?:(?:USD|EUR|GBP|INR|CAD|AUD|JPY)\s*)?"
        r"([$€£₹¥]?\s*\d{1,3}(?:,\d{3})*(?:\.\d{2})?"
        r"|\$?\s*\d+(?:\.\d{2})?)"
    )
    match = pattern.search(text)
    if not match:
        return NOT_FOUND

    amount = clean_line(match.group(1))
    return re.sub(r"\s+", "", amount)


def extract_pdf(uploaded_file) -> tuple[dict[str, str], list[str]]:
    warnings: list[str] = []
    row = {
        "Filename": uploaded_file.name,
        "Vendor Name": NOT_FOUND,
        "Invoice Number": NOT_FOUND,
        "Invoice Date": NOT_FOUND,
        "Total Amount": NOT_FOUND,
    }

    try:
        with pdfplumber.open(uploaded_file) as pdf:
            pages = [page.extract_text() or "" for page in pdf.pages]
    except Exception as exc:
        warnings.append(
            f"Could not read **{uploaded_file.name}**: {type(exc).__name__}."
        )
        return row, warnings

    text = "\n".join(pages).strip()
    if not text:
        warnings.append(
            f"No readable text was found in **{uploaded_file.name}**."
        )
        return row, warnings

    row["Vendor Name"] = extract_vendor(text)
    row["Invoice Number"] = extract_invoice_number(text)
    row["Invoice Date"] = extract_invoice_date(text)
    row["Total Amount"] = extract_total_amount(text)

    missing = [field for field in COLUMNS[1:] if row[field] == NOT_FOUND]
    if missing:
        warnings.append(
            f"**{uploaded_file.name}** is missing: {', '.join(missing)}."
        )

    return row, warnings


def parse_amount(value: object) -> Decimal:
    if not isinstance(value, str) or value == NOT_FOUND:
        return Decimal("0")

    cleaned = re.sub(r"[^\d.,]", "", value)
    if not cleaned:
        return Decimal("0")

    if "," in cleaned and "." in cleaned:
        if cleaned.rfind(",") > cleaned.rfind("."):
            cleaned = cleaned.replace(".", "").replace(",", ".")
        else:
            cleaned = cleaned.replace(",", "")
    elif "," in cleaned:
        parts = cleaned.split(",")
        if len(parts[-1]) == 2:
            cleaned = "".join(parts[:-1]) + "." + parts[-1]
        else:
            cleaned = "".join(parts)

    try:
        return Decimal(cleaned)
    except InvalidOperation:
        return Decimal("0")


def build_excel(df: pd.DataFrame) -> bytes:
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Invoices"
    worksheet.append(COLUMNS)

    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(color="FFFFFF", bold=True)
    for cell in worksheet[1]:
        cell.fill = header_fill
        cell.font = header_font

    for row in df[COLUMNS].itertuples(index=False, name=None):
        worksheet.append(list(row))

    for column_index, column_name in enumerate(COLUMNS, start=1):
        max_length = max(
            len(column_name),
            *(len(str(value)) for value in df[column_name]),
        )
        worksheet.column_dimensions[get_column_letter(column_index)].width = min(
            max_length + 2, 45
        )

    output = io.BytesIO()
    workbook.save(output)
    return output.getvalue()


def handle_editor_changes() -> None:
    edited_rows = st.session_state["invoice_editor"].get("edited_rows", {})
    dataframe = st.session_state["invoice_data"].copy()
    for row_index, changes in edited_rows.items():
        for column_name, value in changes.items():
            dataframe.at[int(row_index), column_name] = value
    st.session_state["invoice_data"] = dataframe


st.set_page_config(
    page_title="Bulk PDF Invoice to Excel Extractor",
    page_icon="📄",
    layout="wide",
)

st.title("Bulk PDF Invoice to Excel Extractor")
st.caption(
    "Upload invoice PDFs, review extracted fields, then export a clean spreadsheet."
)

with st.sidebar:
    st.header("How it works")
    st.markdown(
        """
1. Upload one or more PDF invoices.
2. Review the extracted fields in the table.
3. Edit any incorrect values directly.
4. Download the result as Excel or CSV.

Rows containing **Not Found** need review. The app continues processing
even when a PDF is unreadable or a field cannot be detected.
"""
    )

uploaded_files = st.file_uploader(
    "Upload invoice PDFs",
    type=["pdf"],
    accept_multiple_files=True,
    help="Select multiple PDF invoices at once.",
)

if not uploaded_files:
    st.info("Upload one or more PDF files to begin.")
    st.stop()

upload_signature = tuple(
    (file.name, file.size, file.file_id) for file in uploaded_files
)
if st.session_state.get("upload_signature") != upload_signature:
    rows = []
    warnings = []
    for uploaded_file in uploaded_files:
        row, file_warnings = extract_pdf(uploaded_file)
        rows.append(row)
        warnings.extend(file_warnings)

    st.session_state["upload_signature"] = upload_signature
    st.session_state["invoice_data"] = pd.DataFrame(rows, columns=COLUMNS)
    st.session_state["extraction_warnings"] = warnings

dataframe = st.session_state["invoice_data"]
total_value = sum(parse_amount(value) for value in dataframe["Total Amount"])
files_needing_review = int(
    dataframe[COLUMNS[1:]].eq(NOT_FOUND).any(axis=1).sum()
)

metric_columns = st.columns(3)
metric_columns[0].metric("Total Files Processed", len(dataframe))
metric_columns[1].metric("Total Extracted Value", f"{total_value:,.2f}")
metric_columns[2].metric("Files Needing Review", files_needing_review)

for warning in st.session_state["extraction_warnings"]:
    st.warning(warning)

st.subheader("Extracted invoice data")
st.caption("Click any cell to correct extraction errors before downloading.")
edited_dataframe = st.data_editor(
    dataframe,
    key="invoice_editor",
    on_change=handle_editor_changes,
    use_container_width=True,
    hide_index=True,
    column_config={
        "Filename": st.column_config.TextColumn(disabled=True),
        "Vendor Name": st.column_config.TextColumn(required=True),
        "Invoice Number": st.column_config.TextColumn(required=True),
        "Invoice Date": st.column_config.TextColumn(required=True),
        "Total Amount": st.column_config.TextColumn(required=True),
    },
)

if edited_dataframe is not dataframe:
    st.session_state["invoice_data"] = edited_dataframe

st.divider()
download_columns = st.columns(2)
with download_columns[0]:
    st.download_button(
        label="Download Excel (.xlsx)",
        data=build_excel(st.session_state["invoice_data"]),
        file_name="extracted_invoices.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )

with download_columns[1]:
    st.download_button(
        label="Download CSV (.csv)",
        data=st.session_state["invoice_data"].to_csv(index=False).encode("utf-8"),
        file_name="extracted_invoices.csv",
        mime="text/csv",
        use_container_width=True,
    )
