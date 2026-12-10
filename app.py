import io
import re
from decimal import Decimal, InvalidOperation
from typing import Any

import pandas as pd
import pdfplumber
import streamlit as st
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.workbook import Workbook


NOT_FOUND = "Not Found"
SUMMARY_COLUMNS = [
    "Filename",
    "Vendor Name",
    "Invoice Number",
    "Invoice Date",
    "PO Number",
    "Subtotal",
    "Tax/GST",
    "Total Amount",
    "Status",
]
LINE_ITEM_COLUMNS = [
    "Filename",
    "Vendor",
    "Description",
    "Qty",
    "Unit Price",
    "Line Total",
]


def clean_line(line: str) -> str:
    return re.sub(r"\s+", " ", line).strip()


def extract_labeled_value(
    text: str,
    labels: tuple[str, ...],
    value_pattern: str,
) -> str:
    label_pattern = "|".join(labels)
    pattern = re.compile(
        rf"(?im)(?<![A-Z0-9])(?:{label_pattern})(?![A-Z0-9])"
        rf"\s*[:\-]?\s*({value_pattern})"
    )
    match = pattern.search(text)
    return clean_line(match.group(1)) if match else NOT_FOUND


def extract_vendor(text: str) -> str:
    for line in text.splitlines():
        line = clean_line(line)
        if line:
            return line
    return NOT_FOUND


def extract_invoice_number(text: str) -> str:
    return extract_labeled_value(
        text,
        (
            r"invoice\s*(?:number|no\.?|#)",
            r"inv\s*#",
        ),
        r"[A-Z0-9][A-Z0-9._/-]*",
    )


def extract_invoice_date(text: str) -> str:
    return extract_labeled_value(
        text,
        (
            r"invoice\s+date",
            r"date\s+issued",
            r"date",
        ),
        (
            r"[A-Za-z]{3,9}\s+\d{1,2},?\s+\d{4}"
            r"|\d{1,4}[\s./-]\d{1,2}[\s./-]\d{1,4}"
        ),
    )


def extract_po_number(text: str) -> str:
    return extract_labeled_value(
        text,
        (
            r"po\s*(?:number|no\.?)",
            r"p\.?\s*o\.?\s*(?:number|no\.?)",
            r"purchase\s+order",
        ),
        r"[A-Z0-9][A-Z0-9._/-]*",
    )


def extract_amount(text: str, labels: tuple[str, ...]) -> str:
    return extract_labeled_value(
        text,
        labels,
        (
            r"(?:USD|EUR|GBP|INR|CAD|AUD|JPY)\s*"
            r"[$€£₹¥]?\s*\d[\d,.]*"
            r"|[$€£₹¥]?\s*\d[\d,.]*"
        ),
    )


def parse_amount(value: object) -> Decimal | None:
    if isinstance(value, Decimal):
        return value
    if isinstance(value, (int, float)):
        return Decimal(str(value))
    if not isinstance(value, str) or value.strip() in {"", NOT_FOUND}:
        return None

    cleaned = re.sub(r"[^\d.,]", "", value)
    if not cleaned:
        return None

    if "," in cleaned and "." in cleaned:
        if cleaned.rfind(",") > cleaned.rfind("."):
            cleaned = cleaned.replace(".", "").replace(",", ".")
        else:
            cleaned = cleaned.replace(",", "")
    elif "," in cleaned:
        parts = cleaned.split(",")
        cleaned = (
            "".join(parts[:-1]) + "." + parts[-1]
            if len(parts[-1]) == 2
            else "".join(parts)
        )

    try:
        return Decimal(cleaned)
    except InvalidOperation:
        return None


def normalize_header(value: object) -> str:
    return re.sub(r"[^a-z0-9]+", " ", str(value or "").lower()).strip()


def parse_line_items(
    tables: list[list[list[str | None]]],
    filename: str,
    vendor: str,
) -> list[dict[str, object]]:
    items: list[dict[str, object]] = []
    for table in tables:
        if not table:
            continue

        header_index = next(
            (
                index
                for index, row in enumerate(table)
                if any("description" in normalize_header(cell) for cell in row)
                and any(
                    "line total" in normalize_header(cell)
                    or "amount" in normalize_header(cell)
                    for cell in row
                )
            ),
            None,
        )
        if header_index is None:
            continue

        headers = [normalize_header(cell) for cell in table[header_index]]
        column_map: dict[str, int] = {}
        for index, header in enumerate(headers):
            if "description" in header or "item" in header:
                column_map["Description"] = index
            elif header in {"qty", "quantity"} or header.startswith("qty"):
                column_map["Qty"] = index
            elif "unit" in header and "price" in header:
                column_map["Unit Price"] = index
            elif "line total" in header or header in {"amount", "total"}:
                column_map["Line Total"] = index

        if not {"Description", "Qty", "Unit Price", "Line Total"} <= set(
            column_map
        ):
            continue

        for row in table[header_index + 1 :]:
            if not row or not any(clean_line(str(cell or "")) for cell in row):
                continue
            description = clean_line(str(row[column_map["Description"]] or ""))
            if not description or description.lower() in {"subtotal", "tax", "total"}:
                continue
            items.append(
                {
                    "Filename": filename,
                    "Vendor": vendor,
                    "Description": description,
                    "Qty": parse_number(row[column_map["Qty"]]),
                    "Unit Price": parse_amount(str(row[column_map["Unit Price"]])),
                    "Line Total": parse_amount(str(row[column_map["Line Total"]])),
                }
            )
    return items


def parse_number(value: object) -> float | None:
    cleaned = re.sub(r"[^\d.]", "", str(value or ""))
    if not cleaned:
        return None
    try:
        return float(cleaned)
    except ValueError:
        return None


def parse_text_line_items(
    text: str,
    filename: str,
    vendor: str,
) -> list[dict[str, object]]:
    items: list[dict[str, object]] = []
    pattern = re.compile(
        r"(?im)^(.{3,70}?)\s+"
        r"(\d+(?:\.\d+)?)\s+"
        r"([$€£₹¥]?\s*\d[\d,.]*\.\d{2})\s+"
        r"([$€£₹¥]?\s*\d[\d,.]*\.\d{2})\s*$"
    )
    for match in pattern.finditer(text):
        description = clean_line(match.group(1))
        if normalize_header(description) in {
            "description",
            "item",
            "subtotal",
            "tax",
            "tax gst",
            "total",
        }:
            continue
        items.append(
            {
                "Filename": filename,
                "Vendor": vendor,
                "Description": description,
                "Qty": parse_number(match.group(2)),
                "Unit Price": parse_amount(match.group(3)),
                "Line Total": parse_amount(match.group(4)),
            }
        )
    return items


def validate_invoice(
    fields: dict[str, object],
    line_items: list[dict[str, object]],
    tolerance: Decimal = Decimal("0.05"),
) -> tuple[list[str], str]:
    warnings: list[str] = []
    required_fields = [
        "Vendor Name",
        "Invoice Number",
        "Invoice Date",
        "PO Number",
        "Subtotal",
        "Tax/GST",
        "Total Amount",
    ]
    for field in required_fields:
        value = fields[field]
        if (
            value is None
            or value == NOT_FOUND
            or (isinstance(value, str) and not value.strip())
            or (not isinstance(value, (list, dict)) and pd.isna(value))
        ):
            warnings.append(f"Missing {field}")

    subtotal = parse_amount(fields["Subtotal"])
    tax = parse_amount(fields["Tax/GST"])
    total = parse_amount(fields["Total Amount"])
    if subtotal is not None and tax is not None and total is not None:
        calculated_total = subtotal + tax
        if abs(calculated_total - total) > tolerance:
            warnings.append(
                "Subtotal + Tax does not match Total Amount "
                f"({calculated_total:.2f} vs {total:.2f})"
            )
    if not line_items:
        warnings.append("No line items extracted")

    status = "✅ Verified" if not warnings else "⚠️ Review Needed"
    return warnings, status


def process_document(
    filename: str,
    text: str,
    tables: list[list[list[str | None]]],
) -> tuple[dict[str, Any], list[dict[str, object]], list[str], str]:
    vendor = extract_vendor(text)
    fields: dict[str, object] = {
        "Filename": filename,
        "Vendor Name": vendor,
        "Invoice Number": extract_invoice_number(text),
        "Invoice Date": extract_invoice_date(text),
        "PO Number": extract_po_number(text),
        "Subtotal": extract_amount(text, ("subtotal",)),
        "Tax/GST": extract_amount(
            text,
            ("tax(?:\\s*/\\s*gst)?", "gst", "vat"),
        ),
        "Total Amount": extract_amount(
            text,
            (
                "total\\s+amount\\s+due",
                "balance\\s+due",
                "grand\\s+total",
            ),
        ),
    }
    line_items = parse_line_items(tables, filename, vendor)
    if not line_items:
        line_items = parse_text_line_items(text, filename, vendor)
    warnings, status = validate_invoice(fields, line_items)
    fields["Status"] = status
    return fields, line_items, warnings, text


def extract_pdf(
    uploaded_file: Any,
) -> tuple[dict[str, Any], list[dict[str, object]], list[str], str]:
    try:
        with pdfplumber.open(uploaded_file) as pdf:
            text = "\n".join(page.extract_text() or "" for page in pdf.pages)
            tables = [
                table
                for page in pdf.pages
                for table in (page.extract_tables() or [])
            ]
    except Exception as exc:
        fields = {
            "Filename": uploaded_file.name,
            "Vendor Name": NOT_FOUND,
            "Invoice Number": NOT_FOUND,
            "Invoice Date": NOT_FOUND,
            "PO Number": NOT_FOUND,
            "Subtotal": None,
            "Tax/GST": None,
            "Total Amount": None,
            "Status": "⚠️ Review Needed",
        }
        return (
            fields,
            [],
            [f"Could not read {uploaded_file.name}: {type(exc).__name__}"],
            "",
        )

    if not text.strip():
        fields = {
            "Filename": uploaded_file.name,
            "Vendor Name": NOT_FOUND,
            "Invoice Number": NOT_FOUND,
            "Invoice Date": NOT_FOUND,
            "PO Number": NOT_FOUND,
            "Subtotal": None,
            "Tax/GST": None,
            "Total Amount": None,
            "Status": "⚠️ Review Needed",
        }
        return fields, [], [f"No readable text found in {uploaded_file.name}"], ""

    return process_document(uploaded_file.name, text, tables)


def build_summary_dataframe(rows: list[dict[str, Any]]) -> pd.DataFrame:
    dataframe = pd.DataFrame(rows, columns=SUMMARY_COLUMNS)
    for column in ("Subtotal", "Tax/GST", "Total Amount"):
        dataframe[column] = dataframe[column].map(parse_amount)
    dataframe["Status"] = dataframe["Status"].map(
        lambda value: [value] if isinstance(value, str) else []
    )
    return dataframe


def rebuild_summary_status(
    dataframe: pd.DataFrame,
    tolerance: Decimal,
    line_items: pd.DataFrame,
) -> pd.DataFrame:
    updated = dataframe.copy()
    status_values: list[list[str]] = []
    for row in updated.itertuples(index=False):
        fields = {
            "Vendor Name": row[1],
            "Invoice Number": row[2],
            "Invoice Date": row[3],
            "PO Number": row[4],
            "Subtotal": row[5],
            "Tax/GST": row[6],
            "Total Amount": row[7],
        }
        file_items = [
            item
            for item in line_items.to_dict("records")
            if item["Filename"] == row[0]
        ]
        warnings, status = validate_invoice(fields, file_items, tolerance)
        status_values.append([status])
    updated["Status"] = status_values
    return updated


def collect_validation_warnings(
    dataframe: pd.DataFrame,
    line_items: pd.DataFrame,
    tolerance: Decimal,
) -> list[str]:
    warnings: list[str] = []
    line_item_records = line_items.to_dict("records")
    for row in dataframe.itertuples(index=False):
        fields = {
            "Vendor Name": row[1],
            "Invoice Number": row[2],
            "Invoice Date": row[3],
            "PO Number": row[4],
            "Subtotal": row[5],
            "Tax/GST": row[6],
            "Total Amount": row[7],
        }
        file_items = [
            item
            for item in line_item_records
            if item["Filename"] == row[0]
        ]
        file_warnings, _ = validate_invoice(fields, file_items, tolerance)
        warnings.extend(
            f"{row[0]}: {warning}" for warning in file_warnings
        )
    return warnings


def build_excel(
    summary: pd.DataFrame,
    line_items: pd.DataFrame,
    include_line_items: bool,
    include_summary_kpis: bool,
    total_value: Decimal,
    warning_count: int,
) -> bytes:
    workbook = Workbook()
    summary_sheet = workbook.active
    summary_sheet.title = "Invoice Summary"
    summary_export = summary.copy()
    summary_export["Status"] = summary_export["Status"].map(
        lambda value: value[0] if isinstance(value, list) and value else ""
    )
    summary_sheet.append(list(summary_export.columns))

    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(color="FFFFFF", bold=True)
    for cell in summary_sheet[1]:
        cell.fill = header_fill
        cell.font = header_font

    for row in summary_export.itertuples(index=False, name=None):
        summary_sheet.append(list(row))

    sheets = [summary_sheet]
    if include_summary_kpis:
        kpi_sheet = workbook.create_sheet("Summary KPIs")
        kpi_sheet.append(["Metric", "Value"])
        kpi_sheet.append(["Files Processed", len(summary)])
        kpi_sheet.append(["Total Value", float(total_value)])
        kpi_sheet.append(["Line Items Extracted", len(line_items)])
        kpi_sheet.append(["Validation Warnings", warning_count])
        for cell in kpi_sheet[1]:
            cell.fill = header_fill
            cell.font = header_font
        sheets.append(kpi_sheet)

    if include_line_items:
        line_sheet = workbook.create_sheet("All Line Items")
        line_sheet.append(list(line_items.columns))
        for cell in line_sheet[1]:
            cell.fill = header_fill
            cell.font = header_font
        for row in line_items.itertuples(index=False, name=None):
            line_sheet.append(list(row))
        sheets.append(line_sheet)

    for sheet in sheets:
        for column_index, column_name in enumerate(sheet[1], start=1):
            value_lengths = [
                len(
                    str(
                        sheet.cell(
                            row=row_index,
                            column=column_index,
                        ).value
                        or ""
                    )
                )
                for row_index in range(2, sheet.max_row + 1)
            ]
            max_length = max([len(str(column_name)), *value_lengths])
            sheet.column_dimensions[get_column_letter(column_index)].width = min(
                max_length + 2, 45
            )

    output = io.BytesIO()
    workbook.save(output)
    return output.getvalue()


def get_file_signature(files: list[Any]) -> tuple[tuple[str, int, str], ...]:
    return tuple(
        (
            file.name,
            getattr(file, "size", 0),
            str(getattr(file, "file_id", file.name)),
        )
        for file in files
    )


def format_invoice_date(value: object, date_format: str) -> str:
    if not isinstance(value, str) or value == NOT_FOUND:
        return NOT_FOUND
    if date_format == "Original":
        return value

    parsed = None
    for date_pattern in (
        "%Y-%m-%d",
        "%m/%d/%Y",
        "%d/%m/%Y",
        "%b %d, %Y",
        "%B %d, %Y",
    ):
        try:
            parsed = pd.to_datetime(value, format=date_pattern).date()
            break
        except ValueError:
            continue

    if parsed is None:
        return value
    if date_format == "YYYY-MM-DD":
        return parsed.strftime("%Y-%m-%d")
    return parsed.strftime("%m/%d/%Y")


def sanitize_filename(value: str) -> str:
    cleaned = re.sub(r"[^\w.-]+", "_", value.strip())
    return cleaned.strip("._") or "extracted_invoices"


def load_documents(files: list[Any]) -> tuple[
    list[dict[str, Any]],
    list[dict[str, object]],
    list[str],
    dict[str, str],
]:
    rows: list[dict[str, Any]] = []
    items: list[dict[str, object]] = []
    warnings: list[str] = []
    raw_text: dict[str, str] = {}
    for uploaded_file in files:
        row, file_items, file_warnings, text = extract_pdf(uploaded_file)
        rows.append(row)
        items.extend(file_items)
        warnings.extend(
            f"{uploaded_file.name}: {warning}" for warning in file_warnings
        )
        raw_text[uploaded_file.name] = text
    return rows, items, warnings, raw_text


st.set_page_config(
    page_title="InvoiceFlow — PDF to Excel",
    page_icon=":material/receipt_long:",
    layout="wide",
)

st.session_state.setdefault("summary_data", pd.DataFrame(columns=SUMMARY_COLUMNS))
st.session_state.setdefault("line_items_data", pd.DataFrame(columns=LINE_ITEM_COLUMNS))
st.session_state.setdefault("raw_text", {})
st.session_state.setdefault("warnings", [])

st.html(
    """
    <style>
    .invoiceflow-hero {
        padding: 2.1rem 2.2rem;
        border-radius: 18px;
        color: white;
        background: linear-gradient(120deg, #1E3A8A 0%, #0EA5E9 100%);
        box-shadow: 0 12px 32px rgba(30, 58, 138, 0.18);
    }
    .invoiceflow-hero h1 {
        margin: 0 0 0.45rem;
        color: white;
        font-size: clamp(2rem, 4vw, 3.25rem);
        line-height: 1.1;
    }
    .invoiceflow-hero p {
        margin: 0;
        color: rgba(255, 255, 255, 0.92);
        font-size: 1.05rem;
    }
    .st-key-kpi-files { border-left: 5px solid #2563EB !important; background: #EFF6FF; }
    .st-key-kpi-value { border-left: 5px solid #10B981 !important; background: #ECFDF5; }
    .st-key-kpi-items { border-left: 5px solid #6366F1 !important; background: #EEF2FF; }
    .st-key-kpi-warnings { border-left: 5px solid #F59E0B !important; background: #FFFBEB; }
    .st-key-kpi-clear { border-left: 5px solid #10B981 !important; background: #ECFDF5; }
    </style>
    """
)
st.html(
    """
    <div class="invoiceflow-hero">
        <h1>InvoiceFlow — PDF to Excel</h1>
        <p>Upload commercial invoices, validate every total, and export a clean workbook in minutes.</p>
    </div>
    """
)

with st.sidebar:
    st.header("Controls")
    with st.expander("Quick Start Guide", expanded=True):
        st.markdown(
            """
1. Upload one or more PDF invoices.
2. Review extracted fields and validation.
3. Download your Excel or CSV export.
"""
        )

    st.subheader("Display & Formatting")
    currency_symbol = st.selectbox(
        "Currency symbol",
        ["$", "€", "£", "CAD $"],
        index=0,
    )
    date_format = st.selectbox(
        "Date format",
        ["Original", "YYYY-MM-DD", "MM/DD/YYYY"],
        index=0,
    )

    st.subheader("Validation Settings")
    tolerance = st.slider(
        "Math tolerance",
        min_value=0.01,
        max_value=1.00,
        value=0.05,
        step=0.01,
        format="$%.2f",
    )

    st.subheader("Table Filter")
    table_filter = st.segmented_control(
        "Invoice status",
        ["All Invoices", "Needs Review Only", "Verified Only"],
        default="All Invoices",
        label_visibility="collapsed",
    )

    st.subheader("Export Options")
    include_line_items = st.checkbox(
        "Include Line Items sheet in Excel",
        value=True,
    )
    include_summary_kpis = st.checkbox(
        "Include Summary KPIs sheet",
        value=True,
    )
    export_filename = st.text_input(
        "Export filename",
        value="extracted_invoices",
    )

uploaded_files = st.file_uploader(
    "Upload invoice PDFs",
    type=["pdf"],
    accept_multiple_files=True,
    help="Upload one or more commercial invoices.",
)

if uploaded_files:
    signature = get_file_signature(uploaded_files)
    if st.session_state.get("upload_signature") != signature:
        rows, items, warnings, raw_text = load_documents(uploaded_files)
        st.session_state["upload_signature"] = signature
        st.session_state["summary_data"] = build_summary_dataframe(rows)
        st.session_state["line_items_data"] = pd.DataFrame(
            items,
            columns=LINE_ITEM_COLUMNS,
        )
        st.session_state["warnings"] = warnings
        st.session_state["raw_text"] = raw_text
elif "upload_signature" in st.session_state:
    st.session_state["upload_signature"] = None
    st.session_state["summary_data"] = pd.DataFrame(columns=SUMMARY_COLUMNS)
    st.session_state["line_items_data"] = pd.DataFrame(
        columns=LINE_ITEM_COLUMNS
    )
    st.session_state["warnings"] = []
    st.session_state["raw_text"] = {}

summary = st.session_state["summary_data"]
line_items = st.session_state["line_items_data"]
raw_text = st.session_state["raw_text"]
tolerance_decimal = Decimal(str(tolerance))
if not summary.empty:
    summary = rebuild_summary_status(summary, tolerance_decimal, line_items)
    st.session_state["summary_data"] = summary
warnings = collect_validation_warnings(
    summary,
    line_items,
    tolerance_decimal,
)
st.session_state["warnings"] = warnings

if summary.empty:
    st.subheader("How InvoiceFlow works")
    onboarding_columns = st.columns(3)
    onboarding = [
        ("1", "Drop PDFs", "Upload one or many commercial invoices.", "upload_file"),
        (
            "2",
            "Auto-Validate & Edit",
            "Review fields, line items, and math checks.",
            "fact_check",
        ),
        (
            "3",
            "Download Excel",
            "Export a clean, structured workbook.",
            "download",
        ),
    ]
    for column, (number, title, description, icon) in zip(
        onboarding_columns, onboarding
    ):
        with column:
            with st.container(border=True):
                st.caption(f"Step {number}")
                st.subheader(title)
                st.write(description)
                st.badge(
                    "Ready",
                    icon=f":material/{icon}:",
                    color="blue",
                )
    st.stop()

total_value = sum(
    (parse_amount(value) or Decimal("0")) for value in summary["Total Amount"]
)
metric_columns = st.columns(4)
with metric_columns[0]:
    with st.container(border=True, key="kpi-files"):
        st.badge("Files", icon=":material/upload_file:", color="blue")
        st.metric("Files Processed", len(summary))
with metric_columns[1]:
    with st.container(border=True, key="kpi-value"):
        st.badge("Revenue", icon=":material/payments:", color="green")
        st.metric("Total Value", f"{currency_symbol}{total_value:,.2f}")
with metric_columns[2]:
    with st.container(border=True, key="kpi-items"):
        st.badge("Items", icon=":material/list_alt:", color="violet")
        st.metric("Line Items Extracted", len(line_items))
with metric_columns[3]:
    warning_key = "kpi-warnings" if len(warnings) else "kpi-clear"
    with st.container(border=True, key=warning_key):
        st.badge(
            "Validation",
            icon=(
                ":material/warning:"
                if len(warnings)
                else ":material/check_circle:"
            ),
            color="orange" if len(warnings) else "green",
        )
        st.metric("Validation Warnings", len(warnings))

summary_tab, line_items_tab, inspector_tab = st.tabs(
    [
        ":material/table_view: Summary & Export",
        ":material/list_alt: Line Items",
        ":material/document_search: Document Inspector",
    ],
    on_change="rerun",
)

with summary_tab:
    if summary_tab.open:
        st.subheader("Invoice summary")
        st.caption("Edit extracted values directly. Validation updates after each edit.")

        visible_summary = summary.copy()
        visible_summary["Invoice Date"] = visible_summary["Invoice Date"].map(
            lambda value: format_invoice_date(value, date_format)
        )
        if table_filter == "Needs Review Only":
            visible_summary = visible_summary[
                visible_summary["Status"].apply(
                    lambda status: status == ["⚠️ Review Needed"]
                )
            ]
        elif table_filter == "Verified Only":
            visible_summary = visible_summary[
                visible_summary["Status"].apply(
                    lambda status: status == ["✅ Verified"]
                )
            ]

        edited_summary = st.data_editor(
            visible_summary,
            key="summary_editor",
            hide_index=True,
            column_config={
                "Filename": st.column_config.TextColumn(disabled=True, pinned=True),
                "Vendor Name": st.column_config.TextColumn(required=True),
                "Invoice Number": st.column_config.TextColumn(required=True),
                "Invoice Date": st.column_config.TextColumn(required=True),
                "PO Number": st.column_config.TextColumn(required=True),
                "Subtotal": st.column_config.NumberColumn(
                    format=f"{currency_symbol}%.2f",
                    min_value=0,
                    step=0.01,
                ),
                "Tax/GST": st.column_config.NumberColumn(
                    format=f"{currency_symbol}%.2f",
                    min_value=0,
                    step=0.01,
                ),
                "Total Amount": st.column_config.NumberColumn(
                    format=f"{currency_symbol}%.2f",
                    min_value=0,
                    step=0.01,
                ),
                "Status": st.column_config.MultiselectColumn(
                    options=["✅ Verified", "⚠️ Review Needed"],
                    color=["green", "orange"],
                    disabled=True,
                ),
            },
            alt="Editable invoice summary with validation status",
        )

        edited_rows = st.session_state.get("summary_editor", {}).get(
            "edited_rows",
            {},
        )
        if edited_rows:
            updated_summary = summary.copy()
            updated_summary.update(edited_summary)
            updated_summary = rebuild_summary_status(
                updated_summary,
                tolerance_decimal,
                line_items,
            )
            st.session_state["summary_data"] = updated_summary
            st.session_state["warnings"] = collect_validation_warnings(
                updated_summary,
                line_items,
                tolerance_decimal,
            )

        if warnings:
            with st.expander(
                f"{len(warnings)} validation warning(s)",
                icon=":material/warning:",
            ):
                for warning in warnings:
                    st.warning(warning, icon=":material/error:")

        export_columns = st.columns(2)
        with export_columns[0]:
            excel_summary = summary.copy()
            excel_summary["Invoice Date"] = excel_summary["Invoice Date"].map(
                lambda value: format_invoice_date(value, date_format)
            )
            excel_summary["Status"] = excel_summary["Status"].map(
                lambda value: value[0] if isinstance(value, list) and value else ""
            )
            st.download_button(
                "Download Excel (.xlsx)",
                data=build_excel(
                    excel_summary,
                    line_items,
                    include_line_items,
                    include_summary_kpis,
                    total_value,
                    len(warnings),
                ),
                file_name=f"{sanitize_filename(export_filename)}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                icon=":material/download:",
                width="stretch",
            )
        with export_columns[1]:
            csv_summary = summary.copy()
            csv_summary["Invoice Date"] = csv_summary["Invoice Date"].map(
                lambda value: format_invoice_date(value, date_format)
            )
            csv_summary["Status"] = csv_summary["Status"].map(
                lambda value: value[0] if isinstance(value, list) and value else ""
            )
            st.download_button(
                "Download CSV (.csv)",
                data=csv_summary.to_csv(index=False).encode("utf-8"),
                file_name=f"{sanitize_filename(export_filename)}.csv",
                mime="text/csv",
                icon=":material/download:",
                width="stretch",
            )

with line_items_tab:
    if line_items_tab.open:
        st.subheader("All extracted line items")
        vendor_options = ["All vendors", *sorted(line_items["Vendor"].dropna().unique())]
        vendor_filter = st.selectbox(
            "Filter by vendor",
            vendor_options,
        )
        filtered_items = line_items
        if vendor_filter != "All vendors":
            filtered_items = line_items[line_items["Vendor"] == vendor_filter]

        st.dataframe(
            filtered_items,
            key="line_items_table",
            hide_index=True,
            column_config={
                "Filename": st.column_config.TextColumn(pinned=True),
                "Vendor": st.column_config.TextColumn(pinned=True),
                "Description": st.column_config.TextColumn(width="large"),
                "Qty": st.column_config.NumberColumn(format="%.2f", step=1),
                "Unit Price": st.column_config.NumberColumn(
                    format=f"{currency_symbol}%.2f"
                ),
                "Line Total": st.column_config.NumberColumn(
                    format=f"{currency_symbol}%.2f"
                ),
            },
            alt="Extracted invoice line items filtered by vendor",
        )

with inspector_tab:
    if inspector_tab.open:
        st.subheader("Document inspector")
        selected_filename = st.selectbox(
            "Choose a document",
            list(raw_text),
        )
        selected_row = summary[
            summary["Filename"] == selected_filename
        ].iloc[0]

        inspector_columns = st.columns(2)
        with inspector_columns[0]:
            with st.container(border=True):
                st.markdown("**Extracted fields**")
                for field in SUMMARY_COLUMNS[1:-1]:
                    value = selected_row[field]
                    if field in {"Subtotal", "Tax/GST", "Total Amount"}:
                        value = (
                            f"{currency_symbol}{value:,.2f}"
                            if pd.notna(value)
                            else NOT_FOUND
                        )
                    elif field == "Invoice Date":
                        value = format_invoice_date(value, date_format)
                    st.text_input(
                        field,
                        value=str(value),
                        disabled=True,
                        key=f"inspect_{field}",
                    )
                status = selected_row["Status"]
                st.badge(
                    status[0],
                    icon=(
                        ":material/check_circle:"
                        if status == ["✅ Verified"]
                        else ":material/warning:"
                    ),
                    color="green" if status == ["✅ Verified"] else "orange",
                )

        with inspector_columns[1]:
            with st.container(border=True):
                st.markdown("**Raw extracted text**")
                st.code(raw_text[selected_filename] or "No text extracted.", language=None)
