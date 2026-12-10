import io
import re
from dataclasses import dataclass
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


@dataclass
class DemoInvoice:
    name: str
    text: str
    tables: list[list[list[str | None]]]


DEMO_INVOICES = [
    DemoInvoice(
        name="Northstar_Cloud_Services.pdf",
        text="""NORTHSTAR CLOUD SERVICES
        1200 Meridian Avenue, Seattle, WA 98101
        Invoice #: INV-2026-104
        Date Issued: 2026-11-15
        PO Number: PO-88421
        Bill To: Acme Robotics, Inc.

        Description                         Qty    Unit Price    Line Total
        Enterprise cloud platform            12       125.00        1500.00
        Managed security monitoring           3       275.00         825.00
        Data migration services               1       950.00         950.00
        Subtotal: 3275.00
        Tax/GST: 262.00
        Total Amount Due: $3,537.00
        """,
        tables=[
            [
                ["Description", "Qty", "Unit Price", "Line Total"],
                ["Enterprise cloud platform", "12", "$125.00", "$1,500.00"],
                ["Managed security monitoring", "3", "$275.00", "$825.00"],
                ["Data migration services", "1", "$950.00", "$950.00"],
            ]
        ],
    ),
    DemoInvoice(
        name="Apex_Logistics.pdf",
        text="""APEX LOGISTICS INTERNATIONAL
        88 Harbor Way, Rotterdam, Netherlands
        Invoice Number: INV-8892
        Invoice Date: 28/11/2026
        Purchase Order: PO-55270

        Description                         Qty    Unit Price    Line Total
        International freight                2       220.00         440.00
        Customs clearance                    1       180.00         180.00
        Insurance                            1        45.50          45.50
        Subtotal: 665.50
        Tax/GST: 53.24
        Balance Due: EUR 718.74
        """,
        tables=[
            [
                ["Description", "Qty", "Unit Price", "Line Total"],
                ["International freight", "2", "EUR 220.00", "EUR 440.00"],
                ["Customs clearance", "1", "EUR 180.00", "EUR 180.00"],
                ["Insurance", "1", "EUR 45.50", "EUR 45.50"],
            ]
        ],
    ),
    DemoInvoice(
        name="Summit_Office_Supplies.pdf",
        text="""SUMMIT OFFICE SUPPLIES LTD
        45 Commerce Street, London
        Inv #: INV-3301
        Date: Nov 15, 2026
        P.O. Number: PO-71304

        Description                         Qty    Unit Price    Line Total
        Ergonomic task chairs                8       149.99        1199.92
        Standing desks                       4       389.00        1556.00
        Installation and setup               1       275.00         275.00
        Subtotal: 3030.92
        Tax/GST: 606.18
        Grand Total: £3,637.10
        """,
        tables=[
            [
                ["Description", "Qty", "Unit Price", "Line Total"],
                ["Ergonomic task chairs", "8", "£149.99", "£1,199.92"],
                ["Standing desks", "4", "£389.00", "£1,556.00"],
                ["Installation and setup", "1", "£275.00", "£275.00"],
            ]
        ],
    ),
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
        if abs(calculated_total - total) > Decimal("0.05"):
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


def rebuild_summary_status(dataframe: pd.DataFrame) -> pd.DataFrame:
    updated = dataframe.copy()
    status_values: list[list[str]] = []
    for row in updated.itertuples(index=False):
        fields = {
            "Vendor Name": row._1,
            "Invoice Number": row._2,
            "Invoice Date": row._3,
            "PO Number": row._4,
            "Subtotal": row._5,
            "Tax/GST": row._6,
            "Total Amount": row._7,
        }
        file_items = [
            item
            for item in st.session_state["line_items_data"].to_dict("records")
            if item["Filename"] == row._0
        ]
        warnings, status = validate_invoice(fields, file_items)
        status_values.append([status])
    updated["Status"] = status_values
    return updated


def collect_validation_warnings(
    dataframe: pd.DataFrame,
    line_items: pd.DataFrame,
) -> list[str]:
    warnings: list[str] = []
    line_item_records = line_items.to_dict("records")
    for row in dataframe.itertuples(index=False):
        fields = {
            "Vendor Name": row._1,
            "Invoice Number": row._2,
            "Invoice Date": row._3,
            "PO Number": row._4,
            "Subtotal": row._5,
            "Tax/GST": row._6,
            "Total Amount": row._7,
        }
        file_items = [
            item
            for item in line_item_records
            if item["Filename"] == row._0
        ]
        file_warnings, _ = validate_invoice(fields, file_items)
        warnings.extend(
            f"{row._0}: {warning}" for warning in file_warnings
        )
    return warnings


def build_excel(summary: pd.DataFrame, line_items: pd.DataFrame) -> bytes:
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

    line_sheet = workbook.create_sheet("All Line Items")
    line_sheet.append(list(line_items.columns))
    for cell in line_sheet[1]:
        cell.fill = header_fill
        cell.font = header_font
    for row in line_items.itertuples(index=False, name=None):
        line_sheet.append(list(row))

    for sheet in (summary_sheet, line_sheet):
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


def load_demo_documents() -> tuple[
    list[dict[str, Any]],
    list[dict[str, object]],
    list[str],
    dict[str, str],
]:
    rows: list[dict[str, Any]] = []
    items: list[dict[str, object]] = []
    warnings: list[str] = []
    raw_text: dict[str, str] = {}
    for invoice in DEMO_INVOICES:
        row, file_items, file_warnings, text = process_document(
            invoice.name,
            invoice.text,
            invoice.tables,
        )
        rows.append(row)
        items.extend(file_items)
        warnings.extend(f"{invoice.name}: {warning}" for warning in file_warnings)
        raw_text[invoice.name] = text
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
st.session_state.setdefault("demo_mode", False)

with st.container(border=True):
    st.title(
        "InvoiceFlow — PDF to Excel",
        icon=":material/receipt_long:",
    )
    st.caption(
        "Turn complex commercial invoices into validated, export-ready spreadsheets."
    )

with st.sidebar:
    st.header("Quick start")
    st.markdown(
        """
1. Upload one or more PDFs or try the demo.
2. Review and edit extracted values.
3. Export the summary and line items.
"""
    )
    currency_symbol = st.selectbox(
        "Currency symbol",
        ["$", "€", "£"],
        index=0,
    )
    hide_verified = st.toggle("Hide verified rows", value=False)

uploader_column, demo_column = st.columns([3, 1], vertical_alignment="bottom")
with uploader_column:
    uploaded_files = st.file_uploader(
        "Upload invoice PDFs",
        type=["pdf"],
        accept_multiple_files=True,
        help="Upload one or more commercial invoices.",
    )
with demo_column:
    demo_clicked = st.button(
        "Try with 3 Sample Invoices",
        icon=":material/play_arrow:",
        type="primary",
        width="stretch",
    )

if uploaded_files:
    st.session_state["demo_mode"] = False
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
elif demo_clicked:
    st.session_state["demo_mode"] = True
    rows, items, warnings, raw_text = load_demo_documents()
    st.session_state["upload_signature"] = None
    st.session_state["summary_data"] = build_summary_dataframe(rows)
    st.session_state["line_items_data"] = pd.DataFrame(
        items,
        columns=LINE_ITEM_COLUMNS,
    )
    st.session_state["warnings"] = warnings
    st.session_state["raw_text"] = raw_text

summary = st.session_state["summary_data"]
line_items = st.session_state["line_items_data"]
warnings = st.session_state["warnings"]
raw_text = st.session_state["raw_text"]

if summary.empty:
    st.info(
        "Upload PDF invoices or use the sample invoices to explore InvoiceFlow.",
        icon=":material/upload_file:",
    )
    st.stop()

total_value = sum(
    (parse_amount(value) or Decimal("0")) for value in summary["Total Amount"]
)
metric_columns = st.columns(4)
with metric_columns[0]:
    with st.container(border=True):
        st.metric("Files Processed", len(summary))
with metric_columns[1]:
    with st.container(border=True):
        st.metric("Total Value", f"{currency_symbol}{total_value:,.2f}")
with metric_columns[2]:
    with st.container(border=True):
        st.metric("Line Items Extracted", len(line_items))
with metric_columns[3]:
    with st.container(border=True):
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

        visible_summary = summary
        if hide_verified:
            visible_summary = summary[
                summary["Status"].apply(
                    lambda status: status != ["✅ Verified"]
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

        if not edited_summary.equals(summary):
            updated_summary = summary.copy()
            updated_summary.update(edited_summary)
            updated_summary = rebuild_summary_status(updated_summary)
            st.session_state["summary_data"] = updated_summary
            st.session_state["warnings"] = collect_validation_warnings(
                updated_summary,
                line_items,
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
            excel_summary["Status"] = excel_summary["Status"].map(
                lambda value: value[0] if isinstance(value, list) and value else ""
            )
            st.download_button(
                "Download Excel (.xlsx)",
                data=build_excel(excel_summary, line_items),
                file_name="invoiceflow_export.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                icon=":material/download:",
                width="stretch",
            )
        with export_columns[1]:
            csv_summary = summary.copy()
            csv_summary["Status"] = csv_summary["Status"].map(
                lambda value: value[0] if isinstance(value, list) and value else ""
            )
            st.download_button(
                "Download CSV (.csv)",
                data=csv_summary.to_csv(index=False).encode("utf-8"),
                file_name="invoiceflow_summary.csv",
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
