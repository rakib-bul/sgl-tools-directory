"""Workbook parsing, return/replace analysis, reporting, and Excel export."""

import re
from dataclasses import dataclass, field

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

TRACKED_QUANTITIES = [
    ("Issue Return Qty", "issuereturnqty"),
    ("Receive Return Qty", "receivereturnqty"),
    ("Replace Qty", "replaceqty"),
    ("Replace-Return Qty", "replacereturnqty"),
]
DETAIL_FIELDS = [
    ("Trans. Ref.", ("transref",)),
    ("Prod. ID", ("prodid",)),
    ("Date", ("transdate",)),
    ("Store", ("storename",)),
    ("Category", ("category",)),
    ("Group", ("groupname", "itemgroup", "itemsubgroup")),
    ("Item Description", ("itemdescription", "description", "itemdesc")),
    ("UOM", ("uom",)),
    ("Issue Qty", ("issueqty",)),
    ("Amount (TK)", ("amounttk",)),
    ("Amount (USD)", ("amountusd",)),
    ("Actual Amt", ("actualamt",)),
    ("Amount", ("amount",)),
    ("Department", ("department",)),
]
AMOUNT_NORMS = {"amounttk", "amountusd", "actualamt", "amount"}


def norm(s):
    return re.sub(r"[^a-z0-9]", "", str(s).lower())


def find_col(df, *keys):
    """First column whose normalised name is in keys."""
    for column in df.columns:
        if norm(column) in keys:
            return column
    return None


def fmt(value):
    return f"{value:,.0f}" if abs(value - round(value)) < 1e-9 else f"{value:,.2f}"


@dataclass
class Table:
    section: str
    sub: str
    header: list
    header_row: int
    rows: list = field(default_factory=list)
    total: tuple = None

    @property
    def label(self):
        return self.section if self.sub == "Order Item" else f"{self.section} / {self.sub}"


def unique_headers(row):
    last = max(i for i, cell in enumerate(row) if cell not in (None, ""))
    seen, headers = {}, []
    for index, cell in enumerate(row[:last + 1]):
        name = str(cell).strip() if cell not in (None, "") else f"(col {index + 1})"
        seen[name] = seen.get(name, 0) + 1
        headers.append(name if seen[name] == 1 else f"{name}.{seen[name] - 1}")
    return headers


def is_num(value):
    return isinstance(value, (int, float)) and not isinstance(value, bool)


def parse_report(path, sheet=None):
    workbook = load_workbook(path, data_only=True)
    worksheet = workbook[sheet] if sheet else workbook.worksheets[0]
    tables, meta = [], {"title": None, "company": None, "sheet": worksheet.title}
    section, sub, current = "Report", "Order Item", None

    for row_number, row in enumerate(worksheet.iter_rows(values_only=True), start=1):
        cells = [cell for cell in row if cell not in (None, "")]
        if not cells:
            continue
        first = row[0]
        first_text = first.strip() if isinstance(first, str) else None

        if first_text == "SL":
            current = Table(section, sub, unique_headers(row), row_number)
            tables.append(current)
        elif any(isinstance(cell, str) and cell.strip() == "Total:" for cell in row):
            if current is not None:
                current.total, current = row, None
        elif (current is not None and current.rows and cells
              and len(cells) < len(current.header)
              and all(is_num(cell) for cell in cells)):
            current.total, current = row, None
        elif is_num(first) and current is not None:
            current.rows.append(row)
        elif first_text and first_text.startswith("Company Name"):
            meta["company"] = first_text.split(":", 1)[-1].strip()
        elif first_text and len(cells) == 1:
            if first_text.lower().startswith("non order"):
                sub, current = "Non Order Item", None
            elif first_text.endswith(":"):
                section, sub, current = first_text.rstrip(":").strip(), "Order Item", None
            elif "report" in first_text.lower() and not meta["title"]:
                meta["title"] = first_text
    return tables, meta


def to_frame(table):
    column_count = len(table.header)
    rows = [list(row[:column_count]) + [None] * (column_count - len(row)) for row in table.rows]
    frame = pd.DataFrame(rows, columns=table.header)
    numeric_columns = {key for _, key in TRACKED_QUANTITIES} | AMOUNT_NORMS | {"issueqty"}
    for column in frame.columns:
        if norm(column) in numeric_columns:
            frame[column] = pd.to_numeric(frame[column], errors="coerce").fillna(0.0)
    return frame


def report_sheet_date(tables):
    """Return the date or date range found in the blocks' Trans. Date columns."""
    dates = set()
    for table in tables:
        frame = to_frame(table)
        date_column = find_col(frame, "transdate")
        if date_column is None:
            continue
        parsed_dates = pd.to_datetime(frame[date_column], errors="coerce", dayfirst=True)
        dates.update(parsed_dates.dropna().dt.date)

    if not dates:
        return "0"
    ordered_dates = sorted(dates)
    if len(ordered_dates) == 1:
        return ordered_dates[0].strftime("%d/%m/%Y")
    return f"{ordered_dates[0]:%d/%m/%Y} to {ordered_dates[-1]:%d/%m/%Y}"


def group_quantity_by_uom(frame, quantity_column, uom_column):
    """Return one subtotal per UOM, never combining different units."""
    if uom_column is None:
        return {"(UOM not stated)": float(frame[quantity_column].sum())}
    uoms = frame[uom_column].fillna("(blank)").astype(str).str.strip().replace("", "(blank)")
    return frame[quantity_column].groupby(uoms, sort=False).sum().to_dict()


def describe_uom_totals(totals):
    nonzero = [(uom, value) for uom, value in totals.items() if value != 0]
    if not nonzero:
        return "0 in each UOM"
    return "; ".join(f"{uom}: {fmt(float(value))}" for uom, value in nonzero)


def number_matches(left, right):
    return abs(float(left) - float(right)) <= max(0.005, abs(float(left)) * 1e-6)


def check_quantity_total(table, frame, column, quantity_name):
    if column is None:
        return {
            "Quantity": quantity_name,
            "Line sum by UOM": 0,
            "Report total": 0,
            "Status": "NO COLUMN",
        }

    uom_column = find_col(frame, "uom")
    totals_by_uom = group_quantity_by_uom(frame, column, uom_column)
    sum_by_uom = describe_uom_totals(totals_by_uom)
    if table.total is None:
        return {
            "Quantity": quantity_name,
            "Line sum by UOM": sum_by_uom,
            "Report total": 0,
            "Status": "NO TOTAL ROW",
        }
    active_totals = [value for value in totals_by_uom.values() if value != 0]
    if len(active_totals) > 1:
        return {
            "Quantity": quantity_name,
            "Line sum by UOM": sum_by_uom,
            "Report total": ", ".join(fmt(float(value)) for value in table.total if is_num(value)) or "none",
            "Status": "NOT COMPARABLE (multiple non-zero UOMs)",
        }

    line_total = float(active_totals[0]) if active_totals else 0.0
    report_values = [float(value) for value in table.total if is_num(value)]
    header_index = table.header.index(column)
    positioned_value = table.total[header_index] if header_index < len(table.total) else None
    if is_num(positioned_value) and number_matches(line_total, positioned_value):
        matching_values = [float(positioned_value)]
    else:
        matching_values = [value for value in report_values if number_matches(line_total, value)]

    if matching_values:
        status = "OK"
        report_total = ", ".join(fmt(value) for value in matching_values)
    else:
        status = "MISMATCH"
        report_total = ", ".join(fmt(value) for value in report_values) or "no numeric totals"
    return {
        "Quantity": quantity_name,
        "Line sum by UOM": sum_by_uom,
        "Report total": report_total,
        "Status": status,
    }


def display_value(value):
    if value is None or (not isinstance(value, (list, tuple, dict)) and pd.isna(value)):
        return 0
    if isinstance(value, str) and not value.strip():
        return 0
    return value


def build_summary_tables(tables):
    summary_rows, detail_rows, check_rows = [], [], []
    detail_columns = ["Section", "Block"] + [label for label, _ in DETAIL_FIELDS]
    detail_columns += [label for label, _ in TRACKED_QUANTITIES]
    summary_columns = ["Section", "Block", "UOM", "Lines"]
    for label, _ in TRACKED_QUANTITIES:
        summary_columns.extend([label, f"{label} non-zero lines"])

    for table in tables:
        frame = to_frame(table)
        quantity_columns = {}
        uom_column = find_col(frame, "uom")
        for label, normalized_name in TRACKED_QUANTITIES:
            column = find_col(frame, normalized_name)
            quantity_columns[label] = column
            check_rows.append({
                "Section": table.section,
                "Block": table.label,
                **check_quantity_total(table, frame, column, label),
            })

        if uom_column is None:
            uom_values = pd.Series("(UOM not stated)", index=frame.index, dtype="object")
        else:
            uom_values = (
                frame[uom_column].fillna("(blank)").astype(str).str.strip()
                .replace("", "(blank)")
            )
        uom_groups = [
            (uom, frame.index[uom_values.eq(uom)])
            for uom in dict.fromkeys(uom_values)
        ]
        if not uom_groups:
            uom_groups = [("", frame.index)]
        for uom, row_indices in uom_groups:
            uom_frame = frame.loc[row_indices]
            summary_row = {
                "Section": table.section,
                "Block": table.label,
                "UOM": uom,
                "Lines": len(uom_frame),
            }
            for label, _ in TRACKED_QUANTITIES:
                column = quantity_columns[label]
                if column is None:
                    summary_row[label] = 0
                    summary_row[f"{label} non-zero lines"] = 0
                    continue
                values = uom_frame[column]
                if label == "Issue Return Qty":
                    summary_row[label] = float(values.sum())
                else:
                    summary_row[label] = describe_uom_totals(
                        group_quantity_by_uom(uom_frame, column, uom_column)
                    )
                summary_row[f"{label} non-zero lines"] = int(values.ne(0).sum())
            summary_rows.append(summary_row)

        selected = pd.Series(False, index=frame.index)
        for column in quantity_columns.values():
            if column is not None:
                selected |= frame[column].ne(0)
        for _, source in frame.loc[selected].iterrows():
            detail = {"Section": table.section, "Block": table.label}
            for label, aliases in DETAIL_FIELDS:
                source_column = find_col(frame, *aliases)
                detail[label] = display_value(source[source_column]) if source_column else 0
            for label, _ in TRACKED_QUANTITIES:
                source_column = quantity_columns[label]
                detail[label] = display_value(source[source_column]) if source_column else 0
            detail_rows.append(detail)

    summary = pd.DataFrame(summary_rows, columns=summary_columns)
    details = pd.DataFrame(detail_rows, columns=detail_columns)
    checks = pd.DataFrame(
        check_rows,
        columns=["Section", "Block", "Quantity", "Line sum by UOM", "Report total", "Status"],
    )
    return summary, details, checks


def format_report(meta, summary, details, checks):
    output = [
        meta["title"] or "Store report summary",
        f"Company: {meta['company'] or '0'}",
        f"Sheet: {meta['sheet']}",
        "",
        "SUMMARY BY BLOCK",
        summary.to_string(index=False),
        "",
        "DETAIL LINES WITH NON-ZERO RETURN/REPLACE QUANTITIES",
        details.to_string(index=False),
        "",
        "TOTAL CHECKS",
        checks.to_string(index=False),
    ]
    return "\n".join(output)


def export_xlsx(path, summary, details, checks, sheet_date="0"):
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        summary.to_excel(writer, sheet_name="Summary", index=False)
        details.to_excel(writer, sheet_name="Detail", index=False, startrow=3)
        checks.to_excel(writer, sheet_name="Checks", index=False)
        detail_sheet = writer.book["Detail"]
        last_column = max(1, len(details.columns))
        last_table_row = 4 + len(details)
        footer_row = last_table_row + 2
        detail_sheet.merge_cells(start_row=1, start_column=1, end_row=1, end_column=last_column)
        detail_sheet.merge_cells(start_row=2, start_column=1, end_row=2, end_column=last_column)
        detail_sheet.merge_cells(
            start_row=footer_row, start_column=1, end_row=footer_row, end_column=last_column
        )
        detail_sheet.cell(row=1, column=1, value="SGL Store Return Report")
        detail_sheet.cell(row=2, column=1, value=f"Date: {sheet_date}")
        detail_sheet.cell(
            row=footer_row,
            column=1,
            value="Data collected from Logic ERP Date Wise Item Receive and Issue Multi Category Report",
        )
        table_border = Border(
            left=Side(style="thin", color="000000"),
            right=Side(style="thin", color="000000"),
            top=Side(style="thin", color="000000"),
            bottom=Side(style="thin", color="000000"),
        )

        for worksheet in writer.book.worksheets:
            header_row = 4 if worksheet.title == "Detail" else 1
            for cell in worksheet[header_row]:
                cell.font = Font(name="Arial", bold=True)
                cell.fill = PatternFill("solid", fgColor="D9E1F2")
            for row in worksheet.iter_rows(min_row=1, max_row=worksheet.max_row):
                for cell in row:
                    if cell.row != header_row:
                        cell.font = Font(name="Arial")
                    if worksheet.title == "Detail" and header_row <= cell.row <= last_table_row:
                        cell.border = table_border
            for column_index in range(1, worksheet.max_column + 1):
                if worksheet.title == "Detail":
                    values = (
                        worksheet.cell(row=row_index, column=column_index).value
                        for row_index in range(header_row, last_table_row + 1)
                    )
                else:
                    values = (
                        worksheet.cell(row=row_index, column=column_index).value
                        for row_index in range(1, worksheet.max_row + 1)
                    )
                width = max((len(str(value)) if value is not None else 0 for value in values), default=0)
                worksheet.column_dimensions[get_column_letter(column_index)].width = min(
                    max(width + 2, 10), 60
                )
            worksheet.freeze_panes = "A5" if worksheet.title == "Detail" else "A2"

        date_column = next(
            (
                column_index
                for column_index in range(1, detail_sheet.max_column + 1)
                if detail_sheet.cell(row=4, column=column_index).value == "Date"
            ),
            None,
        )
        if date_column is not None:
            for row_index in range(5, detail_sheet.max_row + 1):
                detail_sheet.cell(row=row_index, column=date_column).number_format = "dd/mm/yyyy"

        title_cell = detail_sheet.cell(row=1, column=1)
        title_cell.font = Font(name="Arial", bold=True, size=16)
        title_cell.alignment = Alignment(horizontal="center")
        date_cell = detail_sheet.cell(row=2, column=1)
        date_cell.font = Font(name="Arial", italic=True)
        date_cell.alignment = Alignment(horizontal="center")
        detail_sheet.cell(row=footer_row, column=1).font = Font(name="Arial", italic=True)
        detail_sheet.cell(row=footer_row, column=1).alignment = Alignment(wrap_text=True)
