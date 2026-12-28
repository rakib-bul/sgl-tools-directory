#!/usr/bin/env python3
"""Build the sewing end line inspection report as an Excel file.

Usage:  python sewing_report.py INPUT.xlsx [OUTPUT.xlsx]
Needs:  pip install openpyxl
"""
import datetime
import sys
from collections import defaultdict

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# Layout of the source sheet (column indexes are 0-based)
HEADER_ROW = 7                      # row holding the defect names
FIRST_DATA_ROW = 8
DEFECT_COLS = range(8, 148, 2)      # each count is followed by a % column
COL = dict(line=1, buyer=2, style=3, checked=4, good=5,
           defects=148, reject=149, alter=150, rectified=152)
DATA_HEADS = ["Line", "Buyer", "Style", "Checked", "Good", "Alter",
              "Reject", "Rectified", "Defects"]
KEYS = ["line", "buyer", "style", "checked", "good", "alter",
        "reject", "rectified", "defects"]


def num(v):
    return v if isinstance(v, (int, float)) else 0


def _extract_period(grid):
    """Find a date or date-range string in the top header rows of the sheet."""
    for row in grid[:5]:
        for val in row[:6]:
            if isinstance(val, (datetime.date, datetime.datetime)):
                return val.strftime("%d-%m-%Y")
            text = str(val or "").strip()
            low = text.lower()
            if ("from " in low and " to " in low) or low.startswith("date"):
                return text
    if len(grid) >= 3 and grid[2] and grid[2][0]:
        return str(grid[2][0]).strip()
    return ""


def read_source(path):
    ws = load_workbook(path, data_only=True).active
    grid = list(ws.iter_rows(values_only=True))
    period = _extract_period(grid)
    names = {c: str(grid[HEADER_ROW - 1][c]).strip() for c in DEFECT_COLS}
    rows, totals = [], defaultdict(float)
    for r in grid[FIRST_DATA_ROW - 1:]:
        line = str(r[COL["line"]] or "").strip()
        # skip blank, total and percentage rows
        if not line or "total" in f"{r[0]} {line}".lower() \
                or not num(r[COL["checked"]]):
            continue
        row = {k: str(r[COL[k]]).strip() for k in ("line", "buyer", "style")}
        row.update({k: num(r[COL[k]]) for k in KEYS[3:]})
        rows.append(row)
        for c, name in names.items():       # merges duplicate defect names
            totals[name] += num(r[c])
    if not rows:
        sys.exit("No data rows found. Check the layout settings.")
    return rows, totals, period


_THIN_SIDE = Side(style="thin", color="000000")
_ALL_BORDERS = Border(
    left=_THIN_SIDE, right=_THIN_SIDE, top=_THIN_SIDE, bottom=_THIN_SIDE
)


def add_table(ws, top, heads, body, formats=()):
    """Write a header and rows; formats maps 1-based column to number format."""
    formats = dict(formats)
    for c, h in enumerate(heads, 1):
        cell = ws.cell(top, c, h)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F4E78")
        cell.alignment = Alignment(wrap_text=True, vertical="center")
        cell.border = _ALL_BORDERS
    for i, values in enumerate(body, top + 1):
        for c, v in enumerate(values, 1):
            cell = ws.cell(i, c, v)
            cell.border = _ALL_BORDERS
            if c in formats:
                cell.number_format = formats[c]
    return top + len(body)


def title(ws, row, text, size=12):
    ws.cell(row, 1, text).font = Font(bold=True, size=size)


def widths(ws, *values):
    for i, w in enumerate(values, 1):
        ws.column_dimensions[get_column_letter(i)].width = w


def build(rows, defect_totals, out, period=""):
    wb = Workbook()
    summary = wb.active
    summary.title = "Summary"
    defects = wb.create_sheet("Defects")
    checks = wb.create_sheet("Data Quality")
    data = wb.create_sheet("Data")

    # Data sheet: every summary formula reads from here
    last = add_table(data, 1, DATA_HEADS, [[r[k] for k in KEYS] for r in rows],
                     {c: "#,##0" for c in range(4, 10)})
    widths(data, 12, 18, 24, 11, 11, 10, 10, 11, 10)
    data.freeze_panes = "A2"
    data.auto_filter.ref = f"A1:I{last}"

    def rng(key):
        col = get_column_letter(KEYS.index(key) + 1)
        return f"Data!${col}$2:${col}${last}"

    heads = ["Checked", "Good", "Alter", "Reject", "Alter pending",
             "Defects", "DHU %"]
    fmts = {**{c: "#,##0" for c in range(2, 8)}, 8: "0.00%"}

    def grouped(top, label, key, items):
        body = []
        for i, item in enumerate(items, top + 1):
            def s(k):
                return f"SUMIFS({rng(k)},{rng(key)},$A{i})"
            body.append([item, f"={s('checked')}", f"={s('good')}",
                         f"={s('alter')}", f"={s('reject')}",
                         f"={s('alter')}-{s('rectified')}",
                         f"={s('defects')}", f"=IF(B{i}=0,0,G{i}/B{i})"])
        return add_table(summary, top, [label] + heads, body, fmts)

    title(summary, 1, "Southern Garments LTD, Sewing End Line Inspection Report", 14)
    if period:
        summary.cell(2, 1, period).font = Font(italic=True, size=10)
    add_table(summary, 3, ["Total"] + heads, [[
        "All lines", *[f"=SUM({rng(k)})" for k in
                       ("checked", "good", "alter", "reject")],
        f"=D4-SUM({rng('rectified')})", f"=SUM({rng('defects')})",
        "=IF(B4=0,0,G4/B4)"]], fmts)

    by_buyer = defaultdict(float)
    for r in rows:
        by_buyer[r["buyer"]] += r["defects"]

    title(summary, 6, "By line")
    end = grouped(7, "Line", "line", sorted({r["line"] for r in rows}))
    title(summary, end + 2, "By buyer")
    grouped(end + 3, "Buyer", "buyer",
            sorted(by_buyer, key=by_buyer.get, reverse=True))
    widths(summary, 22, 13, 13, 11, 11, 14, 11, 10)

    # Defect Pareto
    ranked = sorted(((k, v) for k, v in defect_totals.items() if v),
                    key=lambda x: -x[1])
    n = len(ranked) + 1
    add_table(defects, 1, ["Defect type", "Count", "Share", "Cumulative"],
              [[k, v, f"=IF(SUM($B$2:$B${n})=0,0,B{i}/SUM($B$2:$B${n}))",
                f"=SUM($C$2:C{i})"]
               for i, (k, v) in enumerate(ranked, 2)],
              {2: "#,##0", 3: "0.0%", 4: "0.0%"})
    widths(defects, 36, 11, 10, 12)
    defects.freeze_panes = "A2"

    # Data quality findings
    silent = [r for r in rows
              if not r["defects"] and r["alter"] + r["reject"] > 0]
    zero = [r for r in rows if not r["defects"]]
    checked = sum(r["checked"] for r in rows)
    add_table(checks, 1, ["Check", "Result"], [
        ["Rows with no defects recorded", len(zero)],
        ["Share of checked pieces on those rows",
         sum(r["checked"] for r in zero) / checked],
        ["Rows with alter/reject but no defects", len(silent)],
        ["Pieces altered/rejected on those rows",
         sum(r["alter"] + r["reject"] for r in silent)],
        ["Rows where checked differs from good + alter + reject",
         sum(r["checked"] != r["good"] + r["alter"] + r["reject"]
             for r in rows)],
        ["Rows where rectified exceeds altered",
         sum(r["rectified"] > r["alter"] for r in rows)],
    ], {2: "#,##0"})
    checks["B3"].number_format = "0.0%"
    widths(checks, 55, 14)

    for ws in (summary, defects, checks):
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True

    wb.save(out)


FINISHING_FIRST_DATA_ROW = 7
FINISHING_HEADS = [
    "SL No", "Buyer", "Style", "Checked", "Good", "Reject", "Alter", "Spot",
    "Alter Replace", "Reject Replace", "Reject Balance", "Alter Balance", "Defects",
]
FINISHING_KEYS = [
    "sl", "buyer", "style", "checked", "good", "reject", "alter", "spot",
    "alter_replace", "reject_replace", "reject_balance", "alter_balance", "defects",
]


def read_finishing(path):
    ws = load_workbook(path, data_only=True).active
    grid = list(ws.iter_rows(values_only=True))
    period = _extract_period(grid)
    rows = []
    for r in grid[FINISHING_FIRST_DATA_ROW - 1:]:
        if len(r) < 16:
            continue
        sl = str(r[0] or "").strip()
        style = str(r[3] or "").strip()
        if not sl or "total" in f"{sl} {style}".lower() or not num(r[4]):
            continue
        rows.append({
            "sl": int(sl) if sl.isdigit() else sl,
            "buyer": str(r[2] or "").strip(),
            "style": style,
            "checked": num(r[4]),
            "good": num(r[5]),
            "defects": num(r[8]),
            "reject": num(r[9]),
            "alter": num(r[10]),
            "spot": num(r[11]),
            "alter_replace": num(r[12]),
            "reject_replace": num(r[13]),
            "reject_balance": num(r[14]),
            "alter_balance": num(r[15]),
        })
    if not rows:
        sys.exit("No finishing data rows found. Check the layout settings.")
    return rows, period


def build_finishing(rows, out, period=""):
    wb = Workbook()
    summary = wb.active
    summary.title = "Summary"
    checks = wb.create_sheet("Data Quality")
    data = wb.create_sheet("Data")

    last = add_table(
        data, 1, FINISHING_HEADS, [[r[k] for k in FINISHING_KEYS] for r in rows],
        {c: "#,##0" for c in range(4, 14)},
    )
    widths(data, 8, 18, 24, 11, 11, 10, 10, 10, 13, 14, 14, 13, 10)
    data.freeze_panes = "A2"
    data.auto_filter.ref = f"A1:M{last}"

    def rng(key):
        col = get_column_letter(FINISHING_KEYS.index(key) + 1)
        return f"Data!${col}$2:${col}${last}"

    heads = [
        "Checked", "Good", "Reject", "Alter", "Spot",
        "Reject Balance", "Alter Balance", "Defects", "DHU %", "Reject %",
    ]
    fmts = {**{c: "#,##0" for c in range(2, 10)}, 10: "0.00%", 11: "0.00%"}

    title(summary, 1, "Southern Garments LTD, Finishing Inspection Report", 14)
    if period:
        summary.cell(2, 1, period).font = Font(italic=True, size=10)

    add_table(summary, 3, ["Total"] + heads, [[
        "All buyers",
        *[f"=SUM({rng(k)})" for k in (
            "checked", "good", "reject", "alter", "spot",
            "reject_balance", "alter_balance", "defects",
        )],
        "=IF(B4=0,0,I4/B4)",
        "=IF(B4=0,0,D4/B4)",
    ]], fmts)

    by_buyer = defaultdict(float)
    for r in rows:
        by_buyer[r["buyer"]] += r["defects"] + r["reject"]

    buyers = sorted(by_buyer, key=by_buyer.get, reverse=True)
    body = []
    for i, buyer in enumerate(buyers, 8):
        def s(k):
            return f"SUMIFS({rng(k)},{rng('buyer')},$A{i})"
        body.append([
            buyer,
            f"={s('checked')}", f"={s('good')}", f"={s('reject')}",
            f"={s('alter')}", f"={s('spot')}", f"={s('reject_balance')}",
            f"={s('alter_balance')}", f"={s('defects')}",
            f"=IF(B{i}=0,0,I{i}/B{i})",
            f"=IF(B{i}=0,0,D{i}/B{i})",
        ])

    title(summary, 6, "By buyer")
    add_table(summary, 7, ["Buyer"] + heads, body, fmts)
    widths(summary, 22, 13, 13, 10, 10, 10, 14, 14, 10, 10, 10)

    silent = [
        r for r in rows
        if not r["defects"] and (r["reject"] + r["alter"] + r["spot"]) > 0
    ]
    zero = [r for r in rows if not r["defects"]]
    checked = sum(r["checked"] for r in rows)
    add_table(checks, 1, ["Check", "Result"], [
        ["Rows with no defects recorded", len(zero)],
        ["Share of checked pieces on those rows",
         sum(r["checked"] for r in zero) / checked],
        ["Rows with reject/alter/spot but no defects", len(silent)],
        ["Pieces rejected/altered/spotted on those rows",
         sum(r["reject"] + r["alter"] + r["spot"] for r in silent)],
        ["Rows where checked differs from good + reject + alter",
         sum(r["checked"] != r["good"] + r["reject"] + r["alter"] for r in rows)],
        ["Rows where reject balance exceeds reject",
         sum(r["reject_balance"] > r["reject"] for r in rows)],
    ], {2: "#,##0"})
    checks["B3"].number_format = "0.0%"
    widths(checks, 55, 14)

    for ws in (summary, checks):
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True

    wb.save(out)


def main():
    args = sys.argv[1:]
    finishing = False
    if "--finishing" in args:
        finishing = True
        args.remove("--finishing")
    if not args:
        sys.exit(__doc__)
    out = args[1] if len(args) > 1 else "sewing_report.xlsx"
    if finishing:
        rows, period = read_finishing(args[0])
        build_finishing(rows, out, period)
    else:
        rows, totals, period = read_source(args[0])
        build(rows, totals, out, period)
    print(f"Saved {out} ({len(rows)} data rows)")


if __name__ == "__main__":
    main()