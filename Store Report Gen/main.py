#!/usr/bin/env python3
"""Store Report entry point.

Usage:
    python main.py store_inv.xlsx
    python main.py store_inv.xlsx --xlsx store_inv_summary.xlsx

With no file argument, the Tkinter interface opens.
"""

import argparse
import sys

from analysis_engine import (
    build_summary_tables,
    export_xlsx,
    format_report,
    parse_report,
    report_sheet_date,
)
from ui import start_gui


def main():
    parser = argparse.ArgumentParser(
        description="Summarise a Date Wise Item Receive Issue Report (.xlsx)"
    )
    parser.add_argument("file", nargs="?", help="the report workbook")
    parser.add_argument("--sheet", help="sheet name (default: first sheet)")
    parser.add_argument("--xlsx", metavar="OUT.xlsx", help="also write the summary to an Excel file")
    args = parser.parse_args()

    if not args.file:
        start_gui()
        return

    try:
        tables, meta = parse_report(args.file, args.sheet)
    except Exception as error:
        sys.exit(f"Could not open report: {error}")
    if not tables:
        sys.exit("No tables found (looked for header rows starting with 'SL').")

    summary, details, checks = build_summary_tables(tables)
    print(format_report(meta, summary, details, checks))
    if args.xlsx:
        try:
            export_xlsx(args.xlsx, summary, details, checks, report_sheet_date(tables))
        except Exception as error:
            sys.exit(f"Could not write summary workbook: {error}")
        print(f"\nSummary workbook written to {args.xlsx}")


if __name__ == "__main__":
    main()
