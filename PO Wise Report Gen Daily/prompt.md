# Daily Production Report Generator

## Purpose
Process the Excel file `August/Po_wise_prod_31_aug_main.xlsx` and generate a cleaned, consolidated daily production report exported to `exported report/production_report.xlsx`.

## Workflow
1. **Load** the Excel file and extract the header row from row index 4 (`Line No`, `Buyer`, `Job`, `Style`, `PO`, `Item`, `Color`, `OR/Qty.`, `Cutting Qty.`, `Today Input`, `Today Sewing Output`).

2. **Select columns** — keep only the base columns (`Line No`, `Buyer`, `Job`, `Style`, `PO`, `Item`, `Color`) and metric columns (`OR/Qty.`, `Cutting Qty.`, `Today Input`, `Today Sewing Output`). Include `Lay Qty` if present.

3. **Filter blank/total rows** — remove rows where `Buyer` is NaN, contains "Total" or "Grand", or equals "Buyer" (repeated sub-headers).

4. **Clean numeric columns** — convert `OR/Qty.`, `Cutting Qty.`, `Today Input`, `Today Sewing Output` to numeric, stripping commas and spaces. 

5. **Forward-fill Line No** — strip whitespace, replace placeholder values (empty, "Line No", "nan", "None") with None, then forward-fill so every row gets its full line name (e.g., "Line 1A", "Line 2J"). Please note. the lines are Merged with two or more cells. Unmerge the cells and ensure lines matches with Their rows.

6. **Remove empty Line No rows** — drop any rows still without a Line No after forward-fill.

7. **Export** — select final columns, reset index, and save to `exported report/production_report.xlsx`.

## Output
- One Excel file at `exported report/production_report.xlsx`
- 175 data rows across 38 unique lines
- Each row retains its full Line No name (forward-filled for sub-entries)
- No empty Line No rows, no repeated header rows
