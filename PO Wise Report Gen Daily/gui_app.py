"""Sewing Report 95: line wise and floor wise reports from the daily sewing sheet.
Needs: pip install openpyxl   (Linux may also need: sudo apt install python3-tk)
"""
import re
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

TEXT = ["Buyer", "Job", "Style", "PO", "Item", "Color"]
NUMS = ["OR/Qty.", "Lay Qty", "Cutting Qty.", "Today Input", "TTL Input",
        "Today Sewing Output", "TTL Sewing Output", "TTL Rej", "Sewing WIP",
        "Previous Poly Output", "Today Poly Output", "TTL Poly Output",
        "Poly Rej.", "Poly WIP"]
ALL = TEXT + NUMS
OPTIONAL = ["Style", "Lay Qty", "Previous Poly Output", "Today Poly Output",
            "TTL Poly Output", "Poly Rej.", "Poly WIP"]
NO_LINE = "No Line (Poly)"
SKIP_LINES = {"1ax", "noline(poly)"}


def norm_line(name):
    return re.sub(r"[\s\-_]+", "", name).lower()


def num(v):
    return v if isinstance(v, (int, float)) else 0


def read_report(path):
    """Return (rows, report_date) from the daily sewing workbook."""
    ws = openpyxl.load_workbook(path, data_only=True).active
    rows, head, floor, line, date = [], {}, 0, None, ""
    for cells in ws.iter_rows(values_only=True):
        first = str(cells[0]).strip() if cells[0] is not None else ""
        if first.startswith("Date:"):
            date = first[5:].strip()
        elif first.startswith("Location"):
            m = re.search(r"Floor:\s*(\d+)", first)
            floor, line = int(m.group(1)) if m else floor, None
        elif first == "Line No":
            head = {str(v).strip(): i for i, v in enumerate(cells) if v}
            line = None
            missing = [c for c in ALL if c not in head]
            if missing:
                raise ValueError("Missing columns: " + ", ".join(missing))
        elif first.endswith("Total"):
            line = None
        elif head and cells[head["Buyer"]]:
            if first:
                line = re.sub(r"^Line\s+", "", first, flags=re.IGNORECASE)
            resolved_line = line or NO_LINE
            if norm_line(resolved_line) in SKIP_LINES:
                continue
            row = {c: cells[head[c]] for c in TEXT}
            row = {c: "" if v is None else str(v) for c, v in row.items()}
            row.update({c: num(cells[head[c]]) for c in NUMS})
            digit = re.match(r"\d+", line or "")
            row["Line"] = resolved_line
            row["Floor"] = int(digit.group()) if digit else floor
            rows.append(row)
    if not rows:
        raise ValueError("No data rows found. Is this the daily sewing report?")
    return rows, date


def total(label, items, cols, refs, kind, lead):
    """One total row. refs are the row positions that Excel should SUM."""
    vals = [label] + [""] * (lead - 1)
    vals += [sum(num(items[i][0][n]) for i in refs) if c in NUMS else ""
             for n, c in enumerate(cols, lead)]
    return (vals, kind, refs)


def group(rows, key):
    out = {}
    for r in rows:
        out.setdefault(key(r), []).append(r)
    return out


def merge(rows, cols):
    """Combine several source rows into one summary row."""
    return [sum(r[c] for r in rows) if c in NUMS else
            ", ".join(dict.fromkeys(r[c] for r in rows)) for c in cols]


def build_views(rows, selected):
    """Return {view name: (headers, [(values, kind, refs), ...])}."""
    floors = dict(sorted(group(rows, lambda r: r["Floor"]).items()))
    detail = [c for c in ALL if c in selected]
    summ = [c for c in detail if c not in ("Job", "PO", "Item", "Color")]

    line_view, grand_refs = [], []
    floor_view = []
    floor_pages = {}
    for f, frows in floors.items():
        lines = group(frows, lambda r: r["Line"])
        lines = dict(sorted(lines.items(), key=lambda kv: kv[0] == NO_LINE))

        start = len(line_view)
        for ln, lrows in lines.items():
            line_view.append(([f"Floor {f}", ln] + merge(lrows, summ), "", None))
        refs = list(range(start, len(line_view)))
        grand_refs.append(len(line_view))
        line_view.append(total(f"Floor {f} Total", line_view, summ, refs, "floor", 2))

        floor_view.append(([f"Floor {f}"] + merge(frows, summ), "", None))

        page, line_totals = [], []
        for ln, lrows in lines.items():
            start = len(page)
            for r in lrows:
                page.append(([ln] + [r[c] for c in detail], "", None))
            refs = list(range(start, len(page)))
            line_totals.append(len(page))
            page.append(total(f"{ln} Total", page, detail, refs, "line", 1))
        page.append(total(f"Floor {f} Total", page, detail, line_totals, "floor", 1))
        floor_pages[f"Floor {f}"] = (["Line"] + detail, page)

    buyer_cols = [c for c in summ if c != "Buyer"]
    buyer_view = [([b] + merge(brows, buyer_cols), "", None)
                  for b, brows in sorted(group(rows, lambda r: r["Buyer"]).items())]
    buyer_view.append(total("Grand Total", buyer_view, buyer_cols,
                            list(range(len(buyer_view))), "grand", 1))

    line_view.append(total("Grand Total", line_view, summ, grand_refs, "grand", 2))
    refs = list(range(len(floor_view)))
    floor_view.append(total("Grand Total", floor_view, summ, refs, "grand", 1))
    return {"Line Wise": (["Floor", "Line"] + summ, line_view),
            "Floor Summary": (["Floor"] + summ, floor_view),
            "Buyer Wise": (["Buyer"] + buyer_cols, buyer_view),
            **floor_pages}


def export(views, path, date):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    side = Side(style="thin", color="999999")
    border = Border(left=side, right=side, top=side, bottom=side)
    fills = {"head": "000080", "line": "DDEBF7", "floor": "FCE4D6", "grand": "F8CBAD"}
    for name, (headers, data) in views.items():
        ws = wb.create_sheet(name)
        ws.append([f"{name} Report"])
        ws.append([f"Southern Garments Limited | Date: {date}"])
        ws.append(["OR/Qty, Lay and Cutting repeat across rows, so totals can overstate."])
        ws.append(headers)
        for vals, kind, refs in data:
            out = list(vals)
            if refs is not None:
                for c, h in enumerate(headers):
                    if h in NUMS:
                        col = get_column_letter(c + 1)
                        cells = ",".join(f"{col}{i + 5}" for i in refs)
                        if refs == list(range(refs[0], refs[-1] + 1)):
                            cells = f"{col}{refs[0] + 5}:{col}{refs[-1] + 5}"
                        # Excel allows at most 255 arguments in SUM
                        out[c] = f"=SUM({cells})" if len(refs) <= 255 else vals[c]
            ws.append(out)
        for row in ws.iter_rows():
            kind = data[row[0].row - 5][1] if row[0].row > 4 else ""
            for cell in row:
                cell.font = Font(name="Arial", size=14 if cell.row == 1 else 10,
                                 bold=cell.row in (1, 4) or bool(kind),
                                 color="FFFFFF" if cell.row == 4 else "000000")
                if cell.row >= 4:
                    cell.border = border
                    cell.number_format = "#,##0;-#,##0;0"
                key = "head" if cell.row == 4 else kind
                if key:
                    cell.fill = PatternFill("solid", fgColor=fills[key])
        for c in range(1, len(headers) + 1):
            ws.column_dimensions[get_column_letter(c)].width = 16
        for cell in ws[4]:
            cell.alignment = Alignment(wrap_text=True)
        ws.freeze_panes = "C5"
        ws.page_setup.orientation = "landscape"
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToHeight = 0
        ws.print_title_rows = "4:4"
    wb.save(path)


GREY, NAVY = "#c0c0c0", "#000080"
FONT = ("MS Sans Serif", 9)


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Sewing Report 95")
        self.geometry("1100x640")
        self.configure(bg=GREY)
        self.option_add("*Font", FONT)
        self.option_add("*Background", GREY)
        self.rows, self.date, self.views = [], "", {}

        st = ttk.Style(self)
        st.theme_use("classic")
        st.configure("Treeview", background="white", fieldbackground="white", font=FONT)
        st.configure("Treeview.Heading", background=GREY, relief="raised", font=FONT)
        st.map("Treeview", background=[("selected", NAVY)],
               foreground=[("selected", "white")])

        menu = tk.Menu(self)
        fm = tk.Menu(menu, tearoff=0)
        fm.add_command(label="Open...", command=self.open_file)
        fm.add_command(label="Export to Excel...", command=self.save_file)
        fm.add_separator()
        fm.add_command(label="Exit", command=self.destroy)
        menu.add_cascade(label="File", menu=fm)
        self.config(menu=menu)

        tk.Label(self, text=" Daily Line / Floor Wise Production Report", bg=NAVY,
                 fg="white", anchor="w", font=FONT + ("bold",)).pack(fill="x", padx=3, pady=3)

        bar = tk.Frame(self, bd=2, relief="raised")
        bar.pack(fill="x", padx=3)
        self.button(bar, "Open...", self.open_file)
        self.button(bar, "Export Excel", self.save_file)
        tk.Label(bar, text="View:").pack(side="left", padx=(15, 3))
        self.view = tk.StringVar(value="Line Wise")
        self.picker = tk.OptionMenu(bar, self.view, "Line Wise")
        self.picker.config(relief="raised", bd=2, width=14, highlightthickness=0)
        self.picker.pack(side="left", pady=3)

        status = tk.Label(self, anchor="w", bd=2, relief="sunken")
        status.pack(side="bottom", fill="x", padx=3, pady=3)
        self.status = status

        side = tk.LabelFrame(self, text="Optional columns", bd=2, relief="groove")
        side.pack(side="left", fill="y", padx=6, pady=6)
        self.checks = {}
        for c in OPTIONAL:
            var = tk.BooleanVar(value=True)
            tk.Checkbutton(side, text=c, variable=var, command=self.refresh,
                           selectcolor="white", anchor="w",
                           highlightthickness=0).pack(fill="x", padx=4)
            self.checks[c] = var
        self.button(side, "Select All", lambda: self.set_all(True), "top")
        self.button(side, "Clear All", lambda: self.set_all(False), "top")

        box = tk.Frame(self, bd=2, relief="sunken")
        box.pack(side="left", fill="both", expand=True, padx=(0, 6), pady=6)
        self.tree = ttk.Treeview(box, show="headings")
        ys = tk.Scrollbar(box, command=self.tree.yview)
        xs = tk.Scrollbar(box, orient="horizontal", command=self.tree.xview)
        self.tree.config(yscrollcommand=ys.set, xscrollcommand=xs.set)
        ys.pack(side="right", fill="y")
        xs.pack(side="bottom", fill="x")
        self.tree.pack(fill="both", expand=True)
        for tag, colour in (("line", "#ddebf7"), ("floor", "#fce4d6"), ("grand", "#f8cbad")):
            self.tree.tag_configure(tag, background=colour)
        self.status.config(text="Ready. Open the daily sewing report to begin.")

    def button(self, parent, text, cmd, side="left"):
        tk.Button(parent, text=text, command=cmd, width=12, bd=2,
                  relief="raised").pack(side=side, padx=3, pady=3)

    def set_all(self, value):
        for var in self.checks.values():
            var.set(value)
        self.refresh()

    def open_file(self):
        path = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx *.xlsm")])
        if not path:
            return
        try:
            self.rows, self.date = read_report(path)
        except Exception as e:
            messagebox.showerror("Cannot open", str(e))
            return
        self.view.set("Line Wise")
        self.refresh()

    def refresh(self):
        if not self.rows:
            return
        selected = [c for c in ALL if c not in self.checks or self.checks[c].get()]
        self.views = build_views(self.rows, selected)
        m = self.picker["menu"]
        m.delete(0, "end")
        for name in self.views:
            m.add_command(label=name, command=lambda n=name: self.show(n))
        self.show(self.view.get())

    def show(self, name):
        self.view.set(name)
        headers, data = self.views[name]
        self.tree.delete(*self.tree.get_children())
        self.tree["columns"] = [str(i) for i in range(len(headers))]
        for i, h in enumerate(headers):
            self.tree.heading(str(i), text=h)
            self.tree.column(str(i), width=130 if h in TEXT or i == 0 else 105,
                             stretch=False, anchor="e" if h in NUMS else "w")
        for vals, kind, _ in data:
            shown = [f"{v:,}" if isinstance(v, (int, float)) else v for v in vals]
            self.tree.insert("", "end", values=shown, tags=(kind,))
        self.status.config(text=f"{name} | Date: {self.date} | {len(data)} rows")

    def save_file(self):
        if not self.views:
            messagebox.showinfo("Export", "Open a report first.")
            return
        path = filedialog.asksaveasfilename(
            defaultextension=".xlsx", filetypes=[("Excel files", "*.xlsx")],
            initialfile=f"line_floor_report_{self.date}.xlsx")
        if not path:
            return
        try:
            export(self.views, path, self.date)
        except Exception as e:
            messagebox.showerror("Export failed", str(e))
            return
        messagebox.showinfo("Export", "Report saved:\n" + path)


if __name__ == "__main__":
    App().mainloop()