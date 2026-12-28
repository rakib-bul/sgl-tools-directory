"""Tkinter interface for the Store Report analysis engine."""

from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox

from analysis_engine import (
    build_summary_tables,
    export_xlsx,
    format_report,
    parse_report,
    report_sheet_date,
)


def start_gui():
    root = tk.Tk()
    root.title("Store Report")
    root.geometry("1000x720")
    root.minsize(760, 520)
    root.configure(background="#c0c0c0")

    gray, navy, white = "#c0c0c0", "#000080", "#ffffff"
    state = {"summary": None, "details": None, "checks": None, "meta": None, "sheet_date": "0"}
    file_var = tk.StringVar()
    status_var = tk.StringVar(value="Ready")

    def classic_button(parent, text, command, **options):
        return tk.Button(
            parent, text=text, command=command, background=gray,
            activebackground="#d4d0c8", relief="raised", borderwidth=2,
            padx=10, pady=3, font=("MS Sans Serif", 9), **options
        )

    def choose_file():
        path = filedialog.askopenfilename(
            parent=root,
            title="Open store report",
            filetypes=[("Excel workbooks", "*.xlsx"), ("All files", "*.*")]
        )
        if path:
            file_var.set(path)
            status_var.set("Workbook selected")

    def analyze():
        path = file_var.get().strip()
        if not path:
            messagebox.showwarning("No workbook selected", "Choose an Excel workbook first.", parent=root)
            return
        state["summary"], state["details"], state["checks"], state["meta"] = None, None, None, None
        state["sheet_date"] = "0"
        export_button.configure(state="disabled")
        output.configure(state="normal")
        output.delete("1.0", "end")
        output.configure(state="disabled")
        try:
            tables, meta = parse_report(path)
            if not tables:
                messagebox.showerror(
                    "No report tables found",
                    "No tables were found. The workbook should contain header rows starting with 'SL'.",
                    parent=root
                )
                status_var.set("No report tables found")
                return
            summary, details, checks = build_summary_tables(tables)
            report = format_report(meta, summary, details, checks)
            sheet_date = report_sheet_date(tables)
        except Exception as error:
            messagebox.showerror("Could not read workbook", str(error), parent=root)
            status_var.set("Could not read workbook")
            return

        output.configure(state="normal")
        output.delete("1.0", "end")
        lines = report.splitlines()
        for index, line in enumerate(lines):
            if line in {"SUMMARY BY BLOCK", "DETAIL LINES WITH NON-ZERO RETURN/REPLACE QUANTITIES",
                        "TOTAL CHECKS"}:
                output.insert("end", line + "\n", "heading")
            elif "MISMATCH" in line or "NOT COMPARABLE" in line:
                output.insert("end", line + "\n", "warning")
            elif line and index + 1 < len(lines) and lines[index + 1] and set(lines[index + 1]) == {"-"}:
                output.insert("end", line + "\n", "heading")
            elif line.startswith("  [!]"):
                output.insert("end", line + "\n", "warning")
            elif line.startswith("  [ok]"):
                output.insert("end", line + "\n", "success")
            else:
                output.insert("end", line + "\n")
        output.configure(state="disabled")
        state["summary"], state["details"], state["checks"], state["meta"], state["sheet_date"] = (
            summary, details, checks, meta, sheet_date
        )
        export_button.configure(state="normal")
        status_var.set(f"Loaded {Path(path).name}  |  {len(tables)} report blocks")

    def export_summary():
        if state["summary"] is None:
            return
        path = filedialog.asksaveasfilename(
            parent=root,
            title="Save summary workbook",
            defaultextension=".xlsx",
            initialfile="store_inv_summary.xlsx",
            filetypes=[("Excel workbooks", "*.xlsx")]
        )
        if not path:
            return
        try:
            export_xlsx(
                path, state["summary"], state["details"], state["checks"], state["sheet_date"]
            )
        except Exception as error:
            messagebox.showerror("Could not export workbook", str(error), parent=root)
            status_var.set("Export failed")
            return
        status_var.set(f"Summary saved to {Path(path).name}")
        messagebox.showinfo("Export complete", f"Summary workbook written to:\n{path}", parent=root)

    def handle_shortcut(event, action):
        if event.widget.winfo_toplevel() == root:
            action()

    menu = tk.Menu(root, tearoff=False, background=gray, activebackground=navy, activeforeground=white)
    file_menu = tk.Menu(menu, tearoff=False, background=gray, activebackground=navy, activeforeground=white)
    file_menu.add_command(label="Open...", accelerator="Ctrl+O", command=choose_file)
    file_menu.add_command(label="Analyze", accelerator="Ctrl+R", command=analyze)
    file_menu.add_command(label="Export summary...", command=export_summary)
    file_menu.add_separator()
    file_menu.add_command(label="Exit", command=root.destroy)
    menu.add_cascade(label="File", menu=file_menu)
    help_menu = tk.Menu(menu, tearoff=False, background=gray, activebackground=navy, activeforeground=white)
    help_menu.add_command(
        label="About",
        command=lambda: messagebox.showinfo(
            "About Store Report",
            "Store Report\nA Windows 98-inspired workbook summary tool.",
            parent=root
        )
    )
    menu.add_cascade(label="Help", menu=help_menu)
    root.configure(menu=menu)
    root.bind("<Control-o>", lambda event: handle_shortcut(event, choose_file))
    root.bind("<Control-r>", lambda event: handle_shortcut(event, analyze))

    title_bar = tk.Frame(root, background=navy, height=30, borderwidth=2, relief="raised")
    title_bar.pack(fill="x", padx=5, pady=(5, 0))
    title_bar.pack_propagate(False)
    tk.Label(
        title_bar, text="  Store Report", background=navy, foreground=white,
        font=("MS Sans Serif", 10, "bold"), anchor="w"
    ).pack(side="left", fill="both", expand=True)
    tk.Label(
        title_bar, text="  _   []   X  ", background=gray, foreground="#000000",
        font=("MS Sans Serif", 9, "bold"), relief="raised", borderwidth=2
    ).pack(side="right", padx=3, pady=2)

    controls = tk.Frame(root, background=gray, borderwidth=2, relief="groove", padx=8, pady=7)
    controls.pack(fill="x", padx=5, pady=5)
    tk.Label(controls, text="Workbook:", background=gray, font=("MS Sans Serif", 9)).grid(
        row=0, column=0, sticky="w", padx=(0, 6)
    )
    file_entry = tk.Entry(controls, textvariable=file_var, relief="sunken", borderwidth=2)
    file_entry.grid(row=0, column=1, sticky="ew", padx=(0, 6), ipady=3)
    classic_button(controls, "Browse...", choose_file).grid(row=0, column=2, padx=(0, 12))
    classic_button(controls, "Analyze", analyze, default="active").grid(row=0, column=3)
    controls.grid_columnconfigure(1, weight=1)

    panel = tk.Frame(root, background=gray, borderwidth=2, relief="sunken")
    panel.pack(fill="both", expand=True, padx=5, pady=(0, 5))
    output = tk.Text(
        panel, wrap="none", state="disabled", background=white, foreground="#000000",
        font=("Courier New", 10), borderwidth=0, padx=8, pady=8, undo=False
    )
    y_scroll = tk.Scrollbar(panel, orient="vertical", command=output.yview, relief="sunken")
    x_scroll = tk.Scrollbar(panel, orient="horizontal", command=output.xview, relief="sunken")
    output.configure(yscrollcommand=y_scroll.set, xscrollcommand=x_scroll.set)
    output.grid(row=0, column=0, sticky="nsew")
    y_scroll.grid(row=0, column=1, sticky="ns")
    x_scroll.grid(row=1, column=0, sticky="ew")
    panel.grid_rowconfigure(0, weight=1)
    panel.grid_columnconfigure(0, weight=1)
    output.tag_configure("heading", foreground=navy, font=("Courier New", 10, "bold"))
    output.tag_configure("warning", foreground="#a00000")
    output.tag_configure("success", foreground="#006000")
    output.configure(state="normal")
    output.insert("end", "Welcome to Store Report\n\nChoose a workbook and select Analyze to view its summary.")
    output.configure(state="disabled")

    footer = tk.Frame(root, background=gray, borderwidth=2, relief="sunken")
    footer.pack(fill="x", padx=5, pady=(0, 5))
    tk.Label(footer, textvariable=status_var, background=gray, anchor="w", padx=6).pack(
        side="left", fill="x", expand=True
    )
    export_button = classic_button(footer, "Export to Excel...", export_summary, state="disabled")
    export_button.pack(side="right", padx=4, pady=2)

    default_workbook = Path(__file__).with_name("store_inv.xlsx")
    if default_workbook.is_file():
        file_var.set(str(default_workbook))
        status_var.set("Ready to analyze the included workbook")
    root.mainloop()
