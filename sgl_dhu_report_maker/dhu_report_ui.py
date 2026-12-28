#!/usr/bin/env python3
"""Windows 95 style GUI for dhu_report_gen.py."""

import os
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox

from dhu_report_gen import build, build_finishing, read_finishing, read_source

# Classic Windows 95 palette
WIN95_BG = "#C0C0C0"
WIN95_NAVY = "#000080"
WIN95_WHITE = "#FFFFFF"
WIN95_BLACK = "#000000"
WIN95_DARK = "#808080"

FONT_UI = ("MS Sans Serif", 9)
FONT_UI_BOLD = ("MS Sans Serif", 9, "bold")
FONT_MONO = ("Courier New", 9)


class Win95ReportApp:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("DHU Report Maker 95")
        self.root.configure(bg=WIN95_BG)
        self.root.resizable(False, False)

        self.input_var = tk.StringVar()
        self.output_var = tk.StringVar()
        self.mode_var = tk.StringVar(value="sewing")
        self.status_var = tk.StringVar(value="Ready")
        self.meta_var = tk.StringVar(value="No file loaded")
        self._busy = False

        self._build_menu()
        self._build_ui()
        self._center_window()

    def _build_menu(self) -> None:
        menubar = tk.Menu(self.root, bg=WIN95_BG, fg=WIN95_BLACK, relief="raised", bd=1)

        file_menu = tk.Menu(menubar, tearoff=0, bg=WIN95_BG, fg=WIN95_BLACK)
        file_menu.add_command(label="Open Input...", command=self._browse_input)
        file_menu.add_command(label="Save Output As...", command=self._browse_output)
        file_menu.add_separator()
        file_menu.add_command(label="Exit", command=self.root.destroy)
        menubar.add_cascade(label="File", menu=file_menu)

        help_menu = tk.Menu(menubar, tearoff=0, bg=WIN95_BG, fg=WIN95_BLACK)
        help_menu.add_command(label="About...", command=self._show_about)
        menubar.add_cascade(label="Help", menu=help_menu)

        self.root.config(menu=menubar)

    def _build_ui(self) -> None:
        outer = tk.Frame(self.root, bg=WIN95_BG, padx=8, pady=8)
        outer.pack(fill="both", expand=True)

        # Classic Win95 navy header banner
        banner = tk.Frame(outer, bg=WIN95_NAVY, relief="raised", bd=2, padx=8, pady=5)
        banner.pack(fill="x", pady=(0, 8))
        tk.Label(
            banner,
            text="Sewing End Line Inspection Report",
            bg=WIN95_NAVY,
            fg=WIN95_WHITE,
            font=FONT_UI_BOLD,
            anchor="w",
        ).pack(side="left")
        tk.Label(
            banner,
            text="v1.0",
            bg=WIN95_NAVY,
            fg=WIN95_BG,
            font=FONT_UI,
            anchor="e",
        ).pack(side="right")

        # Report mode toggle
        mode_box = tk.LabelFrame(
            outer,
            text=" Report Mode ",
            bg=WIN95_BG,
            fg=WIN95_BLACK,
            font=FONT_UI,
            relief="groove",
            bd=2,
            padx=8,
            pady=4,
        )
        mode_box.pack(fill="x", pady=(0, 8))

        for text, val in (("Sewing Output", "sewing"), ("Finishing", "finishing")):
            tk.Radiobutton(
                mode_box,
                text=text,
                variable=self.mode_var,
                value=val,
                command=self._on_mode_change,
                bg=WIN95_BG,
                fg=WIN95_BLACK,
                activebackground=WIN95_BG,
                activeforeground=WIN95_BLACK,
                selectcolor=WIN95_WHITE,
                font=FONT_UI,
                highlightthickness=0,
            ).pack(side="left", padx=(0, 18))

        # Files group box
        files_box = tk.LabelFrame(
            outer,
            text=" Report Files ",
            bg=WIN95_BG,
            fg=WIN95_BLACK,
            font=FONT_UI,
            relief="groove",
            bd=2,
            padx=8,
            pady=8,
        )
        files_box.pack(fill="x", pady=(0, 8))
        files_box.columnconfigure(1, weight=1)

        self._add_file_row(
            files_box,
            row=0,
            label="Input (.xlsx):",
            var=self.input_var,
            btn_text="Browse...",
            cmd=self._browse_input,
        )
        self._add_file_row(
            files_box,
            row=1,
            label="Output (.xlsx):",
            var=self.output_var,
            btn_text="Save As...",
            cmd=self._browse_output,
        )

        # Action buttons
        btn_row = tk.Frame(outer, bg=WIN95_BG)
        btn_row.pack(fill="x", pady=(0, 8))

        self.generate_btn = self._win95_button(
            btn_row, "Generate Report", self._start_generate, width=16, bold=True
        )
        self.generate_btn.pack(side="left", padx=(0, 6))

        self.open_btn = self._win95_button(
            btn_row, "Open Output", self._open_output, width=13
        )
        self.open_btn.config(state="disabled")
        self.open_btn.pack(side="left", padx=(0, 6))

        self._win95_button(btn_row, "Clear", self._clear, width=10).pack(side="right")

        # Output log group box
        log_box = tk.LabelFrame(
            outer,
            text=" Status Log ",
            bg=WIN95_BG,
            fg=WIN95_BLACK,
            font=FONT_UI,
            relief="groove",
            bd=2,
            padx=6,
            pady=6,
        )
        log_box.pack(fill="both", expand=True)

        log_frame = tk.Frame(log_box, bg=WIN95_BG)
        log_frame.pack(fill="both", expand=True)

        self.log_text = tk.Text(
            log_frame,
            height=9,
            width=62,
            bg=WIN95_WHITE,
            fg=WIN95_BLACK,
            font=FONT_MONO,
            relief="sunken",
            bd=2,
            state="disabled",
            wrap="word",
        )
        scrollbar = tk.Scrollbar(
            log_frame,
            command=self.log_text.yview,
            bg=WIN95_BG,
            troughcolor=WIN95_BG,
            relief="raised",
            bd=2,
        )
        self.log_text.config(yscrollcommand=scrollbar.set)
        self.log_text.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        # Bottom Win95 status bar
        status_bar = tk.Frame(self.root, bg=WIN95_BG, bd=1)
        status_bar.pack(fill="x", side="bottom", padx=4, pady=(0, 4))

        tk.Label(
            status_bar,
            textvariable=self.status_var,
            bg=WIN95_BG,
            fg=WIN95_BLACK,
            font=FONT_UI,
            relief="sunken",
            bd=1,
            anchor="w",
            padx=4,
            width=24,
        ).pack(side="left", fill="x", expand=True, padx=(0, 3))

        tk.Label(
            status_bar,
            textvariable=self.meta_var,
            bg=WIN95_BG,
            fg=WIN95_BLACK,
            font=FONT_UI,
            relief="sunken",
            bd=1,
            anchor="e",
            padx=4,
            width=16,
        ).pack(side="left", padx=(0, 3))

        tk.Label(
            status_bar,
            text="Developed by Rakib Hasan bulbul",
            bg=WIN95_BG,
            fg=WIN95_BLACK,
            font=FONT_UI,
            relief="sunken",
            bd=1,
            anchor="e",
            padx=4,
        ).pack(side="right")

        self._log("Select an input Excel file and click Generate Report.")

    def _add_file_row(
        self,
        parent: tk.LabelFrame,
        row: int,
        label: str,
        var: tk.StringVar,
        btn_text: str,
        cmd,
    ) -> None:
        pady = (0, 6) if row == 0 else (0, 0)
        tk.Label(
            parent,
            text=label,
            bg=WIN95_BG,
            fg=WIN95_BLACK,
            font=FONT_UI,
            anchor="w",
            width=13,
        ).grid(row=row, column=0, sticky="w", pady=pady)

        tk.Entry(
            parent,
            textvariable=var,
            bg=WIN95_WHITE,
            fg=WIN95_BLACK,
            font=FONT_UI,
            relief="sunken",
            bd=2,
            width=38,
            highlightthickness=0,
        ).grid(row=row, column=1, sticky="ew", padx=(4, 6), pady=pady)

        self._win95_button(parent, btn_text, cmd, width=10).grid(
            row=row, column=2, pady=pady
        )

    def _win95_button(
        self, parent: tk.Widget, text: str, command, width: int = 12, bold: bool = False
    ) -> tk.Button:
        return tk.Button(
            parent,
            text=text,
            command=command,
            bg=WIN95_BG,
            fg=WIN95_BLACK,
            activebackground=WIN95_BG,
            activeforeground=WIN95_BLACK,
            disabledforeground=WIN95_DARK,
            font=FONT_UI_BOLD if bold else FONT_UI,
            relief="raised",
            bd=2,
            width=width,
            pady=2,
            highlightthickness=1,
            highlightbackground=WIN95_BLACK,
        )

    def _center_window(self) -> None:
        self.root.update_idletasks()
        w = self.root.winfo_width()
        h = self.root.winfo_height()
        x = (self.root.winfo_screenwidth() - w) // 2
        y = (self.root.winfo_screenheight() - h) // 2
        self.root.geometry(f"+{x}+{y}")

    def _log(self, msg: str) -> None:
        self.log_text.config(state="normal")
        self.log_text.insert("end", f"{msg}\n")
        self.log_text.see("end")
        self.log_text.config(state="disabled")

    def _browse_input(self) -> None:
        path = filedialog.askopenfilename(
            title="Select Inspection Workbook",
            filetypes=[("Excel files", "*.xlsx *.xlsm"), ("All files", "*.*")],
        )
        if not path:
            return
        self.input_var.set(path)
        self.meta_var.set(Path(path).name)
        if not self.output_var.get().strip():
            self._set_default_output(path)

    def _set_default_output(self, src_path: str) -> None:
        src = Path(src_path)
        suffix = "finishing_report" if self.mode_var.get() == "finishing" else "sewing_report"
        self.output_var.set(str(src.with_name(f"{src.stem}_{suffix}.xlsx")))

    def _on_mode_change(self) -> None:
        src = self.input_var.get().strip()
        dst = self.output_var.get().strip()
        if src and (not dst or dst.endswith(("_sewing_report.xlsx", "_finishing_report.xlsx"))):
            self._set_default_output(src)

    def _browse_output(self) -> None:
        initial = self.output_var.get().strip() or "sewing_report.xlsx"
        path = filedialog.asksaveasfilename(
            title="Save Report As",
            defaultextension=".xlsx",
            initialfile=Path(initial).name,
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")],
        )
        if path:
            self.output_var.set(path)

    def _start_generate(self) -> None:
        if self._busy:
            return
        src = self.input_var.get().strip()
        dst = self.output_var.get().strip()
        if not src:
            messagebox.showwarning("Missing Input", "Please choose an input .xlsx file.")
            return
        if not os.path.isfile(src):
            messagebox.showerror("File Not Found", f"Input file not found:\n{src}")
            return
        if not dst:
            dst = str(Path(src).with_name("sewing_report.xlsx"))
            self.output_var.set(dst)

        mode = self.mode_var.get()
        self._busy = True
        self.generate_btn.config(state="disabled")
        self.open_btn.config(state="disabled")
        self.status_var.set("Generating report...")
        self._log(f"Mode: {'Finishing' if mode == 'finishing' else 'Sewing Output'}")
        self._log(f"Reading: {src}")

        threading.Thread(target=self._run_build, args=(src, dst, mode), daemon=True).start()

    def _run_build(self, src: str, dst: str, mode: str) -> None:
        try:
            if mode == "finishing":
                rows, period = read_finishing(src)
                build_finishing(rows, dst, period)
                detail = f"Processed {len(rows)} finishing rows."
            else:
                rows, totals, period = read_source(src)
                build(rows, totals, dst, period)
                defect_count = sum(1 for v in totals.values() if v)
                detail = f"Processed {len(rows)} data rows across {defect_count} defect types."
            if period:
                detail = f"Date: {period} | {detail}"
        except SystemExit as exc:
            self.root.after(0, self._on_error, str(exc))
        except Exception as exc:  # noqa: BLE001
            self.root.after(0, self._on_error, f"{type(exc).__name__}: {exc}")
        else:
            self.root.after(0, self._on_success, dst, len(rows), detail)

    def _on_success(self, dst: str, row_count: int, detail: str) -> None:
        self._busy = False
        self.generate_btn.config(state="normal")
        self.open_btn.config(state="normal")
        self.status_var.set("Done")
        self.meta_var.set(f"{row_count} rows")
        self._log(f"Saved: {dst}")
        self._log(detail)

    def _on_error(self, err: str) -> None:
        self._busy = False
        self.generate_btn.config(state="normal")
        self.status_var.set("Error")
        self._log(f"ERROR: {err}")
        messagebox.showerror("Report Generation Failed", err)

    def _open_output(self) -> None:
        dst = self.output_var.get().strip()
        if dst and os.path.isfile(dst):
            os.startfile(dst)
        else:
            messagebox.showwarning("Not Found", "Output file does not exist yet.")

    def _clear(self) -> None:
        if self._busy:
            return
        self.input_var.set("")
        self.output_var.set("")
        self.status_var.set("Ready")
        self.meta_var.set("No file loaded")
        self.open_btn.config(state="disabled")
        self.log_text.config(state="normal")
        self.log_text.delete("1.0", "end")
        self.log_text.config(state="disabled")
        self._log("Select an input Excel file and click Generate Report.")

    def _show_about(self) -> None:
        messagebox.showinfo(
            "About DHU Report Maker 95",
            "Southern Garments LTD\n"
            "Sewing End Line Inspection Report Generator\n\n"
            "Developed by Rakib Hasan bulbul",
        )


def main() -> None:
    root = tk.Tk()
    Win95ReportApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
