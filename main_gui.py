import os
import gc
import pandas as pd
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from difflib import get_close_matches

from reportlab.platypus import (
    SimpleDocTemplate, Table, TableStyle, Paragraph
)
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib import colors

MAX_PDF_ROWS = 200_000

# -------------------- Utilities --------------------

def ensure_dirs():
    for d in [
        "output/combined",
        "output/pdf",
        "output/split",
        "output/logs"
    ]:
        os.makedirs(d, exist_ok=True)

def log_error(msg):
    with open("output/logs/errors.log", "a", encoding="utf-8") as f:
        f.write(msg + "\n")

def safe_name(val):
    return str(val).replace("/", "_").replace("\\", "_").strip()

# -------------------- PDF Utilities (FIXED) --------------------

def dataframe_to_pdf(df, pdf_path, report_title="Excel Report"):
    import pandas as pd
    from datetime import datetime
    from reportlab.platypus import (
        SimpleDocTemplate,
        Table,
        TableStyle,
        Paragraph,
        Spacer,
        PageBreak
    )
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib import colors
    from reportlab.platypus.doctemplate import BaseDocTemplate, PageTemplate, Frame

    # ================= PAGE SETUP =================
    PAGE_SIZE = landscape(A4)
    PAGE_WIDTH, PAGE_HEIGHT = PAGE_SIZE

    LEFT = 25
    RIGHT = 25
    TOP = 60
    BOTTOM = 40

    usable_width = PAGE_WIDTH - LEFT - RIGHT
    usable_height = PAGE_HEIGHT - TOP - BOTTOM

    # ================= DOCUMENT TEMPLATE =================
    doc = BaseDocTemplate(
        pdf_path,
        pagesize=PAGE_SIZE,
        leftMargin=LEFT,
        rightMargin=RIGHT,
        topMargin=TOP,
        bottomMargin=BOTTOM
    )

    frame = Frame(
        LEFT,
        BOTTOM,
        usable_width,
        usable_height,
        id="normal"
    )

    def add_page_number(canvas, doc):
        canvas.saveState()
        canvas.setFont("Helvetica", 8)

        # Header
        canvas.drawString(
            LEFT,
            PAGE_HEIGHT - 40,
            report_title
        )

        # Timestamp
        canvas.drawRightString(
            PAGE_WIDTH - RIGHT,
            PAGE_HEIGHT - 40,
            datetime.now().strftime("Generated on %d-%m-%Y %H:%M")
        )

        # Footer page number
        canvas.drawCentredString(
            PAGE_WIDTH / 2,
            20,
            f"Page {doc.page}"
        )

        canvas.restoreState()

    template = PageTemplate(id="template", frames=frame, onPage=add_page_number)
    doc.addPageTemplates([template])

    elements = []

    # ================= STYLES =================
    styles = getSampleStyleSheet()

    cell_style = ParagraphStyle(
        "cell_style",
        parent=styles["Normal"],
        fontSize=7,
        leading=9,
        wordWrap="LTR",
        splitLongWords=True,
        allowWidows=1,
        allowOrphans=1
    )

    header_style = ParagraphStyle(
        "header_style",
        parent=styles["Normal"],
        fontSize=8,
        leading=10,
        wordWrap="LTR",
        splitLongWords=True,
        textColor=colors.black
    )

    def wrap_cell(value, style):
        if pd.isna(value):
            return Paragraph("", style)
        return Paragraph(str(value), style)

       # ================= COLUMN WIDTH CALC =================
    col_count = len(df.columns)
    sample_df = df.head(400)  # safe sampling

    col_widths = []

    for idx, col in enumerate(df.columns):
        try:
            max_len = max(
                sample_df[col].astype(str).map(len).max(),
                len(str(col))
            )
        except:
            max_len = len(str(col))

        # -------- SPECIAL HANDLING FOR COLUMN 1 & 2 --------
        if idx in (0, 1):   # first two columns
            estimated = max_len * 6.5   # give more expansion factor
            estimated = max(90, min(300, estimated))
        else:
            estimated = max_len * 4.5
            estimated = max(60, min(200, estimated))

        col_widths.append(estimated)

    # -------- SCALE TO FIT PAGE STRICTLY --------
    total_width = sum(col_widths)

    if total_width > usable_width:
        scale = usable_width / total_width
        col_widths = [w * scale for w in col_widths]


    # ================= BUILD TABLE IN MEMORY SAFE CHUNKS =================
    ROWS_PER_CHUNK = 2000
    total_rows = len(df)
    start = 0

    while start < total_rows:
        end = min(start + ROWS_PER_CHUNK, total_rows)
        chunk = df.iloc[start:end]

        table_data = []

        # Header
        table_data.append(
            [wrap_cell(col, header_style) for col in df.columns]
        )

        # Rows
        for idx, row in enumerate(chunk.itertuples(index=False), start=0):
            row_data = []
            for val in row:
                row_data.append(wrap_cell(val, cell_style))
            table_data.append(row_data)

        table = Table(
            table_data,
            colWidths=col_widths,
            repeatRows=1
        )

        # Zebra striping
        style_commands = [
            ("GRID", (0, 0), (-1, -1), 0.25, colors.grey),
            ("BACKGROUND", (0, 0), (-1, 0), colors.lightgrey),
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("LEFTPADDING", (0, 0), (-1, -1), 4),
            ("RIGHTPADDING", (0, 0), (-1, -1), 4),
            ("TOPPADDING", (0, 0), (-1, -1), 2),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
        ]

        for i in range(1, len(table_data)):
            if i % 2 == 0:
                style_commands.append(
                    ("BACKGROUND", (0, i), (-1, i), colors.whitesmoke)
                )

        table.setStyle(TableStyle(style_commands))

        elements.append(table)

        start = end
        if start < total_rows:
            elements.append(PageBreak())

    # ================= BUILD =================
    doc.build(elements)


# -------------------- Split Utility --------------------

def split_by_column(df, column, out_base, source_file):
    os.makedirs(out_base, exist_ok=True)

    for val, group in df.groupby(column):
        fname = f"{safe_name(val)}_{source_file}.xlsx"
        out = os.path.join(out_base, fname)
        group.to_excel(out, index=False)

# -------------------- GUI APP --------------------

class ExcelTool(tk.Tk):

    def __init__(self):
        super().__init__()
        self.title("Excel Bulk Processing Tool")
        self.geometry("650x550")

        self.folder = ""
        self.headers = []
        self.selected_columns = []

        self.combine_var = tk.IntVar()
        self.pdf_var = tk.IntVar()
        self.split_var = tk.IntVar()
        self.split_column = tk.StringVar()

        ensure_dirs()
        self.create_ui()

    # -------------------- UI --------------------

    def create_ui(self):
        tk.Button(self, text="Select Folder", command=self.select_folder).pack(pady=5)
        tk.Button(self, text="Scan Headers", command=self.scan_headers).pack(pady=5)
        tk.Button(self, text="Select Columns (Combine)", command=self.select_columns).pack(pady=5)

        tk.Checkbutton(self, text="Combine Excel Files", variable=self.combine_var).pack()
        tk.Checkbutton(self, text="Convert XLSX to PDF", variable=self.pdf_var).pack()
        tk.Checkbutton(self, text="Split XLSX by Column", variable=self.split_var).pack()

        tk.Label(self, text="Split Column").pack(pady=5)
        self.split_menu = ttk.Combobox(self, textvariable=self.split_column, width=50)
        self.split_menu.pack()

        self.status = tk.Label(self, text="", fg="blue")
        self.status.pack(pady=5)

        self.progress = ttk.Progressbar(self, length=500, mode="determinate")
        self.progress.pack(pady=10)

        tk.Button(self, text="START PROCESSING", command=self.process).pack(pady=20)

    # -------------------- Actions --------------------

    def select_folder(self):
        self.folder = filedialog.askdirectory()
        if self.folder:
            messagebox.showinfo("Selected", self.folder)

    def scan_headers(self):
        if not self.folder:
            messagebox.showerror("Error", "Select folder first")
            return

        headers = set()
        for f in os.listdir(self.folder):
            if f.endswith(".xlsx"):
                try:
                    df = pd.read_excel(
                        os.path.join(self.folder, f),
                        nrows=1,
                        dtype=str
                    )
                    headers.update(df.columns)
                except Exception as e:
                    log_error(f"{f} | {e}")

        self.headers = sorted(headers)
        self.split_menu["values"] = self.headers
        messagebox.showinfo("Headers Found", "\n".join(self.headers))

    def select_columns(self):
        if not self.headers:
            messagebox.showerror("Error", "Scan headers first")
            return

        win = tk.Toplevel(self)
        win.title("Select Columns")

        lb = tk.Listbox(win, selectmode=tk.MULTIPLE, width=60)
        for h in self.headers:
            lb.insert(tk.END, h)
        lb.pack()

        def confirm():
            self.selected_columns = [lb.get(i) for i in lb.curselection()]
            win.destroy()

        tk.Button(win, text="Confirm", command=confirm).pack(pady=10)

    # -------------------- Core Logic --------------------

    def fuzzy_match(self, wanted, available):
        mapping = {}
        for col in wanted:
            match = get_close_matches(col, available, n=1, cutoff=0.7)
            mapping[col] = match[0] if match else None
        return mapping

    def process(self):
        if not self.folder:
            messagebox.showerror("Error", "No folder selected")
            return

        files = [f for f in os.listdir(self.folder) if f.endswith(".xlsx")]
        if not files:
            messagebox.showerror("Error", "No Excel files found")
            return

        self.progress["maximum"] = len(files)
        combined_data = []
        summary = []

        for i, file in enumerate(files, start=1):
            self.status.config(text=f"Processing {file} ({i}/{len(files)})")
            self.update_idletasks()

            path = os.path.join(self.folder, file)
            try:
                df = pd.read_excel(path, dtype=str)
                rows = len(df)

                # ---------- COMBINE ----------
                if self.combine_var.get() and self.selected_columns:
                    mapping = self.fuzzy_match(self.selected_columns, df.columns)
                    temp = pd.DataFrame()

                    for target, source in mapping.items():
                        temp[target] = df[source] if source else ""

                    combined_data.append(temp)

                # ---------- SPLIT ----------
                if self.split_var.get():
                    col = self.split_column.get()
                    if col in df.columns:
                        split_by_column(
                            df,
                            col,
                            f"output/split/{os.path.splitext(file)[0]}",
                            os.path.splitext(file)[0]
                        )

                # ---------- PDF ----------
                if self.pdf_var.get():
                    pdf_path = f"output/pdf/{os.path.splitext(file)[0]}.pdf"
                    if rows <= MAX_PDF_ROWS:
                        dataframe_to_pdf(df, pdf_path)

                summary.append({
                    "file": file,
                    "status": "Processed",
                    "rows": rows
                })

            except Exception as e:
                log_error(f"{file} | {e}")
                summary.append({
                    "file": file,
                    "status": "Skipped",
                    "rows": 0,
                    "reason": str(e)
                })

            self.progress["value"] = i
            gc.collect()

        # ---------- SAVE OUTPUTS ----------
        if self.combine_var.get() and combined_data:
            final_df = pd.concat(combined_data, ignore_index=True)
            final_df.to_excel(
                "output/combined/combined_output.xlsx",
                index=False
            )

        pd.DataFrame(summary).to_excel(
            "output/processing_summary.xlsx",
            index=False
        )

        self.status.config(text="Completed")
        messagebox.showinfo("Done", "Processing completed successfully")

# -------------------- RUN --------------------

if __name__ == "__main__":
    app = ExcelTool()
    app.mainloop()
