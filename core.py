import io
import pandas as pd
import pdfplumber
import re
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import DataBarRule
from openpyxl.utils import get_column_letter as L

def extract(files, dedupe=False):
    """files: list of (name, file object). Returns (data, report)."""
    frames, report = [], []
    for name, f in files:
        rows, note = 0, "OK"
        try:
            with pdfplumber.open(f) as pdf:
                for pno, page in enumerate(pdf.pages, 1):
                    found = page.extract_tables()
                    if not found:
                        note = "Kuch pages par table nahi mili (check karein)"
                    for t in found:
                        head = [str(h or "").strip() or f"Column{i+1}" for i, h in enumerate(t[0])]
                        head = [h if h not in head[:i] else f"{h}_{i+1}" for i, h in enumerate(head)]
                        df = pd.DataFrame(t[1:], columns=head)
                        df["Source_File"], df["Page"] = name, pno
                        rows += len(df)
                        frames.append(df)
            if rows == 0:
                note = "Koi data nahi (scanned PDF ho sakta hai)"
        except Exception as e:
            note = f"Error: {type(e).__name__}"
        report.append({"File": name, "Rows": rows, "Status": note})
    data = pd.concat(frames, ignore_index=True) if frames else pd.DataFrame()
    if dedupe and not data.empty:
        data = data.drop_duplicates(subset=[c for c in data.columns if c not in ("Source_File", "Page")])
    return data, pd.DataFrame(report)

NAVY, COLORS = "17365D", ["1F77B4", "2E8B57", "E67E22", "8E44AD"]
NUM = re.compile(r"-?(0|[1-9]\d{0,14}|[1-9]\d{0,2}(,\d{2,3})+)(\.\d+)?")  # leading zero wale code text rahenge
NO_TOTAL = re.compile(r"\b(no|id|code|rate|price|page|date|year|phone|mobile|account|a/c|balance)\b", re.I)

def put(ws, r, c, v):
    cell = ws.cell(r, c, v)
    cell.font = Font(name="Arial")
    if isinstance(v, str):
        cell.data_type = "s"  # PDF text kabhi formula na bane
    return cell

def banner(ws, text, n, color=NAVY):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=n)
    c = put(ws, 1, 1, text)
    c.font = Font(name="Arial", size=16, bold=True, color="FFFFFF")
    c.fill = PatternFill("solid", fgColor=color)
    c.alignment = Alignment(vertical="center", indent=1)
    ws.row_dimensions[1].height = 32
    ws.sheet_view.showGridLines = False

def clean(col):
    """Poora column number ho tabhi number banayein."""
    text = [str(v).strip() for v in col if str(v).strip()]
    if text and all(NUM.fullmatch(t) for t in text):
        return [float(str(v).replace(",", "")) if str(v).strip() else None for v in col], True
    return [str(v) for v in col], False

def to_excel(data, report):
    wb = Workbook()
    dash = wb.active
    dash.title = "Dashboard"
    banner(dash, "PDF2Excel Pro  |  Dashboard", 10)
    for i, h in enumerate(["File", "Rows", "Status", "Sheet"], 1):
        c = put(dash, 3, i, h)
        c.font = Font(name="Arial", bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=NAVY)
    for col, w in zip("ABCD", (30, 10, 34, 24)):
        dash.column_dimensions[col].width = w
    chart_row = len(report) + 7
    groups = list(data.groupby("Source_File", sort=False))
    sheets = {}
    for n, (name, df) in enumerate(groups, 1):
        df = df.drop(columns=["Source_File", "Page"]).dropna(axis=1, how="all").fillna("")
        stem = re.sub(r"[^\w -]", "_", str(name).rsplit(".", 1)[0])[:25]
        ws = wb.create_sheet(f"{n}_{stem}")
        sheets[name] = ws.title
        color = COLORS[(n - 1) % len(COLORS)]
        ws.sheet_properties.tabColor = color
        cols = len(df.columns)
        banner(ws, str(name), max(cols, 4), color)
        first, last = 4, 3 + len(df)
        numeric, texts = [], []
        for j, h in enumerate(df.columns, 1):
            values, is_num = clean(df[h])
            head = put(ws, 3, j, str(h))
            head.font = Font(name="Arial", bold=True, color="FFFFFF")
            head.fill = PatternFill("solid", fgColor=color)
            if not is_num and not NO_TOTAL.search(str(h)):
                texts.append(j)
            for i, v in enumerate(values):
                c = put(ws, first + i, j, v)
                if is_num:
                    c.number_format = "#,##0" if all(x is None or x == int(x) for x in values) else "#,##0.00"
            width = max([len(str(h))] + [len(str(v)) for v in values])
            ws.column_dimensions[L(j)].width = min(max(width + 4, 12), 45)
            if is_num and not NO_TOTAL.search(str(h)):
                numeric.append(j)
        table = Table(displayName=f"Table{n}", ref=f"A3:{L(cols)}{last}")
        table.tableStyleInfo = TableStyleInfo(name=f"TableStyleMedium{[2, 7, 3, 5][(n - 1) % 4]}", showRowStripes=True)
        ws.add_table(table)
        ws.freeze_panes = "A4"
        for j in numeric:
            rng = f"{L(j)}{first}:{L(j)}{last}"
            c = ws.cell(last + 2, j, f"=SUBTOTAL(109,{rng})")
            c.font, c.number_format = Font(name="Arial", bold=True), "#,##0.##"
            c.fill = PatternFill("solid", fgColor="FFF2CC")
            ws.conditional_formatting.add(rng, DataBarRule(start_type="num", start_value=0, end_type="max", color=color))
        if numeric and 1 not in numeric:
            put(ws, last + 2, 1, "TOTAL").font = Font(name="Arial", bold=True)
        if numeric:
            j = numeric[-1]
            label = texts[0] if texts else 1
            ch = BarChart()
            ch.title, ch.width, ch.height = f"{name}: {df.columns[j - 1]}", 24, 7.5
            ch.add_data(Reference(ws, min_col=j, min_row=3, max_row=last), titles_from_data=True)
            ch.set_categories(Reference(ws, min_col=label, min_row=first, max_row=last))
            ch.series[0].graphicalProperties.solidFill = color
            ch.legend, ch.roundedCorners, ch.title.overlay = None, False, False
            ch.x_axis.delete = ch.y_axis.delete = False
            dash.add_chart(ch, f"A{chart_row}")
            chart_row += 16
        ws.page_setup.orientation = "landscape"
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToHeight = 0
        ws.print_title_rows = "3:3"
    for i, rec in enumerate(report.to_dict("records"), 4):
        for j, v in enumerate([rec["File"], rec["Rows"], rec["Status"], sheets.get(rec["File"], "-")], 1):
            put(dash, i, j, v).fill = PatternFill("solid", fgColor="E2EFDA" if rec["Status"] == "OK" else "FCE4D6")
    dash.page_setup.fitToHeight = 0
    dash.sheet_properties.pageSetUpPr.fitToPage = True
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()
