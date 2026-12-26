import io, re
from datetime import datetime
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.chart import BarChart, Reference
from openpyxl.utils import get_column_letter as L
from core import extract

KINDS = {"date": r"date|tareekh|dob", "phone": r"phone|mobile|contact",
         "amount": r"amount|amt|fee|paid|price|total|sales", "text": r"name|city|shehar|customer"}

def kind(col):
    return next((k for k, p in KINDS.items() if re.search(p, str(col), re.I)), None)

def load(files):
    frames, problems = [], []
    for f in files:
        try:
            ext = f.name.lower().rsplit(".", 1)[-1]
            if ext == "pdf":
                df, rep = extract([(f.name, f)])
                problems += [f"{r.File}: {r.Status}" for r in rep.itertuples() if r.Status != "OK"]
                df = df.drop(columns=["Source_File", "Page"], errors="ignore")
            elif ext == "csv":
                df = pd.read_csv(f, dtype=str)
            else:
                df = pd.read_excel(f, dtype=str)  # sirf pehli sheet
            df = df.rename(columns=lambda c: str(c).strip())
            df["Source_File"] = f.name
            frames.append(df)
        except Exception as e:
            problems.append(f"{f.name}: padh nahi paye ({type(e).__name__})")
    data = pd.concat(frames, ignore_index=True) if frames else pd.DataFrame()
    return data.fillna(""), problems

def fix(value, k):
    """(saaf value, error) lautata hai."""
    s = " ".join(str(value).split())
    if not s:
        return "", "khaali" if k in ("date", "phone", "amount") else ""
    if k == "text":
        return s.title(), ""
    if k == "phone":
        d = re.sub(r"\D", "", re.sub(r"\.0$", "", s))
        if len(d) == 12 and d.startswith("91"):
            d = d[2:]
        elif len(d) == 11 and d.startswith("0"):
            d = d[1:]
        return (d, "") if re.fullmatch(r"[6-9]\d{9}", d) else (s, "galat number")
    if k == "date":
        for f in ("%d-%m-%Y", "%d/%m/%Y", "%d.%m.%Y", "%Y-%m-%d", "%d-%b-%Y", "%d %b %Y", "%Y-%m-%d %H:%M:%S"):
            try:
                return datetime.strptime(s, f), ""
            except ValueError:
                pass
        return s, "galat date"
    if k == "amount":
        t = re.sub(r"₹|Rs\.?|,|\s|/-", "", s, flags=re.I)
        return (float(t), "") if re.fullmatch(r"-?\d+(\.\d+)?", t) else (s, "galat amount")
    return s, ""

def clean(raw):
    cols = [c for c in raw.columns if c != "Source_File"]
    good, bad, dup, log, seen = [], [], [], [], set()
    for n, row in enumerate(raw.to_dict("records"), 1):
        if not any(str(row[c]).strip() for c in cols):
            log.append((n, "-", "", "khaali row hatayi"))
            continue
        new, errors = {}, []
        for c in cols:
            new[c], err = fix(row[c], kind(c))
            if err:
                errors.append(f"{c}: {err}")
            after = new[c].strftime("%d-%m-%Y") if isinstance(new[c], datetime) else new[c]
            if not err and kind(c) in ("text", "phone", "date") and str(after) != str(row[c]):
                log.append((n, c, str(row[c]), str(after)))
        key = tuple(str(new[c]).casefold() for c in cols)
        if key in seen:
            dup.append({"Row": n, **row})
        elif errors:
            bad.append({"Row": n, **row, "Reason": "; ".join(errors)})
        else:
            good.append({**new, "Source_File": row["Source_File"]})
        seen.add(key)
    return (pd.DataFrame(good, columns=list(raw.columns)), pd.DataFrame(bad), pd.DataFrame(dup),
            pd.DataFrame(log, columns=["Row", "Column", "Pehle", "Baad me"]))

def sheet(wb, name, df, color):
    ws = wb.create_sheet(name)
    ws.sheet_properties.tabColor = color
    for j, h in enumerate(df.columns, 1):
        c = ws.cell(1, j, str(h))
        c.font = Font(name="Arial", bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=color)
        ws.column_dimensions[L(j)].width = 20
    for i, row in enumerate(df.itertuples(index=False), 2):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, None if pd.isna(v) else v)
            c.font = Font(name="Arial")
            if isinstance(v, str):
                c.data_type = "s"
            elif isinstance(v, datetime):
                c.number_format = "dd-mm-yyyy"
            elif kind(df.columns[j - 1]) == "amount":
                c.number_format = "#,##0.00"
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{L(max(len(df.columns), 1))}{len(df) + 1}"

def export(good, bad, dup, log):
    wb = Workbook()
    d = wb.active
    d.title = "Dashboard"
    d.sheet_view.showGridLines = False
    for col, w in zip("ABC", (24, 18, 18)):
        d.column_dimensions[col].width = w
    d["A1"] = "Data Cleaner  |  Dashboard"
    d["A1"].font = Font(name="Arial", size=18, bold=True, color="17365D")
    n = len(good) + 1
    ref = lambda c: f"Clean_Data!${L(list(good.columns).index(c) + 1)}$2:${L(list(good.columns).index(c) + 1)}${max(n, 2)}"
    amt = next((c for c in good.columns if kind(c) == "amount"), None)
    date = next((c for c in good.columns if kind(c) == "date"), None)
    kpis = [("Saaf rows", f"=COUNTA({ref('Source_File')})"), ("Error rows", len(bad)), ("Duplicate rows", len(dup))]
    if amt:
        kpis.append((f"Total {amt}", f"=SUM({ref(amt)})"))
    for i, (k, v) in enumerate(kpis, 3):
        d.cell(i, 1, k).font = Font(name="Arial", bold=True)
        c = d.cell(i, 2, v)
        c.number_format, c.fill = "#,##0", PatternFill("solid", fgColor="FFF2CC")
    months = sorted({datetime(x.year, x.month, 1) for x in good[date]}) if date and len(good) else []
    if months:
        for j, h in enumerate(["Mahina", "Entries"] + ([amt] if amt else []), 1):
            c = d.cell(8, j, h)
            c.font = Font(name="Arial", bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor="17365D")
        for i, m in enumerate(months, 9):
            d.cell(i, 1, m).number_format = "mmm-yyyy"
            cond = f'{ref(date)},">="&A{i},{ref(date)},"<"&DATE(YEAR(A{i}),MONTH(A{i})+1,1)'
            d.cell(i, 2, f"=COUNTIFS({cond})")
            if amt:
                d.cell(i, 3, f"=SUMIFS({ref(amt)},{cond})").number_format = "#,##0"
        col = 3 if amt else 2
        ch = BarChart()
        ch.title, ch.legend, ch.roundedCorners, ch.title.overlay = "Monthly summary", None, False, False
        ch.add_data(Reference(d, min_col=col, min_row=8, max_row=8 + len(months)), titles_from_data=True)
        ch.set_categories(Reference(d, min_col=1, min_row=9, max_row=8 + len(months)))
        ch.x_axis.delete = ch.y_axis.delete = False
        ch.x_axis.number_format = "mmm-yy"
        ch.width, ch.height = 20, 9
        d.add_chart(ch, "E3")
    sheet(wb, "Clean_Data", good, "2E8B57")
    sheet(wb, "Errors", bad, "C0392B")
    sheet(wb, "Duplicates", dup, "E67E22")
    sheet(wb, "Kya_Badla", log, "8E44AD")
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()
