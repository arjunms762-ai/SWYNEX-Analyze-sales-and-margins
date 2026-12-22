"""Build the sales/margin workbook from a raw CSV. Usage: python build.py input.csv output.xlsx"""
import csv, hashlib, re, sys
from datetime import date
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Font, PatternFill, Alignment

FIELDS = "order_id date region category quantity unit_price unit_cost returned".split()
REGIONS = ["East", "North", "South", "West"]
CATS = ["Accessories", "Electronics", "Home", "Office"]
BOLD = Font(name="Arial", bold=True)
HEAD = PatternFill("solid", fgColor="1F3864")
MONEY, PCT = '#,##0.00;(#,##0.00);0.00', '0.0%'

def fail(msg):
    sys.exit("INPUT ERROR: " + msg)

def num(s):
    try:
        v = float(s)
        return int(v) if v.is_integer() else v
    except ValueError:
        return s or None

def month_of(s):
    if not re.fullmatch(r"\d{4}-\d\d-\d\d", s): return None
    try: date.fromisoformat(s)
    except ValueError: return None
    return s[:7]

def load(path):
    with open(path, newline="", encoding="utf-8-sig") as f:
        r = csv.DictReader(f)
        missing = [c for c in FIELDS if c not in (r.fieldnames or [])]
        if missing: fail("missing column(s): " + ", ".join(missing))
        rows = [{c: (x[c] or "") for c in FIELDS} for x in r]
    if not rows: fail("no data rows")
    return rows

def header(ws, row, names):
    for i, n in enumerate(names, 1):
        c = ws.cell(row, i, n)
        c.font, c.fill = Font(name="Arial", bold=True, color="FFFFFF"), HEAD

def build(src, out):
    rows = load(src)
    n = len(rows); last = n + 1
    wb = Workbook()
    summary = wb.active; summary.title = "Findings"
    analysis, mc = wb.create_sheet("Analysis"), wb.create_sheet("Month_Category")
    bd, rec = wb.create_sheet("Breakdowns"), wb.create_sheet("Reconciliation")
    calc, raw = wb.create_sheet("Rows"), wb.create_sheet("Raw")
    notes = wb.create_sheet("Assumptions")

    header(raw, 1, FIELDS)
    for i, x in enumerate(rows, 2):
        for j, f in enumerate(FIELDS, 1):
            v = num(x[f]) if j >= 5 else (x[f] or None)
            c = raw.cell(i, j, v)
            if isinstance(v, str): c.data_type = "s"   # never treat input text as a formula

    header(calc, 1, ["order_id","month","region","category","quantity","unit_price","unit_cost","returned",
                     "row_key","first_copy","status","valid","sold","net_sales","cost","gross_profit","returned_valid"])
    cats = "{" + ",".join(f'"{c}"' for c in CATS) + "}"
    regs = "{" + ",".join(f'"{c}"' for c in REGIONS) + "}"
    for i in range(2, last + 1):
        d = f"Raw!B{i}"
        datef = (f'IFERROR(AND(LEN({d})=10,MID({d},5,1)="-",MID({d},8,1)="-",'
                 f'MONTH(DATE(LEFT({d},4),MID({d},6,2),RIGHT({d},2)))=VALUE(MID({d},6,2)),'
                 f'DAY(DATE(LEFT({d},4),MID({d},6,2),RIGHT({d},2)))=VALUE(RIGHT({d},2))),FALSE)')
        f = [f'=TRIM(Raw!A{i})', f'=IF({datef},LEFT({d},7),"")', f'=TRIM(Raw!C{i})',
             f'=PROPER(TRIM(Raw!D{i}))', f'=Raw!E{i}&""', f'=Raw!F{i}&""', f'=Raw!G{i}&""', f'=Raw!H{i}&""',
             "=" + '&"|"&'.join(f"Raw!{c}{i}" for c in "ABCDEFGH"),
             f'=IF(MATCH(I{i},$I$2:$I${last},0)=ROW()-1,1,0)',
             f'=IF(J{i}=0,"Exact duplicate",IF(A{i}="","Missing order_id",'
             f'IF(COUNTIFS($A$2:$A${last},A{i},$J$2:$J${last},1)>1,"Conflicting order_id",'
             f'IF(B{i}="","Invalid date",IF(ISNA(MATCH(C{i},{regs},0)),"Invalid region",'
             f'IF(ISNA(MATCH(D{i},{cats},0)),"Invalid category",'
             f'IF(NOT(IFERROR(AND(VALUE(E{i})>0,VALUE(E{i})=INT(VALUE(E{i}))),FALSE)),"Invalid quantity",'
             f'IF(F{i}="","Missing unit_price",IF(NOT(IFERROR(VALUE(F{i})>0,FALSE)),"Invalid unit_price",'
             f'IF(NOT(IFERROR(VALUE(G{i})>=0,FALSE)),"Invalid unit_cost",'
             f'IF(AND(H{i}<>"0",H{i}<>"1"),"Invalid returned flag","Valid")))))))))))',
             f'=IF(K{i}="Valid",1,0)', f'=IF(AND(L{i}=1,H{i}="0"),1,0)',
             f'=IF(M{i}=1,E{i}*F{i},0)', f'=IF(M{i}=1,E{i}*G{i},0)', f'=N{i}-O{i}',
             f'=IF(AND(L{i}=1,H{i}="1"),1,0)']
        for j, v in enumerate(f, 1): calc.cell(i, j, v)
        for c in "NOP": calc[f"{c}{i}"].number_format = MONEY

    # Dimension labels come from rows that pass the same rules (all values are formulas).
    def ok(x):
        try:
            q, p, k = float(x["quantity"]), float(x["unit_price"]), float(x["unit_cost"])
        except ValueError: return False
        return (bool(month_of(x["date"])) and x["region"].strip() in REGIONS
                and x["category"].strip().title() in CATS and q > 0 and q.is_integer()
                and p > 0 and k >= 0 and x["returned"] in ("0", "1") and bool(x["order_id"].strip()))
    good = [(month_of(x["date"]), x["region"].strip(), x["category"].strip().title()) for x in rows if ok(x)]
    months = sorted({g[0] for g in good})
    col = {"month": "B", "region": "C", "category": "D"}
    R = lambda c: f"Rows!${c}$2:${c}${last}"
    METRICS = ["net_sales","gross_profit","margin_pct","return_rate"]

    def table(ws, top, dims, keys):
        header(ws, top, dims + METRICS + ["cost","valid_txns","returned_txns"])
        k = len(dims); L = "ABCDEFGHIJKL"
        ns, gp, mp, rr, cost, vt, rt = L[k:k+7]
        for r, key in enumerate(keys, top + 1):
            for j, v in enumerate(key, 1): ws.cell(r, j, v)
            cond = "".join(f",{R(col[d])},{L[j]}{r}" for j, d in enumerate(dims))
            ws[f"{ns}{r}"] = f"=SUMIFS({R('N')}{cond})"
            ws[f"{cost}{r}"] = f"=SUMIFS({R('O')}{cond})"
            ws[f"{gp}{r}"] = f"={ns}{r}-{cost}{r}"
            ws[f"{vt}{r}"] = f"=SUMIFS({R('L')}{cond})"
            ws[f"{rt}{r}"] = f"=SUMIFS({R('Q')}{cond})"
            ws[f"{mp}{r}"] = f'=IF({ns}{r}=0,"N/A",{gp}{r}/{ns}{r})'
            ws[f"{rr}{r}"] = f'=IF({vt}{r}=0,"N/A",{rt}{r}/{vt}{r})'
        end = top + len(keys); t = end + 1
        ws.cell(t, 1, "TOTAL")
        for c in (ns, gp, cost, vt, rt):
            ws[f"{c}{t}"] = f"=SUM({c}{top+1}:{c}{end})" if keys else 0
        ws[f"{mp}{t}"] = f'=IF({ns}{t}=0,"N/A",{gp}{t}/{ns}{t})'
        ws[f"{rr}{t}"] = f'=IF({vt}{t}=0,"N/A",{rt}{t}/{vt}{t})'
        for r in range(top + 1, t + 1):
            for c in (ns, gp, cost): ws[f"{c}{r}"].number_format = MONEY
            for c in (mp, rr):
                ws[f"{c}{r}"].number_format = PCT
                ws[f"{c}{r}"].alignment = Alignment(horizontal="right")
        for c in ws[t]: c.font = BOLD
        return t

    at = table(analysis, 1, ["month","region","category"], sorted(set(good)))
    analysis.auto_filter.ref = f"A1:J{at-1}"
    mt = table(mc, 1, ["month","category"], sorted({(g[0], g[2]) for g in good}))
    mc.auto_filter.ref = f"A1:I{mt-1}"
    tops, start = {}, 1
    for dim, keys in (("month", months), ("category", CATS), ("region", REGIONS)):
        t = table(bd, start, [dim], [(k,) for k in keys]); tops[dim] = (start, t); start = t + 3
    for dim, anchor, title in (("month","J1","by month"), ("category","J18","by category")):
        a, t = tops[dim]
        if t - a < 2: continue
        ch = BarChart(); ch.title = f"Net sales and gross profit {title}"
        ch.add_data(Reference(bd, min_col=2, max_col=3, min_row=a, max_row=t-1), titles_from_data=True)
        ch.set_categories(Reference(bd, min_col=1, min_row=a+1, max_row=t-1))
        ch.roundedCorners = False; ch.title.overlay = False; ch.legend.overlay = False; ch.legend.position = "b"
        ch.x_axis.delete = False; ch.y_axis.delete = False; ch.width, ch.height = 18, 8
        bd.add_chart(ch, anchor)

    header(rec, 1, ["row status", "rows"])
    statuses = ["Valid","Exact duplicate","Missing order_id","Conflicting order_id","Invalid date","Invalid region",
                "Invalid category","Invalid quantity","Missing unit_price","Invalid unit_price","Invalid unit_cost","Invalid returned flag"]
    for r, s in enumerate(statuses, 2):
        rec.cell(r, 1, s); rec.cell(r, 2, f'=COUNTIF({R("K")},A{r})')
    e = len(statuses) + 1
    rec.append(["TOTAL classified", f"=SUM(B2:B{e})"]); rec.append(["Raw rows", f"=COUNTA({R('I')})"])
    rec.append([]); header(rec, e + 4, ["check", "difference (0 = reconciled)", "result"])
    checks = [("Rows classified vs raw rows", f"=B{e+1}-B{e+2}")]
    for name, ws, t, k in (("Analysis", analysis, at, 3), ("Month_Category", mc, mt, 2),
                           *[(f"Breakdowns {d}", bd, tops[d][1], 1) for d in tops]):
        L = "ABCDEFGHIJKL"
        checks.append((f"{name}: net sales vs rows", f"=ROUND('{ws.title}'!{L[k]}{t}-SUM({R('N')}),2)"))
        checks.append((f"{name}: gross profit vs rows", f"=ROUND('{ws.title}'!{L[k+1]}{t}-SUM({R('P')}),2)"))
        checks.append((f"{name}: valid count vs rows", f"='{ws.title}'!{L[k+5]}{t}-SUM({R('L')})"))
    for r, (name, f) in enumerate(checks, e + 5):
        rec.cell(r, 1, name); rec.cell(r, 2, f); rec.cell(r, 3, f'=IF(B{r}=0,"PASS","FAIL")')

    findings(summary, src, bd, tops)

    header(notes, 1, ["type", "assumption / decision / limitation"])
    for x in NOTES: notes.append(list(x))

    for ws in wb:
        if ws is summary: continue
        for row in ws.iter_rows():
            for c in row:
                if c.font.name != "Arial":
                    c.font = Font(name="Arial", bold=c.font.bold, color=c.font.color)
        for c, w in zip("ABCDEFGHIJKLMNOPQ", [16]*17): ws.column_dimensions[c].width = w
        ws.freeze_panes = "A2"
        ws.page_setup.orientation = "landscape"; ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
    calc.column_dimensions["I"].width = 55; calc.column_dimensions["K"].width = 22
    rec.column_dimensions["A"].width = 46; rec.column_dimensions["B"].width = 28
    notes.column_dimensions["B"].width = 110
    for row in notes.iter_rows(min_row=2):
        row[1].alignment = Alignment(wrap_text=True, vertical="top")
    wb.save(out)

SUPPLIED_SHA = "c66e88733035cb993b56192d9900c03d4155e13586e789c7acdfbe39c32c61b2"
FINDINGS = [
 "1. Overall: net sales 699,180.00 and gross profit 244,662.88, a 35.0% margin. 39 of 483 valid transactions were returned (8.1%).",
 "2. Sales peaked in March (150,400.00), but margin was lowest that month (33.1%). February had the best margin (37.1%) and gross profit just below May's.",
 "3. Home leads on sales (190,450.00), gross profit (68,606.18) and margin (36.0%). Office has the lowest margin (33.9%).",
 "4. South is weakest: lowest sales (142,400.00), lowest margin (33.6%) and highest return rate (9.7%).",
 "5. Return rate moved from 11.7% in February to 4.0% in May. Counts are small (11 and 4 returns), so treat this as something to watch.",
 "6. Data quality: 8 non-returned rows with invalid dates hold 17,360.00 of sales (about 2.5% of reported net sales). They are excluded; the source should be fixed.",
]

def findings(ws, src, bd, tops):
    ws["A1"] = "Retail profitability (simulated): findings"; ws["A1"].font = Font(name="Arial", bold=True, size=14)
    t = tops["month"][1]
    for r, (label, col, fmt) in enumerate((("Net sales","B",MONEY),("Gross profit","C",MONEY),
            ("Gross margin %","D",PCT),("Return rate","E",PCT),("Valid transactions","G","0")), 3):
        ws.cell(r, 1, label).font = BOLD
        c = ws.cell(r, 2, f"=Breakdowns!{col}{t}"); c.number_format = fmt; c.font = Font(name="Arial")
    with open(src, "rb") as f:
        same = hashlib.sha256(f.read()).hexdigest() == SUPPLIED_SHA
    text = FINDINGS if same else ["Written findings apply only to the supplied file; this input differs."]
    for r, line in enumerate(text, 9):
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
        c = ws.cell(r, 1, line); c.font = Font(name="Arial"); c.alignment = Alignment(wrap_text=True, vertical="top")
        ws.row_dimensions[r].height = 32
    ws.column_dimensions["A"].width = 26
    for x in "BCDEF": ws.column_dimensions[x].width = 18
    ws.sheet_properties.pageSetUpPr.fitToPage = True; ws.page_setup.fitToHeight = 0; ws.page_setup.orientation = "landscape"

NOTES = [
 ("Data", "Fictional practice data (SWYNEX retail-sales-raw.csv). No real customers. No added inputs in the analysis; test files are synthetic."),
 ("Decision", "No Task 01 cleaned file was supplied, so cleaning is rebuilt here. Raw tab keeps the input; Rows tab gives each row a status."),
 ("Decision", "Rows identical in all 8 fields are duplicates: the first copy is kept. Same order_id with different values would exclude all versions."),
 ("Decision", "Category is trimmed and title-cased ('home ' becomes 'Home')."),
 ("Decision", "Invalid dates and blank unit prices are excluded, not guessed. They are excluded from all measures, including region, category and return rate."),
 ("Decision", "Valid: ISO date; region East/North/South/West; category Accessories/Electronics/Home/Office; whole quantity > 0; unit_price > 0; unit_cost >= 0; returned 0 or 1."),
 ("KPI", "Net sales = sum(quantity x unit_price), valid non-returned rows. Gross profit = net sales - sum(quantity x unit_cost), same rows."),
 ("KPI", "Margin % = gross profit / net sales (N/A if zero). Return rate = returned valid transactions / all valid transactions (N/A if none)."),
 ("Assumption", "Each row is one transaction. A returned row removes both its sales and its cost; return handling costs and resale losses are ignored."),
 ("Assumption", "No currency, tax, discount, shipping or overhead is given. Amounts are unitless; gross profit is not net profit."),
 ("Limitation", "Data covers January to May 2026 only: no seasonality or year-on-year conclusion. Small groups make ratios unstable."),
 ("Limitation", "Findings text is a snapshot of the supplied file. Tables recalculate on edits to existing rows; after adding rows or new month/region/category combinations, rerun build.py."),
]

if __name__ == "__main__":
    if len(sys.argv) != 3: fail("usage: build.py input.csv output.xlsx")
    build(sys.argv[1], sys.argv[2])
