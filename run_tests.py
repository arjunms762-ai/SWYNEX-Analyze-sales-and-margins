"""Run validation cases. Needs LibreOffice. Usage (from repo root): python tests/run_tests.py"""
import csv, subprocess, sys, shutil, tempfile
from pathlib import Path
import openpyxl, pandas as pd

ROOT = Path(__file__).resolve().parents[1]
H = "order_id,date,region,category,quantity,unit_price,unit_cost,returned\n"
TMP = Path(tempfile.mkdtemp())

def calc(path):
    """Recalculate a workbook with LibreOffice and return it with cached values."""
    d = TMP / "calc"; d.mkdir(exist_ok=True)
    subprocess.run([shutil.which("soffice") or "libreoffice", "--headless", "--convert-to", "xlsx",
                    "--outdir", str(d), str(path)], check=True, capture_output=True)
    return openpyxl.load_workbook(d / path.name, data_only=True)

def build(src, name):
    out = TMP / name
    p = subprocess.run([sys.executable, str(ROOT / "scripts/build.py"), str(src), str(out)], capture_output=True, text=True)
    return p, out

def table(wb, sheet):
    v = list(wb[sheet].values); return pd.DataFrame(v[1:-1], columns=v[0]), v[-1]

def synth(name, body):
    p = ROOT / "tests" / name; p.write_text(H + body); return p

results = []
def record(i, case, expected, observed, ok, evidence):
    results.append([i, case, expected, observed, "PASS" if ok else "FAIL", evidence])

# T01: independent pandas calculation of the supplied file vs the delivered workbook
src = ROOT / "input/retail-sales-raw.csv"
d = pd.read_csv(src).drop_duplicates()
d["category"] = d.category.str.strip().str.title()
d["dt"] = pd.to_datetime(d.date, format="%Y-%m-%d", errors="coerce")
d = d[d.dt.notna() & d.unit_price.notna()]
s = d[d.returned == 0].assign(net_sales=lambda x: x.quantity * x.unit_price,
                              gross_profit=lambda x: x.quantity * (x.unit_price - x.unit_cost))
exp = s.groupby([s.dt.dt.strftime("%Y-%m").rename("month"), "category"])[["net_sales", "gross_profit"]].sum()
p, out = build(src, "t01.xlsx")
got = table(calc(ROOT / "output/retail-analysis.xlsx"), "Month_Category")[0].set_index(["month", "category"])
diff = (got[["net_sales", "gross_profit"]] - exp).abs().to_numpy().max()
record("T01", "Normal input",
       f"{len(exp)} month/category groups; net sales {exp.net_sales.sum():,.2f}; gross profit {exp.gross_profit.sum():,.2f}",
       f"{len(got)} groups; net sales {got.net_sales.sum():,.2f}; gross profit {got.gross_profit.sum():,.2f}; max group difference {diff:.6f}",
       len(got) == len(exp) and diff < 0.005, "output/retail-analysis.xlsx Month_Category vs pandas recalculation in tests/run_tests.py")

# T02: empty input, and a missing value
p, out = build(synth("t02a_empty.csv", ""), "t02a.xlsx")
record("T02a", "Empty input (header only)", "Build stops with 'no data rows'; no workbook written",
       f"exit {p.returncode}; '{p.stderr.strip()}'; workbook exists: {out.exists()}",
       p.returncode != 0 and "no data rows" in p.stderr and not out.exists(), "tests/t02a_empty.csv")
p, out = build(synth("t02b_missing_price.csv", "A,2026-01-05,North,Home,2,100,60,0\nB,2026-01-06,North,Home,3,,60,0\n"), "t02b.xlsx")
wb = calc(out); _, tot = table(wb, "Month_Category"); st = wb["Rows"]["K3"].value
record("T02b", "Missing unit_price", "Row B = Missing unit_price; net sales 200; gross profit 80",
       f"Row B = {st}; net sales {tot[2]:g}; gross profit {tot[3]:g}",
       st == "Missing unit_price" and tot[2] == 200 and tot[3] == 80, "tests/t02b_missing_price.csv")

# T03: constraint violations (one good row, five bad)
body = ("A,2026-01-05,North,Home,2,100,60,0\nB,2026-01-05,North,Home,-1,100,60,0\n"
        "C,2026-02-30,North,Home,1,100,60,0\nD,2026-01-05,North,Home,1,100,60,2\n"
        "E,2026-01-05,North,Home,1.5,100,60,0\nF,2026-01-05,Centre,Home,1,100,60,0\n")
p, out = build(synth("t03_violations.csv", body), "t03.xlsx")
wb = calc(out); got3 = [wb["Rows"][f"K{r}"].value for r in range(2, 8)]; _, tot = table(wb, "Month_Category")
want = ["Valid", "Invalid quantity", "Invalid date", "Invalid returned flag", "Invalid quantity", "Invalid region"]
record("T03", "Constraint violation", f"{', '.join(want)}; net sales 200",
       f"{', '.join(got3)}; net sales {tot[2]:g}", got3 == want and tot[2] == 200, "tests/t03_violations.csv")

# T04: zero net sales
p, out = build(synth("t04_all_returned.csv", "A,2026-01-05,North,Home,2,100,60,1\n"), "t04.xlsx")
_, tot = table(calc(out), "Month_Category")
record("T04", "Zero net sales (only row returned)", "Margin N/A; return rate 100%",
       f"Margin {tot[4]}; return rate {tot[5]:.0%}", tot[4] == "N/A" and tot[5] == 1, "tests/t04_all_returned.csv")

with open(ROOT / "evidence/validation-completed.csv", "w", newline="") as f:
    w = csv.writer(f); w.writerow("test_id,test_case,expected,observed,pass_fail,evidence".split(",")); w.writerows(results)
log = "\n".join(f"{r[0]} {r[4]} | {r[1]}\n  expected: {r[2]}\n  observed: {r[3]}" for r in results)
(ROOT / "evidence/test-log.txt").write_text(log + "\n"); print(log)


# Copy the observed results into the delivered workbook
out = ROOT / "output/retail-analysis.xlsx"
wb = openpyxl.load_workbook(out)
if "Validation" in wb.sheetnames: del wb["Validation"]
ws = wb.create_sheet("Validation", 5)
ws.append("test_id,test_case,expected,observed,pass_fail,evidence".split(","))
for r in results: ws.append(r)
for row in ws.iter_rows():
    for c in row:
        head = c.row == 1
        c.font = openpyxl.styles.Font(name="Arial", bold=head, color="FFFFFF" if head else "000000")
        c.alignment = openpyxl.styles.Alignment(wrap_text=True, vertical="top")
        if head: c.fill = openpyxl.styles.PatternFill("solid", fgColor="1F3864")
for k, v in zip("ABCDEF", (9, 26, 45, 55, 10, 40)): ws.column_dimensions[k].width = v
ws.freeze_panes = "A2"; ws.page_setup.orientation = "landscape"
ws.sheet_properties.pageSetUpPr.fitToPage = True; ws.page_setup.fitToHeight = 0
wb.save(out)
sys.exit(any(r[4] == "FAIL" for r in results))
