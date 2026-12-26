#!/usr/bin/env python3
"""Tests for TradeBooks SAMPLE suite.

- Extracts the pure JS logic from index.html and runs assertions under node.
- Checks workbook structure/formulas with openpyxl.
- If LibreOffice is available, headless-recalculates the workbook and
  verifies the zero-difference checks are 0 and no formula errors exist.
Prints PASS/FAIL counts; exits non-zero on any failure.
"""
import json
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
PASS = 0
FAIL = 0
FAILURES = []


def check(name, cond, detail=""):
    global PASS, FAIL
    if cond:
        PASS += 1
        print(f"PASS  {name}")
    else:
        FAIL += 1
        FAILURES.append(name)
        print(f"FAIL  {name}  {detail}")


# ---------- JS logic via node extraction ----------
html = (ROOT / "index.html").read_text(encoding="utf-8")
m = re.search(r"/\*PURE_START\*/(.*?)/\*PURE_END\*/", html, re.S)
check("pure JS block extractable", bool(m))
script_m = re.search(r"<script>(.*?)</script>", html, re.S)
check("script block present", bool(script_m))
check("no external CDN/deps", "http://" not in html.split("<script>")[0].replace(
    "https://ahmedezzat72.github.io/", "").replace("https://github.com/ahmedezzat72", "")
    and "cdn" not in html.lower() and "<link" not in html.lower())
check("SAMPLE marked in app", html.count("SAMPLE") >= 5)
check("RTL Arabic app", 'lang="ar" dir="rtl"' in html)

node = shutil.which("node")
check("node available", bool(node))
if node and script_m:
    with tempfile.TemporaryDirectory() as td:
        js = Path(td) / "app.js"
        js.write_text(script_m.group(1), encoding="utf-8")
        r = subprocess.run([node, "--check", str(js)], capture_output=True, text=True)
        check("JS syntax check (node --check)", r.returncode == 0, r.stderr[:400])

if node and m:
    harness = m.group(1) + r"""
const out = {};
const seed = seedData("2026-12-26");
out.seedItems = seed.items.length;
out.seedInvoices = seed.invoices.length;
out.seedSales = seed.invoices.filter(i=>i.type==="sale").length;
out.seedPurchases = seed.invoices.filter(i=>i.type==="purchase").length;
const st = computeState(seed.items, seed.invoices, "2026-12-26");
out.sales = st.sales; out.purchases = st.purchases;
out.arTotal = st.arTotal; out.apTotal = st.apTotal;
out.cogs = st.cogs; out.marginPct = st.marginPct;
out.stockValue = st.stockValue; out.lowCount = st.lowCount;
out.ar = st.ar; out.ap = st.ap;
out.stockQty = {}; Object.keys(st.stock).forEach(k=>out.stockQty[k]=st.stock[k].qty);
out.checks = zeroChecks(seed.items, seed.invoices, "2026-12-26").map(c=>c.value);
// aging bucket boundaries (as-of fixed)
out.buckets = ["2026-12-27","2026-12-26","2026-12-25","2026-11-26","2026-11-25",
               "2026-10-27","2026-10-26","2026-09-27","2026-09-26"]
  .map(d=>agingBucket(d,"2026-12-26"));
// status logic
out.statuses = [
  invoiceStatus({qty:1,unitPrice:100,paid:100,due:"2026-12-01"},"2026-12-26"),
  invoiceStatus({qty:1,unitPrice:100,paid:40,due:"2027-01-10"},"2026-12-26"),
  invoiceStatus({qty:1,unitPrice:100,paid:0,due:"2027-01-10"},"2026-12-26"),
  invoiceStatus({qty:1,unitPrice:100,paid:40,due:"2026-12-01"},"2026-12-26")];
// live-entry: add a sale, stock/AR/margin must move, checks stay zero
const items2 = JSON.parse(JSON.stringify(seed.items));
const inv2 = JSON.parse(JSON.stringify(seed.invoices));
inv2.push({id:"x",no:"SAL-999",type:"sale",party:"عميل اختبار (SAMPLE)",itemId:"i1",
           qty:10,unitPrice:240,date:"2026-12-26",due:"2027-01-25",paid:400});
const st2 = computeState(items2, inv2, "2026-12-26");
out.afterSale = {stockI1: st2.stock.i1.qty, ar: st2.arTotal, sales: st2.sales,
                 checks: zeroChecks(items2, inv2, "2026-12-26").map(c=>c.value)};
// reorder boundary: qty == reorder level must alert
const edge = computeState(
  [{id:"a",code:"A",name:"x",category:"c",unit:"u",cost:10,price:20,opening:5,reorder:5},
   {id:"b",code:"B",name:"y",category:"c",unit:"u",cost:10,price:20,opening:6,reorder:5}], [], "2026-12-26");
out.edgeLow = [edge.stock.a.low, edge.stock.b.low, edge.lowCount];
console.log(JSON.stringify(out));
"""
    with tempfile.TemporaryDirectory() as td:
        js = Path(td) / "pure.js"
        js.write_text(harness, encoding="utf-8")
        r = subprocess.run([node, str(js)], capture_output=True, text=True)
    check("node harness runs", r.returncode == 0, r.stderr[:400])
    if r.returncode == 0:
        o = json.loads(r.stdout.strip().splitlines()[-1])
        check("seed = 10 items", o["seedItems"] == 10, str(o["seedItems"]))
        check("seed = 18 invoices (10 sale / 8 purchase)",
              o["seedInvoices"] == 18 and o["seedSales"] == 10 and o["seedPurchases"] == 8)
        check("sales total 84185", o["sales"] == 84185, str(o["sales"]))
        check("purchases total 62100", o["purchases"] == 62100, str(o["purchases"]))
        check("AR total 57560", o["arTotal"] == 57560, str(o["arTotal"]))
        check("AP total 29200", o["apTotal"] == 29200, str(o["apTotal"]))
        check("COGS 57640", o["cogs"] == 57640, str(o["cogs"]))
        check("gross margin 31.53%", abs(o["marginPct"] - 31.53) < 0.01, str(o["marginPct"]))
        check("stock value 125050", o["stockValue"] == 125050, str(o["stockValue"]))
        check("stock qty i1=160 i2=28 i10=33",
              o["stockQty"]["i1"] == 160 and o["stockQty"]["i2"] == 28 and o["stockQty"]["i10"] == 33,
              str(o["stockQty"]))
        check("3 low-stock alerts", o["lowCount"] == 3, str(o["lowCount"]))
        check("AR buckets", o["ar"] == {"notDue": 21300, "d1_30": 9800, "d31_60": 12420,
                                        "d61_90": 8000, "d90plus": 6040}, str(o["ar"]))
        check("AP buckets", o["ap"] == {"notDue": 13700, "d1_30": 0, "d31_60": 7000,
                                        "d61_90": 5500, "d90plus": 3000}, str(o["ap"]))
        check("all zero checks = 0", all(v == 0 for v in o["checks"]), str(o["checks"]))
        check("aging boundaries", o["buckets"] == ["notDue", "notDue", "d1_30", "d1_30", "d31_60",
                                                   "d31_60", "d61_90", "d61_90", "d90plus"],
              str(o["buckets"]))
        check("invoice statuses", o["statuses"] == ["paid", "partial", "open", "overdue"],
              str(o["statuses"]))
        a = o["afterSale"]
        check("live sale moves stock 160->150, AR +2000, sales +2400",
              a["stockI1"] == 150 and a["ar"] == 59560 and a["sales"] == 86585, str(a))
        check("checks stay zero after live entry", all(v == 0 for v in a["checks"]))
        check("reorder boundary qty==level alerts", o["edgeLow"] == [True, False, 1],
              str(o["edgeLow"]))

# ---------- workbook structure / formulas ----------
xlsx = ROOT / "trading-inventory-erp.xlsx"
check("workbook exists", xlsx.exists())
if xlsx.exists():
    from openpyxl import load_workbook
    wb = load_workbook(xlsx)
    expected = ["شرح", "أصناف", "فواتير", "مخزون", "أعمار AR-AP", "لوحة", "فحوصات"]
    check("7 Arabic sheets", wb.sheetnames == expected, str(wb.sheetnames))
    check("all sheets RTL", all(wb[s].sheet_view.rightToLeft for s in expected))
    formulas = []
    for s in expected:
        for row in wb[s].iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("="):
                    formulas.append(c.value)
    check("live formulas present (>300)", len(formulas) > 300, str(len(formulas)))
    check("SUMIFS used", any("SUMIFS" in f for f in formulas))
    check("COUNTIFS used", any("COUNTIFS" in f for f in formulas))
    check("no external links", not any("[" in f or "http" in f for f in formulas))
    check("as-of date cell present", wb["أعمار AR-AP"]["B2"].value is not None)
    check("freeze panes set", all(wb[s].freeze_panes for s in expected[1:5]))
    check("filters set", bool(wb["فواتير"].auto_filter.ref) and bool(wb["أصناف"].auto_filter.ref))
    seed_rows = sum(1 for r in wb["فواتير"].iter_rows(min_row=4, max_row=63, max_col=1)
                    if r[0].value)
    check("18 seeded invoice rows", seed_rows == 18, str(seed_rows))

    # ---------- LibreOffice recalc ----------
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if soffice:
        with tempfile.TemporaryDirectory() as td:
            r = subprocess.run([soffice, "--headless", "--calc", "--convert-to", "xlsx",
                                "--outdir", td, str(xlsx)],
                               capture_output=True, text=True, timeout=180)
            out = Path(td) / xlsx.name
            check("LibreOffice recalc converts", r.returncode == 0 and out.exists(),
                  (r.stdout + r.stderr)[:400])
            if out.exists():
                wb2 = load_workbook(out, data_only=True)
                vals = [wb2["فحوصات"].cell(row=r, column=2).value for r in range(4, 11)]
                check("recalculated checks all 0", all(v == 0 for v in vals), str(vals))
                dash = wb2["لوحة"]
                check("recalc sales 84185 / AR 57560 / AP 29200",
                      dash["B3"].value == 84185 and dash["B5"].value == 57560
                      and dash["B8"].value == 29200,
                      f'{dash["B3"].value} {dash["B5"].value} {dash["B8"].value}')
                check("recalc stock value 125050", dash["B12"].value == 125050,
                      str(dash["B12"].value))
                check("recalc margin ~31.53%",
                      dash["B11"].value is not None and abs(dash["B11"].value - 0.3153) < 0.001,
                      str(dash["B11"].value))
                errors = []
                for s in wb2.sheetnames:
                    for row in wb2[s].iter_rows():
                        for c in row:
                            if isinstance(c.value, str) and c.value.startswith("#"):
                                errors.append(f"{s}!{c.coordinate}={c.value}")
                check("no formula errors after recalc", not errors, "; ".join(errors[:8]))
    else:
        print("SKIP  LibreOffice not available — recalc checks skipped")

# ---------- supporting files ----------
for name in ["README.md", "preview.svg", "sample-data.csv", "build_workbook.py"]:
    check(f"{name} exists", (ROOT / name).exists())
csv_text = (ROOT / "sample-data.csv").read_text(encoding="utf-8-sig")
check("sample-data.csv SAMPLE + 28 data rows",
      "SAMPLE" in csv_text and len(csv_text.strip().splitlines()) == 29,
      str(len(csv_text.strip().splitlines())))
svg = (ROOT / "preview.svg").read_text(encoding="utf-8")
check("preview.svg SAMPLE watermark", "SAMPLE" in svg)
readme = (ROOT / "README.md").read_text(encoding="utf-8")
check("README demo placeholder marked unpublished",
      "https://ahmedezzat72.github.io/trading-inventory-erp/" in readme
      and "not yet published" in readme)
check("README honest scope + author links",
      "AI" in readme and "https://github.com/ahmedezzat72" in readme
      and "https://ahmedezzat72.github.io/" in readme)

print(f"\n{PASS} passed, {FAIL} failed")
if FAILURES:
    print("Failures:", ", ".join(FAILURES))
sys.exit(1 if FAIL else 0)
