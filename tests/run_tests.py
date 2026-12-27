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
check("no CDN / external deps at all", "jsdelivr" not in html.lower()
      and "exceljs" not in html.lower() and "<link" not in html.lower()
      and 'src="http' not in html)
check("v3 purchase control UI present", all(x in html for x in ["مطابقة ثلاثية","معامل التحويل","معاينة تكلفة FIFO","مستلم غير مفوتر","استيراد مطابقة CSV","v3"]))
check("v2 real-use UI present", all(x in html for x in [
    "إعادة تهيئة / مسح كل البيانات", "تحميل بيانات SAMPLE", "بداية فارغة",
    "نسخة احتياطية JSON", "استرجاع نسخة JSON", "استيراد أصناف CSV",
    "تصدير Excel (.xls)", "دليل الاستخدام", "دفتر حركة المخزون",
    "اقتراحات الشراء", "كشف حساب", "مسودة", "ملغاة", "مؤكدة"]))
check("existing localStorage preserved (no wipe on upgrade)",
      "preserve existing users" in html and "tradebooks-sample-v1" in html)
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

// ---- v2: draft/cancelled excluded ----
const inv3 = JSON.parse(JSON.stringify(seed.invoices));
inv3.push({id:"d1",no:"SAL-DRAFT",type:"sale",party:"عميل مسودة",itemId:"i1",qty:50,unitPrice:240,date:"2026-12-26",due:"2027-01-25",paid:0,status:"draft"});
inv3.push({id:"c1",no:"SAL-CANC",type:"sale",party:"عميل ملغي",itemId:"i1",qty:50,unitPrice:240,date:"2026-12-26",due:"2027-01-25",paid:0,status:"cancelled"});
const st3 = computeState(seed.items, inv3, "2026-12-26");
out.draftCancelled = {sales:st3.sales, ar:st3.arTotal, stockI1:st3.stock.i1.qty,
  draft:st3.draftCount, cancelled:st3.cancelledCount,
  checks:zeroChecks(seed.items,inv3,"2026-12-26").map(c=>c.value),
  statuses:[invoiceStatus(inv3[18],"2026-12-26"),invoiceStatus(inv3[19],"2026-12-26")]};
// ---- v2 validation ----
out.valDupCode = validateItem({code:"it-001",name:"x",category:"c",cost:1,price:2,opening:0,reorder:0},seed.items,null).length;
out.valPaidOver = validateInvoice({no:"X1",type:"sale",party:"p",itemId:"i1",qty:1,unitPrice:100,paid:150,date:"2026-12-26",due:"2027-01-01",status:"confirmed"},seed.items,seed.invoices,null);
out.valNegStock = validateInvoice({no:"X2",type:"sale",party:"p",itemId:"i1",qty:9999,unitPrice:240,paid:0,date:"2026-12-26",due:"2027-01-01",status:"confirmed"},seed.items,seed.invoices,null);
out.valDraftBigOk = validateInvoice({no:"X3",type:"sale",party:"p",itemId:"i1",qty:9999,unitPrice:240,paid:0,date:"2026-12-26",due:"2027-01-01",status:"draft"},seed.items,seed.invoices,null).length;
out.valBadDates = validateInvoice({no:"X4",type:"sale",party:"p",itemId:"i1",qty:1,unitPrice:10,paid:0,date:"2026-02-30",due:"2026-01-01",status:"confirmed"},seed.items,seed.invoices,null).length;
out.valDupNo = validateInvoice({no:"sal-201",type:"sale",party:"p",itemId:"i1",qty:1,unitPrice:10,paid:0,date:"2026-12-26",due:"2027-01-01",status:"confirmed"},seed.items,seed.invoices,null).length;
// ---- v2 CSV import with error report ----
const itemsCsv = "item_code,name,category,unit,cost,price,opening_qty,reorder_level\nNEW-1,صنف جديد,عام,قطعة,10,15,5,2\nIT-001,مكرر,عام,قطعة,1,2,0,0\n,بلا كود,عام,قطعة,1,2,0,0\n";
const impI = importItemsCSV(itemsCsv, seed.items, "t");
out.impItems = {added:impI.added.length, errors:impI.errors.length};
const invCsv = "invoice_no,type,party,item_code,qty,unit_price,paid,date,due_date,status\nIMP-1,sale,عميل مستورد,IT-001,2,240,100,2026-12-26,2027-01-25,confirmed\nIMP-2,sale,عميل,NOPE,1,10,0,2026-12-26,2027-01-25,confirmed\nIMP-3,sale,عميل,IT-001,1,10,999,2026-12-26,2027-01-25,confirmed\n";
const impV = importInvoicesCSV(invCsv, seed.items, seed.invoices, "t");
out.impInvoices = {added:impV.added.length, errors:impV.errors.length, firstErr:impV.errors[0]||""};
// ---- v2 reports ----
const ledger = stockLedger(seed.items, seed.invoices, "i1");
out.ledger = {rows:ledger.length, lastBalance:ledger[ledger.length-1].balance, firstType:ledger[0].type};
const sugg = purchaseSuggestions(seed.items, seed.invoices, "2026-12-26");
out.sugg = sugg.map(x=>({code:x.code,qty:x.qty,suggested:x.suggested,est:x.estCost}));
const margins = marginReport(seed.items, seed.invoices);
out.marginSum = {revenue:Math.round(margins.reduce((a,m)=>a+m.revenue,0)*100)/100,
                 cogs:Math.round(margins.reduce((a,m)=>a+m.cogs,0)*100)/100};
const stmt = partyStatement(seed.invoices, seed.invoices[8].party, "2026-12-26");
out.stmt = {rows:stmt.rows.length,total:stmt.total,paid:stmt.paid,balance:stmt.balance};
// ---- v2 backup validation ----
out.backupOk = validateDataset(makeBackup({items:seed.items,invoices:seed.invoices,meta:{mode:"sample"}},"2026-12-26")).length;
out.backupBad = validateDataset({items:[{id:"a",code:"X",name:"n",category:"c",cost:-1,price:1,opening:0,reorder:0}],
  invoices:[{id:"v",no:"1",type:"sale",party:"p",itemId:"missing",qty:1,unitPrice:1,paid:5,date:"bad",due:"2026-01-01"}]}).length;
out.backupNotObj = validateDataset("nope").length;
// ---- v2 Excel SpreadsheetML (no CDN) ----
// ---- v3 conversion, three-way match, costing preview ----
out.seedPurchaseDocs = seed.purchaseDocs.length;
out.conversion = {i3:convertQty(4,seed.items[2].conversionFactor),
  stockPrice:stockUnitPrice(2100,50), i9Factor:itemConversion(seed.items[8])};
const pm = purchaseMatchSummary(seed.purchaseDocs, seed.items);
out.matchSummary = {total:pm.total,matched:pm.matched,partial:pm.partial,exceptions:pm.exceptions,
  waiting:pm.waiting,grir:pm.grirValue,receivedNotInvoiced:pm.receivedNotInvoicedValue,
  invoicedNotReceived:pm.invoicedNotReceivedValue,held:pm.heldAmount,payable:pm.payableRecommended,
  statuses:pm.rows.map(r=>r.match.status)};
const priceDoc = threeWayMatch(seed.purchaseDocs[1],seed.items[2]);
out.priceException = {pct:priceDoc.priceVarPct,amount:priceDoc.priceVarAmount,
  allowed:priceDoc.allowedPriceVar,held:priceDoc.heldAmount,payable:priceDoc.payableRecommended};
const withinTol = threeWayMatch({...seed.purchaseDocs[0],billedPrice:178},seed.items[0]);
out.withinTolerance = {status:withinTol.status,amount:withinTol.priceVarAmount,allowed:withinTol.allowedPriceVar};
out.badPurchaseDoc = validatePurchaseDoc({poNo:"PO-501",supplier:"",itemId:"missing",orderUnit:"",conversionFactor:0,
  orderedQty:0,poPrice:-1,receivedQty:1,receiptNo:"",billedQty:1,supplierInvoiceNo:"",billedPrice:1,
  tolerancePct:101,toleranceAmount:0},seed.items,seed.purchaseDocs,null).length;
const pdCsv = "po_no,supplier,item_code,order_unit,conversion_factor,ordered_qty,po_price,receipt_no,receipt_date,receiver,received_qty,supplier_invoice_no,supplier_invoice_date,billed_qty,billed_price,tolerance_pct,tolerance_amount,owner,next_action,reason\nPO-900,مورد اختبار,IT-009,كرتونة,12,2,1080,GRN-900,2026-12-26,مخزن,2,SUP-900,2026-12-26,2,1080,2,50,محاسب,سداد,\nPO-901,مورد,NOPE,قطعة,1,1,10,,,,0,,,,0,0,2,0,,,\n";
const impPd = importPurchaseDocsCSV(pdCsv,seed.items,seed.purchaseDocs,"t");
out.impPurchaseDocs = {added:impPd.added.length,errors:impPd.errors.length,
  stockQty:impPd.added.length?threeWayMatch(impPd.added[0],seed.items[8]).receivedStock:0};
const costing = costingPreview(seed.items,seed.invoices);
out.costing = {rows:costing.length,
  fifoChecks:costing.map(c=>c.fifoCheck),movingChecks:costing.map(c=>c.movingCheck),
  fifoCogs:Math.round(costing.reduce((a,c)=>a+c.fifoCogs,0)*100)/100,
  movingCogs:Math.round(costing.reduce((a,c)=>a+c.movingCogs,0)*100)/100,
  fifoClosing:Math.round(costing.reduce((a,c)=>a+c.fifoClosing,0)*100)/100,
  movingClosing:Math.round(costing.reduce((a,c)=>a+c.movingClosing,0)*100)/100};
const knownCost = costingPreview(
  [{id:"k",code:"K",name:"known",category:"c",unit:"u",cost:10,price:25,opening:100,reorder:0}],
  [{id:"a",no:"P1",type:"purchase",party:"s",itemId:"k",qty:100,unitPrice:12,date:"2026-01-02",due:"2026-01-02",paid:0},
   {id:"b",no:"S1",type:"sale",party:"c",itemId:"k",qty:150,unitPrice:25,date:"2026-01-03",due:"2026-01-03",paid:0},
   {id:"c",no:"P2",type:"purchase",party:"s",itemId:"k",qty:100,unitPrice:14,date:"2026-01-04",due:"2026-01-04",paid:0},
   {id:"d",no:"S2",type:"sale",party:"c",itemId:"k",qty:100,unitPrice:25,date:"2026-01-05",due:"2026-01-05",paid:0}])[0];
out.knownCost = knownCost;
out.backupV3 = makeBackup({items:seed.items,invoices:seed.invoices,purchaseDocs:seed.purchaseDocs,meta:{mode:"sample"}},"2026-12-27");
out.backupV3Errors = validateDataset(out.backupV3).length;
out.backupV2Errors = validateDataset({items:seed.items,invoices:seed.invoices}).length;
const sheets = buildExcelSheets(seed.items, seed.invoices, "2026-12-26", seed.purchaseDocs);
const xml = buildSpreadsheetML(sheets, "TradeBooks", "2026-12-26");
out.excel = {sheets:sheets.length, names:sheets.map(x=>x.name),
  xmlOk:xml.indexOf("Excel.Sheet")>=0 && xml.indexOf("<Worksheet")>=0 && xml.indexOf("84185")<0,
  invRows:sheets[1].rows.length};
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
        dc = o["draftCancelled"]
        check("draft+cancelled excluded from sales/AR/stock",
              dc["sales"] == 84185 and dc["ar"] == 57560 and dc["stockI1"] == 160
              and dc["draft"] == 1 and dc["cancelled"] == 1, str(dc))
        check("checks zero with draft/cancelled present", all(v == 0 for v in dc["checks"]))
        check("doc statuses surfaced", dc["statuses"] == ["draft", "cancelled"], str(dc["statuses"]))
        check("duplicate item code rejected (case-insensitive)", o["valDupCode"] >= 1)
        check("paid > total rejected", any("أكبر من إجمالي" in m for m in o["valPaidOver"]), str(o["valPaidOver"]))
        check("negative stock sale prevented", any("سالبًا" in m for m in o["valNegStock"]), str(o["valNegStock"]))
        check("draft may exceed stock (not counted)", o["valDraftBigOk"] == 0)
        check("invalid date + due<date rejected", o["valBadDates"] >= 1)
        check("duplicate invoice no rejected", o["valDupNo"] >= 1)
        check("items CSV import: 1 added, 2 row errors",
              o["impItems"] == {"added": 1, "errors": 2}, str(o["impItems"]))
        check("invoices CSV import: 1 added, 2 row errors with row numbers",
              o["impInvoices"]["added"] == 1 and o["impInvoices"]["errors"] == 2
              and "صف" in o["impInvoices"]["firstErr"], str(o["impInvoices"]))
        check("stock ledger i1 ends at 160 from opening",
              o["ledger"]["lastBalance"] == 160 and o["ledger"]["firstType"] == "opening"
              and o["ledger"]["rows"] >= 3, str(o["ledger"]))
        check("purchase suggestions for 3 low items, qty>0",
              len(o["sugg"]) == 3 and all(x["suggested"] > 0 and x["est"] > 0 for x in o["sugg"]),
              str(o["sugg"]))
        check("margin report sums = sales/COGS",
              o["marginSum"] == {"revenue": 84185, "cogs": 57640}, str(o["marginSum"]))
        check("party statement totals consistent",
              o["stmt"]["rows"] >= 1 and abs(o["stmt"]["total"] - o["stmt"]["paid"]
              - o["stmt"]["balance"]) < 0.01, str(o["stmt"]))
        check("backup of seed validates clean", o["backupOk"] == 0)
        check("corrupt backup rejected with multiple errors", o["backupBad"] >= 3, str(o["backupBad"]))
        check("non-object backup rejected", o["backupNotObj"] >= 1)
        check("Excel .xls SpreadsheetML: 7 sheets, 18 invoice rows",
              o["excel"]["sheets"] == 7 and o["excel"]["invRows"] == 18 and o["excel"]["xmlOk"],
              str(o["excel"]))
        check("v3 seed purchase docs = 5", o["seedPurchaseDocs"] == 5)
        check("unit conversion 4 packs x50 and stock price 42",
              o["conversion"] == {"i3": 200, "stockPrice": 42, "i9Factor": 12}, str(o["conversion"]))
        ms = o["matchSummary"]
        check("three-way statuses matched exception exception waiting partial",
              ms["statuses"] == ["matched", "exception", "exception", "waiting_invoice", "partial"], str(ms))
        check("match summary GRIR and held amounts",
              ms["exceptions"] == 2 and ms["receivedNotInvoiced"] == 10875
              and ms["invoicedNotReceived"] == 1500 and ms["held"] == 1900, str(ms))
        check("price exception uses lower of pct and cash cap",
              o["priceException"] == {"pct": 4.76, "amount": 400, "allowed": 100,
                                      "held": 400, "payable": 8400}, str(o["priceException"]))
        check("price inside tolerance stays matched",
              o["withinTolerance"]["status"] == "matched"
              and o["withinTolerance"]["amount"] == 30, str(o["withinTolerance"]))
        check("invalid purchase doc rejected with many errors", o["badPurchaseDoc"] >= 6)
        check("purchase match CSV import converts cartons to stock units",
              o["impPurchaseDocs"] == {"added": 1, "errors": 1, "stockQty": 24},
              str(o["impPurchaseDocs"]))
        check("costing preview checks zero for every item",
              all(abs(v) < 0.005 for v in o["costing"]["fifoChecks"])
              and all(abs(v) < 0.005 for v in o["costing"]["movingChecks"]), str(o["costing"]))
        kc = o["knownCost"]
        check("known FIFO COGS 2900 closing 700",
              kc["fifoCogs"] == 2900 and kc["fifoClosing"] == 700 and kc["fifoCheck"] == 0, str(kc))
        check("known moving average COGS 2950 closing 650",
              kc["movingCogs"] == 2950 and kc["movingClosing"] == 650 and kc["movingCheck"] == 0, str(kc))
        check("backup v3 includes purchase docs and v2 backup still validates",
              o["backupV3"]["version"] == 3 and len(o["backupV3"]["purchaseDocs"]) == 5
              and o["backupV3Errors"] == 0 and o["backupV2Errors"] == 0)

# ---------- workbook structure / formulas ----------
xlsx = ROOT / "trading-inventory-erp.xlsx"
check("workbook exists", xlsx.exists())
if xlsx.exists():
    from openpyxl import load_workbook
    wb = load_workbook(xlsx)
    expected = ["شرح", "أصناف", "فواتير", "مخزون", "أعمار AR-AP", "لوحة", "مطابقة", "معاينة تكلفة", "فحوصات"]
    check("9 Arabic sheets v3", wb.sheetnames == expected, str(wb.sheetnames))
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
    check("no external links in formulas", not any("[" in f or "http" in f for f in formulas))
    check("invoice doc-status column + confirmed criteria",
          wb["فواتير"]["Q3"].value == "حالة المستند"
          and any('"مؤكدة"' in f for f in formulas))
    check("stock purchase-suggestion columns",
          wb["مخزون"]["L3"].value == "كمية شراء مقترحة")
    check("as-of date cell present", wb["أعمار AR-AP"]["B2"].value is not None)
    check("freeze panes set", all(wb[s].freeze_panes for s in expected[1:5]))
    check("filters set", bool(wb["فواتير"].auto_filter.ref) and bool(wb["أصناف"].auto_filter.ref))
    seed_rows = sum(1 for r in wb["فواتير"].iter_rows(min_row=4, max_row=63, max_col=1)
                    if r[0].value)
    check("18 seeded invoice rows", seed_rows == 18, str(seed_rows))
    check("item conversion columns", wb["أصناف"]["I3"].value == "وحدة الشراء"
          and wb["أصناف"]["J6"].value == 50 and wb["أصناف"]["J12"].value == 12)
    check("match sheet seeded 5 docs with status formulas",
          sum(1 for r in range(4, 24) if wb["مطابقة"].cell(row=r, column=1).value) == 5
          and "استثناء" in str(wb["مطابقة"]["Z4"].value))
    check("costing preview sheet seeded", wb["معاينة تكلفة"]["E4"].value is not None
          and wb["معاينة تكلفة"]["H4"].value is not None)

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
                vals = [wb2["فحوصات"].cell(row=r, column=2).value for r in range(4, 13)]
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
                match_statuses = [wb2["مطابقة"].cell(row=r, column=26).value for r in range(4, 9)]
                check("recalc match statuses", match_statuses == [
                    "مطابقة - جاهز للسداد", "استثناء - احجب قبل السداد",
                    "استثناء - احجب قبل السداد", "انتظار فاتورة مورد", "مطابقة جزئية"],
                    str(match_statuses))
                check("recalc GRIR 9375 and held 1900",
                      abs(sum(wb2["مطابقة"].cell(row=r, column=27).value or 0 for r in range(4, 9)) - 9375) < 0.01
                      and abs(sum(wb2["مطابقة"].cell(row=r, column=31).value or 0 for r in range(4, 9)) - 1900) < 0.01)
                check("recalc dashboard exceptions 2", dash["B19"].value == 2, str(dash["B19"].value))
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
check("README live demo link published",
      "https://ahmedezzat72.github.io/trading-inventory-erp/" in readme
      and "not yet published" not in readme)
check("README v3 match conversion costing", "v3" in readme and "مطابقة ثلاثية" in readme and "FIFO" in readme)
check("README v2 real-use 2026-12-26",
      "v2" in readme and "2026-12-26" in readme and "مسودة" in readme
      and "نسخة احتياطية" in readme)
check("README honest scope + author links",
      "AI" in readme and "https://github.com/ahmedezzat72" in readme
      and "https://ahmedezzat72.github.io/" in readme)

print(f"\n{PASS} passed, {FAIL} failed")
if FAILURES:
    print("Failures:", ", ".join(FAILURES))
sys.exit(1 if FAIL else 0)

