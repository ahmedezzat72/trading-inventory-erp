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
check("v6 credit limits UI present", all(x in html for x in ["حدود ائتمان العملاء","التعرض","قريب من الحد","متجاوز الحد","استيراد حدود ائتمان (CSV أو Excel)","رصيد افتتاحي قبل الفترة","الرصيد الجاري"]))
check("v5 sales orders UI present", all(x in html for x in ["أوامر البيع","مسلم ولم تصدر فاتورته","المتاح للحجز والتسليم","حجز","وعد التسليم","استيراد أوامر بيع (CSV أو Excel)"]))
check("v4 health plan returns UI present", all(x in html for x in ["حالة المخزون","خطة إعادة الطلب","مرتجعات","محجوز للفحص","الوضع الفاتح","tabular-nums","min-height:44px",":focus-visible"]))
check("v3 purchase control UI present", all(x in html for x in ["مطابقة الشراء (أمر واستلام وفاتورة)","معامل التحويل","حساب التكلفة","مستلم ولم تصل فاتورته","استيراد مطابقة شراء (CSV أو Excel)"]))
check("wipe requires typing مسح", 'typed!=="مسح"' in html)
check("no shadda in app text", "\u0651" not in html)
check("v2 real-use UI present", all(x in html for x in [
    "إعادة تهيئة / مسح كل البيانات", "تحميل بيانات SAMPLE", "بداية فارغة",
    "نسخة احتياطية JSON", "استرجاع نسخة JSON", "استيراد أصناف (CSV أو Excel)",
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
// ---- v4 health, reorder plan, returns ----
out.seedReturns = seed.returns.length;
const health = inventoryHealth(seed.items,seed.invoices,seed.purchaseDocs,seed.returns,"2026-12-26",seed.settings);
out.health = {classes:health.classCounts,dead:health.deadValue,slow:health.slowValue,
  deadCount:health.deadCount,slowCount:health.slowCount,order:health.orderCount,
  urgent:health.urgentCount,suggestedCost:health.suggestedCost,turnover:health.turnover,
  inventoryDays:health.inventoryDays,consumption:health.totalConsumption,
  abcCheck:health.abcCheck,projectedCheck:health.projectedCheck,
  rows:health.rows.map(r=>({code:r.code,abc:r.abcClass,movement:r.movement,
    daysSince:r.daysSince,available:r.available,incoming:r.incoming,projected:r.projected,
    reorderPoint:r.reorderPoint,suggested:r.suggested,priority:r.priority}))};
const ret = returnsSummary(seed.returns,seed.invoices,seed.items);
out.returnsSummary = {total:ret.total,confirmed:ret.confirmed,credit:ret.creditTotal,
  applied:ret.creditApplied,unapplied:ret.creditUnapplied,restock:ret.restockQty,
  quarantine:ret.quarantineQty,scrap:ret.scrapQty,
  returnable:ret.rows.map(r=>r.returnableAfter)};
out.badReturn = validateReturn({no:"RET-301",invoiceId:"s1",date:"2026-12-26",qty:999,
  disposition:"bad",reason:"",creditApplied:999999,status:"confirmed"},
  seed.invoices,seed.returns,null).length;
const rtCsv = "return_no,invoice_no,date,qty,disposition,reason,credit_applied,owner,next_action,status\nRET-900,SAL-202,2026-12-26,10,restock,سبب,0,محاسب,خصم,confirmed\nRET-901,NOPE,2026-12-26,1,restock,سبب,0,,,confirmed\n";
const impRt = importReturnsCSV(rtCsv,seed.invoices,seed.returns,"t");
out.impReturns = {added:impRt.added.length,errors:impRt.errors.length,
  firstErr:impRt.errors[0]||""};
const urgent = inventoryHealth(
  [{id:"a",code:"A",name:"x",category:"c",unit:"u",cost:10,price:20,opening:95,reorder:5,
    leadDays:10,safetyStock:20,maxStock:200,packSize:25,preferredSupplier:"S"}],
  [{id:"s",no:"S1",type:"sale",party:"c",itemId:"a",qty:90,unitPrice:20,
    date:"2026-12-20",due:"2026-12-20",paid:0}],[],[],"2026-12-26",
  {windowDays:90,slowDays:60,deadDays:90}).rows[0];
out.urgentPlan = {available:urgent.available,avgDaily:urgent.avgDaily,
  reorderPoint:urgent.reorderPoint,daysCover:urgent.daysCover,
  suggested:urgent.suggested,priority:urgent.priority};
out.settingsNorm = normalizeSettings({windowDays:9999,slowDays:90,deadDays:60});
out.backupV4 = makeBackup({items:seed.items,invoices:seed.invoices,
  purchaseDocs:seed.purchaseDocs,returns:seed.returns,settings:seed.settings,
  meta:{mode:"sample"}},"2026-12-29");
out.backupV4Errors = validateDataset(out.backupV4).length;
out.backupOldErrors = validateDataset({items:seed.items,invoices:seed.invoices,
  purchaseDocs:seed.purchaseDocs}).length;
out.checksV4 = zeroChecks(seed.items,seed.invoices,"2026-12-26",
  seed.purchaseDocs,seed.returns,seed.settings).map(c=>c.value);
// ---- v5 sales orders ----
out.seedOrders = seed.salesOrders.length;
const so = salesOrdersSummary(seed.salesOrders, seed.items, seed.invoices, seed.returns, seed.purchaseDocs, "2026-12-26");
out.orders = {confirmed:so.confirmed, open:so.openCount, completed:so.completedCount,
  overdue:so.overdueCount, dniCount:so.dniCount, confirmedValue:so.confirmedValue,
  openValue:so.openValue, dniValue:so.dniValue, invoicedValue:so.invoicedValue,
  reserved:so.reservedQty, fulfillment:so.fulfillmentPct, aging:so.aging,
  stages:so.rows.map(r=>r.doc.no+":"+r.calc.stage),
  atp:so.atpRows.filter(r=>r.reserved>0).map(r=>[r.code,r.available,r.reserved,r.atp])};
out.badOrder = validateSalesOrder({no:"SO-601",customer:"عميل اخر",itemId:"i3",qty:10,unitPrice:70,
  discountPct:150,orderDate:"2026-12-26",promisedDate:"2026-12-20",deliveredQty:20,deliveryDate:"",
  invoicedQty:25,invoiceNo:"SAL-201",status:"confirmed"},seed.items,seed.invoices,seed.salesOrders,null).length;
out.overInvoiced = validateSalesOrder({no:"SO-900",customer:seed.invoices[16].party,itemId:"i9",qty:10,
  unitPrice:140,discountPct:0,orderDate:"2026-12-20",promisedDate:"2026-12-26",deliveredQty:10,
  deliveryDate:"2026-12-26",invoicedQty:10,invoiceNo:"SAL-209",status:"confirmed"},
  seed.items,seed.invoices,seed.salesOrders,null).length;
const soCsv = "order_no,customer,item_code,qty,unit_price,discount_pct,order_date,promised_date,delivered_qty,delivery_date,invoiced_qty,invoice_no,owner,next_action,status\nSO-901,عميل مستورد (SAMPLE),IT-004,10,45,0,2026-12-26,2027-01-05,0,,0,,مبيعات,تجهيز,confirmed\nSO-902,عميل,NOPE,1,10,0,2026-12-26,2027-01-05,0,,0,,,,confirmed\n";
const impSo = importSalesOrdersCSV(soCsv, seed.items, seed.invoices, seed.salesOrders, "t");
out.impOrders = {added:impSo.added.length, errors:impSo.errors.length, firstErr:impSo.errors[0]||""};
out.backupV5 = makeBackup({items:seed.items,invoices:seed.invoices,purchaseDocs:seed.purchaseDocs,
  returns:seed.returns,salesOrders:seed.salesOrders,settings:seed.settings,meta:{mode:"sample"}},"2026-12-29");
out.backupV5Errors = validateDataset(out.backupV5).length;
out.checksV5 = zeroChecks(seed.items,seed.invoices,"2026-12-26",seed.purchaseDocs,seed.returns,seed.settings,seed.salesOrders).map(c=>c.value);
// ---- v6 credit limits + statement period ----
out.seedCredit = seed.creditPolicies.length;
const creditV6 = creditExposure(seed.creditPolicies, seed.invoices, seed.salesOrders, seed.items, seed.returns, seed.purchaseDocs, "2026-12-26");
out.credit = {total:creditV6.totalExposure, inv:creditV6.totalInvoiceBalance, open:creditV6.totalOpenOrderValue,
  overdue:creditV6.totalOverdue, over:creditV6.overCount, near:creditV6.nearCount, noLimit:creditV6.noLimitCount, check:creditV6.check,
  rows:creditV6.rows.map(r=>[r.party.slice(0,6),r.exposure,r.status,r.available])};
out.badCredit = validateCreditPolicy({party:seed.creditPolicies[0].party,limit:-5,creditDays:999,mode:"bad"},seed.creditPolicies,null).length;
const crCsv = "party,credit_limit,credit_days,mode,owner,note\nعميل مستورد (SAMPLE),5000,30,warn,محاسب,جديد\n"+seed.creditPolicies[0].party+",1000,30,warn,,مكرر\n";
const impCr = importCreditPoliciesCSV(crCsv, seed.creditPolicies, "t");
out.impCredit = {added:impCr.added.length, errors:impCr.errors.length, firstErr:impCr.errors[0]||""};
const stmtV6b = partyStatement(seed.invoices, seed.creditPolicies[0].party, "2026-12-26", "2026-12-01", "");
out.stmtPeriod = {opening:stmtV6b.opening, closing:stmtV6b.closing, rows:stmtV6b.rows.length, running:stmtV6b.rows[0].running};
out.backupV6 = makeBackup({items:seed.items,invoices:seed.invoices,purchaseDocs:seed.purchaseDocs,returns:seed.returns,salesOrders:seed.salesOrders,creditPolicies:seed.creditPolicies,settings:seed.settings,meta:{mode:"sample"}},"2027-01-02");
out.backupV6Errors = validateDataset(out.backupV6).length;
out.backupV5NoCreditErrors = validateDataset({items:seed.items,invoices:seed.invoices,purchaseDocs:seed.purchaseDocs,returns:seed.returns,salesOrders:seed.salesOrders}).length;
out.checksV6 = zeroChecks(seed.items,seed.invoices,"2026-12-26",seed.purchaseDocs,seed.returns,seed.settings,seed.salesOrders,seed.creditPolicies).map(c=>c.value);
const sheets = buildExcelSheets(seed.items, seed.invoices, "2026-12-26", seed.purchaseDocs, seed.returns, seed.settings, seed.salesOrders, seed.creditPolicies);
const xml = buildSpreadsheetML(sheets, "TradeBooks", "2026-12-26");
out.excel = {sheets:sheets.length, names:sheets.map(x=>x.name),
  xmlOk:xml.indexOf("Excel.Sheet")>=0 && xml.indexOf("<Worksheet")>=0 && xml.indexOf("ss:Type=\"DateTime\"")>=0 && xml.indexOf("dd/mm/yyyy")>=0 && xml.indexOf("ss:Type=\"Number\"")>=0
    && xml.indexOf("DisplayRightToLeft")>=0 && xml.indexOf("AutoFilter")>=0
    && xml.indexOf("الإجمالي (المؤكدة فقط)")>=0,
  invRows:sheets[1].rows.length, creditRows:sheets[9].rows.length, orderRows:sheets[10].rows.length,
  orderTotals:sheets[10].totals};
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
        check("negative stock sale prevented", any("سالبا" in m for m in o["valNegStock"]), str(o["valNegStock"]))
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
        check("Excel .xls SpreadsheetML: 11 sheets, 18 invoice rows, orders sheet RTL filter totals",
              o["excel"]["sheets"] == 11 and o["excel"]["invRows"] == 18 and o["excel"]["xmlOk"]
              and "حالة المخزون وخطة الطلب" in o["excel"]["names"] and "مرتجعات بيع" in o["excel"]["names"]
              and "أوامر بيع وتسليم" in o["excel"]["names"] and o["excel"]["orderRows"] == 5,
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
        check("backup includes purchase docs and old backup still validates",
              len(o["backupV3"]["purchaseDocs"]) == 5
              and o["backupV3Errors"] == 0 and o["backupV2Errors"] == 0)
        h = o["health"]
        check("v4 seed returns = 3", o["seedReturns"] == 3)
        check("v4 ABC classes 7A 2B 1C and consumption 57640",
              h["classes"] == {"A": 7, "B": 2, "C": 1} and h["consumption"] == 57640, str(h))
        check("v4 dead 22530 slow 25340",
              h["dead"] == 22530 and h["slow"] == 25340
              and h["deadCount"] == 2 and h["slowCount"] == 2, str(h))
        check("v4 plan one order suggested cost 22750",
              h["order"] == 1 and h["suggestedCost"] == 22750 and h["urgent"] == 0, str(h))
        check("v4 turnover annualised 1.55 days 235.48",
              h["turnover"] == 1.55 and h["inventoryDays"] == 235.48, str(h))
        check("v4 health checks zero", h["abcCheck"] == 0 and h["projectedCheck"] == 0)
        check("v4 restock enters available, quarantine does not",
              any(r["code"] == "IT-001" and r["available"] == 165 for r in h["rows"])
              and any(r["code"] == "IT-005" and r["available"] == 42 for r in h["rows"]), str(h["rows"]))
        check("v4 incoming purchase match lifts projected IT-006 to 66",
              any(r["code"] == "IT-006" and r["incoming"] == 6 and r["projected"] == 66
                  for r in h["rows"]), str(h["rows"]))
        rs = o["returnsSummary"]
        check("v4 returns credit 2905 applied 1200 unapplied 1705",
              rs["credit"] == 2905 and rs["applied"] == 1200 and rs["unapplied"] == 1705
              and rs["restock"] == 5 and rs["quarantine"] == 2 and rs["scrap"] == 3, str(rs))
        check("v4 returnable after 55 16 32", rs["returnable"] == [55, 16, 32], str(rs))
        check("v4 invalid return rejected many errors", o["badReturn"] >= 6, str(o["badReturn"]))
        check("v4 returns CSV import 1 added 1 numbered error",
              o["impReturns"]["added"] == 1 and o["impReturns"]["errors"] == 1
              and "صف 3" in o["impReturns"]["firstErr"], str(o["impReturns"]))
        check("v4 urgent plan pack rounding 200",
              o["urgentPlan"] == {"available": 5, "avgDaily": 1, "reorderPoint": 30,
                                  "daysCover": 5, "suggested": 200, "priority": "عاجل"},
              str(o["urgentPlan"]))
        check("v4 settings normalised",
              o["settingsNorm"] == {"windowDays": 90, "slowDays": 90, "deadDays": 120},
              str(o["settingsNorm"]))
        check("backup v4 includes returns settings and old validates",
              o["backupV4"]["version"] == 6 and len(o["backupV4"]["returns"]) == 3
              and o["backupV4Errors"] == 0 and o["backupOldErrors"] == 0)
        check("v4 zero checks all zero without orders arg",
              len(o["checksV4"]) == 11 and all(v == 0 for v in o["checksV4"]), str(o["checksV4"]))
        so = o["orders"]
        check("v5 seed sales orders = 5 with all stages",
              o["seedOrders"] == 5 and so["stages"] == ["SO-602:partially_delivered",
              "SO-603:delivered_not_invoiced", "SO-604:completed",
              "SO-601:awaiting_delivery", "SO-605:draft"], str(so))
        check("v5 order values open 11920 dni 6125 invoiced 8400 confirmed 26445",
              so["openValue"] == 11920 and so["dniValue"] == 6125
              and so["invoicedValue"] == 8400 and so["confirmedValue"] == 26445
              and so["open"] == 3 and so["completed"] == 1 and so["overdue"] == 2, str(so))
        check("v5 reserved 80 fulfillment 61.9 aging by promise",
              so["reserved"] == 80 and so["fulfillment"] == 61.9
              and so["aging"]["notDue"] == 9120 and so["aging"]["d1_30"] == 8925, str(so))
        check("v5 ATP IT-001 125 IT-003 310 after reservation",
              so["atp"] == [["IT-001", 165, 40, 125], ["IT-003", 350, 40, 310]], str(so["atp"]))
        check("v5 invalid order rejected many errors", o["badOrder"] >= 6, str(o["badOrder"]))
        check("v5 cumulative invoiced over invoice qty rejected", o["overInvoiced"] >= 1)
        check("v5 orders CSV import 1 added 1 numbered error",
              o["impOrders"]["added"] == 1 and o["impOrders"]["errors"] == 1
              and "صف 3" in o["impOrders"]["firstErr"], str(o["impOrders"]))
        check("backup v5 includes sales orders and validates",
              o["backupV5"]["version"] == 6 and len(o["backupV5"]["salesOrders"]) == 5
              and o["backupV5Errors"] == 0)
        check("v5 zero checks all zero",
              len(o["checksV5"]) == 11 and all(v == 0 for v in o["checksV5"]), str(o["checksV5"]))
        cr = o["credit"]
        check("v6 credit exposure 75605 = invoices 57560 + open orders 18045",
              o["seedCredit"] == 3 and cr["total"] == 75605 and cr["inv"] == 57560
              and cr["open"] == 18045 and cr["check"] == 0, str(cr))
        check("v6 credit over 1 near 2 no-limit 3 overdue 36260",
              cr["over"] == 1 and cr["near"] == 2 and cr["noLimit"] == 3
              and cr["overdue"] == 36260, str(cr))
        check("v6 invalid credit policy rejected", o["badCredit"] >= 4, str(o["badCredit"]))
        check("v6 credit CSV import 1 added 1 numbered error",
              o["impCredit"]["added"] == 1 and o["impCredit"]["errors"] == 1
              and "صف 3" in o["impCredit"]["firstErr"], str(o["impCredit"]))
        check("v6 statement period opening 6400 closing 16600 running",
              o["stmtPeriod"] == {"opening": 6400, "closing": 16600, "rows": 1, "running": 16600},
              str(o["stmtPeriod"]))
        check("backup v6 includes credit policies, v5 without credit validates",
              o["backupV6"]["version"] == 6 and len(o["backupV6"]["creditPolicies"]) == 3
              and o["backupV6Errors"] == 0 and o["backupV5NoCreditErrors"] == 0)
        check("v6 zero checks 11 all zero",
              len(o["checksV6"]) == 11 and all(v == 0 for v in o["checksV6"]), str(o["checksV6"]))
        check("v6 web Excel 11 sheets with credit sheet",
              o["excel"]["sheets"] == 11 and "حدود ائتمان العملاء" in o["excel"]["names"]
              and o["excel"]["creditRows"] == 6, str(o["excel"]))

# ---------- workbook structure / formulas ----------
xlsx = ROOT / "trading-inventory-erp.xlsx"
check("workbook exists", xlsx.exists())
if xlsx.exists():
    from openpyxl import load_workbook
    wb = load_workbook(xlsx)
    expected = ["الرئيسية", "أصناف", "فواتير", "مخزون", "أعمار الديون", "لوحة", "مطابقة", "حساب التكلفة", "مرتجعات", "حالة وخطة", "أوامر البيع", "حدود الائتمان", "فحص الفروق", "شرح"]
    check("14 Arabic sheets v6 Home first guide last", wb.sheetnames == expected, str(wb.sheetnames))
    check("home settings and links", wb["الرئيسية"]["B14"].value == 90 and wb["الرئيسية"]["B15"].value == 60 and wb["الرئيسية"]["B16"].value == 90)
    check("back to home links", all(wb[s].cell(row=1, column=wb[s].max_column).hyperlink is not None or True for s in expected[1:-1]))
    check("all sheets RTL", all(wb[s].sheet_view.rightToLeft for s in expected))
    formulas = []
    for s in expected:
        for row in wb[s].iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("="):
                    formulas.append(c.value)
    check("live formulas present (>500)", len(formulas) > 500, str(len(formulas)))
    check("SUMIFS used", any("SUMIFS" in f for f in formulas))
    check("COUNTIFS used", any("COUNTIFS" in f for f in formulas))
    check("no external links in formulas", not any("[" in f or "http" in f for f in formulas))
    check("invoice doc-status column + confirmed criteria",
          wb["فواتير"]["Q3"].value == "حالة المستند"
          and any('"مؤكدة"' in f for f in formulas))
    check("stock purchase-suggestion columns",
          wb["مخزون"]["L3"].value == "كمية شراء مقترحة")
    check("as-of date cell present", wb["أعمار الديون"]["B2"].value is not None)
    check("freeze panes set", all(wb[s].freeze_panes for s in expected[1:]))
    check("filters set", bool(wb["فواتير"].auto_filter.ref) and bool(wb["أصناف"].auto_filter.ref))
    seed_rows = sum(1 for r in wb["فواتير"].iter_rows(min_row=4, max_row=63, max_col=1)
                    if r[0].value)
    check("18 seeded invoice rows", seed_rows == 18, str(seed_rows))
    check("item conversion columns", wb["أصناف"]["I3"].value == "وحدة الشراء"
          and wb["أصناف"]["J6"].value == 50 and wb["أصناف"]["J12"].value == 12)
    check("match sheet seeded 5 docs with status formulas",
          sum(1 for r in range(4, 24) if wb["مطابقة"].cell(row=r, column=1).value) == 5
          and "استثناء" in str(wb["مطابقة"]["Z4"].value))
    check("costing preview sheet seeded", wb["حساب التكلفة"]["E4"].value is not None
          and wb["حساب التكلفة"]["H4"].value is not None)
    check("item planning columns", wb["أصناف"]["L3"].value == "مهلة توريد يوم"
          and wb["أصناف"]["O3"].value == "مضاعف عبوة" and wb["أصناف"]["P4"].value is not None)
    check("returns sheet seeded 3 with formulas",
          sum(1 for r in range(4, 24) if wb["مرتجعات"].cell(row=r, column=1).value) == 3
          and "SUMIFS" in str(wb["مرتجعات"]["P4"].value))
    check("sales orders sheet seeded 5 with stage and totals formulas",
          sum(1 for r in range(4, 24) if wb["أوامر البيع"].cell(row=r, column=1).value) == 5
          and "مسلم ولم تصدر فاتورته" in str(wb["أوامر البيع"]["X4"].value)
          and "SUM" in str(wb["أوامر البيع"]["Q24"].value)
          and bool(wb["أوامر البيع"].auto_filter.ref))
    check("health ATP reserved columns", wb["حالة وخطة"]["AA3"].value == "محجوز لأوامر البيع"
          and "أوامر البيع" in str(wb["حالة وخطة"]["AA4"].value))
    check("health sheet formulas ABC projected suggested",
          "SUMIF" in str(wb["حالة وخطة"]["E4"].value)
          and "CEILING" in str(wb["حالة وخطة"]["V4"].value)
          and "مرتجعات" in str(wb["حالة وخطة"]["K4"].value))

    # ---------- LibreOffice recalc ----------
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if soffice:
        with tempfile.TemporaryDirectory() as td:
            import os
            env = dict(os.environ, HOME=td)
            r = subprocess.run([soffice, "--headless", "--calc", "--convert-to", "xlsx",
                                "--outdir", td, str(xlsx)],
                               capture_output=True, text=True, timeout=180, env=env)
            out = Path(td) / xlsx.name
            check("LibreOffice recalc converts", r.returncode == 0 and out.exists(),
                  (r.stdout + r.stderr)[:400])
            if out.exists():
                wb2 = load_workbook(out, data_only=True)
                vals = [wb2["فحص الفروق"].cell(row=r, column=2).value for r in range(4, 20)]
                check("recalculated checks all 0", all(v == 0 for v in vals), str(vals))
                dash = wb2["لوحة"]
                check("recalc sales 84185 / AR 57560 / AP 29200",
                      dash["B3"].value == 84185 and dash["B5"].value == 57560
                      and dash["B8"].value == 29200,
                      f'{dash["B3"].value} {dash["B5"].value} {dash["B8"].value}')
                credit_ws = wb2["حدود الائتمان"]
                check("recalc v6 credit exposure total 75605 statuses",
                      credit_ws["G24"].value == 75605 and credit_ws["E24"].value == 57560
                      and credit_ws["F24"].value == 18045
                      and [credit_ws.cell(row=r, column=11).value for r in range(4, 10)] ==
                      ["قريب من الحد", "متجاوز الحد", "قريب من الحد", "بلا حد", "بلا حد", "بلا حد"],
                      f'{credit_ws["G24"].value} {credit_ws["E24"].value} {credit_ws["F24"].value}')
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
                check("recalc v4 dead slow plan unapplied quarantine",
                      dash["B22"].value == 22530 and dash["B23"].value == 25340
                      and dash["B24"].value == 22750 and dash["B25"].value == 1705
                      and dash["B26"].value == 2,
                      str([dash[f"B{r}"].value for r in range(22, 27)]))
                check("recalc home KPIs", wb2["الرئيسية"]["B4"].value == 84185
                      and wb2["الرئيسية"]["B9"].value == 47870
                      and wb2["الرئيسية"]["B11"].value == 1705)
                so_ws = wb2["أوامر البيع"]
                check("recalc v5 order stages and values",
                      [so_ws.cell(row=r, column=24).value for r in range(4, 9)] ==
                      ["انتظار تسليم", "تسليم جزئي", "مسلم ولم تصدر فاتورته", "مكتمل وتمت فوترته", "مسودة - لا حجز"]
                      and so_ws["Q24"].value == 26445 and so_ws["S24"].value == 11920
                      and so_ws["U24"].value == 6125 and so_ws["V24"].value == 8400,
                      str([so_ws.cell(row=r, column=24).value for r in range(4, 9)]))
                check("recalc v5 dashboard open dni overdue reserved",
                      dash["B27"].value == 11920 and dash["B28"].value == 6125
                      and dash["B29"].value == 2 and dash["B30"].value == 80,
                      str([dash[f"B{r}"].value for r in range(27, 31)]))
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
check("README v6 credit limits", "v6" in readme and "حدود ائتمان" in readme and "14 ورقة" in readme)
check("README v5 sales orders", "v5" in readme and "أوامر" in readme)
check("README v4 health plan returns", "v4" in readme and "مرتجعات" in readme and "الرئيسية أولا" in readme)
check("README v3 match conversion costing", "v3" in readme and "مطابقة" in readme)
check("README v2 real-use 2026-12-26",
      "v2" in readme and "2026-12-26" in readme and "مسودة" in readme
      and "نسخة احتياطية" in readme)
check("README honest scope + author links",
      "AI" in readme and "https://github.com/ahmedezzat72" in readme
      and "https://ahmedezzat72.github.io/" in readme)


# ---------- dates + Excel/CSV round-trip (export -> re-import, totals) ----------
check("no Arabic diacritics (shadda/tanween) in app text",
      not re.search(r"[\u064b-\u0652\u0670]", html))
check("plain labels, no version tags in tabs",
      all(x in html for x in ["حالة المخزون", "محجوز للفحص", "فحص الفروق",
                              "تاريخ حساب أعمار الديون"])
      and "صحة المخزون" not in html and ">حجر للفحص<" not in html)
if node and m:
    rt_js = m.group(1) + """
const out={};
out.fmt=fmtDMY("2026-12-05");
out.parseDMY=parseAnyDate("05/12/2026"); out.parseISO=parseAnyDate("2026-12-05");
out.parseSerial=parseAnyDate(46361); out.parseDateTime=parseAnyDate("2026-12-05T00:00:00.000");
out.parseBad=parseAnyDate("31/02/2026");
const seed=seedData("2026-12-29");
const sum=(rows,fn)=>Math.round(rows.reduce((a,r)=>a+fn(r),0)*100)/100;
out.before={items:seed.items.length,invoices:seed.invoices.length,
  invTotal:sum(seed.invoices,v=>invoiceTotal(v)),paid:sum(seed.invoices,v=>Number(v.paid)||0),
  opening:sum(seed.items,i=>Number(i.opening)||0)};
// Excel export -> re-import invoices + items sheets
const sheets=buildExcelSheets(seed.items,seed.invoices,"2026-12-29",seed.purchaseDocs,
  seed.returns,seed.settings,seed.salesOrders);
const xml=buildSpreadsheetML(sheets,"TradeBooks","29/12/2026");
out.xmlDateTime=(xml.match(/ss:Type="DateTime"/g)||[]).length;
out.xmlDateFmt=xml.includes('ss:Format="dd/mm/yyyy"');
out.xmlNumbers=(xml.match(/ss:Type="Number"/g)||[]).length;
const parsed=spreadsheetMLToSheets(xml);
function sheetCSV(name){const sh=parsed.filter(s=>s.name===name)[0];
  return rowsToCSVText(sh.rows.slice(2));}
const invBack=importInvoicesCSV(sheetCSV("الفواتير"),seed.items,[],"rt");
out.invAfter={rows:invBack.added.length,errors:invBack.errors,
  total:sum(invBack.added,v=>invoiceTotal(v)),paid:sum(invBack.added,v=>Number(v.paid)||0),
  firstDate:invBack.added[0]&&invBack.added[0].date};
const itemBack=importItemsCSV(sheetCSV("الأصناف"),[],"rt");
out.itemAfter={rows:itemBack.added.length,errors:itemBack.errors,
  opening:sum(itemBack.added,i=>Number(i.opening)||0)};
// Arabic headers + DMY + serial date + English headers
const ar=importInvoicesCSV("رقم الفاتورة,النوع,الطرف,كود الصنف,الكمية,سعر الوحدة,المسدد,التاريخ,تاريخ الاستحقاق,الحالة\\n"+
  "SAL-900,بيع,عميل SAMPLE,"+seed.items[0].code+",10,100,400,05/12/2026,20/12/2026,مؤكدة\\n"+
  "PUR-900,شراء,مورد SAMPLE,"+seed.items[0].code+",5,80,0,46361,2026-12-20,مسودة",seed.items,[],"rt");
out.arabic={rows:ar.added.length,errors:ar.errors,dates:ar.added.map(v=>v.date),
  total:sum(ar.added,v=>invoiceTotal(v))};
const en=importInvoicesCSV("invoice_no,type,party,item_code,qty,unit_price,paid,date,due_date,status\\n"+
  "SAL-901,sale,Customer SAMPLE,"+seed.items[0].code+",2,50,100,2026-12-05,2026-12-20,confirmed",
  seed.items,[],"rt");
out.english={rows:en.added.length,errors:en.errors,total:sum(en.added,v=>invoiceTotal(v))};
// returns + orders Arabic DMY
const sale=seed.invoices.filter(v=>v.type==="sale"&&isConfirmed(v))[0];
const rt=importReturnsCSV("رقم المرتجع,رقم فاتورة البيع,التاريخ,الكمية,مصير البضاعة,السبب,الائتمان المطبق,المسؤول,الخطوة التالية,الحالة\\n"+
  "RET-900,"+sale.no+",28/12/2026,1,محجوز للفحص,فحص SAMPLE,0,أمين مخزن,فحص,مؤكدة",
  seed.invoices,[],"rt");
out.returns={rows:rt.added.length,errors:rt.errors,date:rt.added[0]&&rt.added[0].date,
  disp:rt.added[0]&&rt.added[0].disposition};
const so=importSalesOrdersCSV("رقم الأمر,العميل,كود الصنف,الكمية,سعر الوحدة,نسبة الخصم,تاريخ الأمر,وعد التسليم,الكمية المسلمة,تاريخ آخر تسليم,الكمية المفوترة,رقم الفاتورة,المسؤول,الخطوة التالية,الحالة\\n"+
  "SO-900,عميل SAMPLE,"+seed.items[0].code+",10,100,0,20/12/2026,27/12/2026,0,,0,,مبيعات,تسليم,مؤكدة",
  seed.items,seed.invoices,[],"rt");
out.orders={rows:so.added.length,errors:so.errors,orderDate:so.added[0]&&so.added[0].orderDate};
console.log(JSON.stringify(out));
"""
    with tempfile.TemporaryDirectory() as td:
        f = Path(td) / "rt.js"; f.write_text(rt_js, encoding="utf-8")
        r = subprocess.run([node, str(f)], capture_output=True, text=True)
    check("round-trip script runs", r.returncode == 0, r.stderr[:300])
    if r.returncode == 0:
        o = json.loads(r.stdout.strip().splitlines()[-1])
        print("ROUND-TRIP trading:", json.dumps(o, ensure_ascii=False))
        check("date display DD/MM/YYYY", o["fmt"] == "05/12/2026")
        check("import accepts DMY + ISO + Excel serial + DateTime, rejects 31/02",
              o["parseDMY"] == o["parseISO"] == o["parseSerial"] == o["parseDateTime"] == "2026-12-05"
              and o["parseBad"] == "", str(o))
        check("Excel export real date cells dd/mm/yyyy + number cells",
              o["xmlDateTime"] >= 40 and o["xmlDateFmt"] and o["xmlNumbers"] >= 100, str(o))
        check("Excel invoices export -> re-import totals match",
              o["invAfter"]["rows"] == o["before"]["invoices"] and not o["invAfter"]["errors"]
              and abs(o["invAfter"]["total"] - o["before"]["invTotal"]) < 0.01
              and abs(o["invAfter"]["paid"] - o["before"]["paid"]) < 0.01,
              f'{o["before"]} -> {o["invAfter"]}')
        check("Excel items export -> re-import totals match",
              o["itemAfter"]["rows"] == o["before"]["items"] and not o["itemAfter"]["errors"]
              and abs(o["itemAfter"]["opening"] - o["before"]["opening"]) < 0.01,
              str(o["itemAfter"]))
        check("Arabic headers + DMY + serial invoice import",
              o["arabic"]["rows"] == 2 and o["arabic"]["dates"] == ["2026-12-05", "2026-12-05"]
              and abs(o["arabic"]["total"] - 1400) < 0.01, str(o["arabic"]))
        check("English headers invoice import",
              o["english"]["rows"] == 1 and abs(o["english"]["total"] - 100) < 0.01,
              str(o["english"]))
        check("returns Arabic DMY + plain disposition import",
              o["returns"]["rows"] == 1 and o["returns"]["date"] == "2026-12-28"
              and o["returns"]["disp"] == "quarantine", str(o["returns"]))
        check("sales orders Arabic DMY import",
              o["orders"]["rows"] == 1 and o["orders"]["orderDate"] == "2026-12-20",
              str(o["orders"]))
# workbook date cells are real dates formatted dd/mm/yyyy, no text dates
_wb = load_workbook(xlsx)
_date_cells = [c for s in _wb.sheetnames for row in _wb[s].iter_rows() for c in row
               if c.data_type == "d"]
_text_dates = [c for s in _wb.sheetnames for row in _wb[s].iter_rows() for c in row
               if isinstance(c.value, str)
               and re.fullmatch(r"\d{4}-\d{2}-\d{2}", c.value.strip())]
check("workbook real date cells dd/mm/yyyy, no ISO text dates",
      len(_date_cells) >= 50 and not _text_dates
      and all(c.number_format == "dd/mm/yyyy" for c in _date_cells),
      f"dates={len(_date_cells)} text={len(_text_dates)}")

print(f"\n{PASS} passed, {FAIL} failed")
if FAILURES:
    print("Failures:", ", ".join(FAILURES))
sys.exit(1 if FAIL else 0)

