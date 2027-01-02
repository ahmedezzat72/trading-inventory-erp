#!/usr/bin/env python3
"""Build trading-inventory-erp.xlsx — TradeBooks v6 trading / inventory / الديون workbook (SAMPLE seed, real-use ready).

Standalone openpyxl builder. Usage:
    python3 build_workbook.py [output.xlsx]

Yellow cells = inputs, blue cells = formulas. No macros, no external links.
All data is fictional SAMPLE data. Dates are generated relative to the build
date so the aging buckets stay alive. Designed by accountant Ahmed Ezzat Ahmed.
"""
import sys
from datetime import date, timedelta
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

TODAY = date.today()

ITEMS = [
    # code, name, category, stock unit, cost, price, opening, reorder, purchase unit, conversion, lead, safety, max, pack, supplier
    ("IT-001", "ورق طباعة A4 (كرتونة)", "قرطاسية", "كرتونة", 180, 240, 120, 30, "كرتونة", 1, 7, 20, 300, 10, "مورد أ — مستلزمات (SAMPLE)"),
    ("IT-002", "حبر طابعة ليزر", "إلكترونيات", "قطعة", 650, 850, 25, 30, "قطعة", 1, 10, 10, 60, 5, "مورد أ — مستلزمات (SAMPLE)"),
    ("IT-003", "كرتون تغليف متوسط", "مواد تغليف", "قطعة", 45, 70, 300, 80, "رزمة", 50, 5, 100, 800, 50, "مورد ب — تغليف (SAMPLE)"),
    ("IT-004", "شريط لاصق عريض", "مواد تغليف", "لفة", 28, 45, 180, 50, "لفة", 1, 5, 30, 400, 20, "مورد ب — تغليف (SAMPLE)"),
    ("IT-005", "لوحة مفاتيح مكتبية", "إلكترونيات", "قطعة", 420, 590, 40, 45, "قطعة", 1, 14, 10, 80, 5, "مورد ج — إلكترونيات (SAMPLE)"),
    ("IT-006", "ماوس لاسلكي", "إلكترونيات", "قطعة", 260, 380, 55, 15, "قطعة", 1, 14, 10, 120, 10, "مورد ج — إلكترونيات (SAMPLE)"),
    ("IT-007", "كابل HDMI 1.5م", "إلكترونيات", "قطعة", 110, 175, 70, 20, "قطعة", 1, 7, 15, 150, 10, "مورد ج — إلكترونيات (SAMPLE)"),
    ("IT-008", "دفتر ملاحظات A5", "قرطاسية", "قطعة", 35, 60, 200, 60, "قطعة", 1, 5, 40, 500, 50, "مورد أ — مستلزمات (SAMPLE)"),
    ("IT-009", "أقلام جاف (علبة 12)", "أدوات مكتبية", "علبة", 90, 140, 90, 25, "كرتونة", 12, 7, 15, 200, 12, "مورد أ — مستلزمات (SAMPLE)"),
    ("IT-010", "فلاش USB 64GB", "إلكترونيات", "قطعة", 210, 320, 35, 40, "قطعة", 1, 14, 10, 80, 5, "مورد ج — إلكترونيات (SAMPLE)"),
]

# no, type(بيع/شراء), party, item_code, qty, unit_price, date_offset, due_offset, paid
INVOICES = [
    ("PUR-101", "شراء", "مورد أ — مستلزمات (SAMPLE)", "IT-001", 100, 175, -35, -5, 17500),
    ("PUR-102", "شراء", "مورد ب — تغليف (SAMPLE)", "IT-003", 200, 42, -20, 10, 4000),
    ("PUR-103", "شراء", "مورد ج — إلكترونيات (SAMPLE)", "IT-005", 20, 400, -70, -40, 3000),
    ("PUR-104", "شراء", "مورد ج — إلكترونيات (SAMPLE)", "IT-006", 30, 250, -105, -75, 2000),
    ("PUR-105", "شراء", "مورد ج — إلكترونيات (SAMPLE)", "IT-010", 20, 200, -130, -100, 1000),
    ("PUR-106", "شراء", "مورد أ — مستلزمات (SAMPLE)", "IT-002", 15, 620, -10, 20, 0),
    ("PUR-107", "شراء", "مورد ج — إلكترونيات (SAMPLE)", "IT-007", 40, 105, -50, -20, 4200),
    ("PUR-108", "شراء", "مورد أ — مستلزمات (SAMPLE)", "IT-008", 100, 32, -85, -55, 1200),
    ("SAL-201", "بيع", "عميل أ — شركة تجارية (SAMPLE)", "IT-001", 60, 240, -40, -10, 8000),
    ("SAL-202", "بيع", "عميل ب — متجر تجزئة (SAMPLE)", "IT-003", 150, 70, -15, 15, 3000),
    ("SAL-203", "بيع", "عميل ج — مكتب خدمات (SAMPLE)", "IT-005", 18, 590, -75, -45, 2000),
    ("SAL-204", "بيع", "عميل د — شركة لوجستية (SAMPLE)", "IT-006", 25, 380, -100, -70, 1500),
    ("SAL-205", "بيع", "عميل هـ — مركز تدريب (SAMPLE)", "IT-010", 22, 320, -140, -110, 1000),
    ("SAL-206", "بيع", "عميل أ — شركة تجارية (SAMPLE)", "IT-002", 12, 850, -25, 5, 0),
    ("SAL-207", "بيع", "عميل ج — مكتب خدمات (SAMPLE)", "IT-007", 35, 175, -45, -15, 6125),
    ("SAL-208", "بيع", "عميل ب — متجر تجزئة (SAMPLE)", "IT-008", 80, 60, -65, -35, 1000),
    ("SAL-209", "بيع", "عميل و — مطبعة (SAMPLE)", "IT-009", 40, 140, -5, 25, 2000),
    ("SAL-210", "بيع", "عميل ب — متجر تجزئة (SAMPLE)", "IT-004", 120, 45, -38, -8, 2000),
]

# po, supplier, item, order unit, factor, ordered, po price, receipt, received,
# supplier invoice, billed, billed price, tolerance %, tolerance amount, owner, next, reason
PURCHASE_DOCS = [
    ("PO-501", "مورد أ — مستلزمات (SAMPLE)", "IT-001", "كرتونة", 1, 10, 175, "GRN-501", 10, "SUP-501", 10, 175, 0.02, 100, "محاسب مشتريات", "جاهز للسداد حسب الاستحقاق", ""),
    ("PO-502", "مورد ب — تغليف (SAMPLE)", "IT-003", "رزمة", 50, 4, 2100, "GRN-502", 4, "SUP-502", 4, 2200, 0.02, 100, "مشتريات", "مراجعة زيادة السعر أو طلب إشعار دائن", "سعر الفاتورة أعلى من الأمر"),
    ("PO-503", "مورد ج — إلكترونيات (SAMPLE)", "IT-006", "قطعة", 1, 30, 250, "GRN-503", 24, "SUP-503", 30, 250, 0.02, 100, "مخزن ومشتريات", "حجب قيمة 6 قطع أو انتظار باقي التسليم", "مفوتر أكبر من مستلم"),
    ("PO-504", "مورد أ — مستلزمات (SAMPLE)", "IT-002", "قطعة", 1, 15, 620, "GRN-504", 15, "", 0, 0, 0.02, 100, "محاسب موردين", "طلب فاتورة المورد", "مستلم ولم تصل فاتورته"),
    ("PO-505", "مورد ج — إلكترونيات (SAMPLE)", "IT-007", "قطعة", 1, 40, 105, "GRN-505", 40, "SUP-505", 25, 105, 0.02, 100, "محاسب موردين", "متابعة فاتورة باقي 15 قطعة", "فاتورة جزئية"),
]

# return no, sale invoice, date offset, qty, disposition, reason, credit applied, owner, next, status
RETURNS = [
    ("RET-301", "SAL-201", -3, 5, "إعادة تخزين", "طلب زائد عن حاجة العميل (SAMPLE)", 1200, "محاسب عملاء", "خصم من رصيد الفاتورة", "مؤكد"),
    ("RET-302", "SAL-203", -10, 2, "محجوز للفحص", "فحص حالة بعد النقل (SAMPLE)", 0, "أمين مخزن", "فحص ثم إعادة تخزين أو خردة", "مؤكد"),
    ("RET-303", "SAL-207", -6, 3, "خردة أو إعدام", "تلف ظاهر عند الاستلام (SAMPLE)", 0, "محاسب عملاء", "رد مبلغ أو خصم من فاتورة قادمة", "مؤكد"),
]

# order no, customer, item, qty, unit price, discount decimal, order offset,
# promised offset, delivered, delivery offset (or None), invoiced, invoice no,
# status, owner, next action
SALES_ORDERS = [
    ("SO-601", "عميل أ — شركة تجارية (SAMPLE)", "IT-001", 40, 240, 0.05, -6, 4, 0, None, 0, "", "مؤكد", "مبيعات", "تجهيز وتسليم في الموعد"),
    ("SO-602", "عميل ب — متجر تجزئة (SAMPLE)", "IT-003", 100, 70, 0, -9, -2, 60, -3, 40, "SAL-202", "مؤكد", "مخزن ومبيعات", "تسليم باقي 40 وفوترة المسلم"),
    ("SO-603", "عميل ج — مكتب خدمات (SAMPLE)", "IT-007", 30, 175, 0.10, -12, -1, 30, -2, 0, "", "مؤكد", "محاسب عملاء", "إصدار فاتورة البيع فورا"),
    ("SO-604", "عميل و — مطبعة (SAMPLE)", "IT-009", 40, 140, 0, -7, -5, 40, -5, 40, "SAL-209", "مؤكد", "مبيعات", "متابعة التحصيل من أعمار الذمم"),
    ("SO-605", "عميل د — شركة لوجستية (SAMPLE)", "IT-006", 20, 380, 0, -1, 10, 0, None, 0, "", "مسودة", "مبيعات", "انتظار اعتماد العميل قبل الحجز"),
]

NAVY = "07182E"
TEAL = "0E7490"
YELLOW = PatternFill("solid", fgColor="FFF3B0")   # input
BLUE = PatternFill("solid", fgColor="D6EAF8")     # formula
HEAD_FILL = PatternFill("solid", fgColor=NAVY)
TITLE_FILL = PatternFill("solid", fgColor=TEAL)
HEAD_FONT = Font(name="Calibri", bold=True, color="FFFFFF", size=11)
TITLE_FONT = Font(name="Calibri", bold=True, color="FFFFFF", size=15)
BOLD = Font(name="Calibri", bold=True, size=11)
NORMAL = Font(name="Calibri", size=11)
THIN = Side(style="thin", color="B8C6D6")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
MONEY = '#,##0.00'
QTY = '#,##0'
PCT = '0.00%'
DATEFMT = 'dd/mm/yyyy'

# data row ranges (spare capacity for rollover / new rows)
ITEM_FIRST, ITEM_LAST = 4, 33
MATCH_FIRST, MATCH_LAST = 4, 23
RET_FIRST, RET_LAST = 4, 23            # 20 return rows (3 seeded)
SO_FIRST, SO_LAST = 4, 23              # 20 sales-order rows (5 seeded)
CR_FIRST, CR_LAST = 4, 23              # 20 credit-policy rows (6 seeded customers)
INV_FIRST, INV_LAST = 4, 63          # 60 invoice rows (18 seeded)


def style_header(ws, row, cols):
    for c in range(1, cols + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = HEAD_FILL
        cell.font = HEAD_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER


def setup(ws, title, widths, print_title_rows="1:3"):
    ws.sheet_view.rightToLeft = True
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.print_title_rows = print_title_rows
    ws.oddHeader.center.text = f"{title} — SAMPLE"
    ws.oddFooter.center.text = "TradeBooks SAMPLE — بيانات خيالية للعرض والتعلم — صفحة &P من &N"
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(widths))
    c = ws.cell(row=1, column=1, value=f"{title}  —  SAMPLE")
    c.fill = TITLE_FILL
    c.font = TITLE_FONT
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 30
    if title != "الرئيسية — TradeBooks":
        home = ws.cell(row=1, column=len(widths) + 1, value="الرئيسية")
        home.hyperlink = "#'الرئيسية'!A1"
        home.font = Font(name="Calibri", bold=True, color=TEAL, underline="single")
        ws.column_dimensions[get_column_letter(len(widths) + 1)].width = 14


def note(ws, row, text, cols):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=cols)
    c = ws.cell(row=row, column=1, value=text)
    c.font = Font(name="Calibri", size=10, italic=True, color="44586E")
    c.alignment = Alignment(horizontal="right", wrap_text=True, vertical="center")
    ws.row_dimensions[row].height = 30


def put(ws, row, col, value, fill=None, fmt=None, font=NORMAL, align="right"):
    c = ws.cell(row=row, column=col, value=value)
    if fill:
        c.fill = fill
    if fmt:
        c.number_format = fmt
    c.font = font
    c.border = BORDER
    c.alignment = Alignment(horizontal=align, vertical="center", wrap_text=True)
    return c


# التواريخ: خلايا تاريخ حقيقية بتنسيق يوم/شهر/سنة في كل الشيتات
DATE_FMT = "dd/mm/yyyy"
def fix_date_cells(wb):
    import re as _re
    from datetime import date as _date
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if isinstance(v, str) and _re.fullmatch(r"\d{4}-\d{2}-\d{2}", v.strip()):
                    y, m, d = map(int, v.strip().split("-"))
                    try:
                        c.value = _date(y, m, d)
                    except ValueError:
                        continue
                    c.number_format = DATE_FMT
                elif c.number_format == "dd/mm/yyyy":
                    c.number_format = DATE_FMT
    return wb


def build(out_path: Path) -> Path:
    wb = Workbook()

    # ---------------- الرئيسية (Home) ----------------
    ws = wb.active
    ws.title = "الرئيسية"
    setup(ws, "الرئيسية — TradeBooks", [42, 24, 62], print_title_rows="1:1")
    note(ws, 2, "ابدأ من هنا. الاصفر اعدادات ومدخلات، والازرق معادلات. بيانات SAMPLE خيالية؛ امسح الصفوف الصفراء التجريبية قبل بياناتك الحقيقية أو استخدم تطبيق الويب ببداية فارغة.", 3)
    home_rows = [
        ("إجمالي المبيعات (ج)", "=لوحة!B3", MONEY, "من لوحة المؤشرات"),
        ("ذمم مدينة AR (ج)", "=لوحة!B5", MONEY, ""),
        ("ذمم دائنة AP (ج)", "=لوحة!B8", MONEY, ""),
        ("قيمة المخزون (ج)", "=لوحة!B12", MONEY, ""),
        ("استثناءات مطابقة شراء", "=لوحة!B19", QTY, "احجب قبل السداد"),
        ("مخزون ميت وبطيء (ج)", "=لوحة!B22+لوحة!B23", MONEY, "من شيت حالة وخطة"),
        ("تكلفة خطة طلب مقترحة (ج)", "=لوحة!B24", MONEY, "للمراجعة اليدوية فقط"),
        ("ائتمان مرتجع غير مطبق (ج)", "=لوحة!B25", MONEY, "من شيت مرتجعات"),
    ]
    r = 4
    put(ws, 3, 1, "مؤشر سريع", font=BOLD); put(ws, 3, 2, "القيمة", font=BOLD, align="center"); put(ws, 3, 3, "ملحوظة", font=BOLD)
    style_header(ws, 3, 3)
    for label, formula, fmt, hint in home_rows:
        put(ws, r, 1, label, font=BOLD)
        put(ws, r, 2, formula, fill=BLUE, fmt=fmt, font=BOLD, align="center")
        put(ws, r, 3, hint)
        r += 1
    r += 1
    put(ws, r, 1, "اعدادات صحة المخزون", font=BOLD); put(ws, r, 2, "القيمة", font=BOLD, align="center"); put(ws, r, 3, "تستخدم في شيت حالة وخطة", font=BOLD)
    style_header(ws, r, 3); r += 1
    # settings cells are B14 window, B15 slow, B16 dead (r is 13 header here)
    for label, val, hint in [("نافذة متوسط البيع اليومي (يوم)", 90, "7 إلى 365"),
                             ("بطيء بعد كم يوم بلا بيع", 60, ""),
                             ("ميت بعد كم يوم بلا بيع", 90, "أكبر من حد البطيء")]:
        put(ws, r, 1, label, font=BOLD)
        put(ws, r, 2, val, fill=YELLOW, fmt=QTY, font=BOLD, align="center")
        put(ws, r, 3, hint)
        r += 1
    r += 1
    put(ws, r, 1, "روابط الشيتات", font=BOLD); put(ws, r, 2, "افتح", font=BOLD, align="center"); put(ws, r, 3, "وظيفته", font=BOLD)
    style_header(ws, r, 3); r += 1
    for sheet, desc in [("أصناف", "بيانات الصنف وتحويل الوحدة ومهلة التوريد ومخزون الأمان وحجم العبوة"),
                        ("فواتير", "بيع وشراء وحالة مستند واعمار"),
                        ("مخزون", "حركة وتقييم وتنبيه"),
                        ("أعمار الديون", "فئات ذمم وتاريخ حساب أعمار الديون"),
                        ("لوحة", "مؤشرات حية"),
                        ("مطابقة", "أمر واستلام وفاتورة مورد قبل السداد"),
                        ("حساب التكلفة", "الوارد أولا ومتوسط متحرك للمقارنة"),
                        ("حالة وخطة", "ABC وراكد وخطة طلب بمتوقع وعبوة"),
                        ("مرتجعات", "مرتجع بيع بحجر وائتمان"),
                        ("أوامر البيع", "حجز وتسليم جزئي ومسلم ولم تصدر فاتورته ومتاح للوعد"),
                        ("حدود الائتمان", "حد كل عميل وتعرضه ومتاحه ومتأخره"),
                        ("فحص الفروق", "فروق يجب أن تكون صفرا"),
                        ("شرح", "دليل الاستخدام والحدود الصادقة")]:
        put(ws, r, 1, sheet, font=BOLD)
        link = put(ws, r, 2, "افتح الشيت", align="center")
        link.hyperlink = f"#{sheet}!A1" if " " not in sheet else f"#'{sheet}'!A1"
        link.font = Font(name="Calibri", bold=True, color=TEAL, underline="single")
        put(ws, r, 3, desc)
        r += 1
    ws.freeze_panes = "A4"
    ws.sheet_properties.tabColor = TEAL

    # ---------------- شرح lines (sheet created last) ----------------
    lines = [
        ("الغرض", "نظام SAMPLE لشركة تجارية صغيرة: أصناف، فواتير بيع وشراء، حركة مخزون وتقييم، أعمار ذمم مدينة (AR) ودائنة (AP)، هامش ربح إجمالي، وتنبيهات إعادة طلب."),
        ("الأصفر = إدخال", "اكتب فقط في الخلايا الصفراء. الخلايا الزرقاء معادلات — لا تكتب فوقها."),
        ("تاريخ الأعمار", "غير خلية «كما في» في شيت (أعمار الديون) وستتحدث الفئات والحالات فورا. التواريخ التجريبية مولدة نسبيا ليوم إنشاء الملف."),
        ("منطق المخزون", "رصيد الصنف = رصيد أول المدة + كميات الشراء − كميات البيع (SUMIFS من شيت الفواتير)."),
        ("التقييم — افتراض", "قيمة المخزون الأساسية = الرصيد × تكلفة الصنف الثابتة. شيت حساب التكلفة يقارن الوارد أولا والمتوسط المتحرك فقط ولا يغير اللوحة."),
        ("تكلفة البضاعة تكلفة البضاعة المباعة", "لكل فاتورة بيع: الكمية × تكلفة الصنف. هامش الربح الإجمالي = (المبيعات − تكلفة البضاعة المباعة) ÷ المبيعات."),
        ("الذمم", "AR = إجمالي فواتير البيع − المسدد. AP = إجمالي فواتير الشراء − المسدد. الأعمار على الرصيد المتبقي فقط حسب أيام التأخير عن الاستحقاق."),
        ("تنبيه إعادة الطلب", "يظهر عندما يكون رصيد الصنف ≤ حد إعادة الطلب."),
        ("فحص الفروق", "شيت (فحص الفروق) يجب أن يظهر 0.00 في كل الفروق. أي رقم غير صفري يعني خطأ إدخال أو معادلة معدلة."),
        ("الإصدار v2 — استخدام حقيقي (2026-12-26)", "المصنف يبدأ ببيانات SAMPLE خيالية للتجربة؛ لاستخدامه فعليا امسح الصفوف الصفراء التجريبية وأدخل أصنافك وفواتيرك، أو استخدم تطبيق الويب (بداية فارغة + استيراد CSV + نسخة JSON)."),
        ("حالة المستند", "عمود (حالة المستند) في شيت الفواتير: مؤكدة تحتسب في كل الإجماليات والمخزون والذمم؛ مسودة وملغاة محفوظة ولا تحتسب أبدا — تماما كتطبيق الويب."),
        ("اقتراح الشراء", "شيت المخزون يعرض كمية مقترحة للأصناف عند حد الطلب أو أقل (ترفع الرصيد لضعف الحد) وتكلفتها التقديرية بالتكلفة الثابتة."),
        ("بداية فترة جديدة", "انسخ الملف، حدث أرصدة أول المدة في شيت الأصناف، وامسح صفوف الفواتير الصفراء فقط. توجد صفوف احتياطية (30 صنفا / 60 فاتورة) بمعادلات جاهزة."),
        ("الإصدار v3 — مطابقة وتحويل وتكلفة (2026-12-27)", "شيت مطابقة الشراء يربط أمر الشراء والاستلام وفاتورة المورد قبل السداد، بتحويل وحدة الشراء إلى وحدة المخزون وسماح سعر ومستلم ولم تصل فاتورته رقابي. السجل لا يضاعف المخزون أو الذمم. شيت حساب التكلفة يعرض الوارد أولا والمتوسط المتحرك بفحص صفر."),
        ("حدود النموذج", "فاتورة = صنف واحد، تقييم أساسي بالتكلفة الثابتة ومعاينة الوارد أولا ومتوسط فقط، ولا ضرائب في الحسابات. أداة متابعة لشركة صغيرة وليست بديلا عن محاسب أو نظام متكامل، ولا تقدم إقرارات ضريبية."),
        ("المصمم", "أحمد عزت أحمد — محاسب (تقارير مالية ومطابقة إيرادات وأنظمة Excel) — القاهرة وعن بعد. https://ahmedezzat72.github.io/"),
        ("الترخيص", "© Ahmed Ezzat — portfolio SAMPLE. بيانات خيالية بالكامل؛ أسماء الأطراف والأصناف عامة."),
    ]
    lines.append(("الإصدار v4 — حالة المخزون وخطة الطلب والمرتجعات (29/12/2026)", "ورقة حالة المخزون وخطة الطلب: تصنيف ABC من استهلاك آخر 365 يوما، ويحدد البطيء والميت من تاريخ آخر بيع بإعدادات في الورقة الرئيسية، والمخزون المتوقع يساوي المتاح زائد مرتجعات إعادة التخزين زائد كمية أوامر الشراء التي لم تستلم بعد، ونقطة إعادة الطلب من مهلة التوريد ومخزون الأمان ومتوسط البيع، والاقتراح مقرب إلى مضاعف حجم العبوة وللمراجعة اليدوية. ورقة المرتجعات تربط المرتجع بفاتورة بيع وتحسب المبلغ المخصوم من الرصيد بسعرها الأصلي وما طبق منه وما لم يطبق والكمية القابلة للإرجاع؛ إعادة التخزين وحدها تدخل في المتاح، والمحجوز للفحص والخردة خارجه، ولا تغير الفاتورة الأصلية."))

    # ---------------- أصناف ----------------
    lines.append(("الإصدار v6 — حدود ائتمان العملاء (02/01/2027)", "ورقة حدود الائتمان: لكل عميل حد وأيام ائتمان ووضع تحذير أو منع رقابي ومسؤول اعتماد في الأصفر، والتعرض بالأزرق يساوي رصيد فواتير البيع المؤكدة زائد قيمة أوامر البيع المؤكدة غير المفوترة (المفتوح والمسلم ولم تصدر فاتورته) بمعادلات SUMIFS، مع المتاح ونسبة المستخدم والمتأخر منفصلا عن الحد والحالة. حد صفر أو فارغ يعني بلا حد. اذكر كل عميل له رصيد في الورقة حتى يطابق مجموع رصيد الفواتير ذمم العملاء في فحص الفروق."))
    lines.append(("الإصدار v5 — أوامر البيع والتسليم (29/12/2026)", "ورقة أوامر البيع: الأمر المؤكد يحجز الكمية المفتوحة من المتاح للحجز والتسليم في ورقة حالة المخزون وخطة الطلب، ومراحل التسليم الجزئي و«مسلم ولم تصدر فاتورته» والفوترة الجزئية والمكتمل تحسب بمعادلات، مع نسبة الخصم وأيام التأخير عن وعد التسليم مقابل تاريخ حساب أعمار الديون. الأمر لا يضيف مبيعات ولا ذمما ولا يخصم مخزونا؛ فاتورة البيع المؤكدة في ورقة الفواتير هي التي تحرك المخزون وذمم العملاء مرة واحدة، ثم يربط رقمها بالأمر. مجموع القيمة المفتوحة وقيمة «مسلم ولم تصدر فاتورته» والقيمة المفوترة يساوي قيمة الأوامر المؤكدة، وفحصه في ورقة فحص الفروق."))
    ws = wb.create_sheet("أصناف")
    headers = ["كود الصنف", "اسم الصنف", "التصنيف", "وحدة المخزون", "التكلفة (ج)", "سعر البيع (ج)", "رصيد أول المدة", "حد إعادة الطلب", "وحدة الشراء", "معامل التحويل", "تكلفة وحدة الشراء (ج)", "مهلة توريد يوم", "مخزون الأمان", "حد أقصى", "مضاعف عبوة", "مورد مفضل"]
    setup(ws, "الأصناف", [14, 30, 18, 14, 15, 15, 16, 16, 14, 15, 18, 14, 13, 13, 13, 30])
    note(ws, 2, "أصفر = إدخال. المعامل يعني وحدات مخزون في وحدة شراء واحدة، وتكلفة وحدة الشراء معادلة. مهلة التوريد ومخزون الأمان والحد الأقصى وحجم العبوة والمورد المفضل لخطة الطلب. صفوف احتياطية حتى الصف 33.", len(headers))
    for i, h in enumerate(headers, 1):
        put(ws, 3, i, h)
    style_header(ws, 3, len(headers))
    for idx in range(ITEM_FIRST, ITEM_LAST + 1):
        seed = ITEMS[idx - ITEM_FIRST] if idx - ITEM_FIRST < len(ITEMS) else None
        vals = list(seed) if seed else [None] * 15
        # seed order maps to cols 1-10 then 12-16; col 11 is formula
        col_vals = {i + 1: vals[i] for i in range(10)}
        col_vals.update({12 + i: vals[10 + i] for i in range(5)})
        for col, v in col_vals.items():
            fmt = MONEY if col in (5, 6) else (QTY if col in (7, 8, 12, 13, 14, 15) else None)
            put(ws, idx, col, v, fill=YELLOW, fmt=fmt,
                align="center" if col in (1, 3, 4, 9) else "right")
        put(ws, idx, 11, f'=IF($A{idx}="","",ROUND($E{idx}*$J{idx},2))', fill=BLUE, fmt=MONEY)
    ws.freeze_panes = "A4"
    ws.auto_filter.ref = f"A3:P{ITEM_LAST}"

    # ---------------- فواتير ----------------
    ws = wb.create_sheet("فواتير")
    headers = ["رقم الفاتورة", "النوع", "الطرف (عميل/مورد)", "كود الصنف", "الكمية", "سعر الوحدة (ج)",
               "الإجمالي (ج)", "المسدد (ج)", "المتبقي (ج)", "تاريخ الفاتورة", "الاستحقاق",
               "أيام التأخير", "فئة العمر", "الحالة", "تكلفة الوحدة (ج)", "تكلفة البضاعة المباعة (ج)", "حالة المستند"]
    setup(ws, "فواتير البيع والشراء", [14, 10, 34, 12, 10, 14, 15, 14, 14, 14, 14, 12, 14, 12, 15, 15, 15])
    note(ws, 2, "أصفر = إدخال، أزرق = معادلة. النوع: بيع أو شراء. حالة المستند: مؤكدة تحتسب، مسودة/ملغاة لا تحتسب. الأعمار مقارنة بتاريخ «كما في» في شيت الأعمار (B2). صفوف احتياطية حتى الصف 63.", len(headers))
    for i, h in enumerate(headers, 1):
        put(ws, 3, i, h)
    style_header(ws, 3, len(headers))
    asof = "'أعمار الديون'!$B$2"
    for idx in range(INV_FIRST, INV_LAST + 1):
        seed = INVOICES[idx - INV_FIRST] if idx - INV_FIRST < len(INVOICES) else None
        if seed:
            no, typ, party, code, qty, price, d_off, due_off, paid = seed
            put(ws, idx, 1, no, fill=YELLOW, align="center")
            put(ws, idx, 2, typ, fill=YELLOW, align="center")
            put(ws, idx, 3, party, fill=YELLOW)
            put(ws, idx, 4, code, fill=YELLOW, align="center")
            put(ws, idx, 5, qty, fill=YELLOW, fmt=QTY)
            put(ws, idx, 6, price, fill=YELLOW, fmt=MONEY)
            put(ws, idx, 8, paid, fill=YELLOW, fmt=MONEY)
            put(ws, idx, 10, TODAY + timedelta(days=d_off), fill=YELLOW, fmt=DATEFMT, align="center")
            put(ws, idx, 11, TODAY + timedelta(days=due_off), fill=YELLOW, fmt=DATEFMT, align="center")
            put(ws, idx, 17, "مؤكدة", fill=YELLOW, align="center")
        else:
            for col in (1, 2, 3, 4, 5, 6, 8, 10, 11, 17):
                fmt = MONEY if col in (6, 8) else (QTY if col == 5 else (DATEFMT if col in (10, 11) else None))
                put(ws, idx, col, None, fill=YELLOW, fmt=fmt, align="center" if col in (1, 2, 4, 10, 11, 17) else "right")
        put(ws, idx, 7, f'=IF($A{idx}="","",ROUND($E{idx}*$F{idx},2))', fill=BLUE, fmt=MONEY)
        put(ws, idx, 9, f'=IF($A{idx}="","",ROUND($G{idx}-$H{idx},2))', fill=BLUE, fmt=MONEY)
        put(ws, idx, 12, f'=IF($A{idx}="","",MAX(0,{asof}-$K{idx}))', fill=BLUE, fmt=QTY, align="center")
        put(ws, idx, 13,
            f'=IF($A{idx}="","",IF($Q{idx}<>"مؤكدة",$Q{idx},IF($I{idx}<=0,"مسددة",IF($L{idx}<=0,"غير مستحق",'
            f'IF($L{idx}<=30,"1-30",IF($L{idx}<=60,"31-60",IF($L{idx}<=90,"61-90","أكثر من 90")))))))',
            fill=BLUE, align="center")
        put(ws, idx, 14,
            f'=IF($A{idx}="","",IF($Q{idx}<>"مؤكدة",$Q{idx},IF($I{idx}<=0,"مسددة",IF($L{idx}>0,"متأخرة",IF($H{idx}>0,"جزئية","مفتوحة")))))',
            fill=BLUE, align="center")
        put(ws, idx, 15,
            f'=IF($A{idx}="","",IFERROR(INDEX(أصناف!$E${ITEM_FIRST}:$E${ITEM_LAST},'
            f'MATCH($D{idx},أصناف!$A${ITEM_FIRST}:$A${ITEM_LAST},0)),0))',
            fill=BLUE, fmt=MONEY)
        put(ws, idx, 16, f'=IF($A{idx}="","",IF(AND($B{idx}="بيع",$Q{idx}="مؤكدة"),ROUND($E{idx}*$O{idx},2),0))', fill=BLUE, fmt=MONEY)
    dv = DataValidation(type="list", formula1='"بيع,شراء"', allow_blank=True)
    dv.prompt = "اختر بيع أو شراء"
    ws.add_data_validation(dv)
    dv.add(f"B{INV_FIRST}:B{INV_LAST}")
    dv2 = DataValidation(type="list", formula1='"مؤكدة,مسودة,ملغاة"', allow_blank=True)
    dv2.prompt = "مؤكدة تحتسب؛ مسودة/ملغاة لا تحتسب"
    ws.add_data_validation(dv2)
    dv2.add(f"Q{INV_FIRST}:Q{INV_LAST}")
    for rng in (f"E{INV_FIRST}:F{INV_LAST}", f"H{INV_FIRST}:H{INV_LAST}"):
        dvn = DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0", allow_blank=True)
        dvn.error = "القيمة يجب أن تكون صفرا أو أكثر"
        dvn.errorTitle = "قيمة سالبة"
        ws.add_data_validation(dvn)
        dvn.add(rng)
    ws.freeze_panes = "A4"
    ws.auto_filter.ref = f"A3:Q{INV_LAST}"

    inv = f"فواتير!$A${INV_FIRST}:$Q${INV_LAST}"  # noqa: F841 (documented range)
    Q = f"فواتير!$Q${INV_FIRST}:$Q${INV_LAST}"
    B = f"فواتير!$B${INV_FIRST}:$B${INV_LAST}"
    D = f"فواتير!$D${INV_FIRST}:$D${INV_LAST}"
    E = f"فواتير!$E${INV_FIRST}:$E${INV_LAST}"
    G = f"فواتير!$G${INV_FIRST}:$G${INV_LAST}"
    H = f"فواتير!$H${INV_FIRST}:$H${INV_LAST}"
    I = f"فواتير!$I${INV_FIRST}:$I${INV_LAST}"
    M = f"فواتير!$M${INV_FIRST}:$M${INV_LAST}"
    N = f"فواتير!$N${INV_FIRST}:$N${INV_LAST}"
    P = f"فواتير!$P${INV_FIRST}:$P${INV_LAST}"

    # ---------------- مخزون ----------------
    ws = wb.create_sheet("مخزون")
    headers = ["كود الصنف", "اسم الصنف", "التصنيف", "أول المدة", "+ مشتريات", "− مبيعات",
               "الرصيد الحالي", "التكلفة (ج)", "قيمة المخزون (ج)", "حد إعادة الطلب", "تنبيه",
               "كمية شراء مقترحة", "تكلفة تقديرية (ج)"]
    setup(ws, "حركة المخزون والتقييم", [14, 30, 18, 13, 13, 13, 15, 13, 17, 15, 16, 17, 17])
    note(ws, 2, "كل الخلايا معادلات (أزرق): الرصيد = أول المدة + شراء − بيع من الفواتير، والقيمة = الرصيد × التكلفة الثابتة.", len(headers))
    for i, h in enumerate(headers, 1):
        put(ws, 3, i, h)
    style_header(ws, 3, len(headers))
    for idx in range(ITEM_FIRST, ITEM_LAST + 1):
        put(ws, idx, 1, f'=IF(أصناف!$A{idx}="","",أصناف!$A{idx})', fill=BLUE, align="center")
        put(ws, idx, 2, f'=IF(أصناف!$A{idx}="","",أصناف!$B{idx})', fill=BLUE)
        put(ws, idx, 3, f'=IF(أصناف!$A{idx}="","",أصناف!$C{idx})', fill=BLUE, align="center")
        put(ws, idx, 4, f'=IF(أصناف!$A{idx}="","",أصناف!$G{idx})', fill=BLUE, fmt=QTY)
        put(ws, idx, 5, f'=IF($A{idx}="","",SUMIFS({E},{B},"شراء",{D},$A{idx},{Q},"مؤكدة"))', fill=BLUE, fmt=QTY)
        put(ws, idx, 6, f'=IF($A{idx}="","",SUMIFS({E},{B},"بيع",{D},$A{idx},{Q},"مؤكدة"))', fill=BLUE, fmt=QTY)
        put(ws, idx, 7, f'=IF($A{idx}="","",$D{idx}+$E{idx}-$F{idx})', fill=BLUE, fmt=QTY, font=BOLD)
        put(ws, idx, 8, f'=IF(أصناف!$A{idx}="","",أصناف!$E{idx})', fill=BLUE, fmt=MONEY)
        put(ws, idx, 9, f'=IF($A{idx}="","",ROUND($G{idx}*$H{idx},2))', fill=BLUE, fmt=MONEY)
        put(ws, idx, 10, f'=IF(أصناف!$A{idx}="","",أصناف!$H{idx})', fill=BLUE, fmt=QTY)
        put(ws, idx, 11, f'=IF($A{idx}="","",IF($G{idx}<=$J{idx},"⚠️ إعادة طلب",""))', fill=BLUE, align="center")
        put(ws, idx, 12, f'=IF($A{idx}="","",IF($G{idx}<=$J{idx},MAX(0,2*$J{idx}-$G{idx}),0))', fill=BLUE, fmt=QTY)
        put(ws, idx, 13, f'=IF($A{idx}="","",ROUND($L{idx}*$H{idx},2))', fill=BLUE, fmt=MONEY)
    tot = ITEM_LAST + 1
    put(ws, tot, 2, "الإجمالي", font=BOLD)
    put(ws, tot, 7, f"=SUM(G{ITEM_FIRST}:G{ITEM_LAST})", fill=BLUE, fmt=QTY, font=BOLD)
    put(ws, tot, 9, f"=SUM(I{ITEM_FIRST}:I{ITEM_LAST})", fill=BLUE, fmt=MONEY, font=BOLD)
    put(ws, tot, 11, f'=COUNTIF(K{ITEM_FIRST}:K{ITEM_LAST},"⚠️*")&" تنبيه"', fill=BLUE, align="center", font=BOLD)
    ws.freeze_panes = "A4"
    ws.auto_filter.ref = f"A3:K{ITEM_LAST}"

    # ---------------- أعمار الديون ----------------
    ws = wb.create_sheet("أعمار الديون")
    setup(ws, "أعمار الذمم المدينة والدائنة", [30, 20, 20, 20], print_title_rows="1:4")
    put(ws, 2, 1, "تاريخ الأعمار (كما في) — عدله هنا:", font=BOLD)
    put(ws, 2, 2, TODAY, fill=YELLOW, fmt=DATEFMT, font=BOLD, align="center")
    note(ws, 3, "الفئات على الرصيد المتبقي فقط: غير مستحق / 1-30 / 31-60 / 61-90 / أكثر من 90 يوم تأخير عن الاستحقاق.", 4)
    for i, h in enumerate(["الفئة", "ذمم مدينة AR (ج)", "ذمم دائنة AP (ج)", "عدد الفواتير المفتوحة"], 1):
        put(ws, 4, i, h)
    style_header(ws, 4, 4)
    buckets = ["غير مستحق", "1-30", "31-60", "61-90", "أكثر من 90"]
    for j, b in enumerate(buckets):
        r = 5 + j
        put(ws, r, 1, b, font=BOLD)
        put(ws, r, 2, f'=SUMIFS({I},{B},"بيع",{M},"{b}",{Q},"مؤكدة")', fill=BLUE, fmt=MONEY)
        put(ws, r, 3, f'=SUMIFS({I},{B},"شراء",{M},"{b}",{Q},"مؤكدة")', fill=BLUE, fmt=MONEY)
        put(ws, r, 4, f'=COUNTIFS({M},"{b}",{Q},"مؤكدة")', fill=BLUE, fmt=QTY, align="center")
    put(ws, 10, 1, "الإجمالي", font=BOLD)
    put(ws, 10, 2, "=SUM(B5:B9)", fill=BLUE, fmt=MONEY, font=BOLD)
    put(ws, 10, 3, "=SUM(C5:C9)", fill=BLUE, fmt=MONEY, font=BOLD)
    put(ws, 10, 4, "=SUM(D5:D9)", fill=BLUE, fmt=QTY, font=BOLD, align="center")
    put(ws, 12, 1, "فواتير متأخرة (عدد)", font=BOLD)
    put(ws, 12, 2, f'=COUNTIFS({B},"بيع",{N},"متأخرة",{Q},"مؤكدة")', fill=BLUE, fmt=QTY, align="center")
    put(ws, 12, 3, f'=COUNTIFS({B},"شراء",{N},"متأخرة",{Q},"مؤكدة")', fill=BLUE, fmt=QTY, align="center")
    ws.freeze_panes = "A5"

    # ---------------- لوحة ----------------
    ws = wb.create_sheet("لوحة")
    setup(ws, "لوحة المؤشرات", [42, 24, 55], print_title_rows="1:2")
    note(ws, 2, "كل المؤشرات معادلات حية من شيتي الفواتير والمخزون — عدل المدخلات الصفراء هناك فقط.", 3)
    rows = [
        ("إجمالي المبيعات (ج)", f'=SUMIFS({G},{B},"بيع",{Q},"مؤكدة")', MONEY, "مجموع إجمالي فواتير البيع"),
        ("المسدد من العملاء (ج)", f'=SUMIFS({H},{B},"بيع",{Q},"مؤكدة")', MONEY, ""),
        ("ذمم مدينة AR (ج)", f'=SUMIFS({I},{B},"بيع",{Q},"مؤكدة")', MONEY, "المبيعات − المسدد"),
        ("إجمالي المشتريات (ج)", f'=SUMIFS({G},{B},"شراء",{Q},"مؤكدة")', MONEY, "مجموع إجمالي فواتير الشراء"),
        ("المسدد للموردين (ج)", f'=SUMIFS({H},{B},"شراء",{Q},"مؤكدة")', MONEY, ""),
        ("ذمم دائنة AP (ج)", f'=SUMIFS({I},{B},"شراء",{Q},"مؤكدة")', MONEY, "المشتريات − المسدد"),
        ("تكلفة البضاعة المباعة تكلفة البضاعة المباعة (ج)", f"=SUM({P})", MONEY, "كمية البيع × تكلفة الصنف"),
        ("مجمل الربح (ج)", "=B3-B9", MONEY, "المبيعات − تكلفة البضاعة المباعة"),
        ("هامش الربح الإجمالي", '=IF(B3=0,0,B10/B3)', PCT, "مجمل الربح ÷ المبيعات"),
        ("قيمة المخزون بالتكلفة (ج)", f"=مخزون!I{ITEM_LAST+1}", MONEY, "من شيت المخزون"),
        ("وحدات في المخزون", f"=مخزون!G{ITEM_LAST+1}", QTY, ""),
        ("أصناف تحت حد إعادة الطلب", f'=COUNTIF(مخزون!K{ITEM_FIRST}:K{ITEM_LAST},"⚠️*")', QTY, "الرصيد ≤ حد الطلب"),
        ("عدد فواتير البيع", f'=COUNTIF({B},"بيع")', QTY, ""),
        ("عدد فواتير الشراء", f'=COUNTIF({B},"شراء")', QTY, ""),
        ("AR متأخر أكثر من 90 يوم (ج)", "='أعمار الديون'!B9", MONEY, "يحتاج متابعة تحصيل"),
        ("AP متأخر أكثر من 90 يوم (ج)", "='أعمار الديون'!C9", MONEY, "يحتاج جدولة سداد"),
        ("استثناءات مطابقة شراء", f'=COUNTIF(مطابقة!Z{MATCH_FIRST}:Z{MATCH_LAST},"استثناء*")', QTY, "احجب قبل السداد"),
        ("مستلم ولم تصل فاتورته رقابي (ج)", f"=SUM(مطابقة!AA{MATCH_FIRST}:AA{MATCH_LAST})", MONEY, "مستلم ناقص مفوتر بسعر الأمر"),
        ("محجوب من مطابقة الشراء (ج)", f"=SUM(مطابقة!AE{MATCH_FIRST}:AE{MATCH_LAST})", MONEY, "فرق سعر أو كمية غير مستلمة"),
        ("مخزون ميت بالتكلفة (ج)", f"=SUM('حالة وخطة'!S{ITEM_FIRST}:S{ITEM_LAST})", MONEY, "بلا بيع أكثر من حد الميت في الرئيسية"),
        ("مخزون بطيء بالتكلفة (ج)", f"=SUM('حالة وخطة'!T{ITEM_FIRST}:T{ITEM_LAST})", MONEY, ""),
        ("تكلفة خطة طلب مقترحة (ج)", f"=SUM('حالة وخطة'!W{ITEM_FIRST}:W{ITEM_LAST})", MONEY, "للمراجعة اليدوية، لا أمر تلقائي"),
        ("ائتمان مرتجع غير مطبق (ج)", f"=SUM(مرتجعات!O{RET_FIRST}:O{RET_LAST})", MONEY, "مستحق للعميل أو خصم لاحق"),
        ("كمية محجوزة للفحص", f"=SUM('حالة وخطة'!L{ITEM_FIRST}:L{ITEM_LAST})", QTY, "خارج القابل للبيع"),
        ("قيمة أوامر البيع مفتوحة (ج)", f"=SUM('أوامر البيع'!S{SO_FIRST}:S{SO_LAST})", MONEY, "غير مسلمة من أوامر مؤكدة"),
        ("مسلم ولم تصدر فاتورته (ج)", f"=SUM('أوامر البيع'!U{SO_FIRST}:U{SO_LAST})", MONEY, "يحتاج فاتورة بيع مؤكدة"),
        ("أوامر متأخرة عن الوعد", f"=COUNTIFS('أوامر البيع'!Y{SO_FIRST}:Y{SO_LAST},\">0\")", QTY, "مفتوح أو مسلم ولم تصدر فاتورته"),
        ("كمية محجوزة لأوامر البيع", f"=SUM('أوامر البيع'!Z{SO_FIRST}:Z{SO_LAST})", QTY, "من المتاح للحجز والتسليم فقط"),
    ]
    # rows start at row 3; formulas above assume B3=sales ... keep in sync
    for j, (label, formula, fmt, hint) in enumerate(rows):
        r = 3 + j
        put(ws, r, 1, label, font=BOLD)
        put(ws, r, 2, formula, fill=BLUE, fmt=fmt, font=BOLD, align="center")
        put(ws, r, 3, hint)
        ws.row_dimensions[r].height = 24
    ws.freeze_panes = "A3"


    # ---------------- مطابقة الشراء ----------------
    ws = wb.create_sheet("مطابقة")
    headers = ["أمر الشراء", "المورد", "كود الصنف", "وحدة الشراء", "المعامل", "كمية الأمر", "سعر الأمر",
               "إذن الاستلام", "مستلم", "فاتورة المورد", "مفوتر", "سعر الفاتورة", "نسبة السماح في السعر", "حد السماح النقدي",
               "المسؤول", "الخطوة التالية", "سبب الاستثناء", "أمر مخزون", "مستلم مخزون", "مفوتر مخزون",
               "سعر أمر مخزون", "سعر فاتورة مخزون", "فرق سعر %", "فرق سعر", "سماح مسموح", "الحالة",
               "مستلم ولم تصل فاتورته", "مستلم ولم تصل فاتورته", "مفوتر ولم يستلم", "مقترح للسداد", "محجوب"]
    setup(ws, "مطابقة الشراء أمر واستلام وفاتورة", [14, 30, 12, 13, 10, 11, 12, 14, 11, 14, 11, 13, 10, 13, 18, 30, 26] + [14] * 14)
    note(ws, 2, "اصفر = إدخال بوحدة الشراء، ازرق = تحويل وحالة ومستلم ولم تصل فاتورته رقابي. لا يضاعف هذا الشيت المخزون أو الذمم. السماح هو الأقل بين النسبة والحد النقدي عند ادخالهما.", len(headers))
    for i, h in enumerate(headers, 1):
        put(ws, 3, i, h)
    style_header(ws, 3, len(headers))
    for idx in range(MATCH_FIRST, MATCH_LAST + 1):
        seed = PURCHASE_DOCS[idx - MATCH_FIRST] if idx - MATCH_FIRST < len(PURCHASE_DOCS) else None
        vals = list(seed) if seed else [None] * 17
        for col, v in enumerate(vals, 1):
            fmt = MONEY if col in (7, 12, 14) else (PCT if col == 13 else ("#,##0.00" if col in (5, 6, 9, 11) else None))
            put(ws, idx, col, v, fill=YELLOW, fmt=fmt, align="center" if col in (1, 3, 4, 8, 10) else "right")
        formulas = {
            18: f'=IF($A{idx}="","",ROUND($F{idx}*$E{idx},2))',
            19: f'=IF($A{idx}="","",ROUND($I{idx}*$E{idx},2))',
            20: f'=IF($A{idx}="","",ROUND($K{idx}*$E{idx},2))',
            21: f'=IF($A{idx}="","",IF($E{idx}=0,0,ROUND($G{idx}/$E{idx},2)))',
            22: f'=IF($A{idx}="","",IF($E{idx}=0,0,ROUND($L{idx}/$E{idx},2)))',
            23: f'=IF($A{idx}="","",IF($G{idx}=0,0,($L{idx}-$G{idx})/$G{idx}))',
            24: f'=IF($A{idx}="","",ROUND(($L{idx}-$G{idx})*$K{idx},2))',
            25: f'=IF($A{idx}="","",IF($N{idx}>0,MIN(ROUND($G{idx}*$K{idx}*$M{idx},2),$N{idx}),ROUND($G{idx}*$K{idx}*$M{idx},2)))',
            26: (f'=IF($A{idx}="","",IF(OR($T{idx}>$S{idx},$X{idx}>$Y{idx}+0.004,$I{idx}>$F{idx}),"استثناء - احجب قبل السداد",'
                 f'IF($I{idx}<=0,"انتظار استلام",IF($K{idx}<=0,"انتظار فاتورة مورد",'
                 f'IF(OR($K{idx}<$I{idx},$I{idx}<$F{idx}),"مطابقة جزئية","مطابقة - جاهز للسداد")))))'),
            27: f'=IF($A{idx}="","",ROUND(($S{idx}-$T{idx})*$U{idx},2))',
            28: f'=IF($A{idx}="","",ROUND(MAX(0,$S{idx}-$T{idx})*$U{idx},2))',
            29: f'=IF($A{idx}="","",ROUND(MAX(0,$T{idx}-$S{idx})*$U{idx},2))',
            30: f'=IF($A{idx}="","",ROUND(MIN($K{idx},$I{idx})*IF($X{idx}>$Y{idx}+0.004,$G{idx},$L{idx}),2))',
            31: f'=IF($A{idx}="","",ROUND(MAX(0,$K{idx}*$L{idx}-$AD{idx}),2))',
        }
        for col, formula in formulas.items():
            fmt = PCT if col == 23 else ("#,##0.00" if col in (18, 19, 20) else MONEY)
            put(ws, idx, col, formula, fill=BLUE, fmt=None if col == 26 else fmt,
                align="center" if col == 26 else "right")
    ws.freeze_panes = "A4"
    ws.auto_filter.ref = f"A3:AE{MATCH_LAST}"

    # ---------------- حساب التكلفة ----------------
    # الوارد أولا / moving تكلفة البضاعة المباعة seed values computed from the same chronological SAMPLE
    # movements as the web preview; closing and checks remain live formulas.
    def costing_seed():
        out = {}
        for code, _name, _cat, _unit, cost, _price, opening, *_rest in ITEMS:
            moves = sorted([v for v in INVOICES if v[3] == code],
                           key=lambda v: (v[6], 0 if v[1] == "شراء" else 1, v[0]))
            layers = [[opening, cost]] if opening else []
            fifo = 0.0
            ma_qty, ma_value, ma_cogs = opening, opening * cost, 0.0
            for _no, typ, _party, _code, qty, price, *_rest in moves:
                if typ == "شراء":
                    layers.append([qty, price])
                    ma_qty += qty
                    ma_value += qty * price
                else:
                    need = qty
                    while need > 0 and layers:
                        take = min(need, layers[0][0])
                        fifo += take * layers[0][1]
                        layers[0][0] -= take
                        need -= take
                        if layers[0][0] <= 0:
                            layers.pop(0)
                    if ma_qty > 0:
                        take = min(qty, ma_qty)
                        c = ma_value * take / ma_qty
                        ma_cogs += c
                        ma_value -= c
                        ma_qty -= take
            out[code] = (round(fifo, 2), round(ma_cogs, 2),
                         " + ".join(f"{q:g} × {c:.2f}" for q, c in layers if q > 0))
        return out

    seed_costing = costing_seed()
    ws = wb.create_sheet("حساب التكلفة")
    headers = ["كود الصنف", "اسم الصنف", "الرصيد", "قيمة متاحة", "الوارد أولا تكلفة البضاعة المباعة", "الوارد أولا مخزون", "فحص الوارد أولا",
               "متوسط تكلفة البضاعة المباعة", "متوسط مخزون", "فحص متوسط", "فرق تكلفة البضاعة المباعة", "طبقات الوارد أولا المتبقية"]
    setup(ws, "معاينة الوارد أولا والمتوسط المتحرك", [14, 30, 13, 16, 16, 16, 13, 16, 16, 13, 14, 42])
    note(ws, 2, "معاينة مقارنة فقط. قيم تكلفة البضاعة المباعة الصفراء محسوبة من حركات SAMPLE عند البناء أو تنقل من معاينة الويب لبياناتك، والمخزون والفحص معادلات. لا تغير تقييم اللوحة الأساسي.", len(headers))
    for i, h in enumerate(headers, 1):
        put(ws, 3, i, h)
    style_header(ws, 3, len(headers))
    for idx in range(ITEM_FIRST, ITEM_LAST + 1):
        seed = ITEMS[idx - ITEM_FIRST] if idx - ITEM_FIRST < len(ITEMS) else None
        fifo_cogs, moving_cogs, layers_text = seed_costing.get(seed[0], (None, None, "")) if seed else (None, None, "")
        put(ws, idx, 1, f'=IF(أصناف!$A{idx}="","",أصناف!$A{idx})', fill=BLUE, align="center")
        put(ws, idx, 2, f'=IF(أصناف!$A{idx}="","",أصناف!$B{idx})', fill=BLUE)
        put(ws, idx, 3, f'=IF($A{idx}="","",مخزون!$G{idx})', fill=BLUE, fmt=QTY)
        put(ws, idx, 4, f'=IF($A{idx}="","",ROUND(أصناف!$G{idx}*أصناف!$E{idx}+SUMIFS({G},{B},"شراء",{D},$A{idx},{Q},"مؤكدة"),2))', fill=BLUE, fmt=MONEY)
        put(ws, idx, 5, fifo_cogs, fill=YELLOW, fmt=MONEY)
        put(ws, idx, 6, f'=IF($A{idx}="","",ROUND($D{idx}-$E{idx},2))', fill=BLUE, fmt=MONEY)
        put(ws, idx, 7, f'=IF($A{idx}="","",ROUND($E{idx}+$F{idx}-$D{idx},2))', fill=BLUE, fmt=MONEY)
        put(ws, idx, 8, moving_cogs, fill=YELLOW, fmt=MONEY)
        put(ws, idx, 9, f'=IF($A{idx}="","",ROUND($D{idx}-$H{idx},2))', fill=BLUE, fmt=MONEY)
        put(ws, idx, 10, f'=IF($A{idx}="","",ROUND($H{idx}+$I{idx}-$D{idx},2))', fill=BLUE, fmt=MONEY)
        put(ws, idx, 11, f'=IF($A{idx}="","",ROUND($H{idx}-$E{idx},2))', fill=BLUE, fmt=MONEY)
        put(ws, idx, 12, layers_text, fill=YELLOW)
    ws.freeze_panes = "A4"
    ws.auto_filter.ref = f"A3:L{ITEM_LAST}"


    # ---------------- مرتجعات ----------------
    ws = wb.create_sheet("مرتجعات")
    headers = ["رقم المرتجع", "فاتورة بيع أصلية", "التاريخ", "الكمية", "المصير", "السبب",
               "ائتمان مطبق (ج)", "المسؤول", "الخطوة التالية", "الحالة", "كود الصنف", "العميل",
               "سعر اصلي (ج)", "قيمة ائتمان (ج)", "غير مطبق (ج)", "قابل للإرجاع بعد", "تنبيه"]
    setup(ws, "مرتجعات بيع مرتبطة بفاتورة", [14, 16, 13, 10, 16, 34, 15, 16, 30, 11, 12, 30, 13, 15, 15, 16, 18])
    note(ws, 2, "اصفر = ادخال، ازرق = صنف وعميل وسعر وائتمان وقابل للإرجاع. إعادة التخزين وحدها تدخل المتاح في حالة وخطة، والمحجوز للفحص والخردة خارجه. لا يعيد هذا الشيت كتابة الفاتورة الأصلية.", len(headers))
    for i, h in enumerate(headers, 1):
        put(ws, 3, i, h)
    style_header(ws, 3, len(headers))
    for idx in range(RET_FIRST, RET_LAST + 1):
        seed = RETURNS[idx - RET_FIRST] if idx - RET_FIRST < len(RETURNS) else None
        if seed:
            no, inv_no, d_off, qty, disp, reason, applied, owner, nxt, status = seed
            put(ws, idx, 1, no, fill=YELLOW, align="center")
            put(ws, idx, 2, inv_no, fill=YELLOW, align="center")
            put(ws, idx, 3, TODAY + timedelta(days=d_off), fill=YELLOW, fmt=DATEFMT, align="center")
            put(ws, idx, 4, qty, fill=YELLOW, fmt="#,##0.00")
            put(ws, idx, 5, disp, fill=YELLOW, align="center")
            put(ws, idx, 6, reason, fill=YELLOW)
            put(ws, idx, 7, applied, fill=YELLOW, fmt=MONEY)
            put(ws, idx, 8, owner, fill=YELLOW)
            put(ws, idx, 9, nxt, fill=YELLOW)
            put(ws, idx, 10, status, fill=YELLOW, align="center")
        else:
            for col in range(1, 11):
                fmt = DATEFMT if col == 3 else (MONEY if col == 7 else ("#,##0.00" if col == 4 else None))
                put(ws, idx, col, None, fill=YELLOW, fmt=fmt, align="center" if col in (1, 2, 3, 5, 10) else "right")
        inv_match = f'MATCH($B{idx},فواتير!$A${INV_FIRST}:$A${INV_LAST},0)'
        put(ws, idx, 11, f'=IF($A{idx}="","",IFERROR(INDEX(فواتير!$D${INV_FIRST}:$D${INV_LAST},{inv_match}),""))', fill=BLUE, align="center")
        put(ws, idx, 12, f'=IF($A{idx}="","",IFERROR(INDEX(فواتير!$C${INV_FIRST}:$C${INV_LAST},{inv_match}),""))', fill=BLUE)
        put(ws, idx, 13, f'=IF($A{idx}="","",IFERROR(INDEX(فواتير!$F${INV_FIRST}:$F${INV_LAST},{inv_match}),0))', fill=BLUE, fmt=MONEY)
        put(ws, idx, 14, f'=IF($A{idx}="","",IF($J{idx}="مؤكد",ROUND($D{idx}*$M{idx},2),0))', fill=BLUE, fmt=MONEY)
        put(ws, idx, 15, f'=IF($A{idx}="","",ROUND($N{idx}-IF($J{idx}="مؤكد",$G{idx},0),2))', fill=BLUE, fmt=MONEY)
        put(ws, idx, 16, f'=IF($A{idx}="","",IFERROR(INDEX(فواتير!$E${INV_FIRST}:$E${INV_LAST},{inv_match}),0)-SUMIFS($D${RET_FIRST}:$D${RET_LAST},$B${RET_FIRST}:$B${RET_LAST},$B{idx},$J${RET_FIRST}:$J${RET_LAST},"مؤكد"))', fill=BLUE, fmt="#,##0.00")
        put(ws, idx, 17, f'=IF($A{idx}="","",IF($P{idx}<0,"تجاوز القابل للإرجاع",IF($O{idx}<0,"مطبق أكبر من الائتمان","")))', fill=BLUE, align="center")
    dv = DataValidation(type="list", formula1='"إعادة تخزين,محجوز للفحص,خردة أو إعدام"', allow_blank=True)
    ws.add_data_validation(dv); dv.add(f"E{RET_FIRST}:E{RET_LAST}")
    dv = DataValidation(type="list", formula1='"مؤكد,مسودة,ملغي"', allow_blank=True)
    ws.add_data_validation(dv); dv.add(f"J{RET_FIRST}:J{RET_LAST}")
    ws.freeze_panes = "A4"
    ws.auto_filter.ref = f"A3:Q{RET_LAST}"

    # ---------------- حالة وخطة ----------------
    ws = wb.create_sheet("حالة وخطة")
    headers = ["كود الصنف", "اسم الصنف", "ABC", "حصة %", "تراكمي %", "استهلاك 365 (ج)", "مباع 365",
               "آخر بيع", "أيام بلا بيع", "الحركة", "متاح قابل للبيع", "محجوز من المرتجعات", "وارد لم يستلم",
               "متوقع", "متوسط بيع يومي", "أيام تغطية", "نقطة طلب", "هدف", "قيمة ميت (ج)",
               "قيمة بطيء (ج)", "عبوة", "مقترح شراء", "تكلفة مقترحة (ج)", "المورد", "الأولوية", "الإجراء",
               "محجوز لأوامر البيع", "المتاح الذي يمكن الوعد به"]
    setup(ws, "صحة مخزون ABC وخطة إعادة طلب", [13, 28, 8, 10, 11, 16, 11, 13, 12, 14, 14, 13, 14, 12, 14, 12, 12, 12, 15, 15, 10, 13, 16, 28, 13, 44, 15, 15])
    note(ws, 2, "كلها معادلات من اصناف وفواتير ومطابقة ومرتجعات واعدادات الرئيسية. ABC باستهلاك 365 يوما، والمتوقع متاح زائد وارد لم يستلم، والمقترح مقرب لعبوة وللمراجعة اليدوية فقط.", len(headers))
    for i, h in enumerate(headers, 1):
        put(ws, 3, i, h)
    style_header(ws, 3, len(headers))
    asof = "'أعمار الديون'!$B$2"
    inv_date = f"فواتير!$J${INV_FIRST}:$J${INV_LAST}"
    for idx in range(ITEM_FIRST, ITEM_LAST + 1):
        put(ws, idx, 1, f'=IF(أصناف!$A{idx}="","",أصناف!$A{idx})', fill=BLUE, align="center")
        put(ws, idx, 2, f'=IF(أصناف!$A{idx}="","",أصناف!$B{idx})', fill=BLUE)
        put(ws, idx, 7, f'=IF($A{idx}="","",SUMIFS({E},{B},"بيع",{D},$A{idx},{Q},"مؤكدة",{inv_date},">="&{asof}-364,{inv_date},"<="&{asof}))', fill=BLUE, fmt=QTY)
        put(ws, idx, 6, f'=IF($A{idx}="","",ROUND($G{idx}*أصناف!$E{idx},2))', fill=BLUE, fmt=MONEY)
        put(ws, idx, 4, f'=IF($A{idx}="","",IF(SUM($F${ITEM_FIRST}:$F${ITEM_LAST})=0,0,$F{idx}/SUM($F${ITEM_FIRST}:$F${ITEM_LAST})))', fill=BLUE, fmt=PCT)
        put(ws, idx, 5, f'=IF($A{idx}="","",IF(SUM($F${ITEM_FIRST}:$F${ITEM_LAST})=0,0,(SUMIF($F${ITEM_FIRST}:$F${ITEM_LAST},">"&$F{idx})+$F{idx})/SUM($F${ITEM_FIRST}:$F${ITEM_LAST})))', fill=BLUE, fmt=PCT)
        put(ws, idx, 3, f'=IF($A{idx}="","",IF($F{idx}<=0,"C",IF($E{idx}-$D{idx}<0.8,"A",IF($E{idx}-$D{idx}<0.95,"B","C"))))', fill=BLUE, align="center", font=BOLD)
        put(ws, idx, 8, f'=IF($A{idx}="","",IF(SUMPRODUCT(MAX(({D}=$A{idx})*({B}="بيع")*({Q}="مؤكدة")*{inv_date}))=0,"",SUMPRODUCT(MAX(({D}=$A{idx})*({B}="بيع")*({Q}="مؤكدة")*{inv_date}))))', fill=BLUE, fmt=DATEFMT, align="center")
        put(ws, idx, 9, f'=IF($A{idx}="","",IF($H{idx}="","",{asof}-$H{idx}))', fill=BLUE, fmt=QTY, align="center")
        put(ws, idx, 11, f'=IF($A{idx}="","",مخزون!$G{idx}+SUMIFS(مرتجعات!$D${RET_FIRST}:$D${RET_LAST},مرتجعات!$K${RET_FIRST}:$K${RET_LAST},$A{idx},مرتجعات!$E${RET_FIRST}:$E${RET_LAST},"إعادة تخزين",مرتجعات!$J${RET_FIRST}:$J${RET_LAST},"مؤكد"))', fill=BLUE, fmt=QTY)
        put(ws, idx, 12, f'=IF($A{idx}="","",SUMIFS(مرتجعات!$D${RET_FIRST}:$D${RET_LAST},مرتجعات!$K${RET_FIRST}:$K${RET_LAST},$A{idx},مرتجعات!$E${RET_FIRST}:$E${RET_LAST},"محجوز للفحص",مرتجعات!$J${RET_FIRST}:$J${RET_LAST},"مؤكد"))', fill=BLUE, fmt=QTY)
        put(ws, idx, 13, f'=IF($A{idx}="","",SUMPRODUCT((مطابقة!$C${MATCH_FIRST}:$C${MATCH_LAST}=$A{idx})*((مطابقة!$F${MATCH_FIRST}:$F${MATCH_LAST}-مطابقة!$I${MATCH_FIRST}:$I${MATCH_LAST})>0)*(مطابقة!$F${MATCH_FIRST}:$F${MATCH_LAST}-مطابقة!$I${MATCH_FIRST}:$I${MATCH_LAST})*مطابقة!$E${MATCH_FIRST}:$E${MATCH_LAST}))', fill=BLUE, fmt="#,##0.00")
        put(ws, idx, 14, f'=IF($A{idx}="","",$K{idx}+$M{idx})', fill=BLUE, fmt=QTY, font=BOLD)
        put(ws, idx, 15, f'=IF($A{idx}="","",SUMIFS({E},{B},"بيع",{D},$A{idx},{Q},"مؤكدة",{inv_date},">="&{asof}-الرئيسية!$B$14+1,{inv_date},"<="&{asof})/الرئيسية!$B$14)', fill=BLUE, fmt="#,##0.0000")
        put(ws, idx, 16, f'=IF($A{idx}="","",IF($O{idx}<=0,"",$K{idx}/$O{idx}))', fill=BLUE, fmt="#,##0.0")
        put(ws, idx, 10, f'=IF($A{idx}="","",IF($K{idx}<=0,"لا رصيد متاح",IF(OR($I{idx}="",$I{idx}>الرئيسية!$B$16),"ميت",IF($I{idx}>الرئيسية!$B$15,"بطيء","نشط"))))', fill=BLUE, align="center")
        put(ws, idx, 17, f'=IF($A{idx}="","",MAX(أصناف!$H{idx},أصناف!$M{idx}+$O{idx}*أصناف!$L{idx}))', fill=BLUE, fmt="#,##0.00")
        put(ws, idx, 18, f'=IF($A{idx}="","",IF(أصناف!$N{idx}>0,أصناف!$N{idx},$Q{idx}+$O{idx}*30))', fill=BLUE, fmt="#,##0.00")
        put(ws, idx, 19, f'=IF($A{idx}="","",IF($J{idx}="ميت",ROUND(MAX($K{idx},0)*أصناف!$E{idx},2),0))', fill=BLUE, fmt=MONEY)
        put(ws, idx, 20, f'=IF($A{idx}="","",IF($J{idx}="بطيء",ROUND(MAX($K{idx},0)*أصناف!$E{idx},2),0))', fill=BLUE, fmt=MONEY)
        put(ws, idx, 21, f'=IF($A{idx}="","",IF(أصناف!$O{idx}>0,أصناف!$O{idx},1))', fill=BLUE, fmt="#,##0.00")
        put(ws, idx, 22, f'=IF($A{idx}="","",IF(OR($N{idx}>$Q{idx},$J{idx}="ميت",$J{idx}="بطيء"),0,CEILING(MAX($R{idx}-$N{idx},$U{idx}),$U{idx})))', fill=BLUE, fmt=QTY, font=BOLD)
        put(ws, idx, 23, f'=IF($A{idx}="","",ROUND($V{idx}*أصناف!$E{idx},2))', fill=BLUE, fmt=MONEY)
        put(ws, idx, 24, f'=IF($A{idx}="","",IF(أصناف!$P{idx}<>"",أصناف!$P{idx},"—"))', fill=BLUE)
        put(ws, idx, 25, f'=IF($A{idx}="","",IF($J{idx}="ميت","ميت",IF(AND($V{idx}>0,OR($K{idx}<=0,AND($P{idx}<>"",$P{idx}<أصناف!$L{idx}))),"عاجل",IF($V{idx}>0,"اطلب الآن",IF($J{idx}="بطيء","بطيء",IF(AND($P{idx}<>"",$P{idx}>180),"زائد","سليم"))))))', fill=BLUE, align="center")
        put(ws, idx, 26, f'=IF($A{idx}="","",IF($Y{idx}="ميت","أوقف الشراء وراجع السبب ثم بيع بحزمة أو خصم أو إرجاع مورد أو مخصص",IF($Y{idx}="عاجل","اطلب الآن بعد مراجعة يدوية",IF($Y{idx}="اطلب الآن","راجع الاقتراح والعبوة والمورد ثم أنشئ الأمر يدويا",IF($Y{idx}="بطيء","لا شراء جديد وراجع السعر والتسويق",IF($Y{idx}="زائد","اجل الشراء وراجع الحد الأقصى","متابعة دورية حسب ABC"))))))', fill=BLUE)
        put(ws, idx, 27, f'=IF($A{idx}="","",SUMIFS(\'أوامر البيع\'!$Z${SO_FIRST}:$Z${SO_LAST},\'أوامر البيع\'!$C${SO_FIRST}:$C${SO_LAST},$A{idx}))', fill=BLUE, fmt=QTY)
        put(ws, idx, 28, f'=IF($A{idx}="","",$K{idx}-$AA{idx})', fill=BLUE, fmt=QTY, font=BOLD)
    ws.freeze_panes = "A4"
    ws.auto_filter.ref = f"A3:AB{ITEM_LAST}"

    # ---------------- أوامر البيع والتسليم ----------------
    ws = wb.create_sheet("أوامر البيع")
    headers = ["رقم الأمر", "العميل", "كود الصنف", "كمية مطلوبة", "سعر وحدة (ج)", "خصم",
               "تاريخ الأمر", "وعد التسليم", "كمية مسلمة", "تاريخ آخر تسليم", "كمية مفوترة",
               "فاتورة بيع مرتبطة", "حالة المستند", "المسؤول", "الخطوة التالية",
               "سعر صافي (ج)", "قيمة الأمر المؤكد (ج)", "مفتوح كمية", "قيمة مفتوحة (ج)",
               "مسلم ولم تصدر فاتورته كمية", "قيمة مسلم ولم تصدر فاتورته (ج)", "قيمة مفوترة (ج)",
               "تنفيذ", "المرحلة", "أيام تأخير", "محجوز", "تنبيه"]
    setup(ws, "أوامر البيع: حجز وتسليم جزئي وفوترة", [13, 30, 12, 12, 13, 9, 13, 13, 12, 14, 12, 15, 12, 16, 30, 13, 17, 12, 15, 16, 19, 15, 10, 20, 11, 11, 34])
    note(ws, 2, "اصفر = ادخال، ازرق = سعر صافي وقيم ومرحلة وتاخير وحجز. الأمر المؤكد يحجز المفتوح من المتاح للحجز والتسليم فقط ولا يرحل مبيعات أو مخزونا؛ فاتورة البيع المؤكدة في شيت فواتير ترحل مرة واحدة ثم يربط رقمها هنا. الخصم نسبة عشرية: 5% تكتب 0.05 وتعرض كنسبة.", len(headers))
    for i, h in enumerate(headers, 1):
        put(ws, 3, i, h)
    style_header(ws, 3, len(headers))
    asof = "'أعمار الديون'!$B$2"
    for idx in range(SO_FIRST, SO_LAST + 1):
        seed = SALES_ORDERS[idx - SO_FIRST] if idx - SO_FIRST < len(SALES_ORDERS) else None
        if seed:
            no, cust, code, qty, price, disc, o_off, p_off, delivered, d_off, invoiced, inv_no, status, owner, nxt = seed
            put(ws, idx, 1, no, fill=YELLOW, align="center")
            put(ws, idx, 2, cust, fill=YELLOW)
            put(ws, idx, 3, code, fill=YELLOW, align="center")
            put(ws, idx, 4, qty, fill=YELLOW, fmt="#,##0.00")
            put(ws, idx, 5, price, fill=YELLOW, fmt=MONEY)
            put(ws, idx, 6, disc, fill=YELLOW, fmt=PCT, align="center")
            put(ws, idx, 7, TODAY + timedelta(days=o_off), fill=YELLOW, fmt=DATEFMT, align="center")
            put(ws, idx, 8, TODAY + timedelta(days=p_off), fill=YELLOW, fmt=DATEFMT, align="center")
            put(ws, idx, 9, delivered, fill=YELLOW, fmt="#,##0.00")
            put(ws, idx, 10, TODAY + timedelta(days=d_off) if d_off is not None else None,
                fill=YELLOW, fmt=DATEFMT, align="center")
            put(ws, idx, 11, invoiced, fill=YELLOW, fmt="#,##0.00")
            put(ws, idx, 12, inv_no or None, fill=YELLOW, align="center")
            put(ws, idx, 13, status, fill=YELLOW, align="center")
            put(ws, idx, 14, owner, fill=YELLOW)
            put(ws, idx, 15, nxt, fill=YELLOW)
        else:
            for col in range(1, 16):
                fmt = DATEFMT if col in (7, 8, 10) else (PCT if col == 6 else
                      (MONEY if col == 5 else ("#,##0.00" if col in (4, 9, 11) else None)))
                put(ws, idx, col, None, fill=YELLOW, fmt=fmt,
                    align="center" if col in (1, 3, 6, 7, 8, 10, 12, 13) else "right")
        conf = f'$M{idx}="مؤكد"'
        put(ws, idx, 16, f'=IF($A{idx}="","",ROUND($E{idx}*(1-$F{idx}),2))', fill=BLUE, fmt=MONEY)
        put(ws, idx, 17, f'=IF($A{idx}="","",IF({conf},ROUND($D{idx}*$P{idx},2),0))', fill=BLUE, fmt=MONEY, font=BOLD)
        put(ws, idx, 18, f'=IF($A{idx}="","",IF({conf},MAX($D{idx}-$I{idx},0),0))', fill=BLUE, fmt="#,##0.00")
        put(ws, idx, 19, f'=IF($A{idx}="","",ROUND($R{idx}*$P{idx},2))', fill=BLUE, fmt=MONEY)
        put(ws, idx, 20, f'=IF($A{idx}="","",IF({conf},MAX($I{idx}-$K{idx},0),0))', fill=BLUE, fmt="#,##0.00")
        put(ws, idx, 21, f'=IF($A{idx}="","",ROUND($T{idx}*$P{idx},2))', fill=BLUE, fmt=MONEY)
        put(ws, idx, 22, f'=IF($A{idx}="","",IF({conf},ROUND($K{idx}*$P{idx},2),0))', fill=BLUE, fmt=MONEY)
        put(ws, idx, 23, f'=IF($A{idx}="","",IF($D{idx}=0,0,$I{idx}/$D{idx}))', fill=BLUE, fmt=PCT, align="center")
        put(ws, idx, 24, f'=IF($A{idx}="","",IF($M{idx}="مسودة","مسودة - لا حجز",IF($M{idx}="ملغي","ملغي - لا حجز",IF($K{idx}>=$D{idx},"مكتمل وتمت فوترته",IF(AND($I{idx}>=$D{idx},$K{idx}>0),"فوترة جزئية",IF($I{idx}>=$D{idx},"مسلم ولم تصدر فاتورته",IF($I{idx}>0,"تسليم جزئي","انتظار تسليم")))))))', fill=BLUE, align="center")
        put(ws, idx, 25, f'=IF($A{idx}="","",IF(AND({conf},OR($R{idx}>0,$T{idx}>0)),MAX({asof}-$H{idx},0),0))', fill=BLUE, fmt=QTY, align="center")
        put(ws, idx, 26, f'=IF($A{idx}="","",$R{idx})', fill=BLUE, fmt="#,##0.00")
        put(ws, idx, 27, f'=IF($A{idx}="","",IF($I{idx}>$D{idx},"مسلم أكبر من مطلوب",IF($K{idx}>$I{idx},"مفوتر أكبر من مسلم",IF(AND($K{idx}>0,$L{idx}=""),"مفوتر بلا رقم فاتورة",IF(OR($F{idx}<0,$F{idx}>1),"خصم خارج صفر إلى 100%","")))))', fill=BLUE, align="center")
    # totals row under the data range
    tr = SO_LAST + 1
    put(ws, tr, 1, "الإجمالي (المؤكدة فقط)", font=BOLD)
    for col, fmt in [(4, "#,##0.00"), (9, "#,##0.00"), (11, "#,##0.00"), (17, MONEY),
                     (18, "#,##0.00"), (19, MONEY), (20, "#,##0.00"), (21, MONEY),
                     (22, MONEY), (26, "#,##0.00")]:
        letter = get_column_letter(col)
        # qty totals count confirmed rows only
        formula = (f'=SUMIFS({letter}{SO_FIRST}:{letter}{SO_LAST},$M${SO_FIRST}:$M${SO_LAST},"مؤكد")'
                   if col in (4, 9, 11) else f"=SUM({letter}{SO_FIRST}:{letter}{SO_LAST})")
        put(ws, tr, col, formula, fill=BLUE, fmt=fmt, font=BOLD)
    dv = DataValidation(type="list", formula1='"مؤكد,مسودة,ملغي"', allow_blank=True)
    ws.add_data_validation(dv); dv.add(f"M{SO_FIRST}:M{SO_LAST}")
    dv = DataValidation(type="decimal", operator="between", formula1="0", formula2="1",
                        allow_blank=True, showErrorMessage=True,
                        errorTitle="خصم غير صالح", error="الخصم نسبة عشرية بين صفر وواحد")
    ws.add_data_validation(dv); dv.add(f"F{SO_FIRST}:F{SO_LAST}")
    for rng in (f"D{SO_FIRST}:E{SO_LAST}", f"I{SO_FIRST}:I{SO_LAST}", f"K{SO_FIRST}:K{SO_LAST}"):
        dv = DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0",
                            allow_blank=True, showErrorMessage=True,
                            errorTitle="قيمة سالبة", error="الكميات والسعر صفر أو أكثر")
        ws.add_data_validation(dv); dv.add(rng)
    ws.freeze_panes = "A4"
    ws.auto_filter.ref = f"A3:AA{SO_LAST}"


    # ---------------- حدود ائتمان العملاء ----------------
    ws = wb.create_sheet("حدود الائتمان")
    headers = ["العميل", "حد الائتمان (ج)", "أيام الائتمان", "عند التجاوز", "رصيد فواتير (ج)",
               "أوامر بيع غير مفوترة (ج)", "التعرض (ج)", "المتاح (ج)", "المستخدم", "متأخر (ج)",
               "الحالة", "مسؤول الاعتماد", "ملاحظة"]
    setup(ws, "حدود ائتمان العملاء والتعرض", [32, 16, 13, 16, 16, 20, 16, 16, 11, 16, 16, 18, 30])
    note(ws, 2, "اصفر = عميل وحد وايام ووضع ومسؤول. ازرق = رصيد فواتير بيع مؤكدة زائد اوامر بيع مؤكدة غير مفوترة يساوي التعرض، مع متاح ونسبة مستخدم ومتاخر منفصل عن الحد. حد صفر او فارغ يعني بلا حد. اذكر كل عميل له رصيد حتى يطابق المجموع ذمم العملاء.", len(headers))
    for i, h in enumerate(headers, 1):
        put(ws, 3, i, h)
    style_header(ws, 3, len(headers))
    credit_seed = [
        ("عميل أ — شركة تجارية (SAMPLE)", 30000, 30, "تحذير", "محاسب عملاء", "عميل منتظم (SAMPLE)"),
        ("عميل ب — متجر تجزئة (SAMPLE)", 12000, 21, "منع رقابي", "مدير مالي", "مراجعة قبل بيع آجل جديد (SAMPLE)"),
        ("عميل ج — مكتب خدمات (SAMPLE)", 15000, 45, "تحذير", "محاسب عملاء", "(SAMPLE)"),
        ("عميل د — شركة لوجستية (SAMPLE)", 0, 30, "تحذير", "", "بلا حد حتى الان (SAMPLE)"),
        ("عميل هـ — مركز تدريب (SAMPLE)", 0, 30, "تحذير", "", "بلا حد حتى الان (SAMPLE)"),
        ("عميل و — مطبعة (SAMPLE)", 0, 30, "تحذير", "", "بلا حد حتى الان (SAMPLE)"),
    ]
    party_rng = f"فواتير!$C${INV_FIRST}:$C${INV_LAST}"
    due_rng = f"فواتير!$K${INV_FIRST}:$K${INV_LAST}"
    asof = "'أعمار الديون'!$B$2"
    for idx in range(CR_FIRST, CR_LAST + 1):
        seed = credit_seed[idx - CR_FIRST] if idx - CR_FIRST < len(credit_seed) else None
        if seed:
            put(ws, idx, 1, seed[0], fill=YELLOW)
            put(ws, idx, 2, seed[1], fill=YELLOW, fmt=MONEY)
            put(ws, idx, 3, seed[2], fill=YELLOW, fmt=QTY, align="center")
            put(ws, idx, 4, seed[3], fill=YELLOW, align="center")
            put(ws, idx, 12, seed[4] or None, fill=YELLOW)
            put(ws, idx, 13, seed[5], fill=YELLOW)
        else:
            for col in (1, 2, 3, 4, 12, 13):
                put(ws, idx, col, None, fill=YELLOW, fmt=MONEY if col == 2 else (QTY if col == 3 else None),
                    align="center" if col in (3, 4) else "right")
        put(ws, idx, 5, f'=IF($A{idx}="","",SUMIFS({I},{B},"بيع",{party_rng},$A{idx},{Q},"مؤكدة"))', fill=BLUE, fmt=MONEY)
        put(ws, idx, 6, f'=IF($A{idx}="","",SUMIFS(\'أوامر البيع\'!$S${SO_FIRST}:$S${SO_LAST},\'أوامر البيع\'!$B${SO_FIRST}:$B${SO_LAST},$A{idx})+SUMIFS(\'أوامر البيع\'!$U${SO_FIRST}:$U${SO_LAST},\'أوامر البيع\'!$B${SO_FIRST}:$B${SO_LAST},$A{idx}))', fill=BLUE, fmt=MONEY)
        put(ws, idx, 7, f'=IF($A{idx}="","",ROUND($E{idx}+$F{idx},2))', fill=BLUE, fmt=MONEY, font=BOLD)
        put(ws, idx, 8, f'=IF($A{idx}="","",IF($B{idx}>0,ROUND($B{idx}-$G{idx},2),""))', fill=BLUE, fmt=MONEY)
        put(ws, idx, 9, f'=IF($A{idx}="","",IF($B{idx}>0,$G{idx}/$B{idx},""))', fill=BLUE, fmt=PCT, align="center")
        put(ws, idx, 10, f'=IF($A{idx}="","",SUMIFS({I},{B},"بيع",{party_rng},$A{idx},{Q},"مؤكدة",{I},">0",{due_rng},"<"&{asof}))', fill=BLUE, fmt=MONEY)
        put(ws, idx, 11, f'=IF($A{idx}="","",IF(OR($B{idx}="",$B{idx}<=0),"بلا حد",IF($G{idx}>$B{idx},"متجاوز الحد",IF($I{idx}>=0.8,"قريب من الحد","داخل الحد"))))', fill=BLUE, align="center")
    tr = CR_LAST + 1
    put(ws, tr, 1, "الإجمالي", font=BOLD)
    for col in (5, 6, 7, 10):
        letter = get_column_letter(col)
        put(ws, tr, col, f"=SUM({letter}{CR_FIRST}:{letter}{CR_LAST})", fill=BLUE, fmt=MONEY, font=BOLD)
    dv = DataValidation(type="list", formula1='"تحذير,منع رقابي"', allow_blank=True)
    ws.add_data_validation(dv); dv.add(f"D{CR_FIRST}:D{CR_LAST}")
    for rng in (f"B{CR_FIRST}:B{CR_LAST}", f"C{CR_FIRST}:C{CR_LAST}"):
        dv = DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0",
                            allow_blank=True, showErrorMessage=True,
                            errorTitle="قيمة سالبة", error="الحد والأيام صفر أو أكثر")
        ws.add_data_validation(dv); dv.add(rng)
    ws.freeze_panes = "A4"
    ws.auto_filter.ref = f"A3:M{CR_LAST}"

    # ---------------- فحص الفروق ----------------
    ws = wb.create_sheet("فحص الفروق")
    setup(ws, "فحص الفروق — الفرق يجب أن يكون 0.00", [58, 20, 30], print_title_rows="1:3")
    note(ws, 2, "أي قيمة غير 0.00 تعني خطأ. لا تعدل هذه المعادلات.", 3)
    for i, h in enumerate(["الفحص", "الفرق", "الحالة"], 1):
        put(ws, 3, i, h)
    style_header(ws, 3, 3)
    checks = [
        ("AR + مسدد البيع − إجمالي البيع", "=لوحة!B5+لوحة!B4-لوحة!B3"),
        ("AP + مسدد الشراء − إجمالي الشراء", "=لوحة!B8+لوحة!B7-لوحة!B6"),
        ("مجموع فئات أعمار AR − إجمالي AR", "='أعمار الديون'!B10-لوحة!B5"),
        ("مجموع فئات أعمار AP − إجمالي AP", "='أعمار الديون'!C10-لوحة!B8"),
        ("مطابقة حركة المخزون: (أول+شراء−بيع) − الرصيد",
         f"=SUM(مخزون!D{ITEM_FIRST}:D{ITEM_LAST})+SUM(مخزون!E{ITEM_FIRST}:E{ITEM_LAST})"
         f"-SUM(مخزون!F{ITEM_FIRST}:F{ITEM_LAST})-SUM(مخزون!G{ITEM_FIRST}:G{ITEM_LAST})"),
        ("مجموع تقييم الأصناف − إجمالي قيمة المخزون",
         f"=SUM(مخزون!I{ITEM_FIRST}:I{ITEM_LAST})-لوحة!B12"),
        ("تكلفة البضاعة المباعة: مجموع فواتير البيع − لوحة تكلفة البضاعة المباعة", f"=SUM({P})-لوحة!B9"),
        ("معاينة الوارد أولا: تكلفة البضاعة المباعة + مخزون − قيمة متاحة", f"=SUM(معاينة_تكلفة!G{ITEM_FIRST}:G{ITEM_LAST})".replace("معاينة_تكلفة", "'حساب التكلفة'")),
        ("معاينة متوسط: تكلفة البضاعة المباعة + مخزون − قيمة متاحة", f"=SUM('حساب التكلفة'!J{ITEM_FIRST}:J{ITEM_LAST})"),
        ("مرتجعات: مطبق + غير مطبق − ائتمان",
         f"=SUMIFS(مرتجعات!G{RET_FIRST}:G{RET_LAST},مرتجعات!J{RET_FIRST}:J{RET_LAST},\"مؤكد\")"
         f"+SUM(مرتجعات!O{RET_FIRST}:O{RET_LAST})-SUM(مرتجعات!N{RET_FIRST}:N{RET_LAST})"),
        ("ABC: استهلاك الشيت − استهلاك فواتير 365",
         f"=SUM('حالة وخطة'!F{ITEM_FIRST}:F{ITEM_LAST})-SUMIFS({P},{B},\"بيع\",{Q},\"مؤكدة\","
         f"فواتير!$J${INV_FIRST}:$J${INV_LAST},\">=\"&'أعمار الديون'!$B$2-364,"
         f"فواتير!$J${INV_FIRST}:$J${INV_LAST},\"<=\"&'أعمار الديون'!$B$2)"),
        ("متوقع: مجموع المتوقع − متاح − وارد",
         f"=SUM('حالة وخطة'!N{ITEM_FIRST}:N{ITEM_LAST})-SUM('حالة وخطة'!K{ITEM_FIRST}:K{ITEM_LAST})"
         f"-SUM('حالة وخطة'!M{ITEM_FIRST}:M{ITEM_LAST})"),
        ("أوامر البيع: مفتوح + مسلم ولم تصدر فاتورته + مفوتر − قيمة مؤكدة",
         f"=SUM('أوامر البيع'!S{SO_FIRST}:S{SO_LAST})+SUM('أوامر البيع'!U{SO_FIRST}:U{SO_LAST})"
         f"+SUM('أوامر البيع'!V{SO_FIRST}:V{SO_LAST})-SUM('أوامر البيع'!Q{SO_FIRST}:Q{SO_LAST})"),
        ("ائتمان: تعرض − رصيد فواتير − أوامر غير مفوترة",
         f"=SUM('حدود الائتمان'!G{CR_FIRST}:G{CR_LAST})-SUM('حدود الائتمان'!E{CR_FIRST}:E{CR_LAST})"
         f"-SUM('حدود الائتمان'!F{CR_FIRST}:F{CR_LAST})"),
        ("ائتمان: رصيد فواتير الورقة − ذمم عملاء AR",
         f"=SUM('حدود الائتمان'!E{CR_FIRST}:E{CR_LAST})-لوحة!B5"),
        ("متاح: حالة وخطة − رصيد مخزون − إعادة تخزين",
         f"=SUM('حالة وخطة'!K{ITEM_FIRST}:K{ITEM_LAST})-SUM(مخزون!G{ITEM_FIRST}:G{ITEM_LAST})"
         f"-SUMIFS(مرتجعات!D{RET_FIRST}:D{RET_LAST},مرتجعات!E{RET_FIRST}:E{RET_LAST},\"إعادة تخزين\","
         f"مرتجعات!J{RET_FIRST}:J{RET_LAST},\"مؤكد\")"),
    ]
    for j, (label, formula) in enumerate(checks):
        r = 4 + j
        put(ws, r, 1, label)
        put(ws, r, 2, f"=ROUND({formula[1:]},2)", fill=BLUE, fmt=MONEY, font=BOLD, align="center")
        put(ws, r, 3, f'=IF(ABS(B{r})<0.005,"✔ صفر — متطابق","✖ يوجد فرق")', fill=BLUE, align="center")
        ws.row_dimensions[r].height = 26
    ws.freeze_panes = "A4"

    # ---------------- شرح (guide last) ----------------
    ws = wb.create_sheet("شرح")
    setup(ws, "دليل استخدام TradeBooks", [38, 105], print_title_rows="1:1")
    r = 3
    for k, v in lines:
        put(ws, r, 1, k, font=BOLD)
        put(ws, r, 2, v)
        ws.row_dimensions[r].height = 48
        r += 1
    ws.freeze_panes = "A3"

    wb.properties.creator = "Ahmed Ezzat Ahmed"
    wb.properties.title = "TradeBooks v6 — Trading, Inventory, AR/AP & Customer Credit Limits (SAMPLE seed, real-use)"
    wb.properties.description = "Fictional SAMPLE workbook: Home first and guide last, items, invoices, stock, AR/AP aging, three-way match, costing preview, ABC health and reorder plan, sales returns, sales orders with reservation and delivered-not-invoiced, customer credit limits and exposure, zero-difference checks."
    wb.active = wb["الرئيسية"]
    out_path.parent.mkdir(parents=True, exist_ok=True)
    fix_date_cells(wb)
    wb.save(out_path)
    return out_path


if __name__ == "__main__":
    default = Path(__file__).resolve().parent / "trading-inventory-erp.xlsx"
    out = Path(sys.argv[1]).expanduser() if len(sys.argv) > 1 else default
    print(f"Built {build(out)}")
