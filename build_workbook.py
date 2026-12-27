#!/usr/bin/env python3
"""Build trading-inventory-erp.xlsx — TradeBooks v3 trading / inventory / AR-AP workbook (SAMPLE seed, real-use ready).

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
    # code, name, category, stock unit, cost, price, opening, reorder, purchase unit, conversion factor
    ("IT-001", "ورق طباعة A4 (كرتونة)", "قرطاسية", "كرتونة", 180, 240, 120, 30, "كرتونة", 1),
    ("IT-002", "حبر طابعة ليزر", "إلكترونيات", "قطعة", 650, 850, 25, 30, "قطعة", 1),
    ("IT-003", "كرتون تغليف متوسط", "مواد تغليف", "قطعة", 45, 70, 300, 80, "رزمة", 50),
    ("IT-004", "شريط لاصق عريض", "مواد تغليف", "لفة", 28, 45, 180, 50, "لفة", 1),
    ("IT-005", "لوحة مفاتيح مكتبية", "إلكترونيات", "قطعة", 420, 590, 40, 45, "قطعة", 1),
    ("IT-006", "ماوس لاسلكي", "إلكترونيات", "قطعة", 260, 380, 55, 15, "قطعة", 1),
    ("IT-007", "كابل HDMI 1.5م", "إلكترونيات", "قطعة", 110, 175, 70, 20, "قطعة", 1),
    ("IT-008", "دفتر ملاحظات A5", "قرطاسية", "قطعة", 35, 60, 200, 60, "قطعة", 1),
    ("IT-009", "أقلام جاف (علبة 12)", "أدوات مكتبية", "علبة", 90, 140, 90, 25, "كرتونة", 12),
    ("IT-010", "فلاش USB 64GB", "إلكترونيات", "قطعة", 210, 320, 35, 40, "قطعة", 1),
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
    ("PO-502", "مورد ب — تغليف (SAMPLE)", "IT-003", "رزمة", 50, 4, 2100, "GRN-502", 4, "SUP-502", 4, 2200, 0.02, 100, "مشتريات", "مراجعة زيادة السعر او طلب اشعار دائن", "سعر الفاتورة اعلى من الامر"),
    ("PO-503", "مورد ج — إلكترونيات (SAMPLE)", "IT-006", "قطعة", 1, 30, 250, "GRN-503", 24, "SUP-503", 30, 250, 0.02, 100, "مخزن ومشتريات", "حجب قيمة 6 قطع او انتظار باقي التسليم", "مفوتر اكبر من مستلم"),
    ("PO-504", "مورد أ — مستلزمات (SAMPLE)", "IT-002", "قطعة", 1, 15, 620, "GRN-504", 15, "", 0, 0, 0.02, 100, "محاسب موردين", "طلب فاتورة المورد", "مستلم غير مفوتر"),
    ("PO-505", "مورد ج — إلكترونيات (SAMPLE)", "IT-007", "قطعة", 1, 40, 105, "GRN-505", 40, "SUP-505", 25, 105, 0.02, 100, "محاسب موردين", "متابعة فاتورة باقي 15 قطعة", "فاتورة جزئية"),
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
DATEFMT = 'yyyy-mm-dd'

# data row ranges (spare capacity for rollover / new rows)
ITEM_FIRST, ITEM_LAST = 4, 33
MATCH_FIRST, MATCH_LAST = 4, 23        # 30 item rows (10 seeded)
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


def build(out_path: Path) -> Path:
    wb = Workbook()

    # ---------------- شرح ----------------
    ws = wb.active
    ws.title = "شرح"
    setup(ws, "نظام التجارة والمخزون والذمم — TradeBooks", [34, 95], print_title_rows="1:1")
    lines = [
        ("الغرض", "نظام SAMPLE لشركة تجارية صغيرة: أصناف، فواتير بيع وشراء، حركة مخزون وتقييم، أعمار ذمم مدينة (AR) ودائنة (AP)، هامش ربح إجمالي، وتنبيهات إعادة طلب."),
        ("الأصفر = إدخال", "اكتب فقط في الخلايا الصفراء. الخلايا الزرقاء معادلات — لا تكتب فوقها."),
        ("تاريخ الأعمار", "غيّر خلية «كما في» في شيت (أعمار AR-AP) وستتحدث الفئات والحالات فورًا. التواريخ التجريبية مولّدة نسبيًا ليوم إنشاء الملف."),
        ("منطق المخزون", "رصيد الصنف = رصيد أول المدة + كميات الشراء − كميات البيع (SUMIFS من شيت الفواتير)."),
        ("التقييم — افتراض", "قيمة المخزون الاساسية = الرصيد × تكلفة الصنف الثابتة. شيت معاينة تكلفة يقارن FIFO والمتوسط المتحرك فقط ولا يغير اللوحة."),
        ("تكلفة البضاعة COGS", "لكل فاتورة بيع: الكمية × تكلفة الصنف. هامش الربح الإجمالي = (المبيعات − COGS) ÷ المبيعات."),
        ("الذمم", "AR = إجمالي فواتير البيع − المسدد. AP = إجمالي فواتير الشراء − المسدد. الأعمار على الرصيد المتبقي فقط حسب أيام التأخير عن الاستحقاق."),
        ("تنبيه إعادة الطلب", "يظهر عندما يكون رصيد الصنف ≤ حد إعادة الطلب."),
        ("الفحوصات", "شيت (فحوصات) يجب أن يظهر 0.00 في كل الفروق. أي رقم غير صفري يعني خطأ إدخال أو معادلة معدّلة."),
        ("الإصدار v2 — استخدام حقيقي (2026-12-26)", "المصنف يبدأ ببيانات SAMPLE خيالية للتجربة؛ لاستخدامه فعليًا امسح الصفوف الصفراء التجريبية وأدخل أصنافك وفواتيرك، أو استخدم تطبيق الويب (بداية فارغة + استيراد CSV + نسخة JSON)."),
        ("حالة المستند", "عمود (حالة المستند) في شيت الفواتير: مؤكدة تُحتسب في كل الإجماليات والمخزون والذمم؛ مسودة وملغاة محفوظة ولا تُحتسب أبدًا — تمامًا كتطبيق الويب."),
        ("اقتراح الشراء", "شيت المخزون يعرض كمية مقترحة للأصناف عند حد الطلب أو أقل (ترفع الرصيد لضعف الحد) وتكلفتها التقديرية بالتكلفة الثابتة."),
        ("بداية فترة جديدة", "انسخ الملف، حدّث أرصدة أول المدة في شيت الأصناف، وامسح صفوف الفواتير الصفراء فقط. توجد صفوف احتياطية (30 صنفًا / 60 فاتورة) بمعادلات جاهزة."),
        ("الاصدار v3 — مطابقة وتحويل وتكلفة (2026-12-27)", "شيت مطابقة ثلاثية يربط امر الشراء والاستلام وفاتورة المورد قبل السداد، بتحويل وحدة الشراء الى وحدة المخزون وسماح سعر وGRIR رقابي. السجل لا يضاعف المخزون او الذمم. شيت معاينة تكلفة يعرض FIFO والمتوسط المتحرك بفحص صفر."),
        ("حدود النموذج", "فاتورة = صنف واحد، تقييم اساسي بالتكلفة الثابتة ومعاينة FIFO ومتوسط فقط، ولا ضرائب في الحسابات. أداة متابعة لشركة صغيرة وليست بديلًا عن محاسب أو نظام متكامل، ولا تقدم إقرارات ضريبية."),
        ("المصمم", "أحمد عزت أحمد — محاسب (تقارير مالية ومطابقة إيرادات وأنظمة Excel) — القاهرة وعن بُعد. https://ahmedezzat72.github.io/"),
        ("الترخيص", "© Ahmed Ezzat — portfolio SAMPLE. بيانات خيالية بالكامل؛ أسماء الأطراف والأصناف عامة."),
    ]
    r = 3
    for k, v in lines:
        put(ws, r, 1, k, font=BOLD)
        put(ws, r, 2, v)
        ws.row_dimensions[r].height = 42
        r += 1

    # ---------------- أصناف ----------------
    ws = wb.create_sheet("أصناف")
    headers = ["كود الصنف", "اسم الصنف", "التصنيف", "وحدة المخزون", "التكلفة (ج)", "سعر البيع (ج)", "رصيد أول المدة", "حد إعادة الطلب", "وحدة الشراء", "معامل التحويل", "تكلفة وحدة الشراء (ج)"]
    setup(ws, "الأصناف", [14, 30, 18, 14, 15, 15, 16, 16, 14, 15, 18])
    note(ws, 2, "أصفر = إدخال. المعامل يعني وحدات مخزون في وحدة شراء واحدة، وتكلفة وحدة الشراء معادلة. صفوف احتياطية حتى الصف 33.", len(headers))
    for i, h in enumerate(headers, 1):
        put(ws, 3, i, h)
    style_header(ws, 3, len(headers))
    for idx in range(ITEM_FIRST, ITEM_LAST + 1):
        seed = ITEMS[idx - ITEM_FIRST] if idx - ITEM_FIRST < len(ITEMS) else None
        vals = list(seed) if seed else [None] * 10
        for col, v in enumerate(vals, 1):
            fmt = MONEY if col in (5, 6) else (QTY if col in (7, 8) else None)
            put(ws, idx, col, v, fill=YELLOW, fmt=fmt,
                align="center" if col in (1, 3, 4, 9) else "right")
        put(ws, idx, 11, f'=IF($A{idx}="","",ROUND($E{idx}*$J{idx},2))', fill=BLUE, fmt=MONEY)
    ws.freeze_panes = "A4"
    ws.auto_filter.ref = f"A3:K{ITEM_LAST}"

    # ---------------- فواتير ----------------
    ws = wb.create_sheet("فواتير")
    headers = ["رقم الفاتورة", "النوع", "الطرف (عميل/مورد)", "كود الصنف", "الكمية", "سعر الوحدة (ج)",
               "الإجمالي (ج)", "المسدد (ج)", "المتبقي (ج)", "تاريخ الفاتورة", "الاستحقاق",
               "أيام التأخير", "فئة العمر", "الحالة", "تكلفة الوحدة (ج)", "COGS (ج)", "حالة المستند"]
    setup(ws, "فواتير البيع والشراء", [14, 10, 34, 12, 10, 14, 15, 14, 14, 14, 14, 12, 14, 12, 15, 15, 15])
    note(ws, 2, "أصفر = إدخال، أزرق = معادلة. النوع: بيع أو شراء. حالة المستند: مؤكدة تُحتسب، مسودة/ملغاة لا تُحتسب. الأعمار مقارنة بتاريخ «كما في» في شيت الأعمار (B2). صفوف احتياطية حتى الصف 63.", len(headers))
    for i, h in enumerate(headers, 1):
        put(ws, 3, i, h)
    style_header(ws, 3, len(headers))
    asof = "'أعمار AR-AP'!$B$2"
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
    dv2.prompt = "مؤكدة تُحتسب؛ مسودة/ملغاة لا تُحتسب"
    ws.add_data_validation(dv2)
    dv2.add(f"Q{INV_FIRST}:Q{INV_LAST}")
    for rng in (f"E{INV_FIRST}:F{INV_LAST}", f"H{INV_FIRST}:H{INV_LAST}"):
        dvn = DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0", allow_blank=True)
        dvn.error = "القيمة يجب أن تكون صفرًا أو أكثر"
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

    # ---------------- أعمار AR-AP ----------------
    ws = wb.create_sheet("أعمار AR-AP")
    setup(ws, "أعمار الذمم المدينة والدائنة", [30, 20, 20, 20], print_title_rows="1:4")
    put(ws, 2, 1, "تاريخ الأعمار (كما في) — عدّله هنا:", font=BOLD)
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
    note(ws, 2, "كل المؤشرات معادلات حية من شيتَي الفواتير والمخزون — عدّل المدخلات الصفراء هناك فقط.", 3)
    rows = [
        ("إجمالي المبيعات (ج)", f'=SUMIFS({G},{B},"بيع",{Q},"مؤكدة")', MONEY, "مجموع إجمالي فواتير البيع"),
        ("المسدد من العملاء (ج)", f'=SUMIFS({H},{B},"بيع",{Q},"مؤكدة")', MONEY, ""),
        ("ذمم مدينة AR (ج)", f'=SUMIFS({I},{B},"بيع",{Q},"مؤكدة")', MONEY, "المبيعات − المسدد"),
        ("إجمالي المشتريات (ج)", f'=SUMIFS({G},{B},"شراء",{Q},"مؤكدة")', MONEY, "مجموع إجمالي فواتير الشراء"),
        ("المسدد للموردين (ج)", f'=SUMIFS({H},{B},"شراء",{Q},"مؤكدة")', MONEY, ""),
        ("ذمم دائنة AP (ج)", f'=SUMIFS({I},{B},"شراء",{Q},"مؤكدة")', MONEY, "المشتريات − المسدد"),
        ("تكلفة البضاعة المباعة COGS (ج)", f"=SUM({P})", MONEY, "كمية البيع × تكلفة الصنف"),
        ("مجمل الربح (ج)", "=B3-B9", MONEY, "المبيعات − COGS"),
        ("هامش الربح الإجمالي", '=IF(B3=0,0,B10/B3)', PCT, "مجمل الربح ÷ المبيعات"),
        ("قيمة المخزون بالتكلفة (ج)", f"=مخزون!I{ITEM_LAST+1}", MONEY, "من شيت المخزون"),
        ("وحدات في المخزون", f"=مخزون!G{ITEM_LAST+1}", QTY, ""),
        ("أصناف تحت حد إعادة الطلب", f'=COUNTIF(مخزون!K{ITEM_FIRST}:K{ITEM_LAST},"⚠️*")', QTY, "الرصيد ≤ حد الطلب"),
        ("عدد فواتير البيع", f'=COUNTIF({B},"بيع")', QTY, ""),
        ("عدد فواتير الشراء", f'=COUNTIF({B},"شراء")', QTY, ""),
        ("AR متأخر أكثر من 90 يوم (ج)", "='أعمار AR-AP'!B9", MONEY, "يحتاج متابعة تحصيل"),
        ("AP متأخر أكثر من 90 يوم (ج)", "='أعمار AR-AP'!C9", MONEY, "يحتاج جدولة سداد"),
        ("استثناءات مطابقة شراء", f'=COUNTIF(مطابقة!Z{MATCH_FIRST}:Z{MATCH_LAST},"استثناء*")', QTY, "احجب قبل السداد"),
        ("GRIR رقابي (ج)", f"=SUM(مطابقة!AA{MATCH_FIRST}:AA{MATCH_LAST})", MONEY, "مستلم ناقص مفوتر بسعر الامر"),
        ("محجوب من مطابقة الشراء (ج)", f"=SUM(مطابقة!AE{MATCH_FIRST}:AE{MATCH_LAST})", MONEY, "فرق سعر او كمية غير مستلمة"),
    ]
    # rows start at row 3; formulas above assume B3=sales ... keep in sync
    for j, (label, formula, fmt, hint) in enumerate(rows):
        r = 3 + j
        put(ws, r, 1, label, font=BOLD)
        put(ws, r, 2, formula, fill=BLUE, fmt=fmt, font=BOLD, align="center")
        put(ws, r, 3, hint)
        ws.row_dimensions[r].height = 24


    # ---------------- مطابقة ثلاثية ----------------
    ws = wb.create_sheet("مطابقة")
    headers = ["امر الشراء", "المورد", "كود الصنف", "وحدة الشراء", "المعامل", "كمية الامر", "سعر الامر",
               "اذن الاستلام", "مستلم", "فاتورة المورد", "مفوتر", "سعر الفاتورة", "سماح سعر", "حد سماح نقدي",
               "المسؤول", "الخطوة التالية", "سبب الاستثناء", "امر مخزون", "مستلم مخزون", "مفوتر مخزون",
               "سعر امر مخزون", "سعر فاتورة مخزون", "فرق سعر %", "فرق سعر", "سماح مسموح", "الحالة",
               "GRIR", "مستلم غير مفوتر", "مفوتر غير مستلم", "مقترح للسداد", "محجوب"]
    setup(ws, "مطابقة ثلاثية امر واستلام وفاتورة", [14, 30, 12, 13, 10, 11, 12, 14, 11, 14, 11, 13, 10, 13, 18, 30, 26] + [14] * 14)
    note(ws, 2, "اصفر = ادخال بوحدة الشراء، ازرق = تحويل وحالة وGRIR رقابي. لا يضاعف هذا الشيت المخزون او الذمم. السماح هو الاقل بين النسبة والحد النقدي عند ادخالهما.", len(headers))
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

    # ---------------- معاينة تكلفة ----------------
    # FIFO / moving COGS seed values computed from the same chronological SAMPLE
    # movements as the web preview; closing and checks remain live formulas.
    def costing_seed():
        out = {}
        for code, _name, _cat, _unit, cost, _price, opening, _reorder, _pu, _factor in ITEMS:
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
    ws = wb.create_sheet("معاينة تكلفة")
    headers = ["كود الصنف", "اسم الصنف", "الرصيد", "قيمة متاحة", "FIFO COGS", "FIFO مخزون", "فحص FIFO",
               "متوسط COGS", "متوسط مخزون", "فحص متوسط", "فرق COGS", "طبقات FIFO المتبقية"]
    setup(ws, "معاينة FIFO والمتوسط المتحرك", [14, 30, 13, 16, 16, 16, 13, 16, 16, 13, 14, 42])
    note(ws, 2, "معاينة مقارنة فقط. قيم COGS الصفراء محسوبة من حركات SAMPLE عند البناء او تنقل من معاينة الويب لبياناتك، والمخزون والفحص معادلات. لا تغير تقييم اللوحة الاساسي.", len(headers))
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

    # ---------------- فحوصات ----------------
    ws = wb.create_sheet("فحوصات")
    setup(ws, "فحوصات صفرية — الفرق يجب أن يكون 0.00", [58, 20, 30], print_title_rows="1:3")
    note(ws, 2, "أي قيمة غير 0.00 تعني خطأ. لا تعدّل هذه المعادلات.", 3)
    for i, h in enumerate(["الفحص", "الفرق", "الحالة"], 1):
        put(ws, 3, i, h)
    style_header(ws, 3, 3)
    checks = [
        ("AR + مسدد البيع − إجمالي البيع", "=لوحة!B5+لوحة!B4-لوحة!B3"),
        ("AP + مسدد الشراء − إجمالي الشراء", "=لوحة!B8+لوحة!B7-لوحة!B6"),
        ("مجموع فئات أعمار AR − إجمالي AR", "='أعمار AR-AP'!B10-لوحة!B5"),
        ("مجموع فئات أعمار AP − إجمالي AP", "='أعمار AR-AP'!C10-لوحة!B8"),
        ("مطابقة حركة المخزون: (أول+شراء−بيع) − الرصيد",
         f"=SUM(مخزون!D{ITEM_FIRST}:D{ITEM_LAST})+SUM(مخزون!E{ITEM_FIRST}:E{ITEM_LAST})"
         f"-SUM(مخزون!F{ITEM_FIRST}:F{ITEM_LAST})-SUM(مخزون!G{ITEM_FIRST}:G{ITEM_LAST})"),
        ("مجموع تقييم الأصناف − إجمالي قيمة المخزون",
         f"=SUM(مخزون!I{ITEM_FIRST}:I{ITEM_LAST})-لوحة!B12"),
        ("COGS: مجموع فواتير البيع − لوحة COGS", f"=SUM({P})-لوحة!B9"),
        ("معاينة FIFO: COGS + مخزون − قيمة متاحة", f"=SUM(معاينة_تكلفة!G{ITEM_FIRST}:G{ITEM_LAST})".replace("معاينة_تكلفة", "'معاينة تكلفة'")),
        ("معاينة متوسط: COGS + مخزون − قيمة متاحة", f"=SUM('معاينة تكلفة'!J{ITEM_FIRST}:J{ITEM_LAST})"),
    ]
    for j, (label, formula) in enumerate(checks):
        r = 4 + j
        put(ws, r, 1, label)
        put(ws, r, 2, f"=ROUND({formula[1:]},2)", fill=BLUE, fmt=MONEY, font=BOLD, align="center")
        put(ws, r, 3, f'=IF(ABS(B{r})<0.005,"✔ صفر — متطابق","✖ يوجد فرق")', fill=BLUE, align="center")
        ws.row_dimensions[r].height = 26

    wb.properties.creator = "Ahmed Ezzat Ahmed"
    wb.properties.title = "TradeBooks v3 — Trading, Inventory & AR/AP (SAMPLE seed, real-use)"
    wb.properties.description = "Fictional SAMPLE workbook: items, sales/purchase invoices, stock valuation, AR/AP aging, gross margin, reorder alerts, zero-difference checks."
    wb.active = wb["لوحة"]
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    return out_path


if __name__ == "__main__":
    default = Path(__file__).resolve().parent / "trading-inventory-erp.xlsx"
    out = Path(sys.argv[1]).expanduser() if len(sys.argv) > 1 else default
    print(f"Built {build(out)}")
