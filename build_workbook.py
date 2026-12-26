#!/usr/bin/env python3
"""Build trading-inventory-erp.xlsx — TradeBooks v2 trading / inventory / AR-AP workbook (SAMPLE seed, real-use ready).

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
    # code, name, category, unit, cost, price, opening, reorder
    ("IT-001", "ورق طباعة A4 (كرتونة)", "قرطاسية", "كرتونة", 180, 240, 120, 30),
    ("IT-002", "حبر طابعة ليزر", "إلكترونيات", "قطعة", 650, 850, 25, 30),
    ("IT-003", "كرتون تغليف متوسط", "مواد تغليف", "قطعة", 45, 70, 300, 80),
    ("IT-004", "شريط لاصق عريض", "مواد تغليف", "لفة", 28, 45, 180, 50),
    ("IT-005", "لوحة مفاتيح مكتبية", "إلكترونيات", "قطعة", 420, 590, 40, 45),
    ("IT-006", "ماوس لاسلكي", "إلكترونيات", "قطعة", 260, 380, 55, 15),
    ("IT-007", "كابل HDMI 1.5م", "إلكترونيات", "قطعة", 110, 175, 70, 20),
    ("IT-008", "دفتر ملاحظات A5", "قرطاسية", "قطعة", 35, 60, 200, 60),
    ("IT-009", "أقلام جاف (علبة 12)", "أدوات مكتبية", "علبة", 90, 140, 90, 25),
    ("IT-010", "فلاش USB 64GB", "إلكترونيات", "قطعة", 210, 320, 35, 40),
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
ITEM_FIRST, ITEM_LAST = 4, 33        # 30 item rows (10 seeded)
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
        ("التقييم — افتراض", "قيمة المخزون = الرصيد × تكلفة الصنف الثابتة في شيت الأصناف. لا يوجد متوسط متحرك ولا FIFO في هذا النموذج التعليمي."),
        ("تكلفة البضاعة COGS", "لكل فاتورة بيع: الكمية × تكلفة الصنف. هامش الربح الإجمالي = (المبيعات − COGS) ÷ المبيعات."),
        ("الذمم", "AR = إجمالي فواتير البيع − المسدد. AP = إجمالي فواتير الشراء − المسدد. الأعمار على الرصيد المتبقي فقط حسب أيام التأخير عن الاستحقاق."),
        ("تنبيه إعادة الطلب", "يظهر عندما يكون رصيد الصنف ≤ حد إعادة الطلب."),
        ("الفحوصات", "شيت (فحوصات) يجب أن يظهر 0.00 في كل الفروق. أي رقم غير صفري يعني خطأ إدخال أو معادلة معدّلة."),
        ("الإصدار v2 — استخدام حقيقي (2026-12-26)", "المصنف يبدأ ببيانات SAMPLE خيالية للتجربة؛ لاستخدامه فعليًا امسح الصفوف الصفراء التجريبية وأدخل أصنافك وفواتيرك، أو استخدم تطبيق الويب (بداية فارغة + استيراد CSV + نسخة JSON)."),
        ("حالة المستند", "عمود (حالة المستند) في شيت الفواتير: مؤكدة تُحتسب في كل الإجماليات والمخزون والذمم؛ مسودة وملغاة محفوظة ولا تُحتسب أبدًا — تمامًا كتطبيق الويب."),
        ("اقتراح الشراء", "شيت المخزون يعرض كمية مقترحة للأصناف عند حد الطلب أو أقل (ترفع الرصيد لضعف الحد) وتكلفتها التقديرية بالتكلفة الثابتة."),
        ("بداية فترة جديدة", "انسخ الملف، حدّث أرصدة أول المدة في شيت الأصناف، وامسح صفوف الفواتير الصفراء فقط. توجد صفوف احتياطية (30 صنفًا / 60 فاتورة) بمعادلات جاهزة."),
        ("حدود النموذج", "فاتورة = صنف واحد، تقييم بالتكلفة الثابتة بلا متوسط متحرك أو FIFO، ولا ضرائب في الحسابات. أداة متابعة لشركة صغيرة وليست بديلًا عن محاسب أو نظام متكامل، ولا تقدم إقرارات ضريبية."),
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
    headers = ["كود الصنف", "اسم الصنف", "التصنيف", "الوحدة", "التكلفة (ج)", "سعر البيع (ج)", "رصيد أول المدة", "حد إعادة الطلب"]
    setup(ws, "الأصناف", [14, 30, 18, 12, 15, 15, 16, 16])
    note(ws, 2, "أصفر = إدخال. التكلفة هنا هي أساس تقييم المخزون وCOGS. صفوف احتياطية حتى الصف 33.", len(headers))
    for i, h in enumerate(headers, 1):
        put(ws, 3, i, h)
    style_header(ws, 3, len(headers))
    for idx in range(ITEM_FIRST, ITEM_LAST + 1):
        seed = ITEMS[idx - ITEM_FIRST] if idx - ITEM_FIRST < len(ITEMS) else None
        vals = list(seed) if seed else [None] * 8
        for col, v in enumerate(vals, 1):
            fmt = MONEY if col in (5, 6) else (QTY if col in (7, 8) else None)
            put(ws, idx, col, v, fill=YELLOW, fmt=fmt,
                align="center" if col in (1, 3, 4) else "right")
    ws.freeze_panes = "A4"
    ws.auto_filter.ref = f"A3:H{ITEM_LAST}"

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
    ]
    # rows start at row 3; formulas above assume B3=sales ... keep in sync
    for j, (label, formula, fmt, hint) in enumerate(rows):
        r = 3 + j
        put(ws, r, 1, label, font=BOLD)
        put(ws, r, 2, formula, fill=BLUE, fmt=fmt, font=BOLD, align="center")
        put(ws, r, 3, hint)
        ws.row_dimensions[r].height = 24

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
    ]
    for j, (label, formula) in enumerate(checks):
        r = 4 + j
        put(ws, r, 1, label)
        put(ws, r, 2, f"=ROUND({formula[1:]},2)", fill=BLUE, fmt=MONEY, font=BOLD, align="center")
        put(ws, r, 3, f'=IF(ABS(B{r})<0.005,"✔ صفر — متطابق","✖ يوجد فرق")', fill=BLUE, align="center")
        ws.row_dimensions[r].height = 26

    wb.properties.creator = "Ahmed Ezzat Ahmed"
    wb.properties.title = "TradeBooks v2 — Trading, Inventory & AR/AP (SAMPLE seed, real-use)"
    wb.properties.description = "Fictional SAMPLE workbook: items, sales/purchase invoices, stock valuation, AR/AP aging, gross margin, reorder alerts, zero-difference checks."
    wb.active = wb["لوحة"]
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    return out_path


if __name__ == "__main__":
    default = Path(__file__).resolve().parent / "trading-inventory-erp.xlsx"
    out = Path(sys.argv[1]).expanduser() if len(sys.argv) > 1 else default
    print(f"Built {build(out)}")
