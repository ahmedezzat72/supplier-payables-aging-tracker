#!/usr/bin/env python3
"""Build the Supplier Payables Aging Tracker workbook (SAMPLE data only).

Usage:
    python3 build_workbook.py [output.xlsx]

Default output: supplier-payables-aging-tracker.xlsx next to this script.
Only dependency: openpyxl.
"""
from __future__ import annotations

import sys
from datetime import date, timedelta
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import CellIsRule, DataBarRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

TEAL = "062E2B"
TEAL2 = "0C5A52"
BRASS = "C9A24B"
IVORY = "F7F2E7"
CARD = "FFFDF7"
YELLOW = "FFF3B0"   # input cells
BLUE = "DCEEFF"     # formula cells
RED_BG = "FDECEC"
GREEN_BG = "E7F6EC"
THIN = Side(style="thin", color="DDD3BA")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
TITLE_FONT = Font(name="Calibri", size=18, bold=True, color="FFFFFF")
HEAD_FONT = Font(name="Calibri", size=11, bold=True, color="F3E7C8")
BODY_FONT = Font(name="Calibri", size=11, color="1C2420")
BOLD_FONT = Font(name="Calibri", size=11, bold=True, color="1C2420")
MONEY = '#,##0.00'
DATE_FMT = 'dd/mm/yyyy'
PCT_FMT = '0.00%'

# (supplier, invoice_no, invoice_offset, due_offset, amount, paid, withholding_rate, notes, hold_reason, planned_offset)
# v2 (2026-12-26): hold/dispute reason + planned payment date + payment-run flag
SAMPLE = [
    ("شركة النور للتوريدات (SAMPLE)", "SMP-1001", -105, -75, 85000, 20000, 0.01, "SAMPLE — متأخرة 61–90", "بدون حجز", 2),
    ("مؤسسة الأفق للمواد (SAMPLE)", "SMP-1002", -75, -45, 42000, 0, 0.01, "SAMPLE — متأخرة 31–60", "مستندات ناقصة", 10),
    ("شركة الريان للتغليف (SAMPLE)", "SMP-1003", -45, -15, 26500, 5000, 0.00, "SAMPLE — متأخرة 1–30، سداد جزئي", "فرق سعر", None),
    ("مكتب السلام للخدمات (SAMPLE)", "SMP-1004", -32, -2, 12000, 0, 0.05, "SAMPLE — متأخرة يومين", "بدون حجز", None),
    ("شركة النور للتوريدات (SAMPLE)", "SMP-1005", -27, 3, 64000, 0, 0.01, "SAMPLE — تستحق خلال 3 أيام، مبلغ كبير", "بدون حجز", 3),
    ("مؤسسة الأفق للمواد (SAMPLE)", "SMP-1006", -24, 6, 18750, 0, 0.00, "SAMPLE — تستحق خلال 6 أيام", "بدون حجز", 6),
    ("شركة الريان للتغليف (SAMPLE)", "SMP-1007", -10, 20, 33100, 0, 0.01, "SAMPLE — غير مستحقة بعد", "بدون حجز", None),
    ("مكتب السلام للخدمات (SAMPLE)", "SMP-1008", -40, -10, 20000, 19000, 0.05, "SAMPLE — مسددة كليا بعد الاستقطاع", "بدون حجز", None),
    ("شركة البيان للتوريدات (SAMPLE)", "SMP-1009", -130, -100, 54000, 10000, 0.01, "SAMPLE — متأخرة أكثر من 90", "بانتظار اعتماد", None),
]

FIRST_ROW, LAST_ROW = 4, 33          # data rows on إدخال (spare capacity included)
TOTAL_ROW = LAST_ROW + 1             # 34
HEADERS = ["المورد", "رقم الفاتورة", "تاريخ الفاتورة", "تاريخ الاستحقاق", "مبلغ الفاتورة",
           "المبلغ المسدد", "نسبة الاستقطاع", "قيمة الاستقطاع", "الصافي المستحق",
           "أيام التأخير", "فئة التأخير", "أولوية السداد", "الحالة", "ملاحظات", "سبب الحجز / النزاع", "تاريخ السداد المخطط", "ضمن خطة سداد 7 أيام", "خصم تعجيل %", "ينتهي الخصم في", "خصم مأخوذ", "خصم متاح",
           "رقم أمر الشراء", "رقم إذن الاستلام", "الكمية المطلوبة", "الكمية المستلمة", "الكمية المفوترة",
           "سعر وحدة أمر الشراء", "سعر وحدة الفاتورة", "المطابقة الثلاثية", "فرق الكمية", "فرق السعر %", "فرق السعر مبلغ"]
WIDTHS = [30, 15, 15, 16, 16, 15, 14, 16, 17, 13, 15, 14, 16, 34, 20, 18, 20, 14, 16, 14, 14,
          16, 16, 14, 14, 14, 17, 17, 18, 12, 12, 15]
# v5 SAMPLE three-way data by invoice no (money totals unchanged; SMP-1007 mismatch)
MATCH_SAMPLE = {
    "SMP-1001": ("PO-SAMPLE-1", "GRN-SAMPLE-1", 100, 100, 100, 850, 850),
    "SMP-1005": ("PO-SAMPLE-5", "GRN-SAMPLE-5", 80, 80, 80, 800, 800),
    "SMP-1006": ("PO-SAMPLE-6", "GRN-SAMPLE-6", 25, 25, 25, 750, 750),
    "SMP-1007": ("PO-SAMPLE-7", "GRN-SAMPLE-7", 50, 40, 50, 662, 662),
}


def style_title(ws, cell_range, text):
    ws.merge_cells(cell_range)
    c = ws[cell_range.split(":")[0]]
    c.value = text
    c.font = TITLE_FONT
    c.fill = PatternFill("solid", fgColor=TEAL)
    c.alignment = Alignment(horizontal="right", vertical="center")
    ws.row_dimensions[c.row].height = 34


def header_row(ws, row, values, widths=None):
    for col, value in enumerate(values, start=1):
        c = ws.cell(row=row, column=col, value=value)
        c.font = HEAD_FONT
        c.fill = PatternFill("solid", fgColor=TEAL)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BORDER
    ws.row_dimensions[row].height = 30
    if widths:
        for col, w in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(col)].width = w


def setup_sheet(ws, landscape=True, fit_w=1, fit_h=0):
    ws.sheet_view.rightToLeft = True
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "landscape" if landscape else "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = fit_w
    ws.page_setup.fitToHeight = fit_h
    ws.page_margins.left = ws.page_margins.right = 0.35
    ws.page_margins.top = ws.page_margins.bottom = 0.45
    ws.oddHeader.center.text = "متابعة أعمار مستحقات الموردين — SAMPLE"
    ws.oddFooter.center.text = "صفحة &P من &N"
    ws.sheet_properties.pageSetUpPr.fitToPage = True


def build(output: Path) -> Path:
    today = date.today()
    wb = Workbook()

    # ---------- شرح ----------
    ws = wb.active
    ws.title = "Home"
    setup_sheet(ws, landscape=False)
    ws.column_dimensions["A"].width = 28
    ws.column_dimensions["B"].width = 95
    style_title(ws, "A1:B1", "متابعة مستحقات الموردين الإصدار 5 — SAMPLE")
    lines = [
        ("الهدف", "متابعة فواتير الموردين: الاستقطاع، الصافي، الأعمار، الأولوية، الحجز، خطة السداد، الدفعات المقدمة واعتماد الدفع وخصم التعجيل. الإصدار 5 — 29/12/2026: مطابقة ثلاثية ومخاطر تكرار وبنود تسوية كشف المورد."),
        ("الحجز وخطة السداد", "عمود «سبب الحجز / النزاع» قائمة اختيار؛ الفاتورة المحجوزة لا تدخل خطة السداد. «ضمن خطة سداد 7 أيام» = الصافي إذا كانت مفتوحة وغير محجوزة وتاريخها المخطط من «حتى تاريخ» وحتى 7 أيام بعده، وإلا صفر."),
        ("البيانات", "كل البيانات هنا تجريبية (SAMPLE) بأسماء ومبالغ افتراضية، ولا تمثل أي شركة أو مورد حقيقي."),
        ("الألوان", "الأصفر = إدخال يدوي. الأزرق = معادلات محسوبة، لا تكتب فوقها."),
        ("أين أدخل؟", "في شيت «إدخال» فقط: المورد، رقم الفاتورة، التاريخان، المبلغ، المسدد، نسبة الاستقطاع، الملاحظات. وعدل «حتى تاريخ» في الخلية B2. التواريخ تظهر بصيغة يوم/شهر/سنة مثل 31/12/2026."),
        ("المعادلة الأساسية", "قيمة الاستقطاع = مبلغ الفاتورة × نسبة الاستقطاع. الصافي المستحق = المبلغ − الاستقطاع − المسدد − الخصم المأخوذ."),
        ("فئات التأخير", "غير مستحقة بعد / 1–30 / 31–60 / 61–90 / أكثر من 90 يوم تأخير (للفواتير المفتوحة فقط)."),
        ("أولوية السداد", "عاجلة: متأخرة أكثر من 30 يوما، أو تستحق خلال 3 أيام وصافيها 50,000 أو أكثر. متوسطة: متأخرة 1–30 يوما أو تستحق خلال 7 أيام. عادية: ما عدا ذلك."),
        ("لوحة المؤشرات", "شيت «لوحة المؤشرات» يعرض KPIs ورسم فئات التأخير، ويتحدث تلقائيا من شيت الإدخال."),
        ("التقرير والفحوصات", "شيت «تقرير» للملخصات، وشيت «فحوصات» يجب أن تكون كل فروقه صفرا."),
        ("عن المشروع", "مشروع محفظة/تعلم — أحمد عزت أحمد (Ahmed Ezzat Ahmed)، محاسب: تقارير مالية وP&L وتسوية إيرادات، Microsoft 365 Excel."),
    ]
    r = 3
    for key, text in lines:
        a = ws.cell(row=r, column=1, value=key)
        a.font = BOLD_FONT
        a.fill = PatternFill("solid", fgColor="E9EFE6")
        a.alignment = Alignment(vertical="center", wrap_text=True)
        a.border = BORDER
        b = ws.cell(row=r, column=2, value=text)
        b.font = BODY_FONT
        b.alignment = Alignment(vertical="center", wrap_text=True)
        b.border = BORDER
        ws.row_dimensions[r].height = 34
        r += 1
    ws.print_title_rows = "1:1"

    # ---------- إدخال ----------
    inp = wb.create_sheet("إدخال")
    setup_sheet(inp)
    style_title(inp, "A1:AF1", "إدخال فواتير الموردين — SAMPLE (الأصفر إدخال، الأزرق معادلات)")
    inp["A2"] = "حتى تاريخ (تاريخ الحساب):"
    inp["A2"].font = BOLD_FONT
    inp["B2"] = today
    inp["B2"].number_format = DATE_FMT
    inp["B2"].fill = PatternFill("solid", fgColor=YELLOW)
    inp["B2"].border = BORDER
    inp["C2"] = "غير هذا التاريخ لتحديث أيام التأخير والفئات والأولويات."
    inp["C2"].font = Font(name="Calibri", size=10, italic=True, color="64706A")
    inp.merge_cells("C2:H2")
    header_row(inp, 3, HEADERS, WIDTHS)

    yellow = PatternFill("solid", fgColor=YELLOW)
    blue = PatternFill("solid", fgColor=BLUE)
    for row in range(FIRST_ROW, LAST_ROW + 1):
        sample = SAMPLE[row - FIRST_ROW] if row - FIRST_ROW < len(SAMPLE) else None
        values = [None] * 32
        if sample:
            sup, no, io, do, amt, paid, rate, notes, hold, planned = sample
            values = [sup, no, today + timedelta(days=io), today + timedelta(days=do),
                      amt, paid, rate, None, None, None, None, None, None, notes, hold,
                      (today + timedelta(days=planned)) if planned is not None else None, None, (0.02 if no=="SMP-1006" else 0), (today+timedelta(days=5) if no=="SMP-1006" else None), 0, None,
                      *(MATCH_SAMPLE.get(no, (None,) * 7)), None, None, None, None]
        formulas = {
            8: f'=IF(A{row}="","",ROUND(E{row}*G{row},2))',
            9: f'=IF(A{row}="","",E{row}-H{row}-F{row}-T{row})',
            10: f'=IF(A{row}="","",IF(I{row}<=0,0,$B$2-D{row}))',
            11: (f'=IF(A{row}="","",IF(I{row}<=0,"مسددة",IF(J{row}<=0,"غير مستحقة",'
                 f'IF(J{row}<=30,"1-30",IF(J{row}<=60,"31-60",IF(J{row}<=90,"61-90","90+"))))))'),
            12: (f'=IF(A{row}="","",IF(I{row}<=0,"—",IF(OR(J{row}>30,AND(J{row}>=-3,J{row}<=0,I{row}>=50000)),'
                 f'"عاجلة",IF(OR(AND(J{row}>=1,J{row}<=30),AND(J{row}>=-7,J{row}<=0)),"متوسطة","عادية"))))'),
            13: (f'=IF(A{row}="","",IF(I{row}<=0,"مسددة كليا",IF(J{row}>0,"متأخرة",'
                 f'IF(F{row}>0,"مسددة جزئيا",IF(J{row}>=-7,"مستحقة قريبا","مفتوحة")))))'),
            17: (f'=IF(A{row}="","",IF(AND(I{row}>0,OR(O{row}="",O{row}="بدون حجز"),AC{row}<>"تحتاج مراجعة",'
                 f'P{row}<>"",P{row}>=$B$2,P{row}<=$B$2+7),I{row},0))'),
            21: (f'=IF(A{row}="","",IF(AND(I{row}>0,R{row}>0,S{row}<>"",S{row}>=$B$2,OR(O{row}="",O{row}="بدون حجز")),ROUND(I{row}*R{row},2),0))'),
            29: (f'=IF(A{row}="","",IF(AND(V{row}="",W{row}="",X{row}="",Y{row}="",Z{row}="",AA{row}="",AB{row}=""),"غير مفحوصة",'
                 f'IF(OR(V{row}="",W{row}="",AND(Y{row}="",Z{row}<>""),AND(Y{row}<>"",Z{row}=""),AND(AA{row}="",AB{row}<>""),AND(AA{row}<>"",AB{row}=""),'
                 f'AND(Y{row}<>"",Z{row}<>"",Z{row}>Y{row}),'
                 f'AND(AA{row}<>"",AB{row}<>"",AA{row}>0,ABS(AB{row}-AA{row})/AA{row}>0.01)),"تحتاج مراجعة","مطابقة")))'),
            30: f'=IF(A{row}="","",IF(AND(Y{row}<>"",Z{row}<>""),MAX(0,Z{row}-Y{row}),0))',
            31: f'=IF(A{row}="","",IF(AND(AA{row}<>"",AB{row}<>"",AA{row}>0),ABS(AB{row}-AA{row})/AA{row},0))',
            32: f'=IF(A{row}="","",IF(AND(AA{row}<>"",AB{row}<>""),(AB{row}-AA{row})*IF(Z{row}="",1,Z{row}),0))',
        }
        for col in range(1, 33):
            c = inp.cell(row=row, column=col)
            c.font = BODY_FONT
            c.border = BORDER
            c.alignment = Alignment(vertical="center", wrap_text=(col in (1, 14, 15)))
            if col in formulas:
                c.value = formulas[col]
                c.fill = blue
            else:
                c.value = values[col - 1]
                c.fill = yellow
            if col in (3, 4, 16, 19):
                c.number_format = DATE_FMT
            elif col in (5, 6, 8, 9, 17, 20, 21, 27, 28, 32):
                c.number_format = MONEY
            elif col in (7, 18, 31):
                c.number_format = PCT_FMT
            elif col in (10, 24, 25, 26, 30):
                c.number_format = '0'

    inp.cell(row=TOTAL_ROW, column=1, value="الإجمالي").font = BOLD_FONT
    for col in (5, 6, 8, 9, 17, 20, 21):
        letter = get_column_letter(col)
        c = inp.cell(row=TOTAL_ROW, column=col,
                     value=f"=SUM({letter}{FIRST_ROW}:{letter}{LAST_ROW})")
        c.number_format = MONEY
        c.font = BOLD_FONT
        c.fill = PatternFill("solid", fgColor="E9EFE6")
        c.border = BORDER
    for col in range(1, 33):
        c = inp.cell(row=TOTAL_ROW, column=col)
        c.border = BORDER
        if c.fill == PatternFill():
            c.fill = PatternFill("solid", fgColor="E9EFE6")

    inp.freeze_panes = "A4"
    inp.auto_filter.ref = f"A3:AF{LAST_ROW}"
    inp.print_title_rows = "1:3"
    inp.sheet_properties.pageSetUpPr.fitToPage = True
    dv_amount = DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0",
                               allow_blank=True, showErrorMessage=True,
                               errorTitle="قيمة غير صالحة", error="أدخل مبلغا صفرا أو أكبر.")
    inp.add_data_validation(dv_amount)
    dv_amount.add(f"E{FIRST_ROW}:F{LAST_ROW}")
    dv_amount.add(f"X{FIRST_ROW}:AB{LAST_ROW}")
    dv_rate = DataValidation(type="decimal", operator="between", formula1="0", formula2="1",
                             allow_blank=True, showErrorMessage=True,
                             errorTitle="نسبة غير صالحة", error="أدخل نسبة الاستقطاع بين 0% و100%.")
    inp.add_data_validation(dv_rate)
    dv_rate.add(f"G{FIRST_ROW}:G{LAST_ROW}"); dv_rate.add(f"R{FIRST_ROW}:R{LAST_ROW}")
    dv_hold = DataValidation(type="list", allow_blank=True, showErrorMessage=True,
                             formula1='"بدون حجز,فرق سعر,فرق كمية / استلام,مستندات ناقصة,جودة / مرتجع,بانتظار اعتماد,سبب آخر"',
                             errorTitle="سبب غير صالح", error="اختر سبب حجز من القائمة.")
    inp.add_data_validation(dv_hold)
    dv_hold.add(f"O{FIRST_ROW}:O{LAST_ROW}")
    inp.conditional_formatting.add(
        f"J{FIRST_ROW}:J{LAST_ROW}",
        CellIsRule(operator="greaterThan", formula=["30"],
                   fill=PatternFill("solid", fgColor=RED_BG),
                   font=Font(color="9B2226", bold=True)))
    inp.conditional_formatting.add(
        f"AC{FIRST_ROW}:AC{LAST_ROW}",
        CellIsRule(operator="equal", formula=['"تحتاج مراجعة"'],
                   fill=PatternFill("solid", fgColor="FDF3E0"),
                   font=Font(color="9A6206", bold=True)))
    inp.conditional_formatting.add(
        f"I{FIRST_ROW}:I{LAST_ROW}",
        DataBarRule(start_type="num", start_value=0, end_type="num", end_value=65000,
                    color=TEAL2))

    rng = lambda col: f"'إدخال'!${col}${FIRST_ROW}:${col}${LAST_ROW}"  # noqa: E731

    # ---------- تقرير ----------
    rep = wb.create_sheet("تقرير")
    setup_sheet(rep, landscape=False)
    rep.column_dimensions["A"].width = 42
    rep.column_dimensions["B"].width = 22
    rep.column_dimensions["C"].width = 18
    style_title(rep, "A1:C1", "تقرير أعمار مستحقات الموردين — SAMPLE")
    header_row(rep, 2, ["المؤشر", "القيمة", "العدد"])
    kpis = [
        ("إجمالي الصافي المستحق (المفتوح)", f"=SUMIF({rng('I')},\">0\")", f"=COUNTIF({rng('I')},\">0\")"),
        ("المبلغ المتأخر", f"=SUMIFS({rng('I')},{rng('I')},\">0\",{rng('J')},\">0\")",
         f"=COUNTIFS({rng('I')},\">0\",{rng('J')},\">0\")"),
        ("يستحق خلال 7 أيام", f"=SUMIFS({rng('I')},{rng('I')},\">0\",{rng('J')},\">=-7\",{rng('J')},\"<=0\")",
         f"=COUNTIFS({rng('I')},\">0\",{rng('J')},\">=-7\",{rng('J')},\"<=0\")"),
        ("فواتير مفتوحة", f"=SUMIF({rng('I')},\">0\")", f"=COUNTIF({rng('I')},\">0\")"),
        ("محجوزة / متنازع عليها",
         f"=SUMIFS({rng('I')},{rng('I')},\">0\",{rng('O')},\"<>\",{rng('O')},\"<>بدون حجز\")",
         f"=COUNTIFS({rng('I')},\">0\",{rng('O')},\"<>\",{rng('O')},\"<>بدون حجز\")"),
        ("خطة سداد 7 أيام (مخططة وغير محجوزة)", f"=SUM({rng('Q')})", f"=COUNTIF({rng('Q')},\">0\")"),
        ("خصم تعجيل متاح", f"=SUM({rng('U')})", f"=COUNTIF({rng('U')},\">0\")"),
        ("دفعات مقدمة غير مخصصة", "='الدفعات ومقترحات الدفع'!B3", "='الدفعات ومقترحات الدفع'!B4"),
        ("مقترحات بانتظار الاعتماد", "='الدفعات ومقترحات الدفع'!B5", "='الدفعات ومقترحات الدفع'!B6"),
        ("مطابقة ثلاثية تحتاج مراجعة",
         f"=SUMIFS({rng('I')},{rng('I')},\">0\",{rng('AC')},\"تحتاج مراجعة\")",
         f"=COUNTIFS({rng('I')},\">0\",{rng('AC')},\"تحتاج مراجعة\")"),
        ("فواتير عليها علم خطر تكرار", "='مخاطر التكرار'!B3", "='مخاطر التكرار'!B4"),
    ]
    r = 3
    for label, amount_f, count_f in kpis:
        rep.cell(row=r, column=1, value=label).font = BODY_FONT
        b = rep.cell(row=r, column=2, value=amount_f)
        b.number_format = MONEY
        b.fill = blue
        c = rep.cell(row=r, column=3, value=count_f)
        c.number_format = '0'
        c.fill = blue
        for col in range(1, 4):
            rep.cell(row=r, column=col).border = BORDER
        r += 1

    r += 1  # blank row 7 -> bucket header row 8
    bucket_header_row = r
    header_row(rep, r, ["فئة التأخير", "الصافي المستحق", "عدد الفواتير"])
    buckets = [("غير مستحقة بعد", "غير مستحقة"), ("متأخرة 1–30 يوم", "1-30"),
               ("متأخرة 31–60 يوم", "31-60"), ("متأخرة 61–90 يوم", "61-90"),
               ("متأخرة أكثر من 90 يوم", "90+")]
    bucket_first = r + 1
    for label, key in buckets:
        r += 1
        rep.cell(row=r, column=1, value=label).font = BODY_FONT
        b = rep.cell(row=r, column=2,
                     value=f"=SUMIFS({rng('I')},{rng('I')},\">0\",{rng('K')},\"{key}\")")
        b.number_format = MONEY
        b.fill = blue
        c = rep.cell(row=r, column=3,
                     value=f"=COUNTIFS({rng('I')},\">0\",{rng('K')},\"{key}\")")
        c.number_format = '0'
        c.fill = blue
        for col in range(1, 4):
            rep.cell(row=r, column=col).border = BORDER
    bucket_last = r

    r += 2
    header_row(rep, r, ["أولوية السداد", "الصافي المستحق", "عدد الفواتير"])
    priority_first = r + 1
    for label in ("عاجلة", "متوسطة", "عادية"):
        r += 1
        rep.cell(row=r, column=1, value=label).font = BODY_FONT
        b = rep.cell(row=r, column=2,
                     value=f"=SUMIFS({rng('I')},{rng('I')},\">0\",{rng('L')},\"{label}\")")
        b.number_format = MONEY
        b.fill = blue
        c = rep.cell(row=r, column=3,
                     value=f"=COUNTIFS({rng('I')},\">0\",{rng('L')},\"{label}\")")
        c.number_format = '0'
        c.fill = blue
        for col in range(1, 4):
            rep.cell(row=r, column=col).border = BORDER
    priority_last = r
    rep.freeze_panes = "A3"
    rep.print_title_rows = "1:2"

    # ---------- لوحة المؤشرات (dashboard) ----------
    dash = wb.create_sheet("لوحة المؤشرات", 1)  # after شرح
    setup_sheet(dash)
    for col, w in zip("ABCDEFGH", [24, 22, 24, 22, 24, 22, 24, 22]):
        dash.column_dimensions[col].width = w
    style_title(dash, "A1:H1", "لوحة مؤشرات مستحقات الموردين — SAMPLE")
    dash.merge_cells("A2:H2")
    dash["A2"] = "تتحدث تلقائيا من شيت «إدخال» (حتى تاريخ في إدخال!B2). الأصفر إدخال، الأزرق معادلات."
    dash["A2"].font = Font(name="Calibri", size=10, italic=True, color="64706A")
    cards = [
        ("إجمالي الصافي المستحق", "='تقرير'!B3", MONEY),
        ("المبلغ المتأخر", "='تقرير'!B4", MONEY),
        ("يستحق خلال 7 أيام", "='تقرير'!B5", MONEY),
        ("فواتير مفتوحة", "='تقرير'!C6", '0'),
    ]
    for i, (label, formula, fmt) in enumerate(cards):
        col = i * 2 + 1
        l1, l2 = get_column_letter(col), get_column_letter(col + 1)
        dash.merge_cells(f"{l1}4:{l2}4")
        dash.merge_cells(f"{l1}5:{l2}5")
        lab = dash[f"{l1}4"]
        lab.value = label
        lab.font = Font(name="Calibri", size=11, bold=True, color="F3E7C8")
        lab.fill = PatternFill("solid", fgColor=TEAL)
        lab.alignment = Alignment(horizontal="center", vertical="center")
        val = dash[f"{l1}5"]
        val.value = formula
        val.number_format = fmt
        val.font = Font(name="Calibri", size=20, bold=True, color=TEAL)
        val.fill = PatternFill("solid", fgColor=CARD)
        val.alignment = Alignment(horizontal="center", vertical="center")
        val.border = Border(left=THIN, right=THIN, top=Side(style="medium", color=BRASS), bottom=THIN)
    dash.row_dimensions[4].height = 26
    dash.row_dimensions[5].height = 38

    chart = BarChart()
    chart.type = "col"
    chart.title = "الصافي المستحق حسب فئة التأخير (SAMPLE)"
    chart.y_axis.title = "الصافي المستحق"
    chart.x_axis.title = "فئة التأخير"
    chart.legend = None
    chart.height = 8.5
    chart.width = 17
    data = Reference(rep, min_col=2, min_row=bucket_header_row, max_row=bucket_last)
    cats = Reference(rep, min_col=1, min_row=bucket_first, max_row=bucket_last)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    chart.shape = 4
    dash.add_chart(chart, "A7")

    chart2 = BarChart()
    chart2.type = "bar"
    chart2.title = "الصافي المستحق حسب أولوية السداد (SAMPLE)"
    chart2.legend = None
    chart2.height = 6
    chart2.width = 15
    data2 = Reference(rep, min_col=2, min_row=priority_first - 1, max_row=priority_last)
    cats2 = Reference(rep, min_col=1, min_row=priority_first, max_row=priority_last)
    chart2.add_data(data2, titles_from_data=True)
    chart2.set_categories(cats2)
    dash.add_chart(chart2, "A24")
    dash.sheet_properties.pageSetUpPr.fitToPage = True
    dash.print_title_rows = "1:2"


    # ---------- الدفعات ومقترحات الدفع ----------
    pay = wb.create_sheet("الدفعات ومقترحات الدفع")
    setup_sheet(pay)
    style_title(pay, "A1:I1", "الدفعات المقدمة وتخصيصها واعتماد الدفع — SAMPLE")
    pay["A2"]="ملخص"; pay["A2"].font=BOLD_FONT
    summary=[("دفعات مقدمة غير مخصصة","=SUM(F8:F17)"),("عدد دفعات بها رصيد","=COUNTIF(F8:F17,\">0\")"),("مقترحات بانتظار الاعتماد نقدا","=SUMIFS(C21:C30,H21:H30,\"بانتظار الاعتماد\")"),("عدد مقترحات بانتظار الاعتماد","=COUNTIF(H21:H30,\"بانتظار الاعتماد\")")]
    for i,(lab,f) in enumerate(summary):
        r=3+i; pay.cell(row=r,column=1,value=lab).font=BODY_FONT
        c=pay.cell(row=r,column=2,value=f); c.fill=blue; c.border=BORDER; c.number_format=MONEY if i%2==0 else '0'
    header_row(pay,7,["المورد","تاريخ الدفعة","مبلغ الدفعة المقدمة","المخصص","المرجع / الطريقة","غير المخصص","الحالة","ملاحظة",""],[32,16,20,16,24,18,18,28,10])
    adv_rows=[(SAMPLE[0][0],today-timedelta(days=5),10000,0,"SAMPLE-ADV-1 تحويل"),(SAMPLE[1][0],today-timedelta(days=2),5000,2000,"SAMPLE-ADV-2 تحويل")]
    for row in range(8,18):
        vals=adv_rows[row-8] if row-8<len(adv_rows) else (None,None,None,None,None)
        for col in range(1,9):
            c=pay.cell(row=row,column=col); c.font=BODY_FONT; c.border=BORDER
            if col<=5:c.value=vals[col-1];c.fill=yellow
            elif col==6:c.value=f'=IF(A{row}="","",C{row}-D{row})';c.fill=blue;c.number_format=MONEY
            elif col==7:c.value=f'=IF(A{row}="","",IF(F{row}<=0,"مخصصة بالكامل",IF(D{row}>0,"مخصصة جزئيا","غير مخصصة")))';c.fill=blue
            else:c.value="خصم من صافي فواتير نفس المورد عند التخصيص" if row==8 else None;c.fill=yellow
        pay.cell(row=row,column=2).number_format=DATE_FMT
        pay.cell(row=row,column=3).number_format=MONEY; pay.cell(row=row,column=4).number_format=MONEY
    header_row(pay,20,["المورد","تاريخ الدفع","النقد","خصم تعجيل","الاجمالي الموزع","المعد","المعتمد","الحالة","سبب الرفض / المرجع"],[32,16,16,16,18,18,18,20,30])
    prop_rows=[(SAMPLE[1][0],today+timedelta(days=6),18000,0,"معد SAMPLE","","بانتظار الاعتماد","SAMPLE-PAY-1"),(SAMPLE[5][0],today+timedelta(days=5),18375,375,"معد SAMPLE","معتمد SAMPLE","معتمد","SAMPLE-PAY-2")]
    for row in range(21,31):
        vals=prop_rows[row-21] if row-21<len(prop_rows) else (None,)*8
        raw=[vals[0],vals[1],vals[2],vals[3],None,vals[4],vals[5],vals[6],vals[7]]
        for col in range(1,10):
            c=pay.cell(row=row,column=col);c.font=BODY_FONT;c.border=BORDER
            if col==5:c.value=f'=IF(A{row}="","",C{row}+D{row})';c.fill=blue;c.number_format=MONEY
            else:c.value=raw[col-1];c.fill=yellow
        pay.cell(row=row,column=2).number_format=DATE_FMT;pay.cell(row=row,column=3).number_format=MONEY;pay.cell(row=row,column=4).number_format=MONEY
    dv_status=DataValidation(type="list",allow_blank=True,showErrorMessage=True,formula1='"بانتظار الاعتماد,معتمد,مرفوض,منفذ"',errorTitle="حالة غير صالحة",error="اختر حالة من القائمة.")
    pay.add_data_validation(dv_status);dv_status.add("H21:H30")
    pay.freeze_panes="A8";pay.print_title_rows="1:7"

    # ---------- مخاطر التكرار ----------
    dup = wb.create_sheet("مخاطر التكرار")
    setup_sheet(dup)
    style_title(dup, "A1:H1", "مخاطر تكرار الفواتير — فحص تنبيهي SAMPLE")
    dup["A2"] = "لا حذف ولا حظر تلقائي. العلم يعني راجع أصل الفاتورة قبل السداد."
    dup["A2"].font = Font(name="Calibri", size=10, italic=True, color="64706A")
    dup.merge_cells("A2:H2")
    dup["A3"] = "مبلغ الفواتير المميزة بوضوح (مفتوحة)"; dup["A3"].font = BOLD_FONT
    dup["A4"] = "عدد الفواتير المميزة بوضوح"; dup["A4"].font = BOLD_FONT
    for rr in (3, 4):
        dup.cell(row=rr, column=2).fill = blue
        dup.cell(row=rr, column=2).border = BORDER
    dup["B3"].number_format = MONEY
    headers_dup = ["المورد", "رقم الفاتورة", "الرقم الموحد", "نفس المورد والرقم", "نفس المورد والمبلغ", "نفس الرقم والمبلغ مورد اخر", "الصافي المفتوح", "علم الخطر"]
    # move summary to rows 1-2 area is taken; place table header row 6 and fix summary refs
    dup["B3"] = "=SUMIFS(G7:G36,H7:H36,\"?*\")"
    dup["B4"] = "=COUNTIF(H7:H36,\"?*\")"
    header_row(dup, 6, headers_dup, [32, 16, 18, 18, 18, 22, 17, 30])
    for i in range(30):
        row = 7 + i
        src = FIRST_ROW + i
        formulas_dup = {
            1: f"=IF('إدخال'!A{src}=\"\",\"\",'إدخال'!A{src})",
            2: f"=IF('إدخال'!B{src}=\"\",\"\",'إدخال'!B{src})",
            3: (f'=IF(B{row}="","",SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(UPPER(B{row}),"-","")," ",""),"/",""))'),
            4: f'=IF(C{row}="","",COUNTIFS($A$7:$A$36,A{row},$C$7:$C$36,C{row})-1)',
            5: f'=IF(A{row}="","",SUMPRODUCT(($A$7:$A$36=A{row})*($G$7:$G$36=G{row})*($C$7:$C$36<>C{row})*($A$7:$A$36<>"")*(G{row}>0)))',
            6: f'=IF(C{row}="","",SUMPRODUCT(($C$7:$C$36=C{row})*($G$7:$G$36=G{row})*($A$7:$A$36<>A{row})))',
            7: f"=IF('إدخال'!I{src}=\"\",\"\",MAX(0,'إدخال'!I{src}))",
            8: (f'=IF(A{row}="","",IF(D{row}>0,"عالية: نفس المورد والرقم",'
                f'IF(E{row}>0,"مراجعة: نفس المورد والمبلغ",IF(F{row}>0,"منخفضة: نفس الرقم والمبلغ عند مورد اخر",""))))'),
        }
        for col in range(1, 9):
            c = dup.cell(row=row, column=col, value=formulas_dup[col])
            c.font = BODY_FONT; c.border = BORDER; c.fill = blue
            if col == 7:
                c.number_format = MONEY
    dup.freeze_panes = "A7"
    dup.print_title_rows = "1:6"

    # ---------- تسوية كشف المورد ----------
    stmt = wb.create_sheet("تسوية الكشف")
    setup_sheet(stmt)
    style_title(stmt, "A1:H1", "بنود تسوية كشف المورد — SAMPLE")
    stmt["A2"] = "المورد المختار"; stmt["A2"].font = BOLD_FONT
    stmt["B2"] = SAMPLE[0][0]; stmt["B2"].fill = yellow; stmt["B2"].border = BORDER
    stmt.merge_cells("B2:C2")
    stmt["A3"] = "رصيد كشف المورد"; stmt["A3"].font = BOLD_FONT
    stmt["B3"] = 132510; stmt["B3"].fill = yellow; stmt["B3"].border = BORDER; stmt["B3"].number_format = MONEY
    summary_stmt = [
        ("الصافي المسجل في التطبيق المفتوح", f"=SUMIFS({rng('I')},{rng('A')},B2,{rng('I')},\">0\")"),
        ("مجموع بنود التسوية المفتوحة", "=SUMIFS(D9:D18,A9:A18,B2,G9:G18,\"مفتوح\")"),
        ("رصيد الكشف المعدل", "=B3+B5"),
        ("الفرق (المعدل - الصافي المسجل في التطبيق)", "=B6-B4"),
    ]
    # rows: B4 app, B5 items, B6 adjusted, B7 diff -> fix formulas accordingly
    summary_stmt = [
        ("الصافي المسجل في التطبيق المفتوح", f"=SUMIFS({rng('I')},{rng('A')},B2,{rng('I')},\">0\")"),
        ("مجموع بنود التسوية المفتوحة", "=SUMIFS(D9:D18,A9:A18,B2,G9:G18,\"مفتوح\")"),
        ("رصيد الكشف المعدل = الكشف + البنود المفتوحة", "=B3+B5"),
        ("الفرق (المعدل - الصافي المسجل في التطبيق)", "=B6-B4"),
    ]
    for i, (lab, f) in enumerate(summary_stmt):
        r = 4 + i
        stmt.cell(row=r, column=1, value=lab).font = BODY_FONT
        c = stmt.cell(row=r, column=2, value=f)
        c.fill = blue; c.border = BORDER; c.number_format = MONEY
    stmt["C7"] = '=IF(ABS(B7)<0.01,"✓ مطابق بعد التسوية","✗ يحتاج متابعة")'
    stmt["C7"].font = BOLD_FONT; stmt["C7"].fill = blue; stmt["C7"].border = BORDER
    header_row(stmt, 8, ["المورد", "تاريخ الكشف", "نوع البند", "المبلغ بالزائد أو الناقص", "المسؤول", "تاريخ المتابعة", "الحالة", "ملاحظة"],
               [32, 15, 26, 15, 18, 16, 13, 30])
    stmt_rows = [(SAMPLE[0][0], today, "سداد غير ظاهر في الكشف", -5000, "مسؤول SAMPLE", today + timedelta(days=3), "مفتوح", "SAMPLE")]
    for row in range(9, 19):
        vals = stmt_rows[row - 9] if row - 9 < len(stmt_rows) else (None,) * 8
        for col in range(1, 9):
            c = stmt.cell(row=row, column=col, value=vals[col - 1])
            c.font = BODY_FONT; c.border = BORDER; c.fill = yellow
        stmt.cell(row=row, column=2).number_format = DATE_FMT
        stmt.cell(row=row, column=6).number_format = DATE_FMT
        stmt.cell(row=row, column=4).number_format = MONEY
    dv_type = DataValidation(type="list", allow_blank=True, showErrorMessage=True,
                             formula1='"فاتورة غير مسجلة عندنا,سداد غير ظاهر في الكشف,اشعار دائن غير مطبق,فرق توقيت,اخرى"',
                             errorTitle="نوع غير صالح", error="اختر نوع بند من القائمة.")
    stmt.add_data_validation(dv_type); dv_type.add("C9:C18")
    dv_stmt_status = DataValidation(type="list", allow_blank=True, showErrorMessage=True,
                                    formula1='"مفتوح,مغلق"', errorTitle="حالة غير صالحة", error="اختر مفتوح او مغلق.")
    stmt.add_data_validation(dv_stmt_status); dv_stmt_status.add("G9:G18")
    stmt.freeze_panes = "A9"
    stmt.print_title_rows = "1:8"

    # ---------- فحوصات ----------
    chk = wb.create_sheet("فحوصات")
    setup_sheet(chk, landscape=False)
    chk.column_dimensions["A"].width = 58
    chk.column_dimensions["B"].width = 22
    chk.column_dimensions["C"].width = 22
    style_title(chk, "A1:C1", "فحوصات صفر الفرق — SAMPLE")
    header_row(chk, 2, ["الفحص", "الفرق (يجب أن يكون صفرا)", "النتيجة"])
    checks = [
        ("إجمالي الصافي المفتوح − مجموع فئات التأخير",
         f"='تقرير'!B3-SUM('تقرير'!B{bucket_first}:B{bucket_last})"),
        ("إجمالي الصافي المفتوح − مجموع الأولويات",
         f"='تقرير'!B3-SUM('تقرير'!B{priority_first}:B{priority_last})"),
        ("عدد الفواتير المفتوحة − مجموع أعداد الفئات",
         f"='تقرير'!C6-SUM('تقرير'!C{bucket_first}:C{bucket_last})"),
        ("المبلغ المتأخر − مجموع فئات التأخير (1–30 حتى 90+)",
         f"='تقرير'!B4-SUM('تقرير'!B{bucket_first + 1}:B{bucket_last})"),
        ("إجمالي الصافي (إدخال) − (المبلغ − الاستقطاع − المسدد)",
         f"='إدخال'!I{TOTAL_ROW}-('إدخال'!E{TOTAL_ROW}-'إدخال'!H{TOTAL_ROW}-'إدخال'!F{TOTAL_ROW}-'إدخال'!T{TOTAL_ROW})"),
        ("خطة سداد 7 أيام (تقرير) − مجموع عمود الخطة (إدخال)",
         f"='تقرير'!B8-SUM('إدخال'!Q{FIRST_ROW}:Q{LAST_ROW})"),
        ("المحجوز + غير المحجوز المفتوح − إجمالي الصافي المفتوح",
         f"='تقرير'!B7+SUMIFS('إدخال'!I{FIRST_ROW}:I{LAST_ROW},'إدخال'!I{FIRST_ROW}:I{LAST_ROW},\">0\",'إدخال'!O{FIRST_ROW}:O{LAST_ROW},\"=بدون حجز\")+SUMIFS('إدخال'!I{FIRST_ROW}:I{LAST_ROW},'إدخال'!I{FIRST_ROW}:I{LAST_ROW},\">0\",'إدخال'!O{FIRST_ROW}:O{LAST_ROW},\"=\")-'تقرير'!B3"),
        ("غير مخصص الدفعات − (الدفعات − المخصص)", "='الدفعات ومقترحات الدفع'!B3-(SUM('الدفعات ومقترحات الدفع'!C8:C17)-SUM('الدفعات ومقترحات الدفع'!D8:D17))"),
        ("خصم متاح تقرير − مجموع عمود الخصم المتاح", f"='تقرير'!B9-SUM('إدخال'!U{FIRST_ROW}:U{LAST_ROW})"),
        ("مقترحات منتظرة تقرير − شيت الدفعات ومقترحات الدفع", "='تقرير'!B11-'الدفعات ومقترحات الدفع'!B5"),
        ("تحتاج مراجعة تقرير − مجموعها من إدخال",
         f"='تقرير'!B12-SUMIFS('إدخال'!I{FIRST_ROW}:I{LAST_ROW},'إدخال'!I{FIRST_ROW}:I{LAST_ROW},\">0\",'إدخال'!AC{FIRST_ROW}:AC{LAST_ROW},\"تحتاج مراجعة\")"),
        ("فرق تسوية الكشف المعدل (SAMPLE يجب صفر)", "='تسوية الكشف'!B7"),
        ("عدد المميزة بوضوح تكرار تقرير − شيت مخاطر التكرار", "='تقرير'!C13-'مخاطر التكرار'!B4"),
    ]
    r = 3
    for label, formula in checks:
        chk.cell(row=r, column=1, value=label).font = BODY_FONT
        b = chk.cell(row=r, column=2, value=formula)
        b.number_format = MONEY
        b.fill = blue
        c = chk.cell(row=r, column=3,
                     value=f'=IF(ABS(B{r})<0.01,"✓ صفر فرق","✗ يوجد فرق")')
        c.fill = blue
        c.font = BOLD_FONT
        for col in range(1, 4):
            chk.cell(row=r, column=col).border = BORDER
        r += 1
    chk.conditional_formatting.add(
        f"C3:C{r - 1}",
        CellIsRule(operator="equal", formula=['"✓ صفر فرق"'],
                   fill=PatternFill("solid", fgColor=GREEN_BG)))
    chk.freeze_panes = "A3"
    chk.print_title_rows = "1:2"


    guide = wb.create_sheet("شرح")
    setup_sheet(guide, landscape=False)
    guide.column_dimensions["A"].width=28; guide.column_dimensions["B"].width=95
    style_title(guide,"A1:B1","شرح الاستخدام — الإصدار 5")
    guide_lines=[("البداية","ابدأ من Home ثم ادخل الفواتير في إدخال. الاصفر ادخال والازرق معادلات."),
    ("الدفعات المقدمة","سجلها في الدفعات ومقترحات الدفع. غير المخصص يساوي الدفعة ناقص المخصص، وعند التخصيص في التطبيق يزيد المسدد في فاتورة نفس المورد."),
    ("اعتماد الدفع","المعد يبني المقترح والمعتمد شخص مختلف. لا تنفيذ قبل الاعتماد، والرفض بسبب."),
    ("خصم التعجيل","نسبة وتاريخ انتهاء في إدخال. الخصم المتاح يحسب على الصافي قبل الانتهاء لغير المحجوز، والمأخوذ يخفض الصافي."),
    ("المطابقة الثلاثية","ادخل أمر الشراء وإذن الاستلام والكميات واسعار الوحدة في إدخال. بدون بيانات تكون غير مفحوصة ولا تتعطل. الناقص او المفوتر اكبر من المستلم او فرق سعر اكبر من 1% يعني تحتاج مراجعة وتخرج من خطة السداد."),
    ("مخاطر التكرار","شيت مخاطر التكرار يعلم الفواتير المتشابهة بعد توحيد الرقم. فحص تنبيهي فقط بدون حذف او حظر."),
    ("تسوية الكشف","في تسوية الكشف اختر المورد ورصيد كشفه وسجل بنودا موقعة بمسؤول وتاريخ متابعة. المعدل يساوي الكشف زائد البنود المفتوحة ويقارن بالصافي المسجل في التطبيق."),
    ("الفحوصات","كل فروق فحوصات يجب ان تكون صفرا.")]
    for i,(k,t) in enumerate(guide_lines):
        r=3+i;a=guide.cell(row=r,column=1,value=k);a.font=BOLD_FONT;a.border=BORDER
        b=guide.cell(row=r,column=2,value=t);b.font=BODY_FONT;b.alignment=Alignment(wrap_text=True,vertical="center");b.border=BORDER;guide.row_dimensions[r].height=36
    # Home links (first sheet)
    home=wb["Home"]
    # clear guide-like rows below title by overwriting links area
    for r in range(3,20):
        for c in range(1,3): home.cell(row=r,column=c).value=None
    home["A2"]="اختر الشيت";home["A2"].font=BOLD_FONT
    for i,name in enumerate(["لوحة المؤشرات","إدخال","الدفعات ومقترحات الدفع","مخاطر التكرار","تسوية الكشف","تقرير","فحوصات","شرح"]):
        r=3+i;c=home.cell(row=r,column=1,value=name);c.hyperlink=f"#'{name}'!A1";c.font=Font(name="Calibri",size=14,bold=True,color=TEAL2,underline="single")
        home.cell(row=r,column=2,value="بيانات SAMPLE للتجربة" if name!="شرح" else "دليل الاستخدام").font=BODY_FONT
    for name in ["لوحة المؤشرات","إدخال","الدفعات ومقترحات الدفع","مخاطر التكرار","تسوية الكشف","تقرير","فحوصات","شرح"]:
        sh=wb[name]; c=sh["A1"]
        # back link in a free top-right area via hyperlink on title-adjacent? use Z1 to avoid overwriting
        back=sh["AH1"];back.value="العودة الى Home";back.hyperlink="#'Home'!A1";back.font=Font(name="Calibri",size=11,bold=True,color=TEAL2,underline="single")
    wb._sheets=[wb["Home"],wb["لوحة المؤشرات"],wb["إدخال"],wb["الدفعات ومقترحات الدفع"],wb["مخاطر التكرار"],wb["تسوية الكشف"],wb["تقرير"],wb["فحوصات"],wb["شرح"]]
    wb.active=wb["Home"]

    output.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output)
    return output


def main(argv=None):
    argv = list(sys.argv[1:] if argv is None else argv)
    output = Path(argv[0]) if argv else Path(__file__).resolve().parent / "supplier-payables-aging-tracker.xlsx"
    print(f"Wrote {build(output)}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
