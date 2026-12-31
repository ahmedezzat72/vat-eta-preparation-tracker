#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Build vat-eta-preparation-tracker.xlsx — SAMPLE only.
VAT/ETA data PREPARATION tracker: sales/purchase VAT data, e-invoice upload
status, withholding receipts, missing documents and handoff pack summary for
an external accounting office. It does NOT file returns and gives no tax advice;
rates are editable assumptions. Yellow = input, blue = formula.
"""
import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

ROOT = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(ROOT, "vat-eta-preparation-tracker.xlsx")

EMERALD = "123F48"; BRASS = "17505A"; IVORY = "EDF5F3"
YELLOW = PatternFill("solid", fgColor="FFF3B0")
BLUE = PatternFill("solid", fgColor="D6EAF8")
HEAD = PatternFill("solid", fgColor="17505A")
SUB = PatternFill("solid", fgColor="EDF5F3")
TITLE_F = Font(name="Calibri", size=16, bold=True, color=EMERALD)
HEAD_F = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
BOLD = Font(name="Calibri", size=11, bold=True)
NORMAL = Font(name="Calibri", size=11)
SMALL = Font(name="Calibri", size=10, color="555555")
THIN = Border(*[Side(style="thin", color="B9AC8C")] * 4)
MONEY = '#,##0.00'; PCT = '0.00"%"'; DATEF = 'dd/mm/yyyy'
DISCLAIMER = ("تنبيه مهم: هذا الملف أداة تجهيز بيانات فقط (SAMPLE) — لا يقدم إقرارات ضريبية ولا يقدم "
              "استشارة ضريبية. تقديم الإقرار مسؤولية المكتب الخارجي / المستشار الضريبي المؤهل، "
              "وكل النسب افتراضات قابلة للتعديل يجب تأكيدها مع المكتب.")

SALES = [
    ("2026-01-03","INV-1001","شركة النور للتجارة SAMPLE","100-200-301",125000,14,"مقبولة","ETA-SAMPLE-0001",""),
    ("2026-01-05","INV-1002","مطاعم البستان SAMPLE","100-200-302",86400,14,"مقبولة","ETA-SAMPLE-0002",""),
    ("2026-01-08","INV-1003","مكتبة الأمل SAMPLE","100-200-303",45250.50,14,"مرفوعة","ETA-SAMPLE-0003","مرفوعة وبانتظار القبول"),
    ("2026-01-11","INV-1004","شركة الريان للخدمات SAMPLE","100-200-304",210000,14,"مقبولة","ETA-SAMPLE-0004",""),
    ("2026-01-14","INV-1005","كافيه الياسمين SAMPLE","100-200-305",38900,14,"جاهزة للرفع","","جاهزة للرفع"),
    ("2026-01-17","INV-1006","شركة الصفا للمقاولات SAMPLE","100-200-306",320000,14,"مقبولة","ETA-SAMPLE-0006",""),
    ("2026-01-20","INV-1007","متجر الهدى SAMPLE","100-200-307",15750,14,"مرفوضة","ETA-SAMPLE-0007","مراجعة الرقم الضريبي"),
    ("2026-01-22","INV-1008","شركة النور للتجارة SAMPLE","100-200-301",64000,14,"تحتاج إصلاح","ETA-SAMPLE-0008","كود صنف"),
    ("2026-01-25","INV-1009","عميل نقدي SAMPLE","",9800,14,"مسودة","","بيانات ناقصة"),
    ("2026-01-27","INV-1010","شركة الريان للخدمات SAMPLE","100-200-304",97500,13,"مقبولة","ETA-SAMPLE-0010","نسبة مختلفة كافتراض قابل للتعديل"),
]
PURCHASES = [
    ("2026-01-04","PUR-501","مورد الأغذية SAMPLE","200-300-401",78000,14,"نعم","مستلمة","فاتورة إلكترونية مستلمة"),
    ("2026-01-07","PUR-502","شركة التغليف SAMPLE","200-300-402",23400,14,"نعم","مستلمة",""),
    ("2026-01-10","PUR-503","صيانة المعدات SAMPLE","200-300-403",18500,14,"نعم","مستلمة","خدمة صيانة"),
    ("2026-01-13","PUR-504","مورد الأغذية SAMPLE","200-300-401",91500,14,"نعم","مستلمة",""),
    ("2026-01-16","PUR-505","إيجار مخزن SAMPLE","200-300-405",30000,0,"لا","مستلمة","بدون ضريبة في المثال"),
    ("2026-01-19","PUR-506","أدوات مكتبية SAMPLE","200-300-406",7250.75,14,"نعم","صورة فقط","طلب الأصل الإلكتروني"),
    ("2026-01-23","PUR-507","شركة النقل SAMPLE","200-300-407",14200,14,"لا","ناقصة","فاتورة إلكترونية غير مستلمة"),
    ("2026-01-26","PUR-508","مورد الأغذية SAMPLE","200-300-401",55800,14,"نعم","مستلمة",""),
]
WHT = [
    ("2026-01-10","WHT-01","صيانة المعدات SAMPLE","خدمات","خصمناه من المورد",18500,5,"صادر/مستلم","إيصال صادر للمورد"),
    ("2026-01-13","WHT-02","مورد الأغذية SAMPLE","سلع","خصمناه من المورد",91500,1,"صادر/مستلم",""),
    ("2026-01-16","WHT-03","إيجار مخزن SAMPLE","خدمات","خصمناه من المورد",30000,5,"قيد الانتظار","لم يصدر بعد"),
    ("2026-01-11","WHT-04","شركة الريان للخدمات SAMPLE","سلع","خصمه العملاء منا",210000,1,"صادر/مستلم","إيصال مستلم من العميل"),
    ("2026-01-17","WHT-05","شركة الصفا للمقاولات SAMPLE","سلع","خصمه العملاء منا",320000,1,"قيد الانتظار","بانتظار إيصال العميل"),
    ("2026-01-23","WHT-06","شركة النقل SAMPLE","خدمات","خصمناه من المورد",14200,5,"ناقص","لا يوجد إيصال"),
]
CHECKS = [
    ("مستند ناقص","الفاتورة الإلكترونية من شركة النقل SAMPLE","المحاسب","2026-02-02","ناقص","تؤثر على حساب ضريبة المدخلات"),
    ("مستند ناقص","أصل فاتورة الأدوات المكتبية SAMPLE","المحاسب","2026-02-02","قيد الانتظار","وصلت صورة فقط"),
    ("مستند ناقص","إيصال خصم شركة الصفا SAMPLE","المبيعات","2026-02-03","قيد الانتظار","متابعة العميل"),
    ("مستند ناقص","تصحيح الرقم الضريبي لمتجر الهدى SAMPLE","المبيعات","2026-02-03","ناقص","سبب رفض الفاتورة"),
    ("مستند ناقص","كود الصنف لفاتورة INV-1008 SAMPLE","المحاسب","2026-02-04","قيد الانتظار",""),
    ("مستند ناقص","بيانات العميل النقدي لفاتورة INV-1009 SAMPLE","المبيعات","2026-02-04","قيد الانتظار",""),
    ("تسليم للمكتب","كشف Sales للفترة SAMPLE","المحاسب","2026-02-05","تم",""),
    ("تسليم للمكتب","كشف Purchases للفترة SAMPLE","المحاسب","2026-02-05","تم",""),
    ("تسليم للمكتب","صور Withholding SAMPLE","المحاسب","2026-02-05","قيد الانتظار",""),
    ("تسليم للمكتب","ملخص الفترة الجاهز لمراجعة المكتب SAMPLE","المحاسب","2026-02-06","تم","رقم جاهز لمراجعة المكتب وليس إقرارا ضريبيا"),
    ("تسليم للمكتب","قائمة المستندات الناقصة مع المسؤول SAMPLE","المحاسب","2026-02-06","تم",""),
    ("تسليم للمكتب","تأكيد استلام المكتب الخارجي للملف SAMPLE","المكتب الخارجي SAMPLE","2026-02-06","قيد الانتظار","الإقرار والتقديم مسؤولية المكتب الخارجي"),
]

ADJUSTMENTS = [
    ("2026-01-28","ADJ-01","تصحيح مخرجات فترة سابقة SAMPLE","مخرجات",-2800,"اعتماد SAMPLE","سبب موثق SAMPLE لمراجعة المكتب"),
    ("2026-01-29","ADJ-02","تسوية مدخلات فترة سابقة SAMPLE","مدخلات",1400,"اعتماد SAMPLE","سبب موثق SAMPLE لمراجعة المكتب"),
]
wb = Workbook()

def sheet(name, widths, title, subtitle):
    ws = wb.create_sheet(name) if wb.sheetnames != ["Sheet"] or wb["Sheet"].max_row > 1 else wb.active
    ws.title = name
    ws.sheet_view.rightToLeft = True
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "landscape"; ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0
    ws.page_margins.left = ws.page_margins.right = 0.35
    ws.page_margins.top = ws.page_margins.bottom = 0.45
    ws.oddHeader.center.text = "VAT/ETA Preparation Tracker — SAMPLE"
    ws.oddFooter.center.text = "صفحة &P من &N — تجهيز بيانات فقط، ليس إقرارا ضريبيا"
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(widths))
    c = ws.cell(row=1, column=1, value=title); c.font = TITLE_F
    c.alignment = Alignment(horizontal="right", vertical="center"); ws.row_dimensions[1].height = 28
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(widths))
    c = ws.cell(row=2, column=1, value=subtitle); c.font = SMALL
    c.alignment = Alignment(horizontal="right", wrap_text=True, vertical="center"); ws.row_dimensions[2].height = 30
    if name != "Home":
        c = ws.cell(row=3, column=1, value='=HYPERLINK("#\'Home\'!A1","Back to Home")')
        c.font = Font(name="Calibri", size=11, bold=True, color="17505A", underline="single")
    return ws

def header(ws, row, labels):
    for i, lab in enumerate(labels, 1):
        c = ws.cell(row=row, column=i, value=lab)
        c.font = HEAD_F; c.fill = HEAD; c.border = THIN
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[row].height = 34
    ws.freeze_panes = ws.cell(row=row + 1, column=1).coordinate
    ws.auto_filter.ref = f"A{row}:{get_column_letter(len(labels))}{row}"
    ws.print_title_rows = f"1:{row}"

def put(ws, r, c, v, fill=None, fmt=None, font=NORMAL, align="right"):
    cell = ws.cell(row=r, column=c, value=v)
    cell.font = font; cell.border = THIN
    cell.alignment = Alignment(horizontal=align, vertical="center", wrap_text=True)
    if fill: cell.fill = fill
    if fmt: cell.number_format = fmt
    return cell

from datetime import date
def d(s): y, m, dd = map(int, s.split("-")); return date(y, m, dd)

# 1 home -------------------------------------------------------------------
ws = sheet("Home", [42, 26, 58], "Home — مكتب تجهيز القيمة المضافة والفوترة الإلكترونية v4 SAMPLE",
           "تجهيز بيانات فقط لمراجعة المكتب الخارجي، من غير تقديم إقرارات ومن غير استشارة ضريبية. أصفر إدخال وأزرق معادلة.")
home_rows = [
    ("الرقم الجاهز لمراجعة المكتب", "='Summary'!B15"),
    ("ضريبة المخرجات المعدلة", "='Summary'!B8"),
    ("ضريبة المدخلات المعدلة المحسوبة", "='Summary'!B14"),
    ("جاهزية ملف التسليم %", "='Summary'!B22"),
]
r = 4
for label, formula in home_rows:
    put(ws, r, 1, label, SUB, font=BOLD)
    put(ws, r, 2, formula, BLUE, MONEY, font=BOLD, align="center")
    r += 1
r += 1
put(ws, r, 1, "روابط الأوراق", HEAD, font=HEAD_F); put(ws, r, 2, "رابط", HEAD, font=HEAD_F, align="center"); put(ws, r, 3, "الغرض", HEAD, font=HEAD_F, align="center"); r += 1
for name, purpose in [("Sales","حالة الفوترة وكود الصنف وتصنيف الرفض ومسؤول المتابعة"),
                      ("Purchases","ضريبة مدخلات محسوبة أو غير محسوبة بسبب ومرجع مستند"),
                      ("Adjustments","تصحيحات موقعة بسبب واعتماد"),
                      ("Withholding","متابعة منفصلة عن القيمة المضافة"),
                      ("Documents","ناقص وتسليم بمسؤول وموعد"),
                      ("Summary","الرقم الجاهز لمراجعة المكتب بعد التسويات"),
                      ("Dashboard-Checks","مؤشرات وفحوصات الفرق الصفري"),
                      ("Readiness-GL","أسباب تمنع التسليم ومطابقة دفاتر وتحليل نسب"),
                      ("Follow-up","حالات وموعد داخلي وملف تسليم"),
                      ("V4-Analysis","توزيع مدخلات ومطابقة خصم وسلسلة إشعارات وتصعيد وشلال"),
                      ("Guide","شرح وإعدادات وتنبيه في آخر ورقة")]:
    put(ws, r, 1, name, SUB, font=BOLD)
    c = put(ws, r, 2, f'=HYPERLINK("#\'{name}\'!A1","افتح")', BLUE, font=BOLD, align="center")
    put(ws, r, 3, purpose)
    r += 1
r += 1
ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
put(ws, r, 1, DISCLAIMER, font=BOLD); ws.row_dimensions[r].height = 42

# 2 sales ------------------------------------------------------------------
ws = sheet("Sales", [13, 13, 30, 15, 16, 11, 16, 16, 15, 18, 26, 16, 16, 20],
           "Sales وحالة الفوترة الإلكترونية — SAMPLE",
           "الصافي والنسبة إدخال أصفر، والضريبة والإجمالي معادلات زرقاء. تابع حالة الرفع حتى القبول أو الإصلاح.")
header(ws, 4, ["التاريخ","رقم الفاتورة","العميل","الرقم الضريبي","الصافي قبل الضريبة","النسبة %",
               "ضريبة المخرجات","الإجمالي","حالة الفاتورة الإلكترونية","مرجع الرفع","ملاحظات","حالة كود الصنف","تصنيف الرفض","مسؤول المتابعة"])
LAST_S = 4 + 40
for i in range(40):
    r = 5 + i
    row = SALES[i] if i < len(SALES) else None
    put(ws, r, 1, d(row[0]) if row else None, YELLOW, DATEF, align="center")
    put(ws, r, 2, row[1] if row else None, YELLOW, align="center")
    put(ws, r, 3, row[2] if row else None, YELLOW)
    put(ws, r, 4, row[3] if row else None, YELLOW, align="center")
    put(ws, r, 5, row[4] if row else None, YELLOW, MONEY)
    put(ws, r, 6, row[5] if row else None, YELLOW, PCT, align="center")
    put(ws, r, 7, f'=IF(E{r}="","",IF(I{r}="ملغاة",0,ROUND(E{r}*F{r}/100,2)*IF(I{r}="إشعار دائن",-1,1)))', BLUE, MONEY)
    put(ws, r, 8, f'=IF(E{r}="","",IF(I{r}="ملغاة",0,ROUND(IF(I{r}="إشعار دائن",-E{r},E{r})+G{r},2)))', BLUE, MONEY)
    put(ws, r, 9, row[6] if row else None, YELLOW, align="center")
    put(ws, r, 10, row[7] if row else None, YELLOW, align="center")
    put(ws, r, 11, row[8] if row else None, YELLOW)
    extra_sale = {6:("كود جاهز","رقم ضريبي","المبيعات SAMPLE"),7:("كود ناقص","كود صنف","المحاسب SAMPLE"),8:("كود غير معروف","","المبيعات SAMPLE")}.get(i,("","",""))
    put(ws, r, 12, extra_sale[0] or None, YELLOW, align="center")
    put(ws, r, 13, extra_sale[1] or None, YELLOW, align="center")
    put(ws, r, 14, extra_sale[2] or None, YELLOW, align="center")
dv = DataValidation(type="list", formula1='"مسودة,جاهزة للرفع,مرفوعة,مقبولة,مرفوضة,تحتاج إصلاح,إشعار دائن,ملغاة"', allow_blank=True)
ws.add_data_validation(dv); dv.add(f"I5:I{LAST_S}")
for formula, rng in [('"كود جاهز,كود ناقص,كود غير معروف"', f"L5:L{LAST_S}"), ('"رقم ضريبي,كود صنف,إجماليات,توقيع أو شهادة,بيانات عميل,أخرى"', f"M5:M{LAST_S}")]:
    dv = DataValidation(type="list", formula1=formula, allow_blank=True)
    ws.add_data_validation(dv); dv.add(rng)
tr = LAST_S + 1
put(ws, tr, 3, "الإجمالي", SUB, font=BOLD)
for col in "EGH":
    put(ws, tr, "ABCDEFGH".index(col) + 1, f"=SUM({col}5:{col}{LAST_S})", BLUE, MONEY, font=BOLD)

# 3 purchases --------------------------------------------------------------
ws = sheet("Purchases", [13, 13, 30, 15, 16, 11, 16, 16, 15, 15, 26, 20, 30, 26],
           "Purchases وضريبة المدخلات — SAMPLE",
           "حدد هل ضريبة الضريبة المدخلات المحسوبة في الرقم الجاهز لمراجعة المكتب للخصم، وتابع استلام الفاتورة الإلكترونية من المورد.")
header(ws, 4, ["التاريخ","رقم الفاتورة","المورد","الرقم الضريبي","الصافي قبل الضريبة","النسبة %",
               "ضريبة المدخلات","الإجمالي","قابلة للخصم في التجهيز؟","حالة المستند","ملاحظات","مرجع المستند","سبب عدم الدخول","توزيع ضريبة المدخلات"])
LAST_P = 4 + 40
for i in range(40):
    r = 5 + i
    row = PURCHASES[i] if i < len(PURCHASES) else None
    put(ws, r, 1, d(row[0]) if row else None, YELLOW, DATEF, align="center")
    put(ws, r, 2, row[1] if row else None, YELLOW, align="center")
    put(ws, r, 3, row[2] if row else None, YELLOW)
    put(ws, r, 4, row[3] if row else None, YELLOW, align="center")
    put(ws, r, 5, row[4] if row else None, YELLOW, MONEY)
    put(ws, r, 6, row[5] if row else None, YELLOW, PCT, align="center")
    put(ws, r, 7, f'=IF(E{r}="","",ROUND(E{r}*F{r}/100,2))', BLUE, MONEY)
    put(ws, r, 8, f'=IF(E{r}="","",ROUND(E{r}+G{r},2))', BLUE, MONEY)
    put(ws, r, 9, row[6] if row else None, YELLOW, align="center")
    put(ws, r, 10, row[7] if row else None, YELLOW, align="center")
    put(ws, r, 11, row[8] if row else None, YELLOW)
    put(ws, r, 12, ("ETA-PUR-SAMPLE" if row and row[7]=="مستلمة" else None), YELLOW, align="center")
    put(ws, r, 13, ({4:"بدون ضريبة قيمة مضافة في المثال SAMPLE",6:"مستند غير مستلم SAMPLE"}.get(i) or None), YELLOW)
    put(ws, r, 14, (["مباشر خاضع","مباشر خاضع","مشترك","مباشر خاضع","مباشر غير خاضع","مشترك","مباشر غير خاضع","مباشر خاضع"][i] if row else None), YELLOW, align="center")
for formula, rng in [('"نعم,لا"', f"I5:I{LAST_P}"), ('"مستلمة,صورة فقط,ناقصة"', f"J5:J{LAST_P}"), ('"مباشر خاضع,مباشر غير خاضع,مشترك"', f"N5:N{LAST_P}")]:
    dv = DataValidation(type="list", formula1=formula, allow_blank=True)
    ws.add_data_validation(dv); dv.add(rng)
tr = LAST_P + 1
put(ws, tr, 3, "الإجمالي", SUB, font=BOLD)
for col in "EGH":
    put(ws, tr, "ABCDEFGH".index(col) + 1, f"=SUM({col}5:{col}{LAST_P})", BLUE, MONEY, font=BOLD)

# 3b adjustments -----------------------------------------------------------
ws = sheet("Adjustments", [13, 15, 42, 16, 18, 22, 42],
           "Adjustments الموثقة — SAMPLE",
           "مبلغ بإشارة موجبة أو سالبة موجب يزيد وسالب يخفض، بسبب واعتماد. تدخل الرقم الجاهز لمراجعة المكتب منفصلة عن الفواتير.")
header(ws, 4, ["التاريخ","مرجع التسوية","بيان التسوية","النوع","المبلغ بإشارته","الاعتماد","سبب التسوية"])
LAST_A = 4 + 25
for i in range(25):
    r = 5 + i
    row = ADJUSTMENTS[i] if i < len(ADJUSTMENTS) else None
    put(ws, r, 1, d(row[0]) if row else None, YELLOW, DATEF, align="center")
    put(ws, r, 2, row[1] if row else None, YELLOW, align="center")
    put(ws, r, 3, row[2] if row else None, YELLOW)
    put(ws, r, 4, row[3] if row else None, YELLOW, align="center")
    put(ws, r, 5, row[4] if row else None, YELLOW, MONEY)
    put(ws, r, 6, row[5] if row else None, YELLOW, align="center")
    put(ws, r, 7, row[6] if row else None, YELLOW)
dv = DataValidation(type="list", formula1='"مخرجات,مدخلات"', allow_blank=True)
ws.add_data_validation(dv); dv.add(f"D5:D{LAST_A}")
tr = LAST_A + 1
put(ws, tr, 3, "إجمالي التسويات", SUB, font=BOLD)
put(ws, tr, 5, f"=SUM(E5:E{LAST_A})", BLUE, MONEY, font=BOLD)

# 4 withholding ------------------------------------------------------------
ws = sheet("Withholding", [13, 13, 30, 12, 17, 16, 11, 16, 16, 26],
           "Withholding — SAMPLE",
           "متابعة منفصلة عن ضريبة القيمة المضافة: ما خصمناه من الموردين وما خصمه العملاء منا، وحالة كل إيصال.")
header(ws, 4, ["التاريخ","رقم الإيصال","الطرف","النوع","الاتجاه","الأساس","النسبة %",
               "مبلغ الخصم","حالة الإيصال","ملاحظات"])
LAST_W = 4 + 30
for i in range(30):
    r = 5 + i
    row = WHT[i] if i < len(WHT) else None
    put(ws, r, 1, d(row[0]) if row else None, YELLOW, DATEF, align="center")
    put(ws, r, 2, row[1] if row else None, YELLOW, align="center")
    put(ws, r, 3, row[2] if row else None, YELLOW)
    put(ws, r, 4, row[3] if row else None, YELLOW, align="center")
    put(ws, r, 5, row[4] if row else None, YELLOW, align="center")
    put(ws, r, 6, row[5] if row else None, YELLOW, MONEY)
    put(ws, r, 7, row[6] if row else None, YELLOW, PCT, align="center")
    put(ws, r, 8, f'=IF(F{r}="","",ROUND(F{r}*G{r}/100,2))', BLUE, MONEY)
    put(ws, r, 9, row[7] if row else None, YELLOW, align="center")
    put(ws, r, 10, row[8] if row else None, YELLOW)
for formula, rng in [('"سلع,خدمات,أخرى"', f"D5:D{LAST_W}"),
                     ('"خصمناه من المورد,خصمه العملاء منا"', f"E5:E{LAST_W}"),
                     ('"صادر/مستلم,قيد الانتظار,ناقص"', f"I5:I{LAST_W}")]:
    dv = DataValidation(type="list", formula1=formula, allow_blank=True)
    ws.add_data_validation(dv); dv.add(rng)
tr = LAST_W + 1
put(ws, tr, 3, "الإجمالي", SUB, font=BOLD)
put(ws, tr, 8, f"=SUM(H5:H{LAST_W})", BLUE, MONEY, font=BOLD)

# 5 checklist --------------------------------------------------------------
ws = sheet("Documents", [16, 52, 22, 13, 16, 40],
           "المستندات الناقصة وقائمة التسليم للمكتب — SAMPLE",
           "كل مستند ناقص له مسؤول وموعد، وكل بند تسليم للمكتب الخارجي له حالة واضحة قبل إرسال الملف.")
header(ws, 4, ["النوع","البند","المسؤول","الموعد","الحالة","ملاحظات"])
LAST_C = 4 + 30
for i in range(30):
    r = 5 + i
    row = CHECKS[i] if i < len(CHECKS) else None
    put(ws, r, 1, row[0] if row else None, YELLOW, align="center")
    put(ws, r, 2, row[1] if row else None, YELLOW)
    put(ws, r, 3, row[2] if row else None, YELLOW, align="center")
    put(ws, r, 4, d(row[3]) if row else None, YELLOW, DATEF, align="center")
    put(ws, r, 5, row[4] if row else None, YELLOW, align="center")
    put(ws, r, 6, row[5] if row else None, YELLOW)
for formula, rng in [('"مستند ناقص,تسليم للمكتب"', f"A5:A{LAST_C}"),
                     ('"تم,قيد الانتظار,ناقص,لا ينطبق"', f"E5:E{LAST_C}")]:
    dv = DataValidation(type="list", formula1=formula, allow_blank=True)
    ws.add_data_validation(dv); dv.add(rng)

S, P, W, C, A = "'Sales'", "'Purchases'", "'Withholding'", "'Documents'", "'Adjustments'"
OUT_VAT = f"SUM({S}!G5:G{LAST_S})"
IN_ALL = f"SUM({P}!G5:G{LAST_P})"
IN_DED = f'SUMIFS({P}!G5:G{LAST_P},{P}!I5:I{LAST_P},"نعم")'
IN_NON = f'SUMIFS({P}!G5:G{LAST_P},{P}!I5:I{LAST_P},"لا")'
OUT_ADJ = f'SUMIFS({A}!E5:E{LAST_A},{A}!D5:D{LAST_A},"مخرجات")'
IN_ADJ = f'SUMIFS({A}!E5:E{LAST_A},{A}!D5:D{LAST_A},"مدخلات")'

# 6 period summary ---------------------------------------------------------
ws = sheet("Summary", [52, 22, 52], "ملخص الفترة الجاهز للمراجعة وملف التسليم — SAMPLE",
           "رقم جاهز لمراجعة المكتب لمراجعة المكتب الخارجي فقط — ليس إقرارا ضريبيا ولا استشارة ضريبية. النسب افتراضات قابلة للتعديل.")
summary = [
    ("إجمالي مبيعات الفترة (صافي موقع)", f"=SUM({S}!E5:E{LAST_S})-2*SUMIFS({S}!E5:E{LAST_S},{S}!I5:I{LAST_S},\"إشعار دائن\")-SUMIFS({S}!E5:E{LAST_S},{S}!I5:I{LAST_S},\"ملغاة\")", MONEY),
    ("ضريبة المخرجات على Sales", f"={OUT_VAT}", MONEY),
    ("منها: ضريبة فواتير مقبولة إلكترونيا", f'=SUMIFS({S}!G5:G{LAST_S},{S}!I5:I{LAST_S},"مقبولة")', MONEY),
    ("تسويات المخرجات الموثقة", f"={OUT_ADJ}", MONEY),
    ("ضريبة المخرجات المعدلة", "=ROUND(B5+B7,2)", MONEY),
    ("إجمالي مشتريات الفترة (صافي)", f"=SUM({P}!E5:E{LAST_P})", MONEY),
    ("ضريبة المدخلات كلها", f"={IN_ALL}", MONEY),
    ("ضريبة المدخلات المحسوبة", f"={IN_DED}", MONEY),
    ("ضريبة المدخلات غير المحسوبة في الرقم الجاهز لمراجعة المكتب", f"={IN_NON}", MONEY),
    ("تسويات المدخلات الموثقة", f"={IN_ADJ}", MONEY),
    ("ضريبة المدخلات المعدلة المحسوبة", "=ROUND(B11+B13,2)", MONEY),
    ("الرقم الجاهز لمراجعة المكتب (مخرجات معدلة − مدخلات معدلة)", "=ROUND(B8-B14,2)", MONEY),
    ("تفسير الرقم الجاهز لمراجعة المكتب", f'=IF(B15>0,"مبلغ جاهز لمراجعة المكتب",IF(B15<0,"فائض/قابل للترحيل جاهز للمراجعة للمراجعة","الرقم الجاهز للمراجعة يساوي صفرا"))', None),
    ("إيصالات خصم: خصمناه من الموردين", f'=SUMIFS({W}!H5:H{LAST_W},{W}!E5:E{LAST_W},"خصمناه من المورد")', MONEY),
    ("إيصالات خصم: خصمه العملاء منا ", f'=SUMIFS({W}!H5:H{LAST_W},{W}!E5:E{LAST_W},"خصمه العملاء منا")', MONEY),
    ("فواتير مبيعات مقبولة / كل الفواتير",
     f'=COUNTIF({S}!I5:I{LAST_S},"مقبولة")&" / "&COUNTA({S}!B5:B{LAST_S})', None),
    ("فواتير تحتاج متابعة (مرفوضة + تحتاج إصلاح + مسودة)",
     f'=COUNTIF({S}!I5:I{LAST_S},"مرفوضة")+COUNTIF({S}!I5:I{LAST_S},"تحتاج إصلاح")+COUNTIF({S}!I5:I{LAST_S},"مسودة")', '0'),
    ("بنود مستندات وتسليم تمت / كل البنود",
     f'=COUNTIF({C}!E5:E{LAST_C},"تم")&" / "&COUNTA({C}!B5:B{LAST_C})', None),
    ("جاهزية ملف التسليم %",
     f'=IF(COUNTA({C}!B5:B{LAST_C})=0,0,ROUND(COUNTIF({C}!E5:E{LAST_C},"تم")/COUNTA({C}!B5:B{LAST_C})*100,1))', PCT),
]
r = 4
for label, formula, fmt in summary:
    put(ws, r, 1, label, SUB, font=BOLD)
    put(ws, r, 2, formula, BLUE, fmt, font=BOLD, align="center")
    r += 1
notes = [
    "ملف التسليم للمكتب: هذا الملخص + كشف المبيعات + كشف المشتريات + صور إيصالات الخصم + قائمة المستندات الناقصة.",
    "Withholding معروضة منفصلة ولا تدخل في الرقم الجاهز لمراجعة المكتب لضريبة القيمة المضافة.",
    DISCLAIMER,
]
r += 1
for n in notes:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
    put(ws, r, 1, "• " + n, font=BOLD)
    ws.row_dimensions[r].height = 36; r += 1

# 7 dashboard + checks -----------------------------------------------------
ws = sheet("Dashboard-Checks", [52, 22, 30], "لوحة المتابعة وفحوصات الفرق الصفري — SAMPLE",
           "كل فحص يجب أن يكون صفرا؛ أي رقم غير الصفر يعني خطأ في الإدخال أو المعادلات قبل التسليم للمكتب.")
kpis = [
    ("ضريبة المخرجات", f"={OUT_VAT}"),
    ("ضريبة المدخلات القابلة للخصم في التجهيز", f"={IN_DED}"),
    ("الرقم الجاهز لمراجعة المكتب", "='Summary'!B15"),
    ("إجمالي Withholding", f"=SUM({W}!H5:H{LAST_W})"),
    ("بنود ناقصة أو قيد الانتظار", f'=COUNTIF({C}!E5:E{LAST_C},"ناقص")+COUNTIF({C}!E5:E{LAST_C},"قيد الانتظار")'),
]
r = 4
put(ws, r, 1, "مؤشرات الفترة الجاهز للمراجعةة", HEAD, font=HEAD_F); put(ws, r, 2, "القيمة", HEAD, font=HEAD_F, align="center")
put(ws, r, 3, "", HEAD); r += 1
for label, formula in kpis:
    put(ws, r, 1, label, SUB, font=BOLD)
    put(ws, r, 2, formula, BLUE, MONEY if r < 8 else '0', font=BOLD, align="center")
    r += 1
r += 1
put(ws, r, 1, "فحوصات الفرق الصفري (الفرق يجب أن يكون 0.00)", HEAD, font=HEAD_F)
put(ws, r, 2, "الفرق", HEAD, font=HEAD_F, align="center"); put(ws, r, 3, "الحالة", HEAD, font=HEAD_F, align="center")
first_check = r + 1; r = first_check
checks = [
    ("مبيعات: الإجمالي − (الصافي + الضريبة)",
     f"=ROUND(SUM({S}!H5:H{LAST_S})-(SUM({S}!E5:E{LAST_S})-2*SUMIFS({S}!E5:E{LAST_S},{S}!I5:I{LAST_S},\"إشعار دائن\")-SUMIFS({S}!E5:E{LAST_S},{S}!I5:I{LAST_S},\"ملغاة\"))-SUM({S}!G5:G{LAST_S}),2)"),
    ("مشتريات: الإجمالي − (الصافي + الضريبة)",
     f"=ROUND(SUM({P}!H5:H{LAST_P})-SUM({P}!E5:E{LAST_P})-SUM({P}!G5:G{LAST_P}),2)"),
    ("مدخلات: الكل − (قابلة للخصم + غير قابلة)",
     f"=ROUND({IN_ALL}-{IN_DED}-{IN_NON},2)"),
    ("الرقم الجاهز لمراجعة المكتب − (المخرجات المعدلة − المدخلات المعدلة)",
     f"=ROUND('Summary'!B15-(('Summary'!B8)-('Summary'!B14)),2)"),
    ("تسويات: الكل − (مخرجات + مدخلات)",
     f"=ROUND(SUM({A}!E5:E{LAST_A})-{OUT_ADJ}-{IN_ADJ},2)"),
    ("تحليل النسب: مخرجات النسب − مخرجات الفواتير",
     f"=ROUND(SUM('Readiness-GL'!C18:C21)-{OUT_VAT},2)"),
    ("حالات الفواتير: مجموع الحالات − عدد الفواتير",
     f'=SUM(COUNTIF({S}!I5:I{LAST_S},"مسودة"),COUNTIF({S}!I5:I{LAST_S},"جاهزة للرفع"),'
     f'COUNTIF({S}!I5:I{LAST_S},"مرفوعة"),COUNTIF({S}!I5:I{LAST_S},"مقبولة"),'
     f'COUNTIF({S}!I5:I{LAST_S},"مرفوضة"),COUNTIF({S}!I5:I{LAST_S},"تحتاج إصلاح"),'
     f'COUNTIF({S}!I5:I{LAST_S},"إشعار دائن"),COUNTIF({S}!I5:I{LAST_S},"ملغاة"))-COUNTA({S}!B5:B{LAST_S})'),
    ("خصم: الكل − (خصمناه + خصمه العملاء منا)",
     f'=ROUND(SUM({W}!H5:H{LAST_W})-SUMIFS({W}!H5:H{LAST_W},{W}!E5:E{LAST_W},"خصمناه من المورد")'
     f'-SUMIFS({W}!H5:H{LAST_W},{W}!E5:E{LAST_W},"خصمه العملاء منا"),2)'),
    ("قائمة المستندات: مجموع الحالات − عدد البنود",
     f'=SUM(COUNTIF({C}!E5:E{LAST_C},"تم"),COUNTIF({C}!E5:E{LAST_C},"قيد الانتظار"),'
     f'COUNTIF({C}!E5:E{LAST_C},"ناقص"),COUNTIF({C}!E5:E{LAST_C},"لا ينطبق"))-COUNTA({C}!B5:B{LAST_C})'),
]
for label, formula in checks:
    put(ws, r, 1, label)
    put(ws, r, 2, formula, BLUE, MONEY, font=BOLD, align="center")
    put(ws, r, 3, f'=IF(ABS(B{r})<0.005,"✓ صفر — سليم","✗ راجع الإدخال")', BLUE, font=BOLD, align="center")
    r += 1
ws.merge_cells(start_row=r + 1, start_column=1, end_row=r + 1, end_column=3)
put(ws, r + 1, 1, DISCLAIMER, font=BOLD); ws.row_dimensions[r + 1].height = 40

# 7b gate and reconciliation ----------------------------------------------
ws = sheet("Readiness-GL", [52, 22, 22, 58], "فحص الجاهزية قبل التسليم والمطابقة والتحليل — SAMPLE v4",
           "أسباب واضحة تمنع التسليم قبل التسليم، ومطابقة مع أرصدة دفاتر تدخلها، وتحليل حسب النسبة. تجهيز فقط.")
gate = [
    ("فواتير مرفوضة أو تحتاج إصلاح", f'=COUNTIF({S}!I5:I{LAST_S},"مرفوضة")+COUNTIF({S}!I5:I{LAST_S},"تحتاج إصلاح")'),
    ("فواتير مسودة أو جاهزة للرفع", f'=COUNTIF({S}!I5:I{LAST_S},"مسودة")+COUNTIF({S}!I5:I{LAST_S},"جاهزة للرفع")'),
    ("بنود مستندات وتسليم غير مكتملة", f'=COUNTIF({C}!E5:E{LAST_C},"ناقص")+COUNTIF({C}!E5:E{LAST_C},"قيد الانتظار")'),
    ("ضريبة مدخلات محسوبة ومستندها غير مستلم", f'=COUNTIFS({P}!I5:I{LAST_P},"نعم",{P}!J5:J{LAST_P},"صورة فقط")+COUNTIFS({P}!I5:I{LAST_P},"نعم",{P}!J5:J{LAST_P},"ناقصة")'),
    ("فواتير مقبولة من غير مرجع رفع", f'=COUNTIFS({S}!I5:I{LAST_S},"مقبولة",{S}!J5:J{LAST_S},"")'),
]
r = 4
put(ws, r, 1, "أسباب تمنع التسليم فحص الجاهزية قبل التسليم", HEAD, font=HEAD_F); put(ws, r, 2, "العدد", HEAD, font=HEAD_F, align="center"); r += 1
gate_first = r
for label, formula in gate:
    put(ws, r, 1, label, SUB, font=BOLD)
    put(ws, r, 2, formula, BLUE, '0', font=BOLD, align="center")
    r += 1
put(ws, r, 1, "حكم الفحص الجاهزية", SUB, font=BOLD)
put(ws, r, 2, f'=IF(SUM(B{gate_first}:B{r-1})=0,"جاهزة للتسليم للمكتب","غير جاهزة")', BLUE, font=BOLD, align="center")
r += 2
put(ws, r, 1, "المطابقة مع حسابات ضريبة المخرجات والمدخلات في الدفاتر", HEAD, font=HEAD_F)
put(ws, r, 2, "رصيد الدفاتر إدخال", HEAD, font=HEAD_F, align="center")
put(ws, r, 3, "الفرق جاهز للمراجعة ناقص دفاتر", HEAD, font=HEAD_F, align="center")
put(ws, r, 4, "تفسير الفرق", HEAD, font=HEAD_F, align="center"); r += 1
gl_rows = [("ضريبة المخرجات المعدلة", "='Summary'!B8", 137989.07),
           ("ضريبة المدخلات المعدلة المحسوبة", "='Summary'!B14", 39823.11),
           ("صافي المبيعات الموقع", "='Summary'!B4", 1012600.50)]
for label, prepared, gl in gl_rows:
    put(ws, r, 1, label, SUB, font=BOLD)
    put(ws, r, 2, gl, YELLOW, MONEY, align="center")
    # prepared stored in comment-like formula via difference directly
    put(ws, r, 3, f"=ROUND({prepared[1:]}-B{r},2)", BLUE, MONEY, font=BOLD, align="center")
    put(ws, r, 4, None, YELLOW)
    r += 1
r += 1
# rate breakdown rows 18-21 referenced by dashboard check; pad/align explicitly
while r < 17:
    r += 1
put(ws, 17, 1, "التحليل حسب النسبة %", HEAD, font=HEAD_F)
put(ws, 17, 2, "صافي مبيعات", HEAD, font=HEAD_F, align="center")
put(ws, 17, 3, "مخرجات", HEAD, font=HEAD_F, align="center")
put(ws, 17, 4, "مدخلات محسوبة", HEAD, font=HEAD_F, align="center")
for i, rate in enumerate([14, 13, 0, 5]):
    rr = 18 + i
    put(ws, rr, 1, rate, YELLOW, PCT, font=BOLD, align="center")
    put(ws, rr, 2, f"=SUMIFS({S}!E5:E{LAST_S},{S}!F5:F{LAST_S},A{rr})-2*SUMIFS({S}!E5:E{LAST_S},{S}!F5:F{LAST_S},A{rr},{S}!I5:I{LAST_S},\"إشعار دائن\")-SUMIFS({S}!E5:E{LAST_S},{S}!F5:F{LAST_S},A{rr},{S}!I5:I{LAST_S},\"ملغاة\")", BLUE, MONEY, align="center")
    put(ws, rr, 3, f"=SUMIFS({S}!G5:G{LAST_S},{S}!F5:F{LAST_S},A{rr})", BLUE, MONEY, align="center")
    put(ws, rr, 4, f"=SUMIFS({P}!G5:G{LAST_P},{P}!F5:F{LAST_P},A{rr},{P}!I5:I{LAST_P},\"نعم\")", BLUE, MONEY, align="center")
ws.merge_cells(start_row=23, start_column=1, end_row=23, end_column=4)
put(ws, 23, 1, "نسبة صفر تعرض كما سجلتها فقط ومعالجتها يؤكدها المكتب. " + DISCLAIMER, font=BOLD)
ws.row_dimensions[23].height = 42

# 8 follow-up, internal deadline and handoff --------------------------------
ws = sheet("Follow-up", [52, 22, 52], "متابعة دورة الفاتورة والموعد الداخلي وملف التسليم — SAMPLE v4",
           "موعد داخلي لتسليم ملف التسليم للمكتب فقط، ليس موعدا ضريبيا رسميا ولا إرشادا ضريبيا. تجهيز بيانات فقط.")
follow = [
    ("فواتير مسودة", f'=COUNTIF({S}!I5:I{LAST_S},"مسودة")'),
    ("فواتير جاهزة للرفع", f'=COUNTIF({S}!I5:I{LAST_S},"جاهزة للرفع")'),
    ("فواتير مرفوعة بانتظار القرار", f'=COUNTIF({S}!I5:I{LAST_S},"مرفوعة")'),
    ("فواتير مقبولة", f'=COUNTIF({S}!I5:I{LAST_S},"مقبولة")'),
    ("فواتير مرفوضة", f'=COUNTIF({S}!I5:I{LAST_S},"مرفوضة")'),
    ("فواتير تحتاج إصلاح", f'=COUNTIF({S}!I5:I{LAST_S},"تحتاج إصلاح")'),
    ("اشعارات دائنة تخفض المخرجات", f'=COUNTIF({S}!I5:I{LAST_S},"إشعار دائن")'),
    ("فواتير ملغاة لا تدخل الرقم الجاهز لمراجعة المكتب", f'=COUNTIF({S}!I5:I{LAST_S},"ملغاة")'),
    ("مستندات ناقصة", f'=COUNTIFS({C}!A5:A{LAST_C},"مستند ناقص",{C}!E5:E{LAST_C},"ناقص")'),
    ("بنود غير مكتملة", f'=COUNTIF({C}!E5:E{LAST_C},"ناقص")+COUNTIF({C}!E5:E{LAST_C},"قيد الانتظار")'),
    ("بنود متأخرة عن موعدها", f'=SUMPRODUCT(({C}!D5:D{LAST_C}<>"")*({C}!D5:D{LAST_C}<TODAY())*({C}!E5:E{LAST_C}<>"تم")*({C}!E5:E{LAST_C}<>"لا ينطبق"))'),
    ("إيصالات خصم غير مكتملة منفصلة", f'=COUNTIF({W}!I5:I{LAST_W},"قيد الانتظار")+COUNTIF({W}!I5:I{LAST_W},"ناقص")'),
]
r = 4
put(ws, r, 1, "متابعة دورة الفاتورة والمستندات", HEAD, font=HEAD_F)
put(ws, r, 2, "العدد", HEAD, font=HEAD_F, align="center"); put(ws, r, 3, "ملاحظة", HEAD, font=HEAD_F, align="center"); r += 1
for label, formula in follow:
    put(ws, r, 1, label, SUB, font=BOLD)
    put(ws, r, 2, formula, BLUE, '0', font=BOLD, align="center")
    put(ws, r, 3, "تجهيز ومتابعة فقط، القرار للمكتب الخارجي")
    r += 1
r += 1
handoff = [
    "ملف التسليم: ملخص الفترة + كشف المبيعات وحالاتها + كشف المشتريات + صور إيصالات الخصم منفصلة + قائمة المستندات الناقصة بمسؤول وموعد.",
    "راجع فحوصات الفرق الصفري والبنود المتأخرة قبل التسليم، وسجل من أعد ومن استلم في المكتب.",
    "الموعد الداخلي في ورقة شرح وإعدادات تنظيمي فقط، وأكد أي موعد رسمي مع المكتب الخارجي.",
    "اقفل الشهر في تطبيق الويب بعد اعتماد ملف التسليم، واحفظ نسخة احتياطية JSON قبل أي مسح.",
    DISCLAIMER,
]
for n in handoff:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
    put(ws, r, 1, "• " + n, font=BOLD); ws.row_dimensions[r].height = 36; r += 1


# 8b v4 analysis ------------------------------------------------------------
ws = sheet("V4-Analysis", [52, 22, 58], "V4 analysis — apportionment, withholding, credit chain, escalation, waterfall SAMPLE",
           "مذكرات مراجعة داخلية فقط: توزيع مدخلات ومطابقة خصم ربعية وسلسلة إشعارات وتصعيد بمهلة داخلية وشلال. لا تقديم ولا استشارة.")
r = 4
put(ws, r, 1, "مذكرة توزيع ضريبة المدخلات", HEAD, font=HEAD_F); put(ws, r, 2, "القيمة", HEAD, font=HEAD_F, align="center"); put(ws, r, 3, "ملاحظة", HEAD, font=HEAD_F, align="center"); r += 1
app_rows = [
    ("مبيعات خاضعة للمذكرة إدخال", 900000, MONEY, YELLOW, "SAMPLE"),
    ("مبيعات غير خاضعة للمذكرة إدخال", 112600.50, MONEY, YELLOW, "SAMPLE"),
    ("نسبة استرداد المشترك %", "=IF((B5+B6)=0,100,ROUND(B5/(B5+B6)*100,2))", PCT, BLUE, "مذكرة فقط"),
    ("مدخلات مباشرة خاضعة", f'=SUMIFS({P}!G5:G{LAST_P},{P}!N5:N{LAST_P},"مباشر خاضع")', MONEY, BLUE, ""),
    ("مدخلات مباشرة غير خاضعة", f'=SUMIFS({P}!G5:G{LAST_P},{P}!N5:N{LAST_P},"مباشر غير خاضع")', MONEY, BLUE, ""),
    ("مدخلات مشتركة", f'=SUMIFS({P}!G5:G{LAST_P},{P}!N5:N{LAST_P},"مشترك")', MONEY, BLUE, ""),
    ("قابل للاسترداد من المشترك مذكرة", "=ROUND(B10*B7/100,2)", MONEY, BLUE, ""),
    ("قابل للاسترداد مذكرة", "=ROUND(B8+B11,2)", MONEY, BLUE, "لا يغير الرقم الجاهز تلقائيا"),
    ("غير قابل مذكرة", f"=ROUND({IN_ALL}-B12,2)", MONEY, BLUE, ""),
    ("فرق المذكرة عن المحسوب المدخل", f"=ROUND(B12-{IN_DED},2)", MONEY, BLUE, "قرار المكتب"),
    ("فحص صفر توزيع: قابل + غير قابل − كل المدخلات", f"=ROUND(B12+B13-{IN_ALL},2)", MONEY, BLUE, "يجب أن يكون صفرا"),
]
for label, val, fmt, fill, note in app_rows:
    put(ws, r, 1, label, SUB, font=BOLD)
    put(ws, r, 2, val, fill, fmt, font=BOLD, align="center")
    put(ws, r, 3, note)
    r += 1
r += 1
put(ws, r, 1, "مطابقة خصم وقائمة تجهيز ربعية وشلال", HEAD, font=HEAD_F); put(ws, r, 2, "القيمة", HEAD, font=HEAD_F, align="center"); r += 1
misc = [
    ("إجمالي الخصم في القائمة الربعية تجهيز", f"=SUM({W}!H5:H{LAST_W})", "تجهيز فقط، من غير تقديم نموذج رسمي"),
    ("خصم خصمناه من الموردين", f'=SUMIFS({W}!H5:H{LAST_W},{W}!E5:E{LAST_W},"خصمناه من المورد")', ""),
    ("خصم خصمه العملاء منا", f'=SUMIFS({W}!H5:H{LAST_W},{W}!E5:E{LAST_W},"خصمه العملاء منا")', ""),
    ("فحص صفر خصم ربعي: الكل − الاتجاهين", f'=ROUND(SUM({W}!H5:H{LAST_W})-SUMIFS({W}!H5:H{LAST_W},{W}!E5:E{LAST_W},"خصمناه من المورد")-SUMIFS({W}!H5:H{LAST_W},{W}!E5:E{LAST_W},"خصمه العملاء منا"),2)', "يجب أن يكون صفرا"),
    ("عدد إشعارات دائنة في السلسلة", f'=COUNTIF({S}!I5:I{LAST_S},"إشعار دائن")', "اربط كل إشعار بمرجع أصلي في التطبيق"),
    ("ضريبة إشعارات دائنة", f'=ABS(SUMIFS({S}!G5:G{LAST_S},{S}!I5:I{LAST_S},"إشعار دائن"))', ""),
    ("بنود تصعيد رفض أو إصلاح أو مرفوعة أو جاهزة أو مسودة", f'=COUNTIF({S}!I5:I{LAST_S},"مرفوضة")+COUNTIF({S}!I5:I{LAST_S},"تحتاج إصلاح")+COUNTIF({S}!I5:I{LAST_S},"مرفوعة")+COUNTIF({S}!I5:I{LAST_S},"جاهزة للرفع")+COUNTIF({S}!I5:I{LAST_S},"مسودة")', "مهلة داخلية في التطبيق ليست رسمية"),
    ("شلال: مخرجات فواتير", f"={OUT_VAT}", ""),
    ("شلال: بعد تسويات المخرجات", "='Summary'!B8", ""),
    ("شلال: الرقم الجاهز لمراجعة المكتب", "='Summary'!B15", "آخر خطوة تراكمية"),
    ("فحص صفر شلال: آخر خطوة − الرقم الجاهز", "=ROUND(B{0}-'Summary'!B15,2)".format(r + 9), "يجب أن يكون صفرا"),
]
for label, formula, note in misc:
    put(ws, r, 1, label, SUB, font=BOLD)
    put(ws, r, 2, formula, BLUE, MONEY if "عدد" not in label and "بنود" not in label else '0', font=BOLD, align="center")
    put(ws, r, 3, note)
    r += 1
ws.merge_cells(start_row=r + 1, start_column=1, end_row=r + 1, end_column=3)
put(ws, r + 1, 1, DISCLAIMER, font=BOLD); ws.row_dimensions[r + 1].height = 40


# 1 settings ---------------------------------------------------------------
ws = sheet("Guide", [34, 26, 70], "مكتب تجهيز القيمة المضافة والفوترة الإلكترونية — SAMPLE",
           "تجهيز بيانات المبيعات والمشتريات وحالة رفع الفواتير الإلكترونية وإيصالات الخصم والمستندات الناقصة، ثم تسليم ملف مرتب للمكتب الخارجي.")
rows = [
    ("الفترة الجاهز للمراجعةة (SAMPLE)", "يناير 2026", "غيرها كل فترة؛ انسخ الملف وامسح الإدخالات الصفراء فقط لبدء فترة جديدة."),
    ("الشركة (SAMPLE)", "شركة المثال SAMPLE", "اسم خيالي للعرض فقط."),
    ("المكتب الخارجي (SAMPLE)", "مكتب المحاسبة الخارجي SAMPLE", "المسؤول عن مراجعة الرقم الجاهز لمراجعة المكتب وتقديم الإقرار."),
    ("نسبة ضريبة القيمة المضافة الافتراضية %", 14, "افتراض قابل للتعديل في كل فاتورة — أكد النسبة الصحيحة مع المكتب الخارجي."),
    ("نسبة خصم السلع الافتراضية %", 1, "افتراض قابل للتعديل في كل إيصال."),
    ("نسبة خصم الخدمات الافتراضية %", 5, "افتراض قابل للتعديل في كل إيصال."),
    ("العملة", "جنيه مصري (EGP)", "كل المبالغ بالجنيه، والتقريب لأقرب قرش."),
    ("موعد التسليم الداخلي للمكتب (SAMPLE)", "06/02/2026", "موعد داخلي فقط وليس موعدا ضريبيا رسميا ولا إرشادا ضريبيا، أكد المواعيد الرسمية مع المكتب."),
    ("تنبيه قبل الموعد الداخلي بأيام", 5, "تنبيه تنظيمي داخلي لتجهيز ملف التسليم."),
    ("الإصدار", "v4 للاستخدام الحقيقي — 31/12/2026", "توزيع مدخلات ومطابقة خصم ربعية وسلسلة إشعارات دائنة وتصعيد رفض وشلال، مع ترحيل v1-v3. تجهيز فقط."),
    ("مبيعات خاضعة لمذكرة التوزيع SAMPLE", 900000, "إدخال في ورقة V4-Analysis، مذكرة مراجعة فقط."),
    ("مبيعات غير خاضعة لمذكرة التوزيع SAMPLE", 112600.50, "إدخال في ورقة V4-Analysis، القرار للمكتب."),
]
r = 4
for label, val, note in rows:
    put(ws, r, 1, label, SUB, font=BOLD)
    put(ws, r, 2, val, YELLOW, PCT if isinstance(val, (int, float)) else None, align="center")
    put(ws, r, 3, note)
    ws.row_dimensions[r].height = 26; r += 1
guide = [
    "الأصفر = إدخال يدوي، الأزرق = معادلة حية لا تكتب فوقها.",
    "حالة الفاتورة الإلكترونية: مسودة ثم جاهزة للرفع ثم مرفوعة ثم مقبولة أو مرفوضة أو تحتاج إصلاح أو إشعار دائن يخفض المخرجات أو ملغاة لا تدخل الرقم الجاهز لمراجعة المكتب.",
    "«قابلة للخصم في التجهيز» تعني أن ضريبة مدخلات المشتريات دخلت الرقم الجاهز لمراجعة المكتب — القرار النهائي للمكتب الخارجي.",
    "Withholding تتابع لوحدها ولا تخصم من رقم ضريبة القيمة المضافة الجاهز للمراجعة في هذا الملف.",
    "الرقم النهائي في ملخص الفترة «جاهز لمراجعة المكتب» وليس إقرارا ضريبيا ولا يعني وحده أن هذا المبلغ واجب السداد.",
    "Adjustments مبلغ بإشارة موجبة أو سالبة على المخرجات أو المدخلات بسبب واعتماد، وتدخل الرقم الجاهز لمراجعة المكتب منفصلة عن الفواتير.",
    "فحص الجاهزية قبل التسليم تمنع اعتبار ملف التسليم جاهزة عند وجود فاتورة مرفوضة أو تحتاج إلى إصلاح أو مسودة أو جاهزة للرفع ولم ترفع أو مستند ناقص أو فرق مطابقة بلا تفسير.",
    "أرصدة حسابات ضريبة المخرجات والمدخلات في ورقة Readiness-GL تدخل من دفاترك، واي فرق يحتاج تفسير مكتوب.",
    "ورقة V4-Analysis مذكرات مراجعة: توزيع المدخلات لا يغير الرقم الجاهز تلقائيا، والقائمة الربعية تجهيز فقط من غير تقديم أي نموذج رسمي، وسلسلة الإشعارات والتصعيد بمهلة داخلية ليست رسمية.",
    DISCLAIMER,
]
r += 1
for g in guide:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
    put(ws, r, 1, "• " + g, font=BOLD if g == DISCLAIMER else NORMAL)
    ws.row_dimensions[r].height = 34; r += 1


order = ["Home","Sales","Purchases","Adjustments","Withholding","Documents","Readiness-GL","Follow-up","V4-Analysis","Summary","Dashboard-Checks","Guide"]
wb._sheets = [wb[n] for n in order]
wb.active = wb["Home"]
wb.properties.creator = "Ahmed Ezzat Ahmed"
wb.properties.title = "VAT/ETA Preparation Tracker v4 — SAMPLE"
wb.properties.description = "SAMPLE VAT/ETA data preparation tracker. Not tax filing or tax advice."
wb.save(OUT)
print("saved", OUT)
