#!/usr/bin/env python3
"""Build construction-job-costing.xlsx — معمار MI'MAR v3 (2026-12-27, SAMPLE data).

Reads sample-data.csv beside this script (the same unified CSV the web app
exports/imports) and writes an 9-sheet Arabic RTL workbook:
yellow = input, blue = live formula. No macros, no external links.

Usage: python3 build_workbook.py [output.xlsx]
"""
import csv
import sys
from datetime import date, datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

HERE = Path(__file__).resolve().parent
BASALT, STONE, BRASS = "14110C", "F5ECDB", "C19A4B"
YELLOW, BLUE = "FFF2CC", "DDEBF7"
MONEY, MONEY0, PCT, DATEFMT = '#,##0.00', '#,##0', '0.0%', 'yyyy-mm-dd'
thin = Side(style="thin", color="DDD0B4")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
HDR_FILL = PatternFill("solid", fgColor=BASALT)
HDR_FONT = Font(name="Calibri", bold=True, color=STONE, size=11)
TITLE_FONT = Font(name="Calibri", bold=True, color=BASALT, size=17)
SUB_FONT = Font(name="Calibri", color="6F6350", size=11)
IN_FILL, F_FILL = PatternFill("solid", fgColor=YELLOW), PatternFill("solid", fgColor=BLUE)
F_FONT = Font(name="Calibri", color="1F4E79")
BOLD = Font(name="Calibri", bold=True)
WRAP = Alignment(wrap_text=True, vertical="center")
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)

METHODS = ["نسبة إنجاز BOQ", "تكلفة إلى تكلفة", "مستخلصات معتمدة"]
CATEGORIES = ["مواد", "عمالة", "معدات", "مقاولو باطن", "أخرى"]


def load_csv(path):
    with open(path, encoding="utf-8-sig", newline="") as fh:
        rows = list(csv.DictReader(fh))
    data = {"project": [], "boq": [], "certificate": [], "cost": []}
    for r in rows:
        if r["record_type"] in data:
            data[r["record_type"]].append(r)
    if not data["project"]:
        raise SystemExit(f"No project rows in {path}")
    return data


def fnum(v):
    try:
        return float(str(v).replace(",", "") or 0)
    except ValueError:
        return 0.0


def pdate(v):
    try:
        return datetime.strptime((v or "").strip(), "%Y-%m-%d").date()
    except ValueError:
        return None


def setup(ws, title, subtitle, widths, landscape=True, freeze="A5", repeat="1:4"):
    ws.sheet_view.rightToLeft = True
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "landscape" if landscape else "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.page_margins.left = ws.page_margins.right = 0.3
    ws.page_margins.top = ws.page_margins.bottom = 0.45
    ws.oddHeader.center.text = "مِعمار MI'MAR — تكاليف مقاولات (SAMPLE)"
    ws.oddFooter.center.text = "صفحة &P من &N"
    ws.print_title_rows = repeat
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max(len(widths), 4))
    c = ws.cell(row=1, column=1, value=title)
    c.font, c.alignment = TITLE_FONT, Alignment(vertical="center")
    ws.row_dimensions[1].height = 30
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max(len(widths), 4))
    c = ws.cell(row=2, column=1, value=subtitle)
    c.font, c.alignment = SUB_FONT, WRAP
    ws.row_dimensions[2].height = 30
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    if freeze:
        ws.freeze_panes = freeze
    return ws


def header(ws, row, labels):
    for i, label in enumerate(labels, 1):
        c = ws.cell(row=row, column=i, value=label)
        c.fill, c.font, c.alignment, c.border = HDR_FILL, HDR_FONT, CENTER, BORDER
    ws.row_dimensions[row].height = 42
    ws.auto_filter.ref = f"A{row}:{get_column_letter(len(labels))}{row}"


def put(ws, row, col, value, kind="in", fmt=None, align=None):
    c = ws.cell(row=row, column=col, value=value)
    c.fill = IN_FILL if kind == "in" else F_FILL
    if kind == "f":
        c.font = F_FONT
    c.border = BORDER
    c.alignment = align or Alignment(vertical="center", wrap_text=True)
    if fmt:
        c.number_format = fmt
    return c


def guard(col_letter, row, formula):
    return f'=IF({col_letter}{row}="","",{formula})'


def build(out_path):
    data = load_csv(HERE / "sample-data.csv")
    code_by_id = {p["id"]: p["code"] for p in data["project"]}
    wb = Workbook()

    # ---------- 1) شرح ----------
    ws = wb.active
    ws.title = "شرح"
    setup(ws, "مِعمار MI'MAR — دفتر تكاليف المقاولات والمستخلصات",
          "بيانات SAMPLE خيالية بالكامل لأغراض محفظة الأعمال والتعلم · أصفر = إدخال · أزرق = معادلة حية",
          [34, 110], landscape=False, freeze=None, repeat="1:2")
    notes = [
        ("الغرض", "متابعة مشاريع مقاولات من المقايسة BOQ وموازنة التكلفة إلى المستخلصات والاحتفاظات والدفعات المقدمة والتكاليف والالتزامات، مع WIP وفوترة زائدة/ناقصة وهامش متوقع عند الإتمام."),
        ("ترتيب العمل", "1) عرّف المشروع والعقد ونسبة الاحتفاظ والدفعة المقدمة وETC في «مشاريع-عقود». 2) أدخل بنود المقايسة ونسب إنجازها. 3) سجّل المستخلصات والتحصيل. 4) سجّل التكاليف ملتزمًا وفعليًا. 5) راجع «لوحة-مؤشرات» والفحوصات الصفرية و«ذمم-واحتفاظ»."),
        ("المستخلص", "الاحتفاظ = إجمالي المستخلص × نسبة احتفاظ المشروع. الصافي = الإجمالي − الاحتفاظ − استرداد الدفعة المقدمة − خصومات أخرى. الذمة = الصافي − المحصّل."),
        ("الدفعة المقدمة", "رصيدها = المستلم − مجموع الاستردادات بالمستخلصات. الاسترداد المتوقع إرشادي = إجمالي المستخلص × (المقدم المستلم ÷ قيمة العقد)."),
        ("الإيراد المكتسب", "افتراض قابل للتعديل من «لوحة-مؤشرات» (خلية B3): نسبة إنجاز بنود BOQ، أو تكلفة إلى تكلفة (قيمة العقد × الفعلي ÷ النهائية المتوقعة)، أو المستخلصات المعتمدة — وبحد أقصى قيمة العقد. افتراض عرض تعليمي مبسط وليس سياسة ملزمة."),
        ("WIP والفوترة", "WIP / فوترة ناقصة = MAX(المكتسب − المفوتر، 0). فوترة زائدة = MAX(المفوتر − المكتسب، 0)."),
        ("التكلفة والهامش", "النهائية المتوقعة = الفعلية + ETC (تكلفة متبقية متوقعة قابلة للتعديل لكل مشروع). الهامش المتوقع = قيمة العقد − النهائية المتوقعة. الالتزام المتبقي = MAX(الملتزم − الفعلي، 0)."),
        ("الصفوف الاحتياطية", "كل شيت إدخال فيه صفوف فارغة مهيأة بالمعادلات؛ املأ الأصفر فقط وستتحرك المؤشرات. لا تكتب فوق الأزرق."),
        ("فترة جديدة", "انسخ الملف، ثم امسح قيم الخلايا الصفراء فقط في شيتات الإدخال وابدأ من جديد — المعادلات تبقى."),
        ("حدود النموذج", "مشروع محفظة/تعلم ببيانات خيالية موسومة SAMPLE. لا يقدم استشارة قانونية أو تعاقدية، ولا يغني عن مراجعة مختصة قبل أي قرار."),
        ("الاصدار v3 2026-12-27", "جدول قيم من بنود المقايسة بمواد مخزنة بالموقع ورصيد للانتهاء وفرق عن اجمالي العقد، وفحص محصل ومستحق واحتفاظ لكل مشروع في شيت جدول-القيم-وفحص. المواد المخزنة لا تضاف للمكتسب المركب."),
        ("الاصدار v2 2026-12-27", "دورة مستخلص مسودة الى مقدم الى معتمد الى مصدق الى مدفوع (المسودة والمقدم لا يدخلان المفوتر)، اوامر تغيير معتمدة، احتفاظ مفرج عنه، جدول استرداد مقدم، وقفل شهر في تطبيق الويب. الويب يبدأ فارغا وSAMPLE اختياري معلن."),
        ("المعدّ", "أحمد عزت أحمد — محاسب. العرض التجريبي: https://ahmedezzat72.github.io/construction-job-costing/"),
    ]
    r = 4
    for label, text in notes:
        a = ws.cell(row=r, column=1, value=label)
        a.font, a.alignment, a.border = BOLD, WRAP, BORDER
        a.fill = PatternFill("solid", fgColor="F1E5C9")
        b = ws.cell(row=r, column=2, value=text)
        b.alignment, b.border = WRAP, BORDER
        ws.row_dimensions[r].height = 46
        r += 1

    # ---------- 2) مشاريع-عقود ----------
    P_HDR = ["كود المشروع", "اسم المشروع", "العميل", "الموقع", "الحالة", "قيمة العقد",
             "تاريخ البدء", "الانتهاء المتوقع", "نسبة الاحتفاظ", "دفعة مقدمة مستلمة",
             "تكلفة متبقية ETC", "قيمة المقايسة", "موازنة تكلفة BOQ", "مكتسب BOQ",
             "إنجاز مادي %", "مستخلصات مفوترة", "احتفاظ محتجز", "مقدم مسترد",
             "رصيد دفعة مقدمة", "صافي مستخلصات", "محصّل", "ذمة مستخلصات",
             "ملتزم به", "تكلفة فعلية", "التزام متبقٍ", "نهائية متوقعة",
             "إيراد مكتسب (الافتراض)", "WIP / فوترة ناقصة", "فوترة زائدة",
             "هامش مكتسب", "هامش متوقع نهائي", "هامش متوقع %",
             "اوامر تغيير معتمدة", "احتفاظ مفرج عنه", "اجمالي العقد", "احتفاظ محتجز صافي"]
    P_FIRST, P_LAST = 5, 20  # 16 rows
    ws = wb.create_sheet("مشاريع-عقود")
    setup(ws, "المشاريع والعقود — SAMPLE",
          "أصفر: عقد واحتفاظ ومقدم وETC · أزرق: مجاميع حية من المقايسة والمستخلصات والتكاليف",
          [13, 26, 18, 20, 11, 16, 13, 13, 12, 17, 16] + [16] * 25)
    header(ws, 4, P_HDR)
    dv = DataValidation(type="list", formula1='"جارٍ,مكتمل,متوقف"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add(f"E{P_FIRST}:E{P_LAST}")
    dv_pct = DataValidation(type="decimal", operator="between", formula1="0", formula2="1",
                            allow_blank=True, showErrorMessage=True,
                            errorTitle="نسبة الاحتفاظ", error="أدخل نسبة بين 0% و100%.")
    ws.add_data_validation(dv_pct)
    dv_pct.add(f"I{P_FIRST}:I{P_LAST}")
    for i in range(P_FIRST, P_LAST + 1):
        p = data["project"][i - P_FIRST] if i - P_FIRST < len(data["project"]) else None
        vals = [p["code"], p["name"], p["client"], p["location"], p["status"],
                fnum(p["contract_value"]), pdate(p["start_date"]), pdate(p["end_date"]),
                fnum(p["retention_pct"]) / 100, fnum(p["advance_received"]),
                fnum(p["forecast_etc"])] if p else [None] * 11
        fmts = [None, None, None, None, None, MONEY, DATEFMT, DATEFMT, PCT, MONEY, MONEY]
        for col, (v, fmt) in enumerate(zip(vals, fmts), 1):
            put(ws, i, col, v, "in", fmt)
        F = {
            12: f"SUMIFS('مقايسة-BOQ'!$G$5:$G$44,'مقايسة-BOQ'!$A$5:$A$44,$A{i})",
            13: f"SUMIFS('مقايسة-BOQ'!$I$5:$I$44,'مقايسة-BOQ'!$A$5:$A$44,$A{i})",
            14: f"SUMIFS('مقايسة-BOQ'!$K$5:$K$44,'مقايسة-BOQ'!$A$5:$A$44,$A{i})",
            15: f"IF($L{i}=0,0,$N{i}/$L{i})",
            16: f"SUMIFS(مستخلصات!$D$5:$D$36,مستخلصات!$A$5:$A$36,$A{i},مستخلصات!$P$5:$P$36,\"<>مسودة\",مستخلصات!$P$5:$P$36,\"<>مقدم\")",
            17: f"SUMIFS(مستخلصات!$F$5:$F$36,مستخلصات!$A$5:$A$36,$A{i},مستخلصات!$P$5:$P$36,\"<>مسودة\",مستخلصات!$P$5:$P$36,\"<>مقدم\")",
            18: f"SUMIFS(مستخلصات!$G$5:$G$36,مستخلصات!$A$5:$A$36,$A{i},مستخلصات!$P$5:$P$36,\"<>مسودة\",مستخلصات!$P$5:$P$36,\"<>مقدم\")",
            19: f"$J{i}-$R{i}",
            20: f"SUMIFS(مستخلصات!$I$5:$I$36,مستخلصات!$A$5:$A$36,$A{i},مستخلصات!$P$5:$P$36,\"<>مسودة\",مستخلصات!$P$5:$P$36,\"<>مقدم\")",
            21: f"SUMIFS(مستخلصات!$J$5:$J$36,مستخلصات!$A$5:$A$36,$A{i},مستخلصات!$P$5:$P$36,\"<>مسودة\",مستخلصات!$P$5:$P$36,\"<>مقدم\")",
            22: f"$T{i}-$U{i}",
            23: f"SUMIFS('تكاليف-التزامات'!$F$5:$F$64,'تكاليف-التزامات'!$A$5:$A$64,$A{i})",
            24: f"SUMIFS('تكاليف-التزامات'!$G$5:$G$64,'تكاليف-التزامات'!$A$5:$A$64,$A{i})",
            25: f"MAX($W{i}-$X{i},0)",
            26: f"$X{i}+$K{i}",
            27: (f"MIN($AI{i},IF('لوحة-مؤشرات'!$B$3=\"تكلفة إلى تكلفة\","
                 f"IF($Z{i}=0,0,$AI{i}*MIN(1,$X{i}/$Z{i})),"
                 f"IF('لوحة-مؤشرات'!$B$3=\"مستخلصات معتمدة\",$P{i},$N{i})))"),
            28: f"MAX($AA{i}-$P{i},0)",
            29: f"MAX($P{i}-$AA{i},0)",
            30: f"$AA{i}-$X{i}",
            31: f"$AI{i}-$Z{i}",
            32: f"IF($AI{i}=0,0,$AE{i}/$AI{i})",
        }
        for col, formula in F.items():
            put(ws, i, col, guard("A", i, formula), "f", PCT if col in (15, 32) else MONEY)
        put(ws, i, 33, fnum(p.get("variations")) if p else None, "in", MONEY)
        put(ws, i, 34, fnum(p.get("retention_released")) if p else None, "in", MONEY)
        put(ws, i, 35, guard("A", i, f"$F{i}+$AG{i}"), "f", MONEY)
        put(ws, i, 36, guard("A", i, f"$Q{i}-$AH{i}"), "f", MONEY)
    tot = P_LAST + 1
    put(ws, tot, 1, "الإجمالي", "f")
    ws.cell(row=tot, column=1).font = BOLD
    for col in list(range(6, 37)):
        if col in (7, 8, 9, 15, 32):
            put(ws, tot, col, None, "f")
            continue
        L = get_column_letter(col)
        put(ws, tot, col, f"=SUM({L}{P_FIRST}:{L}{P_LAST})", "f", MONEY)
    ws.conditional_formatting.add(f"AE{P_FIRST}:AE{P_LAST}",
        CellIsRule(operator="lessThan", formula=["0"],
                   fill=PatternFill("solid", fgColor="F8CBAD"), font=Font(color="7C2716", bold=True)))
    ws.conditional_formatting.add(f"AC{P_FIRST}:AC{P_LAST}",
        CellIsRule(operator="greaterThan", formula=["0"],
                   fill=PatternFill("solid", fgColor="FCE4D6")))

    # ---------- 3) مقايسة-BOQ ----------
    B_FIRST, B_LAST = 5, 44
    ws = wb.create_sheet("مقايسة-BOQ")
    setup(ws, "المقايسة BOQ وموازنة التكلفة — SAMPLE",
          "قيمة البند = كمية × سعر عقد · موازنة = كمية × تكلفة وحدة مخططة · مكتسب = قيمة × إنجاز%",
          [14, 12, 34, 12, 14, 16, 17, 17, 17, 12, 17, 17, 17])
    header(ws, 4, ["كود المشروع", "كود البند", "وصف البند", "الوحدة", "الكمية",
                   "سعر عقد الوحدة", "قيمة البند", "تكلفة وحدة مخططة",
                   "موازنة تكلفة البند", "نسبة الإنجاز", "مكتسب البند", "مواد مخزنة بالموقع", "رصيد للانتهاء"])
    dv_pct = DataValidation(type="decimal", operator="between", formula1="0", formula2="1",
                            allow_blank=True, showErrorMessage=True,
                            errorTitle="نسبة الإنجاز", error="أدخل نسبة بين 0% و100%.")
    ws.add_data_validation(dv_pct)
    dv_pct.add(f"J{B_FIRST}:J{B_LAST}")
    for i in range(B_FIRST, B_LAST + 1):
        b = data["boq"][i - B_FIRST] if i - B_FIRST < len(data["boq"]) else None
        vals = [code_by_id.get(b["project_id"], ""), b["code"], b["description"], b["unit"],
                fnum(b["qty"]), fnum(b["rate"]), None, fnum(b["cost_rate"]), None,
                fnum(b["pct_complete"]) / 100, None,
                fnum(b.get("stored_materials")), None] if b else [None] * 13
        for col, v in enumerate(vals, 1):
            if col in (7, 9, 11, 13):
                formula = {7: f"$E{i}*$F{i}", 9: f"$E{i}*$H{i}", 11: f"$G{i}*$J{i}",
                           13: f"$G{i}-$K{i}"}[col]
                put(ws, i, col, guard("A", i, formula), "f", MONEY)
            else:
                fmt = PCT if col == 10 else (MONEY if col == 12 else (MONEY0 if col in (5, 6, 8) else None))
                put(ws, i, col, v, "in", fmt)
    tot = B_LAST + 1
    put(ws, tot, 1, "الإجمالي", "f")
    for col in (7, 9, 11, 12, 13):
        L = get_column_letter(col)
        put(ws, tot, col, f"=SUM({L}{B_FIRST}:{L}{B_LAST})", "f", MONEY)

    # ---------- 4) مستخلصات ----------
    C_FIRST, C_LAST = 5, 36
    ws = wb.create_sheet("مستخلصات")
    setup(ws, "المستخلصات — شهادات تقدم الأعمال SAMPLE",
          "احتفاظ = إجمالي × نسبة المشروع · صافي = إجمالي − احتفاظ − استرداد مقدم − خصومات · ذمة = صافي − محصّل",
          [14, 20, 13, 17, 12, 16, 16, 14, 17, 17, 17, 13, 12, 14, 16, 14])
    header(ws, 4, ["كود المشروع", "المستخلص", "التاريخ", "الإجمالي", "نسبة الاحتفاظ",
                   "الاحتفاظ", "استرداد دفعة مقدمة", "خصومات أخرى", "الصافي المستحق",
                   "المحصّل", "الذمة", "تاريخ الاستحقاق", "أيام التأخير",
                   "فئة العمر", "استرداد متوقع إرشادي", "حالة المستخلص"])
    dv_status = DataValidation(type="list", formula1='"مسودة,مقدم,معتمد,مصدق,مدفوع"', allow_blank=True)
    ws.add_data_validation(dv_status)
    dv_status.add(f"P{C_FIRST}:P{C_LAST}")
    for i in range(C_FIRST, C_LAST + 1):
        c = data["certificate"][i - C_FIRST] if i - C_FIRST < len(data["certificate"]) else None
        inputs = {1: code_by_id.get(c["project_id"], "") if c else None,
                  2: c["code"] if c else None, 3: pdate(c["date"]) if c else None,
                  4: fnum(c["gross"]) if c else None,
                  7: fnum(c["advance_recovery"]) if c else None,
                  8: fnum(c["deductions"]) if c else None,
                  10: fnum(c["collected"]) if c else None,
                  12: pdate(c["due_date"]) if c else None,
                  16: (c.get("cert_status") or "مصدق") if c else None}
        for col in range(1, 17):
            if col in inputs:
                fmt = DATEFMT if col in (3, 12) else (MONEY if col in (4, 7, 8, 10) else None)
                put(ws, i, col, inputs[col], "in", fmt)
        F = {
            5: f"IFERROR(INDEX('مشاريع-عقود'!$I$5:$I$20,MATCH($A{i},'مشاريع-عقود'!$A$5:$A$20,0)),0)",
            6: f"ROUND($D{i}*$E{i},2)",
            9: f"$D{i}-$F{i}-$G{i}-$H{i}",
            11: f"$I{i}-$J{i}",
            13: f"IF($L{i}=\"\",0,'لوحة-مؤشرات'!$B$4-$L{i})",
            14: (f"IF($K{i}<=0,\"مسدد\",IF($M{i}<=0,\"غير مستحق\",IF($M{i}<=30,\"1–30\","
                 f"IF($M{i}<=60,\"31–60\",IF($M{i}<=90,\"61–90\",\"أكثر من 90\")))))"),
            15: (f"IFERROR($D{i}*INDEX('مشاريع-عقود'!$J$5:$J$20,MATCH($A{i},'مشاريع-عقود'!$A$5:$A$20,0))"
                 f"/INDEX('مشاريع-عقود'!$F$5:$F$20,MATCH($A{i},'مشاريع-عقود'!$A$5:$A$20,0)),0)"),
        }
        for col, formula in F.items():
            fmt = PCT if col == 5 else (MONEY if col in (6, 9, 11, 15) else None)
            put(ws, i, col, guard("A", i, formula), "f", fmt)
    tot = C_LAST + 1
    put(ws, tot, 1, "الإجمالي", "f")
    for col in (4, 6, 7, 8, 9, 10, 11):
        L = get_column_letter(col)
        put(ws, tot, col, f"=SUM({L}{C_FIRST}:{L}{C_LAST})", "f", MONEY)
    ws.conditional_formatting.add(f"K{C_FIRST}:K{C_LAST}",
        CellIsRule(operator="greaterThan", formula=["0"],
                   fill=PatternFill("solid", fgColor="FFF2CC")))

    # ---------- 5) تكاليف-التزامات ----------
    K_FIRST, K_LAST = 5, 64
    ws = wb.create_sheet("تكاليف-التزامات")
    setup(ws, "التكاليف والالتزامات — SAMPLE",
          "ملتزم به = ما ارتبطت به المنشأة · فعلي = ما تحقق · متبقٍ = MAX(ملتزم − فعلي، 0)",
          [14, 13, 16, 38, 24, 17, 17, 17])
    header(ws, 4, ["كود المشروع", "التاريخ", "الفئة", "الوصف", "المورد / الجهة",
                   "ملتزم به", "فعلي", "التزام متبقٍ"])
    dv = DataValidation(type="list", formula1='"' + ",".join(CATEGORIES) + '"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add(f"C{K_FIRST}:C{K_LAST}")
    for i in range(K_FIRST, K_LAST + 1):
        k = data["cost"][i - K_FIRST] if i - K_FIRST < len(data["cost"]) else None
        vals = [code_by_id.get(k["project_id"], ""), pdate(k["date"]), k["category"],
                k["description"], k["supplier"], fnum(k["committed"]), fnum(k["actual"])] \
            if k else [None] * 7
        for col, v in enumerate(vals, 1):
            fmt = DATEFMT if col == 2 else (MONEY if col in (6, 7) else None)
            put(ws, i, col, v, "in", fmt)
        put(ws, i, 8, guard("A", i, f"MAX($F{i}-$G{i},0)"), "f", MONEY)
    tot = K_LAST + 1
    put(ws, tot, 1, "الإجمالي", "f")
    for col in (6, 7, 8):
        L = get_column_letter(col)
        put(ws, tot, col, f"=SUM({L}{K_FIRST}:{L}{K_LAST})", "f", MONEY)

    # ---------- 6) لوحة-مؤشرات ----------
    ws = wb.create_sheet("لوحة-مؤشرات")
    setup(ws, "لوحة المؤشرات والفحوصات الصفرية — SAMPLE",
          "غيّر افتراض الإيراد المكتسب وتاريخ «كما في» بالأصفر وستتحرك كل الأرقام",
          [44, 24, 44, 24, 20, 20, 20], freeze=None, repeat="1:2")
    put(ws, 3, 1, "افتراض الإيراد المكتسب", "in")
    ws.cell(row=3, column=1).font = BOLD
    put(ws, 3, 2, METHODS[0], "in")
    dv = DataValidation(type="list", formula1='"' + ",".join(METHODS) + '"', allow_blank=False)
    ws.add_data_validation(dv)
    dv.add("B3")
    put(ws, 4, 1, "تاريخ «كما في» لأعمار الذمم", "in")
    ws.cell(row=4, column=1).font = BOLD
    put(ws, 4, 2, date(2026, 12, 26), "in", DATEFMT)
    P = "'مشاريع-عقود'"
    kpis = [
        ("قيمة العقود واوامر التغيير", f"=SUM({P}!AI5:AI20)"),
        ("قيمة المقايسات BOQ", f"=SUM({P}!L5:L20)"),
        ("موازنة تكلفة المقايسات", f"=SUM({P}!M5:M20)"),
        ("إيراد مكتسب (الافتراض الحالي)", f"=SUM({P}!AA5:AA20)"),
        ("مستخلصات مفوترة (إجمالي)", f"=SUM({P}!P5:P20)"),
        ("WIP / فوترة ناقصة", f"=SUM({P}!AB5:AB20)"),
        ("فوترة زائدة", f"=SUM({P}!AC5:AC20)"),
        ("صافي مستخلصات مستحق", f"=SUM({P}!T5:T20)"),
        ("محصّل من المستخلصات", f"=SUM({P}!U5:U20)"),
        ("ذمم مستخلصات", f"=SUM({P}!V5:V20)"),
        ("احتفاظات محتجزة صافي", f"=SUM({P}!AJ5:AJ20)"),
        ("دفعات مقدمة مستلمة", f"=SUM({P}!J5:J20)"),
        ("مقدم مسترد عبر المستخلصات", f"=SUM({P}!R5:R20)"),
        ("رصيد دفعات مقدمة", f"=SUM({P}!S5:S20)"),
        ("ملتزم به", f"=SUM({P}!W5:W20)"),
        ("تكلفة فعلية", f"=SUM({P}!X5:X20)"),
        ("التزام متبقٍ لم يتحول لتكلفة", f"=SUM({P}!Y5:Y20)"),
        ("تكلفة نهائية متوقعة", f"=SUM({P}!Z5:Z20)"),
        ("هامش مكتسب (مكتسب − فعلي)", f"=SUM({P}!AD5:AD20)"),
        ("هامش متوقع نهائي", f"=SUM({P}!AE5:AE20)"),
    ]
    r0 = 6
    header(ws, r0 - 1, ["المؤشر", "القيمة (جنيه)", "فحص صفري — الفرق يجب أن يكون 0.00", "الفرق"])
    for j, (label, formula) in enumerate(kpis):
        put(ws, r0 + j, 1, label, "f")
        put(ws, r0 + j, 2, formula, "f", MONEY)
    checks = [
        ("مستخلصات: إجمالي − احتفاظ − استرداد − خصومات − صافي",
         f"=SUM({P}!P5:P20)-SUM({P}!Q5:Q20)-SUM({P}!R5:R20)-SUM(مستخلصات!H5:H36)-SUM({P}!T5:T20)"),
        ("ذمم: صافي − محصّل − ذمة",
         f"=SUM({P}!T5:T20)-SUM({P}!U5:U20)-SUM({P}!V5:V20)"),
        ("مقدم: مستلم − مسترد − رصيد",
         f"=SUM({P}!J5:J20)-SUM({P}!R5:R20)-SUM({P}!S5:S20)"),
        ("WIP: مكتسب − مفوتر − WIP + فوترة زائدة",
         f"=SUM({P}!AA5:AA20)-SUM({P}!P5:P20)-SUM({P}!AB5:AB20)+SUM({P}!AC5:AC20)"),
        ("فئات التكلفة − التكلفة الفعلية",
         "=SUM(B29:B33)-SUM('تكاليف-التزامات'!G5:G64)"),
        ("نهائية متوقعة − فعلية − ETC",
         f"=SUM({P}!Z5:Z20)-SUM({P}!X5:X20)-SUM({P}!K5:K20)"),
        ("ذمم مشاريع − ذمم مستخلصات",
         f"=SUM({P}!V5:V20)-SUMIFS(مستخلصات!K5:K36,مستخلصات!P5:P36,\"<>مسودة\",مستخلصات!P5:P36,\"<>مقدم\")"),
        ("احتفاظ: اجمالي − مفرج عنه − محتجز صافي",
         f"=SUM({P}!Q5:Q20)-SUM({P}!AH5:AH20)-SUM({P}!AJ5:AJ20)"),
        ("عقد: اصلي + اوامر تغيير − اجمالي",
         f"=SUM({P}!F5:F20)+SUM({P}!AG5:AG20)-SUM({P}!AI5:AI20)"),
        ("فحص التحصيل: مفوتر − محصل − مستحق − احتفاظ اجمالي − استرداد − خصومات",
         f"=SUM({P}!P5:P20)-SUM({P}!U5:U20)-SUM({P}!V5:V20)-SUM({P}!Q5:Q20)-SUM({P}!R5:R20)-SUMIFS(مستخلصات!H5:H36,مستخلصات!P5:P36,\"<>مسودة\",مستخلصات!P5:P36,\"<>مقدم\")"),
        ("جدول القيم: مجدول − مكتسب مقايسة − رصيد للانتهاء",
         "=SUM('مقايسة-BOQ'!G5:G44)-SUM('مقايسة-BOQ'!K5:K44)-SUM('مقايسة-BOQ'!M5:M44)"),
    ]
    for j, (label, formula) in enumerate(checks):
        put(ws, r0 + j, 3, label, "f")
        put(ws, r0 + j, 4, formula, "f", MONEY)
    ws.conditional_formatting.add(f"D{r0}:D{r0 + len(checks) - 1}",
        CellIsRule(operator="notBetween", formula=["-0.005", "0.005"],
                   fill=PatternFill("solid", fgColor="F8CBAD"), font=Font(color="7C2716", bold=True)))
    # Category table (rows 28-33) + chart
    cr = r0 + len(kpis) + 2  # 28
    header(ws, cr, ["فئة التكلفة", "فعلي", "ملتزم به", "التزام متبقٍ"])
    for j, cat in enumerate(CATEGORIES):
        row = cr + 1 + j
        put(ws, row, 1, cat, "f")
        put(ws, row, 2, f"=SUMIFS('تكاليف-التزامات'!$G$5:$G$64,'تكاليف-التزامات'!$C$5:$C$64,$A{row})", "f", MONEY)
        put(ws, row, 3, f"=SUMIFS('تكاليف-التزامات'!$F$5:$F$64,'تكاليف-التزامات'!$C$5:$C$64,$A{row})", "f", MONEY)
        put(ws, row, 4, f"=MAX($C{row}-$B{row},0)", "f", MONEY)
    chart = BarChart()
    chart.type, chart.style = "col", 10
    chart.title = "التكلفة الفعلية حسب الفئة (SAMPLE)"
    chart.y_axis.numFmt = '#,##0'
    chart.height, chart.width = 7.5, 14
    chart.add_data(Reference(ws, min_col=2, min_row=cr, max_row=cr + 5), titles_from_data=True)
    chart.set_categories(Reference(ws, min_col=1, min_row=cr + 1, max_row=cr + 5))
    chart.legend = None
    ws.add_chart(chart, f"A{cr + 7}")
    # Per-project chart data in F:H
    put(ws, 5, 6, "المشروع", "f"); put(ws, 5, 7, "مكتسب", "f"); put(ws, 5, 8, "مفوتر", "f")
    for j in range(16):
        row = 6 + j
        put(ws, row, 6, f"=IF({P}!A{5 + j}=\"\",\"\",{P}!A{5 + j})", "f")
        put(ws, row, 7, f"=IF($F{row}=\"\",\"\",{P}!AA{5 + j})", "f", MONEY0)
        put(ws, row, 8, f"=IF($F{row}=\"\",\"\",{P}!P{5 + j})", "f", MONEY0)
    chart2 = BarChart()
    chart2.type, chart2.style = "col", 10
    chart2.title = "مكتسب مقابل مفوتر لكل مشروع (SAMPLE)"
    chart2.y_axis.numFmt = '#,##0'
    chart2.height, chart2.width = 7.5, 15
    chart2.add_data(Reference(ws, min_col=7, min_row=5, max_col=8, max_row=11), titles_from_data=True)
    chart2.set_categories(Reference(ws, min_col=6, min_row=6, max_row=11))
    ws.add_chart(chart2, f"A{cr + 23}")
    ws.auto_filter.ref = None

    # ---------- 7) ذمم-واحتفاظ ----------
    ws = wb.create_sheet("ذمم-واحتفاظ")
    setup(ws, "الذمم والاحتفاظات والدفعات المقدمة لكل مشروع — SAMPLE",
          "أعمار الذمم مقابل تاريخ «كما في» في لوحة المؤشرات · الاحتفاظ مستحق لاحقًا بشروط كل عقد",
          [14, 26, 17, 17, 17, 15, 15, 15, 15, 15, 16, 16, 16, 16])
    header(ws, 4, ["كود المشروع", "اسم المشروع", "صافي مستخلصات", "محصّل", "ذمة",
                   "غير مستحق", "1–30 يوم", "31–60 يوم", "61–90 يوم", "أكثر من 90",
                   "احتفاظ محتجز", "مقدم مستلم", "مقدم مسترد", "رصيد مقدم"])
    buckets = ["غير مستحق", "1–30", "31–60", "61–90", "أكثر من 90"]
    for i in range(5, 21):
        pr = i  # same row in projects sheet
        put(ws, i, 1, f"=IF({P}!A{pr}=\"\",\"\",{P}!A{pr})", "f")
        put(ws, i, 2, guard("A", i, f"{P}!B{pr}"), "f")
        for col, pcol in [(3, "T"), (4, "U"), (5, "V"), (11, "Q"), (12, "J"), (13, "R"), (14, "S")]:
            put(ws, i, col, guard("A", i, f"{P}!{pcol}{pr}"), "f", MONEY)
        for j, bucket in enumerate(buckets):
            put(ws, i, 6 + j, guard("A", i,
                f"SUMIFS(مستخلصات!$K$5:$K$36,مستخلصات!$A$5:$A$36,$A{i},"
                f"مستخلصات!$N$5:$N$36,\"{bucket}\")"), "f", MONEY)
    tot = 21
    put(ws, tot, 1, "الإجمالي", "f")
    for col in range(3, 15):
        L = get_column_letter(col)
        put(ws, tot, col, f"=SUM({L}5:{L}20)", "f", MONEY)
    put(ws, 23, 1, "فحص: مجموع فئات العمر − الذمة (يجب 0.00)", "f")
    ws.merge_cells("A23:D23")
    put(ws, 23, 5, "=SUM(F21:J21)-E21", "f", MONEY)
    ws.conditional_formatting.add("E23",
        CellIsRule(operator="notBetween", formula=["-0.005", "0.005"],
                   fill=PatternFill("solid", fgColor="F8CBAD"), font=Font(color="7C2716", bold=True)))

    # ---------- 8) جدول-استرداد-المقدم ----------
    ws = wb.create_sheet("جدول-استرداد-المقدم")
    setup(ws, "جدول استرداد الدفعة المقدمة — SAMPLE",
          "المسودة والمقدم لا يستردان قبل الاعتماد · التراكمي داخل كل مشروع بالترتيب المسجل",
          [14, 20, 13, 14, 17, 16, 16, 16, 16])
    header(ws, 4, ["كود المشروع", "المستخلص", "التاريخ", "الحالة", "الاجمالي",
                   "استرداد فعلي", "استرداد متوقع", "تراكمي مسترد", "رصيد المقدم"])
    for i in range(5, 37):
        put(ws, i, 1, f"=IF(مستخلصات!A{i}=\"\",\"\",مستخلصات!A{i})", "f")
        put(ws, i, 2, guard("A", i, f"مستخلصات!B{i}"), "f")
        put(ws, i, 3, guard("A", i, f"مستخلصات!C{i}"), "f", DATEFMT)
        put(ws, i, 4, guard("A", i, f"مستخلصات!P{i}"), "f")
        put(ws, i, 5, guard("A", i, f"مستخلصات!D{i}"), "f", MONEY)
        put(ws, i, 6, guard("A", i, f'IF(OR($D{i}="مسودة",$D{i}="مقدم"),0,مستخلصات!G{i})'), "f", MONEY)
        put(ws, i, 7, guard("A", i, f"مستخلصات!O{i}"), "f", MONEY)
        if i == 5:
            cum = f"$F{i}"
        else:
            cum = f'IF($A{i}<>$A{i-1},$F{i},$H{i-1}+$F{i})'
        put(ws, i, 8, guard("A", i, cum), "f", MONEY)
        put(ws, i, 9, guard("A", i,
            f"IFERROR(INDEX('مشاريع-عقود'!$J$5:$J$20,MATCH($A{i},'مشاريع-عقود'!$A$5:$A$20,0))-$H{i},0)"),
            "f", MONEY)

    # ---------- 9) جدول-القيم-وفحص ----------
    ws = wb.create_sheet("جدول-القيم-وفحص")
    setup(ws, "جدول القيم وفحص محصل ومستحق واحتفاظ — SAMPLE",
          "مجدول من بنود المقايسة · مواد مخزنة منفصلة عن المكتسب · مفوتر يساوي محصل ومستحق واحتفاظ واسترداد وخصومات",
          [14, 26, 17, 17, 17, 17, 17, 17, 17, 17, 17, 17, 17, 17])
    header(ws, 4, ["كود المشروع", "اسم المشروع", "مجدول جدول القيم", "اجمالي العقد",
                   "فرق الجدول عن العقد", "مكتسب مقايسة", "مواد مخزنة بالموقع",
                   "رصيد للانتهاء", "مفوتر معتمد", "محصل", "مستحق",
                   "احتفاظ اجمالي", "محتجز صافي", "فرق فحص التحصيل"])
    for i in range(5, 21):
        put(ws, i, 1, f"=IF({P}!A{i}=\"\",\"\",{P}!A{i})", "f")
        put(ws, i, 2, guard("A", i, f"{P}!B{i}"), "f")
        F = {3: f"{P}!L{i}", 4: f"{P}!AI{i}", 5: f"$C{i}-$D{i}", 6: f"{P}!N{i}",
             7: f"SUMIFS('مقايسة-BOQ'!$L$5:$L$44,'مقايسة-BOQ'!$A$5:$A$44,$A{i})",
             8: f"$C{i}-$F{i}", 9: f"{P}!P{i}", 10: f"{P}!U{i}", 11: f"{P}!V{i}",
             12: f"{P}!Q{i}", 13: f"{P}!AJ{i}",
             14: f"$I{i}-$J{i}-$K{i}-$L{i}-{P}!R{i}-SUMIFS(مستخلصات!$H$5:$H$36,مستخلصات!$A$5:$A$36,$A{i},مستخلصات!$P$5:$P$36,\"<>مسودة\",مستخلصات!$P$5:$P$36,\"<>مقدم\")"}
        for col, formula in F.items():
            put(ws, i, col, guard("A", i, formula), "f", MONEY)
    tot = 21
    put(ws, tot, 1, "الإجمالي", "f")
    for col in range(3, 15):
        L = get_column_letter(col)
        put(ws, tot, col, f"=SUM({L}5:{L}20)", "f", MONEY)
    ws.conditional_formatting.add("N5:N21",
        CellIsRule(operator="notBetween", formula=["-0.005", "0.005"],
                   fill=PatternFill("solid", fgColor="F8CBAD"), font=Font(color="7C2716", bold=True)))
    ws.conditional_formatting.add("E5:E20",
        CellIsRule(operator="notBetween", formula=["-0.005", "0.005"],
                   fill=PatternFill("solid", fgColor="FFF2CC")))
    header(ws, 23, ["كود المشروع", "بند جدول القيم", "قيمة مجدولة", "انجاز",
                    "مكتسب", "مواد مخزنة", "رصيد للانتهاء"])
    for j in range(40):
        i = 24 + j; b = 5 + j
        put(ws, i, 1, f"=IF('مقايسة-BOQ'!A{b}=\"\",\"\",'مقايسة-BOQ'!A{b})", "f")
        put(ws, i, 2, guard("A", i, f"'مقايسة-BOQ'!B{b}&\" \"&'مقايسة-BOQ'!C{b}"), "f")
        for col, bcol in [(3, "G"), (5, "K"), (6, "L"), (7, "M")]:
            put(ws, i, col, guard("A", i, f"'مقايسة-BOQ'!{bcol}{b}"), "f", MONEY)
        put(ws, i, 4, guard("A", i, f"'مقايسة-BOQ'!J{b}"), "f", PCT)

    wb.properties.creator = "Ahmed Ezzat Ahmed"
    wb.properties.title = "مِعمار MI'MAR — Construction Job Costing (SAMPLE)"
    wb.properties.description = ("Arabic RTL construction job-costing workbook: BOQ budget, "
                                 "progress billings, retention, advances, WIP, over/under billing. "
                                 "Fictional SAMPLE data.")
    wb.active = wb["لوحة-مؤشرات"]
    wb.save(out_path)
    print(f"Wrote {out_path} ({len(wb.sheetnames)} sheets: {', '.join(wb.sheetnames)})")


if __name__ == "__main__":
    build(Path(sys.argv[1]) if len(sys.argv) > 1 else HERE / "construction-job-costing.xlsx")
