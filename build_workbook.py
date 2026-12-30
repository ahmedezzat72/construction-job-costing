#!/usr/bin/env python3
"""Build construction-job-costing.xlsx — معمار MI'MAR v4 (30/12/2026, SAMPLE data).

Reads sample-data.csv beside this script (the same unified CSV the web app
exports/imports) and writes a 12-sheet workbook (Home first, Guide last, English Subcontracts
and Category-Forecast sheets, Arabic RTL project sheets):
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
MONEY, MONEY0, PCT, DATEFMT = '#,##0.00', '#,##0', '0.0%', 'dd/mm/yyyy'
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

METHODS = ["حسب نسبة إنجاز بنود المقايسة (BOQ)", "حسب التكلفة الفعلية إلى التكلفة النهائية المتوقعة", "حسب المستخلصات المعتمدة المفوترة"]
CATEGORIES = ["مواد", "عمالة", "معدات", "مقاولو باطن", "أخرى"]


def load_csv(path):
    with open(path, encoding="utf-8-sig", newline="") as fh:
        rows = list(csv.DictReader(fh))
    data = {"project": [], "boq": [], "certificate": [], "cost": [], "subcontract": [], "forecast": []}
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
        s = (v or "").strip()
        for fmt in ("%d/%m/%Y", "%Y-%m-%d"):
            try:
                return datetime.strptime(s, fmt).date()
            except ValueError:
                continue
        return None
    except ValueError:
        return None


def setup(ws, title, subtitle, widths, landscape=True, freeze="A5", repeat="1:4", back_at="A3"):
    ws.sheet_view.rightToLeft = True
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "landscape" if landscape else "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.page_margins.left = ws.page_margins.right = 0.3
    ws.page_margins.top = ws.page_margins.bottom = 0.45
    ws.oddHeader.center.text = "معمار MI'MAR — دفتر تكاليف المقاولات والمستخلصات (SAMPLE)"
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
    if back_at:
        c = ws[back_at]
        c.value = "← Home"
        c.hyperlink = "#Home!A1"
        c.font = Font(name="Calibri", bold=True, color="1B7F8E", underline="single")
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

    # ---------- 1) Home ----------
    ws = wb.active
    ws.title = "Home"
    setup(ws, "MI'MAR v4 — Construction Job Costing (30/12/2026)",
          "SAMPLE data only, fictional. Yellow = input, blue = live formula. "
          "Start here, use the sheet links, and return with the Home link on every sheet.",
          [34, 78, 24], landscape=False, freeze=None, repeat="1:2", back_at=None)
    ws.sheet_view.rightToLeft = False
    header(ws, 4, ["Sheet", "Purpose", "Go"])
    home_links = [
        ("مشاريع-عقود", "Projects and contracts, BOQ totals, billed, WIP, forecast margin"),
        ("مقايسة-BOQ", "Bill of quantities, budget cost, earned, stored materials"),
        ("مستخلصات", "Progress certificates, retention, advance recovery, receivable aging"),
        ("تكاليف-التزامات", "Committed vs actual costs by category"),
        ("لوحة-مؤشرات", "Dashboard KPIs, earned-revenue method, zero checks, charts"),
        ("ذمم-واحتفاظ", "Receivables, retention and client advances by project"),
        ("جدول-استرداد-الدفعة-المقدمة", "Client advance recovery schedule"),
        ("جدول-القيم-وفحص", "Schedule of values and collected/due/retention check"),
        ("Subcontracts", "Subcontract register: approved vs claimed, retention cap, backcharges, due now, zero check"),
        ("Category-Forecast", "Cost-to-complete forecast by category: budget, committed, actual, ETC, EAC, variance, flags"),
        ("Guide", "Guide: purpose, calculation logic, assumptions, new period"),
    ]
    for j, (sheet, purpose) in enumerate(home_links):
        row = 5 + j
        put(ws, row, 1, sheet, "f")
        put(ws, row, 2, purpose, "f")
        c = put(ws, row, 3, "Open →", "f")
        c.hyperlink = f"#{sheet}!A1"
        c.font = Font(name="Calibri", bold=True, color="1B7F8E", underline="single")
    kr = 5 + len(home_links) + 1
    header(ws, kr, ["Key figure (SAMPLE)", "Value", "Source"])
    home_kpis = [
        ("Total contracts incl. variations", "='لوحة-مؤشرات'!B6", "Dashboard"),
        ("Earned revenue (selected method)", "='لوحة-مؤشرات'!B9", "Dashboard"),
        ("Receivable from certificates", "='لوحة-مؤشرات'!B15", "Dashboard"),
        ("Forecast margin at completion", "='لوحة-مؤشرات'!B25", "Dashboard"),
        ("Subcontract due now", "=SUM(Subcontracts!Y5:Y20)", "Subcontracts"),
        ("Subcontract retention held", "=SUM(Subcontracts!N5:N20)", "Subcontracts"),
        ("Subcontract claim gap (claimed - approved)", "=SUM(Subcontracts!I5:I20)", "Subcontracts"),
        ("Subcontract zero-check difference", "=Subcontracts!AA21", "Subcontracts"),
        ("Category forecast EAC (recorded categories)", "='Category-Forecast'!H45", "Category-Forecast"),
        ("Category forecast declared difference", "='Category-Forecast'!D64", "Category-Forecast"),
    ]
    for j, (label, formula, source) in enumerate(home_kpis):
        row = kr + 1 + j
        put(ws, row, 1, label, "f")
        put(ws, row, 2, formula, "f", MONEY)
        put(ws, row, 3, source, "f")
    ws.auto_filter.ref = None

    # ---------- 2) Guide (شرح, moved last before saving) ----------
    ws = wb.create_sheet("شرح")
    setup(ws, "معمار MI'MAR — دفتر تكاليف المقاولات والمستخلصات",
          "بيانات تجريبية (SAMPLE) خيالية بالكامل لعرض مهارات المحاسبة والتعلم. الأصفر للإدخال، والأزرق للمعادلات الحية",
          [34, 110], landscape=False, freeze=None, repeat="1:2")
    notes = [
        ("الغرض", "متابعة مشاريع المقاولات من مقايسة الأعمال (BOQ) وموازنة التكلفة إلى المستخلصات ومبالغ الاحتفاظ والدفعات المقدمة والتكاليف والمبالغ الملتزم بها، مع الأعمال المنفذة التي لم تفوتر بعد (WIP) والفوترة الزائدة أو الناقصة والهامش المتوقع عند إتمام المشروع."),
        ("ترتيب العمل", "1) عرف المشروع والعقد ونسبة الاحتفاظ والدفعة المقدمة والتكلفة المتبقية المتوقعة لإتمام العمل (ETC) في ورقة مشاريع-عقود. 2) أدخل بنود المقايسة ونسب إنجازها. 3) سجل المستخلصات والمبالغ المحصلة. 4) سجل المبالغ الملتزم بها والتكلفة الفعلية. 5) راجع ورقة لوحة-مؤشرات وفحوصات المطابقة وورقة ذمم-واحتفاظ."),
        ("المستخلص", "مبلغ الاحتفاظ = إجمالي المستخلص × نسبة احتفاظ المشروع. والصافي المستحق = الإجمالي − مبلغ الاحتفاظ − استرداد الدفعة المقدمة − الخصومات الأخرى. والمبلغ المستحق = الصافي المستحق − المبلغ المحصل."),
        ("الدفعة المقدمة", "رصيد الدفعة المقدمة = المبلغ المستلم − مجموع مبالغ الاسترداد في المستخلصات. ومبلغ الاسترداد المتوقع، للإرشاد فقط، = إجمالي المستخلص × (الدفعة المقدمة المستلمة ÷ قيمة العقد)."),
        ("الإيراد المكتسب", "افتراض قابل للتعديل من «لوحة-مؤشرات» (خلية B3): نسبة إنجاز بنود BOQ، أو حسب التكلفة الفعلية إلى التكلفة النهائية المتوقعة (قيمة العقد × الفعلي ÷ النهائية المتوقعة)، أو المستخلصات المعتمدة — وبحد أقصى قيمة العقد. افتراض عرض تعليمي مبسط وليس سياسة ملزمة."),
        ("الأعمال التي لم تفوتر بعد (WIP) والفوترة الزائدة", "الأعمال المنفذة التي لم تفوتر بعد (WIP) = أكبر قيمة بين (الإيراد المكتسب − المبلغ المفوتر) وصفر. والفوترة الزائدة = أكبر قيمة بين (المبلغ المفوتر − الإيراد المكتسب) وصفر."),
        ("التكلفة والهامش", "التكلفة النهائية المتوقعة = التكلفة الفعلية + التكلفة المتبقية المتوقعة لإتمام العمل (ETC) القابلة للتعديل لكل مشروع. والهامش المتوقع = قيمة العقد − التكلفة النهائية المتوقعة. والالتزام المتبقي = أكبر قيمة بين (المبلغ الملتزم به − التكلفة الفعلية) وصفر."),
        ("الصفوف الاحتياطية", "في كل ورقة إدخال صفوف فارغة مهيأة بالمعادلات، فاملأ الخلايا الصفراء فقط وستتغير المؤشرات الرئيسية مباشرة. ولا تكتب فوق الخلايا الزرقاء."),
        ("فترة جديدة", "انسخ الملف، ثم امسح قيم الخلايا الصفراء فقط في أوراق الإدخال وابدأ من جديد، وستبقى المعادلات كما هي."),
        ("حدود الأداة", "مشروع لعرض مهارات المحاسبة والتعلم ببيانات خيالية موسومة SAMPLE. ولا يقدم استشارة قانونية أو تعاقدية، ولا يغني عن مراجعة مختص قبل أي قرار."),
        ("الإصدار v4 30/12/2026", "سجل عقود مقاولي الباطن في ورقة Subcontracts: معتمد تراكمي ومطالبة وفجوة مطالبة ومحتجز بسقف اختياري وخصومات على الحساب بأنواعها ومستحق حالي وفحص صفر لكل عقد. وتوقع تكلفة الإتمام حسب الفئة في ورقة Category-Forecast: موازنة وملتزم وفعلي وتكلفة إتمام يدوية وEAC وفرق بعلامة ومالك توقع وسبب تغيير وتاريخ تحديث وأعلام، وفرق مجموع الفئات عن EAC المشروع معلن في ملخص الورقة ولا يخفى. وورقة Home أولا وGuide أخيرا مع روابط رجوع."),
        ("الإصدار v3 27/12/2026", "جدول قيم بنود المقايسة يوضح قيمة المواد الموجودة بالموقع والمبلغ المتبقي لإتمام كل بند والفرق عن إجمالي العقد، وفحص المبلغ المحصل والمستحق والاحتفاظ لكل مشروع في ورقة جدول-القيم-وفحص. والمواد الموجودة بالموقع لا تضاف إلى الإيراد المكتسب."),
        ("الإصدار v2 27/12/2026", "دورة المستخلص: مسودة، ثم مقدم، ثم معتمد، ثم مصدق، ثم مدفوع، والمستخلص المسودة أو المقدم لم يعتمد بعد فلا يدخل في المبلغ المفوتر. مع أوامر التغيير المعتمدة، ومبلغ الاحتفاظ المفرج عنه، وجدول استرداد الدفعة المقدمة، وقفل الشهر في تطبيق الويب. ويبدأ التطبيق فارغا لبياناتك الفعلية، والبيانات التجريبية (SAMPLE) اختيارية ومعلنة."),
        ("الإعداد", "أحمد عزت أحمد — محاسب. العرض التجريبي: https://ahmedezzat72.github.io/construction-job-costing/"),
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
             "تاريخ البدء", "تاريخ الانتهاء المتوقع", "نسبة الاحتفاظ", "الدفعة المقدمة المستلمة",
             "التكلفة المتبقية المتوقعة لإتمام العمل (ETC)", "قيمة المقايسة", "موازنة تكلفة المقايسة (BOQ)", "الإيراد المكتسب من بنود المقايسة",
             "نسبة الإنجاز من قيمة العقد %", "المبلغ المفوتر بالمستخلصات", "مبلغ الاحتفاظ المحتجز", "إجمالي المسترد من الدفعة المقدمة",
             "رصيد الدفعة المقدمة", "صافي المستخلصات", "المبلغ المحصل", "المبلغ المستحق من المستخلصات",
             "إجمالي المبالغ الملتزم بها", "التكلفة الفعلية", "الالتزام المتبقي", "التكلفة النهائية المتوقعة",
             "الإيراد المكتسب بطريقة الحساب المختارة", "أعمال منفذة لم تفوتر بعد (WIP)", "فوترة زائدة",
             "هامش الإيراد المكتسب", "الهامش المتوقع عند إتمام المشاريع", "الهامش المتوقع %",
             "أوامر التغيير المعتمدة", "مبلغ الاحتفاظ المفرج عنه", "إجمالي العقد", "مبلغ الاحتفاظ المحتجز"]
    P_FIRST, P_LAST = 5, 20  # 16 rows
    ws = wb.create_sheet("مشاريع-عقود")
    setup(ws, "المشاريع والعقود — SAMPLE",
          "الأصفر لبيانات العقد ونسبة الاحتفاظ والدفعة المقدمة والتكلفة المتبقية المتوقعة لإتمام العمل (ETC)، والأزرق لمجاميع حية من المقايسة والمستخلصات والتكاليف",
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
            27: (f"MIN($AI{i},IF('لوحة-مؤشرات'!$B$3=\"حسب التكلفة الفعلية إلى التكلفة النهائية المتوقعة\","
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
    setup(ws, "مقايسة الأعمال (BOQ) وموازنة التكلفة — SAMPLE",
          "قيمة البند = الكمية × سعر العقد. وموازنة تكلفة المقايسة = الكمية × تكلفة الوحدة المخططة. والإيراد المكتسب من البند = قيمة البند × نسبة الإنجاز",
          [14, 12, 34, 12, 14, 16, 17, 17, 17, 12, 17, 17, 17])
    header(ws, 4, ["كود المشروع", "كود البند", "وصف البند", "الوحدة", "الكمية",
                   "سعر الوحدة في العقد", "قيمة البند", "تكلفة الوحدة المخططة",
                   "موازنة تكلفة البند", "نسبة الإنجاز", "الإيراد المكتسب من البند", "قيمة المواد الموجودة بالموقع", "المتبقي لإتمام البند"])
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
    setup(ws, "المستخلصات، شهادات تقدم الأعمال — SAMPLE",
          "مبلغ الاحتفاظ = إجمالي المستخلص × نسبة احتفاظ المشروع. والصافي المستحق = الإجمالي − مبلغ الاحتفاظ − استرداد الدفعة المقدمة − الخصومات الأخرى. والمبلغ المستحق = الصافي المستحق − المبلغ المحصل",
          [14, 20, 13, 17, 12, 16, 16, 14, 17, 17, 17, 13, 12, 14, 16, 14])
    header(ws, 4, ["كود المشروع", "المستخلص", "التاريخ", "الإجمالي", "نسبة الاحتفاظ",
                   "مبلغ الاحتفاظ", "استرداد الدفعة المقدمة (جنيه)", "الخصومات الأخرى", "الصافي المستحق",
                   "المبلغ المحصل", "المبلغ المستحق", "تاريخ الاستحقاق", "أيام التأخير",
                   "فئة عمر المبلغ المستحق", "الاسترداد المتوقع للإرشاد فقط", "حالة المستخلص"])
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
            14: (f"IF($K{i}<=0,\"تم تحصيله بالكامل\",IF($M{i}<=0,\"غير مستحق\",IF($M{i}<=30,\"1–30\","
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
    setup(ws, "التكاليف والمبالغ الملتزم بها — SAMPLE",
          "المبلغ الملتزم به هو ما تعاقدت عليه الشركة ولم تدفعه بالضرورة بعد، والتكلفة الفعلية هي ما حدث فعلا حتى الآن، والالتزام المتبقي = أكبر قيمة بين (المبلغ الملتزم به − التكلفة الفعلية) وصفر",
          [14, 13, 16, 38, 24, 17, 17, 17])
    header(ws, 4, ["كود المشروع", "التاريخ", "الفئة", "الوصف", "المورد أو الجهة",
                   "إجمالي المبالغ الملتزم بها", "التكلفة الفعلية", "الالتزام المتبقي"])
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
    setup(ws, "لوحة المؤشرات الرئيسية وفحوصات المطابقة — SAMPLE",
          "غير طريقة حساب الإيراد المكتسب وتاريخ حساب أعمار المبالغ المستحقة في الخلايا الصفراء، وستتغير كل الأرقام مباشرة",
          [44, 24, 44, 24, 20, 20, 20], freeze=None, repeat="1:2", back_at="F3")
    put(ws, 3, 1, "طريقة حساب الإيراد المكتسب", "in")
    ws.cell(row=3, column=1).font = BOLD
    put(ws, 3, 2, METHODS[0], "in")
    dv = DataValidation(type="list", formula1='"' + ",".join(METHODS) + '"', allow_blank=False)
    ws.add_data_validation(dv)
    dv.add("B3")
    put(ws, 4, 1, "احسب أعمار المبالغ المستحقة حتى تاريخ", "in")
    ws.cell(row=4, column=1).font = BOLD
    put(ws, 4, 2, date(2026, 12, 26), "in", DATEFMT)
    P = "'مشاريع-عقود'"
    kpis = [
        ("إجمالي قيمة العقود وأوامر التغيير", f"=SUM({P}!AI5:AI20)"),
        ("قيمة مقايسات الأعمال (BOQ)", f"=SUM({P}!L5:L20)"),
        ("موازنة تكلفة المقايسات", f"=SUM({P}!M5:M20)"),
        ("الإيراد المكتسب بطريقة الحساب الحالية", f"=SUM({P}!AA5:AA20)"),
        ("المبلغ المفوتر بالمستخلصات (إجمالي)", f"=SUM({P}!P5:P20)"),
        ("أعمال منفذة لم تفوتر بعد (WIP)", f"=SUM({P}!AB5:AB20)"),
        ("فوترة زائدة", f"=SUM({P}!AC5:AC20)"),
        ("صافي المستخلصات المستحق", f"=SUM({P}!T5:T20)"),
        ("المحصل من المستخلصات", f"=SUM({P}!U5:U20)"),
        ("مبالغ مستحقة من المستخلصات", f"=SUM({P}!V5:V20)"),
        ("مبالغ الاحتفاظ المحتجزة", f"=SUM({P}!AJ5:AJ20)"),
        ("دفعات مقدمة مستلمة", f"=SUM({P}!J5:J20)"),
        ("إجمالي المسترد من الدفعة المقدمة عبر المستخلصات", f"=SUM({P}!R5:R20)"),
        ("رصيد الدفعات المقدمة", f"=SUM({P}!S5:S20)"),
        ("إجمالي المبالغ الملتزم بها", f"=SUM({P}!W5:W20)"),
        ("التكلفة الفعلية", f"=SUM({P}!X5:X20)"),
        ("الالتزام المتبقي الذي لم يتحول إلى تكلفة بعد", f"=SUM({P}!Y5:Y20)"),
        ("التكلفة النهائية المتوقعة", f"=SUM({P}!Z5:Z20)"),
        ("هامش الإيراد المكتسب (الإيراد المكتسب − التكلفة الفعلية)", f"=SUM({P}!AD5:AD20)"),
        ("الهامش المتوقع عند إتمام المشاريع", f"=SUM({P}!AE5:AE20)"),
    ]
    r0 = 6
    header(ws, r0 - 1, ["المؤشر", "القيمة (جنيه)", "فحص مطابقة، ويجب أن يكون الفرق 0.00", "الفرق"])
    for j, (label, formula) in enumerate(kpis):
        put(ws, r0 + j, 1, label, "f")
        put(ws, r0 + j, 2, formula, "f", MONEY)
    checks = [
        ("المستخلصات: الإجمالي − مبلغ الاحتفاظ − استرداد الدفعة المقدمة − الخصومات الأخرى − الصافي المستحق",
         f"=SUM({P}!P5:P20)-SUM({P}!Q5:Q20)-SUM({P}!R5:R20)-SUM(مستخلصات!H5:H36)-SUM({P}!T5:T20)"),
        ("المبالغ المستحقة: الصافي المستحق − المبلغ المحصل − المبلغ المستحق المتبقي",
         f"=SUM({P}!T5:T20)-SUM({P}!U5:U20)-SUM({P}!V5:V20)"),
        ("الدفعة المقدمة: المبلغ المستلم − إجمالي المسترد − الرصيد المتبقي",
         f"=SUM({P}!J5:J20)-SUM({P}!R5:R20)-SUM({P}!S5:S20)"),
        ("الأعمال التي لم تفوتر بعد: الإيراد المكتسب − المفوتر − ما لم يفوتر + الفوترة الزائدة",
         f"=SUM({P}!AA5:AA20)-SUM({P}!P5:P20)-SUM({P}!AB5:AB20)+SUM({P}!AC5:AC20)"),
        ("مجموع فئات التكلفة − التكلفة الفعلية",
         "=SUM(B29:B33)-SUM('تكاليف-التزامات'!G5:G64)"),
        ("التكلفة النهائية المتوقعة − التكلفة الفعلية − التكلفة المتبقية المتوقعة لإتمام العمل",
         f"=SUM({P}!Z5:Z20)-SUM({P}!X5:X20)-SUM({P}!K5:K20)"),
        ("المبالغ المستحقة في المشاريع − المبالغ المستحقة من المستخلصات",
         f"=SUM({P}!V5:V20)-SUMIFS(مستخلصات!K5:K36,مستخلصات!P5:P36,\"<>مسودة\",مستخلصات!P5:P36,\"<>مقدم\")"),
        ("مبلغ الاحتفاظ: الإجمالي − المفرج عنه − المحتجز",
         f"=SUM({P}!Q5:Q20)-SUM({P}!AH5:AH20)-SUM({P}!AJ5:AJ20)"),
        ("العقد: القيمة الأصلية + أوامر التغيير المعتمدة − إجمالي العقد",
         f"=SUM({P}!F5:F20)+SUM({P}!AG5:AG20)-SUM({P}!AI5:AI20)"),
        ("فحص التحصيل: المفوتر − المبلغ المحصل − المستحق − إجمالي الاحتفاظ − الاسترداد − الخصومات الأخرى",
         f"=SUM({P}!P5:P20)-SUM({P}!U5:U20)-SUM({P}!V5:V20)-SUM({P}!Q5:Q20)-SUM({P}!R5:R20)-SUMIFS(مستخلصات!H5:H36,مستخلصات!P5:P36,\"<>مسودة\",مستخلصات!P5:P36,\"<>مقدم\")"),
        ("جدول القيم: قيمة البنود − الإيراد المكتسب من المقايسة − المتبقي لإتمام البنود",
         "=SUM('مقايسة-BOQ'!G5:G44)-SUM('مقايسة-BOQ'!K5:K44)-SUM('مقايسة-BOQ'!M5:M44)"),
        ("عقود الباطن: المعتمد − المدفوع − المستحق الحالي − المحتجز الإجمالي − مسترد المقدم − الخصومات على الحساب",
         "=Subcontracts!AA21"),
        ("توقع الفئات المعلن: مجموع EAC الفئات المسجلة − EAC المشاريع التي لها توقع فئات (فرق معلن لا يخفى)",
         "='Category-Forecast'!D64"),
    ]
    for j, (label, formula) in enumerate(checks):
        put(ws, r0 + j, 3, label, "f")
        put(ws, r0 + j, 4, formula, "f", MONEY)
    ws.conditional_formatting.add(f"D{r0}:D{r0 + len(checks) - 1}",
        CellIsRule(operator="notBetween", formula=["-0.005", "0.005"],
                   fill=PatternFill("solid", fgColor="F8CBAD"), font=Font(color="7C2716", bold=True)))
    # Category table (rows 28-33) + chart
    cr = r0 + len(kpis) + 2  # 28
    header(ws, cr, ["فئة التكلفة", "التكلفة الفعلية", "إجمالي المبالغ الملتزم بها", "الالتزام المتبقي"])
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
    put(ws, 5, 6, "المشروع", "f"); put(ws, 5, 7, "الإيراد المكتسب", "f"); put(ws, 5, 8, "المبلغ المفوتر", "f")
    for j in range(16):
        row = 6 + j
        put(ws, row, 6, f"=IF({P}!A{5 + j}=\"\",\"\",{P}!A{5 + j})", "f")
        put(ws, row, 7, f"=IF($F{row}=\"\",\"\",{P}!AA{5 + j})", "f", MONEY0)
        put(ws, row, 8, f"=IF($F{row}=\"\",\"\",{P}!P{5 + j})", "f", MONEY0)
    chart2 = BarChart()
    chart2.type, chart2.style = "col", 10
    chart2.title = "الإيراد المكتسب مقابل المبلغ المفوتر لكل مشروع (SAMPLE)"
    chart2.y_axis.numFmt = '#,##0'
    chart2.height, chart2.width = 7.5, 15
    chart2.add_data(Reference(ws, min_col=7, min_row=5, max_col=8, max_row=11), titles_from_data=True)
    chart2.set_categories(Reference(ws, min_col=6, min_row=6, max_row=11))
    ws.add_chart(chart2, f"A{cr + 23}")
    ws.auto_filter.ref = None

    # ---------- 7) ذمم-واحتفاظ ----------
    ws = wb.create_sheet("ذمم-واحتفاظ")
    setup(ws, "المبالغ المستحقة والاحتفاظات والدفعات المقدمة لكل مشروع — SAMPLE",
          "أعمار المبالغ المستحقة محسوبة حتى التاريخ المختار في ورقة لوحة-مؤشرات. ومبلغ الاحتفاظ المحتجز يبقى مستحقا في وقت لاحق حسب شروط كل عقد",
          [14, 26, 17, 17, 17, 15, 15, 15, 15, 15, 16, 16, 16, 16])
    header(ws, 4, ["كود المشروع", "اسم المشروع", "صافي المستخلصات", "المبلغ المحصل", "المبلغ المستحق",
                   "غير مستحق", "1–30 يوم", "31–60 يوم", "61–90 يوم", "أكثر من 90",
                   "مبلغ الاحتفاظ المحتجز", "الدفعة المقدمة المستلمة", "إجمالي المسترد من الدفعة المقدمة", "رصيد الدفعة المقدمة"])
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
    put(ws, 23, 1, "فحص مطابقة: مجموع فئات العمر − المبلغ المستحق، ويجب أن يكون الفرق 0.00", "f")
    ws.merge_cells("A23:D23")
    put(ws, 23, 5, "=SUM(F21:J21)-E21", "f", MONEY)
    ws.conditional_formatting.add("E23",
        CellIsRule(operator="notBetween", formula=["-0.005", "0.005"],
                   fill=PatternFill("solid", fgColor="F8CBAD"), font=Font(color="7C2716", bold=True)))

    # ---------- 8) جدول-استرداد-الدفعة المقدمة ----------
    ws = wb.create_sheet("جدول-استرداد-الدفعة-المقدمة")
    setup(ws, "جدول استرداد الدفعة المقدمة — SAMPLE",
          "المستخلص المسودة أو المقدم لم يعتمد بعد فلا يسترد منه شيء قبل الاعتماد. وإجمالي المسترد حتى الآن محسوب داخل كل مشروع بالترتيب المسجل",
          [14, 20, 13, 14, 17, 16, 16, 16, 16])
    header(ws, 4, ["كود المشروع", "المستخلص", "التاريخ", "الحالة", "إجمالي المستخلص",
                   "الاسترداد الفعلي", "الاسترداد المتوقع للإرشاد فقط", "إجمالي المسترد حتى الآن", "رصيد الدفعة المقدمة"])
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
    setup(ws, "جدول القيم وفحص المبلغ المحصل والمستحق والاحتفاظ — SAMPLE",
          "قيمة البنود في جدول القيم من بنود المقايسة، والمواد الموجودة بالموقع تعرض منفصلة عن الإيراد المكتسب. والمبلغ المفوتر يساوي مجموع المبلغ المحصل والمبلغ المستحق وإجمالي مبلغ الاحتفاظ واسترداد الدفعة المقدمة والخصومات الأخرى",
          [14, 26, 17, 17, 17, 17, 17, 17, 17, 17, 17, 17, 17, 17])
    header(ws, 4, ["كود المشروع", "اسم المشروع", "قيمة البنود في جدول القيم", "إجمالي العقد",
                   "فرق جدول القيم عن إجمالي العقد", "الإيراد المكتسب من بنود المقايسة", "قيمة المواد الموجودة بالموقع",
                   "المتبقي لإتمام البند", "المبلغ المفوتر بحسب المستخلصات المعتمدة المفوترة", "المبلغ المحصل", "المبلغ المستحق",
                   "إجمالي مبلغ الاحتفاظ", "مبلغ الاحتفاظ المحتجز", "فرق فحص التحصيل"])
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
    header(ws, 23, ["كود المشروع", "بند المقايسة", "قيمة البند في جدول القيم", "نسبة الإنجاز",
                    "الإيراد المكتسب", "قيمة المواد الموجودة بالموقع", "المتبقي لإتمام البند"])
    for j in range(40):
        i = 24 + j; b = 5 + j
        put(ws, i, 1, f"=IF('مقايسة-BOQ'!A{b}=\"\",\"\",'مقايسة-BOQ'!A{b})", "f")
        put(ws, i, 2, guard("A", i, f"'مقايسة-BOQ'!B{b}&\" \"&'مقايسة-BOQ'!C{b}"), "f")
        for col, bcol in [(3, "G"), (5, "K"), (6, "L"), (7, "M")]:
            put(ws, i, col, guard("A", i, f"'مقايسة-BOQ'!{bcol}{b}"), "f", MONEY)
        put(ws, i, 4, guard("A", i, f"'مقايسة-BOQ'!J{b}"), "f", PCT)

    # ---------- 10) Subcontracts (English) ----------
    import json as _json
    ws = wb.create_sheet("Subcontracts")
    setup(ws, "Subcontract Register — SAMPLE",
          "Approved cumulative vs claimed cumulative, retention with optional cap, "
          "advance recovery, detailed backcharges, paid and due now. Zero check per contract: "
          "approved = paid + due now + retention total + advance recovered + backcharges.",
          [13, 12, 30, 30, 11, 16, 16, 16, 16, 11, 16, 16, 16, 16, 14, 16, 16,
           15, 15, 15, 15, 16, 17, 16, 16, 16, 15, 42])
    ws.sheet_view.rightToLeft = False
    header(ws, 4, ["Project", "Code", "Subcontractor", "Scope", "Status", "Contract value",
                   "Approved cumulative", "Claimed cumulative", "Claim gap", "Retention %",
                   "Retention cap (optional)", "Retention total", "Retention released",
                   "Retention held", "Expected release date", "Advance paid",
                   "Advance recovered", "Backcharges: materials", "Backcharges: penalty",
                   "Backcharges: repair", "Backcharges: other", "Backcharges total",
                   "Net cumulative due", "Paid", "Due now", "Remaining contract",
                   "Zero check", "Backcharge detail"])
    dv = DataValidation(type="list", formula1='"جارٍ,مكتمل,متوقف"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add("E5:E20")
    dv_pct = DataValidation(type="decimal", operator="between", formula1="0", formula2="1",
                            allow_blank=True, showErrorMessage=True,
                            errorTitle="Retention %", error="Enter a percentage between 0% and 100%.")
    ws.add_data_validation(dv_pct)
    dv_pct.add("J5:J20")
    type_cols = {"خامات": 18, "غرامة": 19, "إصلاح": 20, "أخرى": 21}
    for i in range(5, 21):
        x = data["subcontract"][i - 5] if i - 5 < len(data["subcontract"]) else None
        back = []
        if x:
            try:
                back = _json.loads(x.get("backcharges_json") or "[]")
            except ValueError:
                back = []
        by_type = {18: 0, 19: 0, 20: 0, 21: 0}
        for b in back:
            by_type[type_cols.get(b.get("type"), 21)] += fnum(b.get("amount"))
        detail = "; ".join(f"{b.get('description','')} | {fnum(b.get('amount')):,.0f} | {b.get('type','')}"
                           for b in back)
        inputs = {
            1: code_by_id.get(x["project_id"], "") if x else None,
            2: x["code"] if x else None, 3: x.get("subcontractor") if x else None,
            4: x.get("scope") if x else None, 5: x.get("status") if x else None,
            6: fnum(x.get("contract_value")) if x else None,
            7: fnum(x.get("approved_cumulative")) if x else None,
            8: fnum(x.get("claimed_cumulative")) if x else None,
            10: fnum(x.get("retention_pct")) / 100 if x else None,
            11: (fnum(x.get("retention_cap")) if x and str(x.get("retention_cap") or "").strip() else None),
            13: fnum(x.get("retention_released")) if x else None,
            15: pdate(x.get("retention_release_date")) if x else None,
            16: fnum(x.get("advance_paid")) if x else None,
            17: fnum(x.get("advance_recovered")) if x else None,
            18: by_type[18] if x else None, 19: by_type[19] if x else None,
            20: by_type[20] if x else None, 21: by_type[21] if x else None,
            24: fnum(x.get("paid")) if x else None,
            28: detail if x else None}
        for col, v in inputs.items():
            fmt = DATEFMT if col == 15 else (PCT if col == 10 else
                  (MONEY if col in (6, 7, 8, 11, 13, 16, 17, 18, 19, 20, 21, 24) else None))
            put(ws, i, col, v, "in", fmt)
        F = {9: f"$H{i}-$G{i}",
             12: f'ROUND(IF($K{i}="",$J{i}*$G{i},MIN($J{i}*$G{i},$K{i})),2)',
             14: f"$L{i}-$M{i}", 22: f"SUM($R{i}:$U{i})",
             23: f"$G{i}-$L{i}-$Q{i}-$V{i}", 25: f"$W{i}-$X{i}",
             26: f"$F{i}-$G{i}", 27: f"$G{i}-($X{i}+$Y{i}+$L{i}+$Q{i}+$V{i})"}
        for col, formula in F.items():
            put(ws, i, col, guard("A", i, formula), "f", MONEY)
    put(ws, 21, 1, "Total", "f")
    ws.cell(row=21, column=1).font = BOLD
    for col in (6, 7, 8, 9, 12, 13, 14, 16, 17, 18, 19, 20, 21, 22, 23, 24, 25, 26, 27):
        L = get_column_letter(col)
        put(ws, 21, col, f"=SUM({L}5:{L}20)", "f", MONEY)
    ws.conditional_formatting.add("AA5:AA21",
        CellIsRule(operator="notBetween", formula=["-0.005", "0.005"],
                   fill=PatternFill("solid", fgColor="F8CBAD"), font=Font(color="7C2716", bold=True)))
    ws.conditional_formatting.add("I5:I20",
        CellIsRule(operator="greaterThan", formula=["0"],
                   fill=PatternFill("solid", fgColor="FFF2CC")))

    # ---------- 11) Category-Forecast (English) ----------
    ws = wb.create_sheet("Category-Forecast")
    setup(ws, "Cost Forecast by Category — SAMPLE",
          "Budget is entered per category (BOQ budget is project-level, shown in the summary). "
          "Committed and actual come from cost records. EAC = actual + cost to complete. "
          "Variance = budget - EAC, signed. The summary declares any difference between "
          "recorded category EAC and project EAC; it is never hidden.",
          [13, 16, 17, 17, 17, 17, 17, 17, 18, 24, 34, 14, 52])
    ws.sheet_view.rightToLeft = False
    header(ws, 4, ["Project", "Category", "Budget", "Committed", "Actual",
                   "Open commitment", "Cost to complete (ETC)", "EAC",
                   "Variance (budget - EAC)", "Forecast owner", "Reason for change",
                   "Updated", "Flags"])
    dv = DataValidation(type="list", formula1='"' + ",".join(CATEGORIES) + '"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add("B5:B44")
    for i in range(5, 45):
        x = data["forecast"][i - 5] if i - 5 < len(data["forecast"]) else None
        inputs = {1: code_by_id.get(x["project_id"], "") if x else None,
                  2: x.get("category") if x else None,
                  3: fnum(x.get("forecast_budget")) if x else None,
                  7: fnum(x.get("cost_to_complete")) if x else None,
                  10: x.get("forecast_owner") if x else None,
                  11: x.get("forecast_reason") if x else None,
                  12: pdate(x.get("forecast_updated")) if x else None}
        for col, v in inputs.items():
            fmt = DATEFMT if col == 12 else (MONEY if col in (3, 7) else None)
            put(ws, i, col, v, "in", fmt)
        F = {4: f"SUMIFS('تكاليف-التزامات'!$F$5:$F$64,'تكاليف-التزامات'!$A$5:$A$64,$A{i},'تكاليف-التزامات'!$C$5:$C$64,$B{i})",
             5: f"SUMIFS('تكاليف-التزامات'!$G$5:$G$64,'تكاليف-التزامات'!$A$5:$A$64,$A{i},'تكاليف-التزامات'!$C$5:$C$64,$B{i})",
             6: f"MAX($D{i}-$E{i},0)", 8: f"$E{i}+$G{i}", 9: f"$C{i}-$H{i}",
             13: (f'TRIM(IF($G{i}<$F{i},"ETC below open commitment. ","")'
                  f'&IF(AND($C{i}>0,$D{i}>$C{i}),"Committed above budget. ","")'
                  f'&IF(OR($L{i}="",\'لوحة-مؤشرات\'!$B$4-$L{i}>35),"Stale forecast (over 35 days or no date). ","")'
                  f'&IF(OR($J{i}="",$K{i}=""),"Missing owner or reason.",""))')}
        for col, formula in F.items():
            put(ws, i, col, guard("A", i, formula), "f", MONEY if col != 13 else None)
    put(ws, 45, 1, "Total", "f")
    ws.cell(row=45, column=1).font = BOLD
    for col in range(3, 10):
        L = get_column_letter(col)
        put(ws, 45, col, f"=SUM({L}5:{L}44)", "f", MONEY)
    ws.conditional_formatting.add("I5:I44",
        CellIsRule(operator="lessThan", formula=["0"],
                   fill=PatternFill("solid", fgColor="FCE4D6")))
    header(ws, 47, ["Project", "Category EAC (recorded)", "Project EAC (actual + project ETC)",
                    "Declared difference", "Forecast rows"])
    for i in range(48, 64):
        pr = i - 43  # project sheet row 5..20
        put(ws, i, 1, f'=IF({P}!A{pr}="","",{P}!A{pr})', "f")
        put(ws, i, 2, guard("A", i, f"SUMIFS($H$5:$H$44,$A$5:$A$44,$A{i})"), "f", MONEY)
        put(ws, i, 3, guard("A", i, f"{P}!Z{pr}"), "f", MONEY)
        put(ws, i, 4, guard("A", i, f"IF($E{i}=0,0,$B{i}-$C{i})"), "f", MONEY)
        put(ws, i, 5, guard("A", i, f"COUNTIF($A$5:$A$44,$A{i})"), "f", MONEY0)
    put(ws, 64, 1, "Total (projects with forecast)", "f")
    ws.cell(row=64, column=1).font = BOLD
    for col in (2, 3, 4, 5):
        L = get_column_letter(col)
        put(ws, 64, col, f"=SUM({L}48:{L}63)", "f", MONEY if col < 5 else MONEY0)
    ws.conditional_formatting.add("D48:D64",
        CellIsRule(operator="notBetween", formula=["-0.005", "0.005"],
                   fill=PatternFill("solid", fgColor="FFF2CC")))
    ws.auto_filter.ref = "A4:M4"

    # Guide last
    guide = wb["شرح"]
    guide.title = "Guide"
    wb.move_sheet("Guide", offset=len(wb.sheetnames) - 1 - wb.sheetnames.index("Guide"))

    wb.properties.creator = "Ahmed Ezzat Ahmed"
    wb.properties.title = "معمار MI'MAR — Construction Job Costing (SAMPLE)"
    wb.properties.description = ("Construction job-costing workbook v4: Home, BOQ budget, "
                                 "progress billings, retention, advances, لم يفوتر بعد (WIP), over/under billing. "
                                 "Fictional SAMPLE data.")
    wb.active = wb["Home"]
    wb.save(out_path)
    print(f"Wrote {out_path} ({len(wb.sheetnames)} sheets: {', '.join(wb.sheetnames)})")


if __name__ == "__main__":
    build(Path(sys.argv[1]) if len(sys.argv) > 1 else HERE / "construction-job-costing.xlsx")
