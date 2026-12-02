# -*- coding: utf-8 -*-
"""مولّد نظام إدارة المراجعة الداخلية (Excel) لمجموعة تجارية عائلية سعودية.
التشغيل:  python3 build_system.py  [مسار الإخراج]
"""
import sys
from datetime import timedelta
from math import ceil

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, Protection
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.hyperlink import Hyperlink
from openpyxl.chart import BarChart, PieChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.utils import get_column_letter as CL

import content_core as CC
import content_program as CP
import content_execution as CE
import content_compliance as CM

OUT = sys.argv[1] if len(sys.argv) > 1 else "نظام_المراجعة_الداخلية.xlsx"
PASSWORD = "IA2026"
FONT = "Arial"

# ------------------------------------------------------------------ أسماء الأوراق
S_DASH = "لوحة التحكم الرئيسية"
S_ORG = "الهيكل التنظيمي للمجموعة"
S_MST = "بيانات الأنشطة والإدارات"
S_PLAN = "الخطة السنوية للمراجعة"
S_RISK = "سجل تقييم المخاطر"
S_CTRL = "تقييم الرقابة الداخلية"
S_PROG = "برنامج المراجعة التفصيلي"
S_TEST = "اختبارات المراجعة والعينات"
S_WP = "أوراق العمل والأدلة"
S_FIND = "سجل الملاحظات والمخالفات"
S_REC = "التوصيات والإجراءات التصحيحية"
S_FU = "متابعة تنفيذ التوصيات"
S_REP = "التقارير النهائية"
S_CMP = "سجل الالتزام بالأنظمة السعودية"
S_KPI = "مؤشرات الأداء"
S_GUIDE = "دليل استخدام النظام"
S_SET = "الإعدادات والقوائم"
ORDER = [S_DASH, S_ORG, S_MST, S_PLAN, S_RISK, S_CTRL, S_PROG, S_TEST, S_WP, S_FIND, S_REC, S_FU, S_REP, S_CMP, S_KPI, S_GUIDE, S_SET]
for _n in ORDER:
    assert len(_n) <= 31, _n

# ------------------------------------------------------------------ الألوان والأنماط
NAVY, BLUE, MBLUE, LBLUE = "1F3864", "2E75B6", "9DC3E6", "DDEBF7"
GRAY, LGRAY, CALC, WHITE = "BFBFBF", "F2F2F2", "EAF0F7", "FFFFFF"
RED_F, RED_T = "F8CBAD", "9C0006"
AMB_F, AMB_T = "FFE699", "7F6000"
GRN_F, GRN_T = "C6EFCE", "006100"
BLU_F, BLU_T = "BDD7EE", "1F3864"

def fill(c):
    return PatternFill("solid", start_color=c, end_color=c)

thin = Side(style="thin", color=GRAY)
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
med = Side(style="medium", color=NAVY)
BOX = Border(left=med, right=med, top=med, bottom=med)

F_BODY = Font(name=FONT, size=10, color="262626")
F_BOLD = Font(name=FONT, size=10, bold=True, color="262626")
F_HEAD = Font(name=FONT, size=10, bold=True, color=WHITE)
F_TITLE = Font(name=FONT, size=16, bold=True, color=WHITE)
F_SUB = Font(name=FONT, size=10, italic=True, color="404040")
F_LINK = Font(name=FONT, size=10, bold=True, color=BLUE, underline="single")
F_NAV = Font(name=FONT, size=10, bold=True, color=WHITE)
F_SECTION = Font(name=FONT, size=12, bold=True, color=WHITE)

A_R = Alignment(horizontal="right", vertical="top", wrap_text=True, readingOrder=2)
A_R1 = Alignment(horizontal="right", vertical="center", wrap_text=False, readingOrder=2)
A_C = Alignment(horizontal="center", vertical="center", wrap_text=True, readingOrder=2)
A_CT = Alignment(horizontal="center", vertical="top", wrap_text=True, readingOrder=2)

UNLOCK = Protection(locked=False)
LOCK = Protection(locked=True)

FMT_DATE = "yyyy/mm/dd"
FMT_PCT = "0%"
FMT_PCT1 = "0.0%"
FMT_NUM = "#,##0"
FMT_DEC = "0.0"


def q(sheet):
    return "'" + sheet + "'!"


def rng(sheet, col, first, last):
    return "%s$%s$%d:$%s$%d" % (q(sheet), col, first, col, last)


# ------------------------------------------------------------------ السعات (قابلية التوسع)
F0 = 5  # أول صف بيانات في جميع السجلات
CAP = {S_PLAN: 60, S_RISK: 150, S_CTRL: 150, S_PROG: 200, S_TEST: 200, S_WP: 200,
       S_FIND: 150, S_REC: 150, S_FU: 150, S_CMP: 100}
LAST = {k: F0 + v - 1 for k, v in CAP.items()}


def R(sheet, col):
    return rng(sheet, col, F0, LAST[sheet])


# بيانات الأنشطة: الأنشطة 5-16، الإدارات 21-60، فريق المراجعة 65-74
ACT_FIRST, ACT_LAST = 5, 16
DEP_FIRST, DEP_LAST = 21, 60
AUD_FIRST, AUD_LAST = 65, 74

# الإعدادات
SETQ = q(S_SET)
RD = SETQ + "$C$7"
HI = SETQ + "$C$8"
MED = SETQ + "$C$9"
SOON = SETQ + "$C$10"
FULLPOP = SETQ + "$C$11"
SET_CL, SET_CF = SETQ + "$F$5:$F$9", SETQ + "$G$5:$G$9"
SET_LV, SET_SMP, SET_TOL = SETQ + "$F$13:$F$15", SETQ + "$G$13:$G$15", SETQ + "$H$13:$H$15"
SET_FT, SET_FS = SETQ + "$F$19:$F$23", SETQ + "$G$19:$G$23"
SET_SL, SET_SD = SETQ + "$F$27:$F$29", SETQ + "$G$27:$G$29"

wb = Workbook()
wb.remove(wb.active)
WS = {name: wb.create_sheet(name) for name in ORDER}


# ------------------------------------------------------------------ أدوات عامة
def setup(ws, title, subtitle, last_col, back=True, tab=NAVY):
    ws.sheet_view.rightToLeft = True
    ws.sheet_view.zoomScale = 90
    ws.sheet_properties.tabColor = tab
    lc = CL(last_col)
    ws.merge_cells("B1:%s1" % lc)
    c = ws["B1"]
    c.value = title
    c.font = F_TITLE
    c.fill = fill(NAVY)
    c.alignment = A_C
    ws.row_dimensions[1].height = 34
    ws.merge_cells("B2:%s2" % lc)
    c = ws["B2"]
    c.value = subtitle
    c.font = F_SUB
    c.alignment = Alignment(horizontal="right", vertical="center", wrap_text=True, readingOrder=2)
    ws.row_dimensions[2].height = 30
    a1 = ws["A1"]
    a1.fill = fill(NAVY)
    if back:
        a1.value = "⌂ الرئيسية"
        a1.font = Font(name=FONT, size=10, bold=True, color=WHITE, underline="single")
        a1.hyperlink = Hyperlink(ref="A1", location="'%s'!A1" % S_DASH, display="⌂ الرئيسية")
        a1.alignment = A_C
    # الهوامش والطباعة
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = ws.page_margins.right = 0.3
    ws.page_margins.top = ws.page_margins.bottom = 0.5
    ws.oddFooter.center.text = "صفحة &P من &N"
    ws.oddFooter.center.font = FONT
    ws.oddHeader.right.text = "&A"
    ws.oddHeader.left.text = CC.GROUP_NAME


def legend(ws, last_col, row=3):
    lc = CL(last_col)
    ws.merge_cells("B%d:%s%d" % (row, lc, row))
    c = ws["B%d" % row]
    c.value = ("دليل الألوان:  الخلايا البيضاء = إدخال يدوي  |  الخلايا الرمادية المزرقة = معادلات تلقائية محمية  |  "
               "أضف السجلات الجديدة في أول صف فارغ (المعادلات معدّة مسبقاً)  |  ⌂ للعودة إلى لوحة التحكم")
    c.font = Font(name=FONT, size=9, color="595959")
    c.alignment = Alignment(horizontal="right", vertical="center", readingOrder=2)
    ws.row_dimensions[row].height = 18


def protect(ws):
    p = ws.protection
    p.sheet = True
    p.password = PASSWORD
    p.autoFilter = False
    p.sort = False
    p.formatColumns = False
    p.formatRows = False
    p.formatCells = True
    p.insertRows = True
    p.deleteRows = True


def est_lines(text, width):
    if text is None:
        return 1
    s = str(text)
    if s.startswith("="):
        return 1
    per = max(4.0, width * 1.15)
    total = 0
    for part in s.split("\n"):
        total += max(1, ceil(len(part) / per))
    return total


def style_cell(c, kind, fmt=None, align=None, bold=False):
    c.border = BORDER
    if kind == "f":
        c.fill = fill(CALC)
        c.protection = LOCK
    else:
        c.protection = UNLOCK
    c.font = F_BOLD if bold else F_BODY
    c.alignment = align or A_R
    if fmt:
        c.number_format = fmt


def header_row(ws, row, headers, widths, height=42):
    for i, (h, w) in enumerate(zip(headers, widths), start=1):
        c = ws.cell(row=row, column=i, value=h)
        c.font = F_HEAD
        c.fill = fill(NAVY if i == 1 else BLUE)
        c.alignment = A_C
        c.border = BORDER
        ws.column_dimensions[CL(i)].width = w
    ws.row_dimensions[row].height = height


DVS = {}


def add_dv(ws, cell_range, kind, key=None, f1=None, f2=None, prompt=None):
    if kind == "list":
        dv = DataValidation(type="list", formula1="=" + key, allow_blank=True, showDropDown=False)
        dv.error = "اختر قيمة من القائمة المنسدلة فقط."
        dv.errorTitle = "قيمة غير صحيحة"
    elif kind == "score":
        dv = DataValidation(type="whole", operator="between", formula1="1", formula2="5", allow_blank=True)
        dv.error = "أدخل رقماً صحيحاً من 1 إلى 5."
        dv.errorTitle = "درجة غير صحيحة"
    elif kind == "pct":
        dv = DataValidation(type="decimal", operator="between", formula1="0", formula2="1", allow_blank=True)
        dv.error = "أدخل نسبة بين 0% و100%."
        dv.errorTitle = "نسبة غير صحيحة"
    elif kind == "num":
        dv = DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0", allow_blank=True)
        dv.error = "أدخل رقماً موجباً."
        dv.errorTitle = "رقم غير صحيح"
    elif kind == "date":
        dv = DataValidation(type="date", operator="between", formula1="DATE(2020,1,1)", formula2="DATE(2040,12,31)", allow_blank=True)
        dv.error = "أدخل تاريخاً صحيحاً (سنة/شهر/يوم)."
        dv.errorTitle = "تاريخ غير صحيح"
    dv.showErrorMessage = True
    if prompt:
        dv.prompt = prompt
        dv.showInputMessage = True
    ws.add_data_validation(dv)
    dv.add(cell_range)


def cf_text(ws, cell_range, first_cell, mapping, mode="eq"):
    """mapping: list of (text, fill, font_color). mode eq | contains"""
    for text, fc, tc in mapping:
        if mode == "eq":
            f = '%s="%s"' % (first_cell, text)
        else:
            f = 'ISNUMBER(SEARCH("%s",%s))' % (text, first_cell)
        ws.conditional_formatting.add(cell_range, FormulaRule(formula=[f], fill=fill(fc), font=Font(name=FONT, color=tc, bold=True)))


LEVEL_MAP = [("مرتفع", RED_F, RED_T), ("متوسط", AMB_F, AMB_T), ("منخفض", GRN_F, GRN_T)]
SEV_MAP = [("عالية", RED_F, RED_T), ("متوسطة", AMB_F, AMB_T), ("منخفضة", GRN_F, GRN_T)]


def build_register(ws, cols, rows, cap, header=4, extra=None):
    """cols: list of dicts {h, w, k('in'|'f'), f(template with {r}), fmt, al, dv:(kind,key), bold}
    rows: list of lists aligned to the *input* columns in order."""
    header_row(ws, header, [c["h"] for c in cols], [c["w"] for c in cols])
    in_idx = [i for i, c in enumerate(cols) if c.get("k", "in") == "in"]
    first, last = header + 1, header + cap
    for r in range(first, last + 1):
        data = rows[r - first] if r - first < len(rows) else None
        max_lines = 1
        for ci, col in enumerate(cols, start=1):
            spec = cols[ci - 1]
            cell = ws.cell(row=r, column=ci)
            kind = spec.get("k", "in")
            if kind == "f":
                cell.value = spec["f"].replace("{r}", str(r)).replace("{p}", str(r - 1))
            elif data is not None:
                pos = in_idx.index(ci - 1)
                v = data[pos] if pos < len(data) else None
                cell.value = v
                if spec.get("al") is not A_C and isinstance(v, str):
                    max_lines = max(max_lines, est_lines(v, spec["w"]))
            style_cell(cell, kind, spec.get("fmt"), spec.get("al"), spec.get("bold", False))
        if data is not None and extra is not None:
            for txt, wdt in extra(data):
                max_lines = max(max_lines, est_lines(txt, wdt))
        ws.row_dimensions[r].height = 18 if data is None else min(409, max(20, 13.5 * max_lines + 6))
    # التحقق من البيانات
    for ci, spec in enumerate(cols, start=1):
        if spec.get("dv"):
            kind, key = spec["dv"] if isinstance(spec["dv"], tuple) else (spec["dv"], None)
            add_dv(ws, "%s%d:%s%d" % (CL(ci), first, CL(ci), last), kind, key)
    ws.auto_filter.ref = "A%d:%s%d" % (header, CL(len(cols)), last)
    ws.freeze_panes = "B%d" % first
    ws.print_title_rows = "%d:%d" % (header, header)
    return first, last


def col(h, w, k="in", f=None, fmt=None, al=None, dv=None, bold=False):
    return dict(h=h, w=w, k=k, f=f, fmt=fmt, al=al, dv=dv, bold=bold)


# ================================================================== 17) الإعدادات والقوائم
ws = WS[S_SET]
setup(ws, "الإعدادات والقوائم المرجعية", "معايير احتساب المخاطر والعينات والخطورة، والقوائم المنسدلة المستخدمة في جميع أوراق النظام. يمكن تعديل القيم البيضاء وإضافة عناصر للقوائم.", 40, tab="7F7F7F")
for c_, w_ in {"A": 12, "B": 34, "C": 24, "D": 40, "E": 3, "F": 26, "G": 20, "H": 24, "I": 34, "J": 3}.items():
    ws.column_dimensions[c_].width = w_

def sec_title(ws, cell_range, text, color=BLUE):
    ws.merge_cells(cell_range)
    c = ws[cell_range.split(":")[0]]
    c.value = text
    c.font = F_SECTION
    c.fill = fill(color)
    c.alignment = A_R1

hdr = ["المعلمة", "القيمة", "الوصف"]
for i, h in enumerate(hdr):
    c = ws.cell(row=4, column=2 + i, value=h)
    c.font = F_HEAD; c.fill = fill(NAVY); c.alignment = A_C; c.border = BORDER
params = [
    ("اسم المجموعة", CC.GROUP_NAME, "يظهر في لوحة التحكم والتقارير", None),
    ("السنة المالية للخطة", CC.PLAN_YEAR, "سنة الخطة السنوية الحالية", "0"),
    ("تاريخ القياس (اليوم)", "=TODAY()", "يُحدَّث تلقائياً؛ يمكن استبداله بتاريخ ثابت لإعداد تقرير بتاريخ محدد", FMT_DATE),
    ("حد المخاطر المرتفعة (≥)", 15, "الدرجة = الاحتمال × الأثر (1-25)", "0"),
    ("حد المخاطر المتوسطة (≥)", 8, "أقل من هذا الحد = منخفض", "0"),
    ("مهلة التنبيه قبل الاستحقاق (يوم)", 30, "تظهر التوصية «مستحقة قريباً» خلالها", "0"),
    ("حد فحص كامل المجتمع (≤ بنود)", 10, "إذا كان المجتمع أصغر يُفحص بالكامل", "0"),
    ("المستهدف: نسبة إنجاز الخطة", 0.9, "مؤشر أداء", FMT_PCT),
    ("المستهدف: نسبة تنفيذ التوصيات", 0.85, "مؤشر أداء", FMT_PCT),
    ("المستهدف: نسبة الالتزام النظامي", 0.95, "مؤشر أداء", FMT_PCT),
    ("المستهدف: إنجاز المهام في موعدها", 0.8, "مؤشر أداء", FMT_PCT),
    ("المستهدف: نسبة الضوابط الفعالة", 0.7, "مؤشر أداء", FMT_PCT),
]
for i, (a, b, c_, fmt) in enumerate(params):
    r = 5 + i
    for j, v in enumerate((a, b, c_)):
        cell = ws.cell(row=r, column=2 + j, value=v)
        cell.border = BORDER
        cell.font = F_BOLD if j == 0 else F_BODY
        cell.alignment = A_R
        cell.protection = UNLOCK if j == 1 else LOCK
        if j == 1:
            cell.fill = fill(WHITE)
            if fmt:
                cell.number_format = fmt
    ws.row_dimensions[r].height = 30 if len(c_) > 40 else 20

def small_table(ws, top, left, headers, rows, fmts=None, editable=True):
    for j, h in enumerate(headers):
        c = ws.cell(row=top, column=left + j, value=h)
        c.font = F_HEAD; c.fill = fill(NAVY); c.alignment = A_C; c.border = BORDER
    for i, row in enumerate(rows):
        for j, v in enumerate(row):
            c = ws.cell(row=top + 1 + i, column=left + j, value=v)
            c.border = BORDER; c.font = F_BODY; c.alignment = A_R
            c.protection = UNLOCK if editable else LOCK
            if fmts and fmts[j]:
                c.number_format = fmts[j]

small_table(ws, 4, 6, ["كفاءة الرقابة", "نسبة تخفيض الخطر"], [["فعالة", 0.6], ["فعالة جزئياً", 0.3], ["غير فعالة", 0], ["لا توجد رقابة", 0], ["لم تُقيّم", 0]], [None, FMT_PCT])
small_table(ws, 12, 6, ["مستوى المخاطر", "حجم العينة الأساسي", "حد الاستثناء المقبول"], [["مرتفع", 40, 0.02], ["متوسط", 25, 0.05], ["منخفض", 15, 0.10]], [None, "0", FMT_PCT])
small_table(ws, 18, 6, ["الأثر المالي من (ريال)", "درجة الأثر المالي"], [[0, 1], [10000, 2], [50000, 3], [200000, 4], [500000, 5]], [FMT_NUM, "0"])
small_table(ws, 26, 6, ["درجة الخطورة", "المهلة القياسية للمعالجة (يوم)"], [["عالية", 60], ["متوسطة", 90], ["منخفضة", 180]], [None, "0"])
small_table(ws, 32, 6, ["الدرجة", "احتمال الحدوث", "الوصف"], [
    [1, "نادر", "قد يحدث في ظروف استثنائية (أقل من مرة كل 5 سنوات)"],
    [2, "غير محتمل", "قد يحدث مرة كل 2-5 سنوات"],
    [3, "ممكن", "قد يحدث مرة سنوياً"],
    [4, "محتمل", "يحدث عدة مرات في السنة"],
    [5, "شبه مؤكد", "يحدث بشكل متكرر أو مستمر"]], ["0", None, None])
small_table(ws, 40, 6, ["الدرجة", "الأثر", "الأثر المالي التقريبي", "الأثر التشغيلي / النظامي"], [
    [1, "طفيف", "أقل من 10,000 ريال", "تأثير محدود دون مخالفة نظامية"],
    [2, "محدود", "10,000 - 49,999 ريال", "تعطل بسيط أو ملاحظة إدارية"],
    [3, "متوسط", "50,000 - 199,999 ريال", "تعطل جزئي أو مخالفة تستوجب تصحيحاً"],
    [4, "كبير", "200,000 - 499,999 ريال", "توقف نشاط أو غرامة نظامية جوهرية"],
    [5, "جسيم", "500,000 ريال فأكثر", "إيقاف ترخيص أو عقوبة جنائية أو ضرر جسيم بالسمعة"]], ["0", None, None, None])
for r in range(33, 46):
    ws.row_dimensions[r].height = 30

LISTS = [
    ("TaskStatus", "حالة المهمة", ["مخطط", "قيد التنفيذ", "مكتمل", "مؤجل", "ملغى"]),
    ("AuditType", "نوع المراجعة", ["مالية", "تشغيلية", "التزام", "حوكمة", "تقنية معلومات", "متابعة", "خاصة/استشارية"]),
    ("Quarter", "الربع", ["الربع الأول", "الربع الثاني", "الربع الثالث", "الربع الرابع"]),
    ("RiskCat", "فئة الخطر", ["مالي", "تشغيلي", "التزام نظامي", "احتيال", "حوكمة", "تقنية المعلومات", "سمعة", "استراتيجي"]),
    ("CtrlRating", "تقييم الضابط", ["فعالة", "فعالة جزئياً", "غير فعالة"]),
    ("Response", "استجابة الخطر", ["تخفيف", "قبول", "نقل", "تجنب"]),
    ("CtrlType", "نوع الضابط", ["وقائي", "اكتشافي", "تصحيحي"]),
    ("CtrlNature", "طبيعة التنفيذ", ["يدوي", "آلي", "شبه آلي"]),
    ("Freq", "التكرار", ["عند كل عملية", "يومي", "أسبوعي", "شهري", "ربع سنوي", "سنوي"]),
    ("COSO", "مكون الرقابة (COSO)", ["بيئة الرقابة", "تقييم المخاطر", "أنشطة الرقابة", "المعلومات والاتصال", "أنشطة المتابعة"]),
    ("TestType", "نوع الاختبار", ["اختبار تفصيلي", "اختبار فعالية الرقابة", "إجراء تحليلي", "جرد ومعاينة فعلية", "مصادقة خارجية", "إعادة احتساب", "استفسار وملاحظة"]),
    ("SampleMethod", "طريقة اختيار العينة", ["عشوائية", "منتظمة", "حكمية", "طبقية", "كامل المجتمع"]),
    ("EvType", "نوع الدليل", ["مستندي", "مادي (جرد/معاينة)", "تحليلي", "مصادقة خارجية", "إفادة/استفسار", "إلكتروني (من النظام)"]),
    ("EvSource", "مصدر الدليل", ["خارجي مستقل", "داخلي", "من إعداد المراجع"]),
    ("EvSuff", "كفاية الدليل", ["كافٍ وملائم", "غير كافٍ - يحتاج استكمال"]),
    ("CritType", "طبيعة المعيار", ["نظامي إلزامي", "سياسة/إجراء داخلي", "إرشادي/ممارسة مهنية"]),
    ("RootCat", "فئة السبب الجذري", ["الأفراد والكفاءات", "السياسات والإجراءات", "الأنظمة والتقنية", "الإشراف والحوكمة", "عوامل خارجية"]),
    ("MgmtResp", "رد الإدارة", ["موافق", "موافق جزئياً", "غير موافق"]),
    ("ImplStatus", "حالة التنفيذ", ["لم يبدأ", "قيد التنفيذ", "منفذ - بانتظار التحقق", "مغلق - تم التحقق", "مخاطر مقبولة من الإدارة"]),
    ("Verify", "نتيجة التحقق", ["لم يتم التحقق بعد", "فعالة - تمت المعالجة", "غير فعالة - إعادة فتح"]),
    ("CmpStatus", "حالة الالتزام", ["ملتزم", "ملتزم جزئياً", "غير ملتزم", "غير منطبق", "لم يُقيّم"]),
    ("RefNature", "طبيعة المرجع", ["إلزامي نظامي", "إرشادي/استرشادي", "سياسة داخلية"]),
    ("Check", "علامة", ["✓"]),
]
LCOL0 = 11  # K
for i, (key, title, items) in enumerate(LISTS):
    cidx = LCOL0 + i
    letter = CL(cidx)
    ws.column_dimensions[letter].width = max(14, max(len(x) for x in items + [title]) * 1.05)
    c = ws.cell(row=4, column=cidx, value=title)
    c.font = F_HEAD; c.fill = fill(BLUE); c.alignment = A_C; c.border = BORDER
    for j, it in enumerate(items):
        cc = ws.cell(row=5 + j, column=cidx, value=it)
        cc.border = BORDER; cc.font = F_BODY; cc.alignment = A_R1; cc.protection = LOCK
    wb.defined_names["lst_" + key] = DefinedName("lst_" + key, attr_text="%s$%s$5:$%s$%d" % (SETQ, letter, letter, 4 + len(items)))
# قائمة النشاط + المجموعة (عام) للالتزام
cidx = LCOL0 + len(LISTS)
letter = CL(cidx)
ws.column_dimensions[letter].width = 34
c = ws.cell(row=4, column=cidx, value="نطاق الالتزام")
c.font = F_HEAD; c.fill = fill(BLUE); c.alignment = A_C; c.border = BORDER
ws.cell(row=5, column=cidx, value=CM.GEN).border = BORDER
for j in range(ACT_LAST - ACT_FIRST + 1):
    cc = ws.cell(row=6 + j, column=cidx, value="=IF(%s$B$%d=\"\",\"\",%s$B$%d)" % (q(S_MST), ACT_FIRST + j, q(S_MST), ACT_FIRST + j))
    cc.border = BORDER; cc.font = F_BODY; cc.fill = fill(CALC)
wb.defined_names["lst_ActivityPlus"] = DefinedName("lst_ActivityPlus", attr_text="%s$%s$5:$%s$%d" % (SETQ, letter, letter, 6 + ACT_LAST - ACT_FIRST))
ws.merge_cells("K3:Z3")
ws["K3"].value = "القوائم المنسدلة (لتعديل قائمة: ألغِ حماية الورقة ثم عدّل العناصر مع الحفاظ على تطابقها مع المعادلات)"
ws["K3"].font = Font(name=FONT, size=9, bold=True, color=NAVY)
ws.freeze_panes = "A5"

# أسماء ديناميكية للقوائم القابلة للتوسع
def dyn(name, sheet, col_, first, last):
    wb.defined_names[name] = DefinedName(name, attr_text="OFFSET(%s$%s$%d,0,0,MAX(1,COUNTA(%s$%s$%d:$%s$%d)),1)" % (q(sheet), col_, first, q(sheet), col_, first, col_, last))

dyn("lst_Activity", S_MST, "B", ACT_FIRST, ACT_LAST)
dyn("lst_Dept", S_MST, "B", DEP_FIRST, DEP_LAST)
dyn("lst_Auditor", S_MST, "B", AUD_FIRST, AUD_LAST)
dyn("lst_TaskID", S_PLAN, "A", F0, LAST[S_PLAN])
dyn("lst_RiskID", S_RISK, "A", F0, LAST[S_RISK])
dyn("lst_StepID", S_PROG, "A", F0, LAST[S_PROG])
dyn("lst_TestID", S_TEST, "A", F0, LAST[S_TEST])
dyn("lst_FindID", S_FIND, "A", F0, LAST[S_FIND])
dyn("lst_RecID", S_REC, "A", F0, LAST[S_REC])

# ================================================================== 3) بيانات الأنشطة والإدارات
ws = WS[S_MST]
setup(ws, "بيانات الأنشطة والإدارات وفريق المراجعة", "البيانات الرئيسية التي تغذي القوائم المنسدلة ولوحة التحكم. لإضافة نشاط أو إدارة أو مراجع جديد: اكتب في أول صف فارغ من الجدول المعني وسيظهر تلقائياً في جميع القوائم والمقارنات.", 11)
sec_title(ws, "A3:K3", "أولاً: الأنشطة الرئيسية للمجموعة (حتى 12 نشاطاً)")
act_cols = ["رمز النشاط", "اسم النشاط", "طبيعة النشاط", "المدير المسؤول", "المحاسب المسؤول (الإدارة المركزية)", "عدد الموظفين",
            "الإيرادات السنوية التقديرية (ريال)", "المواقع", "المدينة", "الجهات الرقابية الرئيسية", "الحالة"]
widths = [12, 30, 26, 30, 30, 11, 18, 26, 18, 50, 10]
header_row(ws, 4, act_cols, widths)
for i in range(ACT_LAST - ACT_FIRST + 1):
    r = ACT_FIRST + i
    data = CC.ACTIVITIES[i] if i < len(CC.ACTIVITIES) else [None] * 11
    lines = 1
    for j, v in enumerate(data):
        c = ws.cell(row=r, column=j + 1, value=v)
        style_cell(c, "in", FMT_NUM if j in (5, 6) else None, A_C if j in (0, 5, 10) else None, bold=(j == 1))
        lines = max(lines, est_lines(v, widths[j]) if isinstance(v, str) else 1)
    ws.row_dimensions[r].height = 20 if data[0] is None else 13.5 * lines + 6

sec_title(ws, "A19:K19", "ثانياً: الإدارات والأقسام (حتى 40 إدارة)")
dep_cols = ["رمز الإدارة", "اسم الإدارة / القسم", "النشاط التابع له", "المسؤول", "عدد الموظفين", "المهام الرئيسية"]
for j, h in enumerate(dep_cols):
    c = ws.cell(row=20, column=j + 1, value=h)
    c.font = F_HEAD; c.fill = fill(NAVY if j == 0 else BLUE); c.alignment = A_C; c.border = BORDER
ws.row_dimensions[20].height = 30
for i in range(DEP_LAST - DEP_FIRST + 1):
    r = DEP_FIRST + i
    data = CC.DEPARTMENTS[i] if i < len(CC.DEPARTMENTS) else [None] * 6
    for j, v in enumerate(data):
        c = ws.cell(row=r, column=j + 1, value=v)
        style_cell(c, "in", "0" if j == 4 else None, A_C if j in (0, 4) else None)
    ws.row_dimensions[r].height = 20
add_dv(ws, "C%d:C%d" % (DEP_FIRST, DEP_LAST), "list", "lst_Activity")

sec_title(ws, "A63:K63", "ثالثاً: فريق المراجعة الداخلية (حتى 10 أعضاء)")
aud_cols = ["الرمز", "الاسم", "المسمى الوظيفي", "التخصص", "الشهادات المهنية"]
for j, h in enumerate(aud_cols):
    c = ws.cell(row=64, column=j + 1, value=h)
    c.font = F_HEAD; c.fill = fill(NAVY if j == 0 else BLUE); c.alignment = A_C; c.border = BORDER
ws.row_dimensions[64].height = 30
for i in range(AUD_LAST - AUD_FIRST + 1):
    r = AUD_FIRST + i
    data = CC.AUDITORS[i] if i < len(CC.AUDITORS) else [None] * 5
    for j, v in enumerate(data):
        style_cell(ws.cell(row=r, column=j + 1, value=v), "in", None, A_C if j == 0 else None)
    ws.row_dimensions[r].height = 20
ws.freeze_panes = "B5"

# ================================================================== 4) الخطة السنوية
ws = WS[S_PLAN]
setup(ws, "الخطة السنوية للمراجعة الداخلية %d" % CC.PLAN_YEAR,
      "خطة قائمة على المخاطر: درجة المخاطر تُستمد تلقائياً من سجل تقييم المخاطر (أعلى خطر متبقٍ مرتبط بالمهمة)، وحالة الجدول الزمني وعدد الملاحظات وتقييم المهمة تُحتسب آلياً.", 22)
legend(ws, 22)
RK = lambda c: R(S_RISK, c)
FD = lambda c: R(S_FIND, c)
plan_cols = [
    col("رقم المهمة", 12, al=A_C, bold=True),
    col("النشاط", 22, dv=("list", "lst_Activity")),
    col("الإدارة / العملية", 26, dv=("list", "lst_Dept")),
    col("عنوان المهمة", 40),
    col("نوع المراجعة", 13, al=A_C, dv=("list", "lst_AuditType")),
    col("أعلى درجة مخاطر متبقية", 12, "f", '=IF($A{r}="","",IF(_xlfn.MAXIFS(%s,%s,$A{r})=0,"",_xlfn.MAXIFS(%s,%s,$A{r})))' % (RK("Q"), RK("W"), RK("Q"), RK("W")), FMT_DEC, A_C),
    col("مستوى المخاطر", 11, "f", '=IF($A{r}="","",IF(F{r}="","غير مقيّم",IF(F{r}>=%s,"مرتفع",IF(F{r}>=%s,"متوسط","منخفض"))))' % (HI, MED), None, A_C),
    col("الربع المخطط", 12, al=A_C, dv=("list", "lst_Quarter")),
    col("تاريخ البدء المخطط", 12, fmt=FMT_DATE, al=A_C, dv=("date", None)),
    col("تاريخ الانتهاء المخطط", 12, fmt=FMT_DATE, al=A_C, dv=("date", None)),
    col("الأيام المخططة (رجل/يوم)", 11, fmt="0", al=A_C, dv=("num", None)),
    col("المراجع المسؤول", 18, dv=("list", "lst_Auditor")),
    col("تاريخ البدء الفعلي", 12, fmt=FMT_DATE, al=A_C, dv=("date", None)),
    col("تاريخ الانتهاء الفعلي", 12, fmt=FMT_DATE, al=A_C, dv=("date", None)),
    col("الأيام الفعلية", 10, fmt="0", al=A_C, dv=("num", None)),
    col("نسبة الإنجاز", 10, fmt=FMT_PCT, al=A_C, dv=("pct", None)),
    col("حالة المهمة", 12, al=A_C, dv=("list", "lst_TaskStatus")),
    col("حالة الجدول الزمني", 16, "f",
        '=IF($A{r}="","",IF(Q{r}="ملغى","ملغاة",IF(Q{r}="مؤجل","مؤجلة",IF(Q{r}="مكتمل",IF(AND(N{r}<>"",J{r}<>"",N{r}>J{r}),"مكتملة متأخرة","مكتملة في الموعد"),'
        'IF(J{r}="","بدون تاريخ",IF(J{r}<%s,"متأخرة",IF(AND(Q{r}="مخطط",I{r}<>"",I{r}<%s),"متأخرة البدء",IF(Q{r}="قيد التنفيذ","جارية ضمن الموعد","لم يحن موعدها"))))))))' % (RD, RD),
        None, A_C),
    col("عدد الملاحظات", 10, "f", '=IF($A{r}="","",COUNTIF(%s,$A{r}))' % FD("B"), "0", A_C),
    col("ملاحظات عالية الخطورة", 10, "f", '=IF($A{r}="","",COUNTIFS(%s,$A{r},%s,"عالية"))' % (FD("B"), FD("P")), "0", A_C),
    col("تقييم المهمة", 15, "f",
        '=IF($A{r}="","",IF(Q{r}<>"مكتمل","لم يصدر بعد",IF(T{r}>0,"غير مُرضٍ",IF(COUNTIFS(%s,$A{r},%s,"متوسطة")>0,"يحتاج إلى تحسين","مُرضٍ"))))' % (FD("B"), FD("P")),
        None, A_C),
    col("ملاحظات", 30),
]
first, last = build_register(ws, plan_cols, CC.PLAN, CAP[S_PLAN])
rr = "%d:%d" % (first, last)
cf_text(ws, "G%d:G%d" % (first, last), "$G%d" % first, LEVEL_MAP)
cf_text(ws, "R%d:R%d" % (first, last), "$R%d" % first, [("متأخر", RED_F, RED_T), ("مكتملة", GRN_F, GRN_T), ("جارية", BLU_F, BLU_T), ("مؤجلة", AMB_F, AMB_T)], mode="contains")
cf_text(ws, "U%d:U%d" % (first, last), "$U%d" % first, [("غير مُرضٍ", RED_F, RED_T), ("يحتاج إلى تحسين", AMB_F, AMB_T), ("مُرضٍ", GRN_F, GRN_T)])
cf_text(ws, "Q%d:Q%d" % (first, last), "$Q%d" % first, [("مكتمل", GRN_F, GRN_T), ("قيد التنفيذ", BLU_F, BLU_T), ("مؤجل", AMB_F, AMB_T)])

# ================================================================== 5) سجل تقييم المخاطر
ws = WS[S_RISK]
setup(ws, "سجل تقييم المخاطر",
      "الدرجة الكامنة = الاحتمال × الأثر الإجمالي (أعلى الآثار المالي/التشغيلي/النظامي). الدرجة المتبقية = الكامنة × (1 − نسبة التخفيض حسب كفاءة الرقابة المستمدة من ورقة تقييم الرقابة الداخلية). الحدود والنسب في ورقة الإعدادات.", 24)
legend(ws, 24)
CT = lambda c: R(S_CTRL, c)
risk_cols = [
    col("رقم الخطر", 11, al=A_C, bold=True),
    col("النشاط", 18, dv=("list", "lst_Activity")),
    col("الإدارة / العملية", 22, dv=("list", "lst_Dept")),
    col("وصف الخطر", 40),
    col("الأسباب / مصادر الخطر", 34),
    col("فئة الخطر", 12, al=A_C, dv=("list", "lst_RiskCat")),
    col("الاحتمال (1-5)", 9, fmt="0", al=A_C, dv=("score", None)),
    col("الأثر المالي (1-5)", 9, fmt="0", al=A_C, dv=("score", None)),
    col("الأثر التشغيلي (1-5)", 9, fmt="0", al=A_C, dv=("score", None)),
    col("الأثر النظامي (1-5)", 9, fmt="0", al=A_C, dv=("score", None)),
    col("الأثر الإجمالي", 9, "f", '=IF(COUNT(H{r}:J{r})=0,"",MAX(H{r}:J{r}))', "0", A_C),
    col("درجة المخاطر الكامنة", 10, "f", '=IF(OR(G{r}="",K{r}=""),"",G{r}*K{r})', "0", A_C),
    col("مستوى المخاطر الكامنة", 11, "f", '=IF(L{r}="","",IF(L{r}>=%s,"مرتفع",IF(L{r}>=%s,"متوسط","منخفض")))' % (HI, MED), None, A_C),
    col("الضابط الرقابي الرئيسي", 34, "f", '=IF($A{r}="","",IFERROR(INDEX(%s,MATCH($A{r},%s,0)),"لا يوجد ضابط موثق"))' % (CT("E"), CT("B"))),
    col("كفاءة الرقابة", 12, "f", '=IF($A{r}="","",IFERROR(INDEX(%s,MATCH($A{r},%s,0)),"لا توجد رقابة"))' % (CT("M"), CT("B")), None, A_C),
    col("نسبة التخفيض", 9, "f", '=IF($A{r}="","",IFERROR(INDEX(%s,MATCH(O{r},%s,0)),0))' % (SET_CF, SET_CL), FMT_PCT, A_C),
    col("درجة المخاطر المتبقية", 10, "f", '=IF(L{r}="","",ROUND(L{r}*(1-P{r}),1))', FMT_DEC, A_C),
    col("مستوى المخاطر المتبقية", 11, "f", '=IF(Q{r}="","",IF(Q{r}>=%s,"مرتفع",IF(Q{r}>=%s,"متوسط","منخفض")))' % (HI, MED), None, A_C),
    col("ترتيب الأولوية", 9, "f", '=IF(Q{r}="","",RANK(Q{r},$Q$%d:$Q$%d,0)+COUNTIF($Q$4:Q{p},Q{r}))' % (F0, LAST[S_RISK]), "0", A_C),
    col("أولوية المراجعة", 20, "f", '=IF(R{r}="","",IF(R{r}="مرتفع","1 - فورية (خلال الربع الحالي)",IF(R{r}="متوسط","2 - ضمن الخطة السنوية","3 - دورية / مراقبة")))', None, A_C),
    col("مالك الخطر", 18),
    col("استجابة الخطر", 10, al=A_C, dv=("list", "lst_Response")),
    col("مهمة المراجعة المرتبطة", 12, al=A_C, dv=("list", "lst_TaskID")),
    col("ملاحظات", 26),
]
risk_rows = [r[:6] + r[6:10] + r[10:] for r in CC.RISKS]
CTRL_BY_RISK = {c[1]: c[2] for c in CC.CONTROLS}
first, last = build_register(ws, risk_cols, risk_rows, CAP[S_RISK], extra=lambda d: [(CTRL_BY_RISK.get(d[0], ""), 34)])
cf_text(ws, "L%d:M%d" % (first, last), "$M%d" % first, LEVEL_MAP)
cf_text(ws, "Q%d:R%d" % (first, last), "$R%d" % first, LEVEL_MAP)
cf_text(ws, "O%d:O%d" % (first, last), "$O%d" % first, [("فعالة جزئياً", AMB_F, AMB_T), ("غير فعالة", RED_F, RED_T), ("لا توجد", RED_F, RED_T), ("لم تُقيّم", LGRAY, "595959"), ("فعالة", GRN_F, GRN_T)], mode="contains")

# ================================================================== 6) تقييم الرقابة الداخلية
ws = WS[S_CTRL]
setup(ws, "تقييم الرقابة الداخلية",
      "تقييم تصميم الضوابط وفعالية تشغيلها وفق مكونات إطار COSO. التقييم الإجمالي يُحتسب آلياً ويُغذي سجل تقييم المخاطر لاحتساب المخاطر المتبقية.", 16)
legend(ws, 16)
TS = lambda c: R(S_TEST, c)
ctrl_cols = [
    col("رقم الضابط", 10, al=A_C, bold=True),
    col("رقم الخطر المرتبط", 11, al=A_C, dv=("list", "lst_RiskID")),
    col("النشاط", 18, "f", '=IF($B{r}="","",IFERROR(INDEX(%s,MATCH($B{r},%s,0)),"خطر غير مسجل"))' % (RK("B"), RK("A"))),
    col("وصف الخطر", 34, "f", '=IF($B{r}="","",IFERROR(INDEX(%s,MATCH($B{r},%s,0)),""))' % (RK("D"), RK("A"))),
    col("وصف الضابط الرقابي", 42),
    col("نوع الضابط", 10, al=A_C, dv=("list", "lst_CtrlType")),
    col("طبيعة التنفيذ", 10, al=A_C, dv=("list", "lst_CtrlNature")),
    col("التكرار", 12, al=A_C, dv=("list", "lst_Freq")),
    col("مكون الرقابة (COSO)", 15, al=A_C, dv=("list", "lst_COSO")),
    col("مالك الضابط", 18),
    col("تقييم التصميم", 12, al=A_C, dv=("list", "lst_CtrlRating")),
    col("تقييم فعالية التشغيل", 12, al=A_C, dv=("list", "lst_CtrlRating")),
    col("التقييم الإجمالي", 12, "f",
        '=IF($A{r}="","",IF(E{r}="","لا توجد رقابة",IF(OR(K{r}="",L{r}=""),"لم تُقيّم",IF(OR(K{r}="غير فعالة",L{r}="غير فعالة"),"غير فعالة",IF(AND(K{r}="فعالة",L{r}="فعالة"),"فعالة","فعالة جزئياً")))))',
        None, A_C),
    col("مرجع الاختبار", 10, al=A_C, dv=("list", "lst_TestID")),
    col("نتيجة الاختبار المرتبط", 16, "f", '=IF(N{r}="","",IFERROR(INDEX(%s,MATCH(N{r},%s,0)),"غير موجود"))' % (TS("Q"), TS("A")), None, A_C),
    col("الفجوة الرقابية / ملاحظات", 30),
]
ctrl_rows = [[c[0], c[1], c[2], c[3], c[4], c[5], c[6], c[7], c[8], c[9], c[10], c[11]] for c in CC.CONTROLS]
RISK_DESC = {x[0]: x[3] for x in CC.RISKS}
first, last = build_register(ws, ctrl_cols, ctrl_rows, CAP[S_CTRL], extra=lambda d: [(RISK_DESC.get(d[1], ""), 34)])
EFF_MAP = [("فعالة جزئياً", AMB_F, AMB_T), ("غير فعالة", RED_F, RED_T), ("لا توجد رقابة", RED_F, RED_T), ("لم تُقيّم", LGRAY, "595959"), ("فعالة", GRN_F, GRN_T)]
cf_text(ws, "K%d:M%d" % (first, last), "K%d" % first, EFF_MAP)
cf_text(ws, "O%d:O%d" % (first, last), "$O%d" % first, [("غير مُرضٍ", RED_F, RED_T), ("طفيفة", AMB_F, AMB_T), ("مُرضٍ", GRN_F, GRN_T)], mode="contains")

# ================================================================== 7) برنامج المراجعة التفصيلي
ws = WS[S_PROG]
setup(ws, "برنامج المراجعة التفصيلي (الذهب • الحديد • العطور • الإدارة المركزية)",
      "مكتبة إجراءات المراجعة مرتبطة بالمهام والمخاطر. حجم العينة ونتيجة الاختبار ومرجع ورقة العمل ورقم الملاحظة والتوصية تُستمد تلقائياً من الأوراق اللاحقة. استخدم عامل التصفية في عمود النشاط لعرض برنامج نشاط واحد.", 21)
legend(ws, 21)
PL = lambda c: R(S_PLAN, c)
RC = lambda c: R(S_REC, c)
prog_cols = [
    col("رقم الإجراء", 10, al=A_C, bold=True),
    col("رقم المهمة", 11, al=A_C, dv=("list", "lst_TaskID")),
    col("النشاط محل المراجعة", 16, "f", '=IF($B{r}="","",IFERROR(INDEX(%s,MATCH($B{r},%s,0)),"مهمة غير موجودة"))' % (PL("B"), PL("A"))),
    col("الإدارة المسؤولة", 20, dv=("list", "lst_Dept")),
    col("مجال المراجعة", 22, bold=True),
    col("هدف المراجعة", 32),
    col("نطاق المراجعة", 26),
    col("رقم الخطر المرتبط", 10, al=A_C, dv=("list", "lst_RiskID")),
    col("المخاطر المرتبطة", 30, "f", '=IF($H{r}="","",IFERROR(INDEX(%s,MATCH($H{r},%s,0)),"خطر غير مسجل"))' % (RK("D"), RK("A"))),
    col("الضوابط الرقابية المتوقعة", 32),
    col("إجراءات الفحص", 55),
    col("أسئلة المراجعة", 34),
    col("المستندات المطلوبة", 30),
    col("حجم العينة", 9, "f", '=IF($A{r}="","",IFERROR(IF(INDEX(%s,MATCH($A{r},%s,0))="","-",INDEX(%s,MATCH($A{r},%s,0))),"-"))' % (TS("K"), TS("B"), TS("K"), TS("B")), "0", A_C),
    col("نتائج الاختبارات", 15, "f", '=IF($A{r}="","",IFERROR(INDEX(%s,MATCH($A{r},%s,0)),"لم يُختبر بعد"))' % (TS("Q"), TS("B")), None, A_C),
    col("الأدلة والمستندات (ورقة العمل)", 12, "f", '=IF($A{r}="","",IFERROR(INDEX(%s,MATCH($A{r},%s,0)),"-"))' % (TS("R"), TS("B")), None, A_C),
    col("الملاحظات (رقم الملاحظة)", 12, "f", '=IF($A{r}="","",IFERROR(INDEX(%s,MATCH($A{r},%s,0)),"لا توجد"))' % (FD("A"), FD("D")), None, A_C),
    col("التوصيات", 32, "f", '=IF(OR(Q{r}="",Q{r}="لا توجد"),"",IFERROR(INDEX(%s,MATCH(Q{r},%s,0)),"لم تُعد بعد"))' % (RC("F"), RC("B"))),
    col("اسم المراجع", 16, dv=("list", "lst_Auditor")),
    col("تاريخ التنفيذ", 11, fmt=FMT_DATE, al=A_C, dv=("date", None)),
    col("حالة الإجراء", 11, "f", '=IF($A{r}="","",IF(OR(O{r}="لم يُختبر بعد",O{r}="لم يُنفذ"),IF(T{r}<>"","قيد التنفيذ","لم يبدأ"),"منفذ"))', None, A_C),
]
prog_rows = [p for p in CP.PROGRAM]
FIND_BY_STEP = {f[2]: f[0] for f in CE.FINDINGS}
REC_BY_FIND = {x[1]: x[2] for x in CE.RECS}
first, last = build_register(ws, prog_cols, prog_rows, CAP[S_PROG], extra=lambda d: [(RISK_DESC.get(d[6], ""), 30), (REC_BY_FIND.get(FIND_BY_STEP.get(d[0], ""), ""), 32)])
TEST_RES_MAP = [("غير مُرضٍ", RED_F, RED_T), ("طفيفة", AMB_F, AMB_T), ("لم ي", LGRAY, "595959"), ("مُرضٍ", GRN_F, GRN_T)]
cf_text(ws, "O%d:O%d" % (first, last), "$O%d" % first, TEST_RES_MAP, mode="contains")
cf_text(ws, "U%d:U%d" % (first, last), "$U%d" % first, [("منفذ", GRN_F, GRN_T), ("قيد التنفيذ", BLU_F, BLU_T), ("لم يبدأ", LGRAY, "595959")])
cf_text(ws, "Q%d:Q%d" % (first, last), "$Q%d" % first, [("F-", RED_F, RED_T)], mode="contains")
# تمييز بداية كل نشاط بلون شريط خفيف في عمود الرقم
for prefix, color in (("GLD", "FFF2CC"), ("STL", "E7E6E6"), ("PRF", "FCE4D6"), ("HQ", "DDEBF7")):
    ws.conditional_formatting.add("A%d:A%d" % (first, last), FormulaRule(formula=['LEFT($A%d,%d)="%s"' % (first, len(prefix), prefix)], fill=fill(color)))

# ================================================================== 8) اختبارات المراجعة والعينات
ws = WS[S_TEST]
setup(ws, "اختبارات المراجعة والعينات",
      "حجم العينة المقترح = كامل المجتمع إذا كان صغيراً أو اختير «كامل المجتمع»، وإلا الأقل من (المجتمع، العينة الأساسية حسب مستوى المخاطر المتبقية للخطر المرتبط). النتيجة تُقارن نسبة الاستثناءات بالحد المقبول لمستوى المخاطر.", 21)
legend(ws, 21)
PG = lambda c: R(S_PROG, c)
WPR = lambda c: R(S_WP, c)
test_cols = [
    col("رقم الاختبار", 10, al=A_C, bold=True),
    col("رقم الإجراء", 10, al=A_C, dv=("list", "lst_StepID")),
    col("رقم المهمة", 11, "f", '=IF($B{r}="","",IFERROR(INDEX(%s,MATCH($B{r},%s,0)),"-"))' % (PG("B"), PG("A")), None, A_C),
    col("النشاط", 16, "f", '=IF($B{r}="","",IFERROR(INDEX(%s,MATCH($B{r},%s,0)),"-"))' % (PG("C"), PG("A"))),
    col("وصف الاختبار", 40),
    col("نوع الاختبار", 14, al=A_C, dv=("list", "lst_TestType")),
    col("مستوى المخاطر", 10, "f", '=IF($B{r}="","",IFERROR(INDEX(%s,MATCH(INDEX(%s,MATCH($B{r},%s,0)),%s,0)),"متوسط"))' % (RK("R"), PG("H"), PG("A"), RK("A")), None, A_C),
    col("طريقة اختيار العينة", 12, al=A_C, dv=("list", "lst_SampleMethod")),
    col("حجم المجتمع", 10, fmt=FMT_NUM, al=A_C, dv=("num", None)),
    col("حجم العينة المقترح", 10, "f", '=IF(OR($A{r}="",I{r}=""),"",IF(OR(H{r}="كامل المجتمع",I{r}<=%s),I{r},MIN(I{r},IFERROR(INDEX(%s,MATCH(G{r},%s,0)),25))))' % (FULLPOP, SET_SMP, SET_LV), FMT_NUM, A_C),
    col("حجم العينة الفعلي", 10, fmt=FMT_NUM, al=A_C, dv=("num", None)),
    col("عدد الاستثناءات", 10, fmt="0", al=A_C, dv=("num", None)),
    col("نسبة الاستثناءات", 10, "f", '=IF(OR($A{r}="",K{r}="",K{r}=0),"",L{r}/K{r})', FMT_PCT1, A_C),
    col("القيمة المختبرة (ريال)", 14, fmt=FMT_NUM, al=A_C, dv=("num", None)),
    col("قيمة الاستثناءات (ريال)", 13, fmt=FMT_NUM, al=A_C, dv=("num", None)),
    col("حد الاستثناء المقبول", 10, "f", '=IF($A{r}="","",IFERROR(INDEX(%s,MATCH(G{r},%s,0)),0.05))' % (SET_TOL, SET_LV), FMT_PCT, A_C),
    col("نتيجة الاختبار", 16, "f", '=IF($A{r}="","",IF(OR(K{r}="",K{r}=0),"لم يُنفذ",IF(L{r}=0,"مُرضٍ",IF(M{r}<=P{r},"مُرضٍ مع استثناءات طفيفة","غير مُرضٍ"))))', None, A_C),
    col("مرجع ورقة العمل", 11, "f", '=IF($A{r}="","",IFERROR(INDEX(%s,MATCH($A{r},%s,0)),"-"))' % (WPR("A"), WPR("D")), None, A_C),
    col("المراجع", 16, dv=("list", "lst_Auditor")),
    col("تاريخ الاختبار", 11, fmt=FMT_DATE, al=A_C, dv=("date", None)),
    col("وصف الاستثناءات / ملاحظات", 34),
]
test_rows = [[t[0], t[1], t[2], t[3], t[4], t[5], t[6], t[7], t[8], t[9], t[10], t[11], t[12]] for t in CE.TESTS]
first, last = build_register(ws, test_cols, test_rows, CAP[S_TEST])
cf_text(ws, "Q%d:Q%d" % (first, last), "$Q%d" % first, TEST_RES_MAP, mode="contains")
cf_text(ws, "G%d:G%d" % (first, last), "$G%d" % first, LEVEL_MAP)
ws.conditional_formatting.add("M%d:M%d" % (first, last), FormulaRule(formula=['AND(ISNUMBER($M%d),$M%d>$P%d)' % (first, first, first)], font=Font(name=FONT, color=RED_T, bold=True)))

# ================================================================== 9) أوراق العمل والأدلة
ws = WS[S_WP]
setup(ws, "أوراق العمل والأدلة",
      "فهرس أوراق العمل وأدلة الإثبات: نوع الدليل ومصدره ومسار حفظه وحالة المراجعة والاعتماد (مراجعة الإشراف). حالة الورقة تُحتسب آلياً.", 16)
legend(ws, 16)
wp_cols = [
    col("رقم ورقة العمل", 11, al=A_C, bold=True),
    col("رقم المهمة", 11, al=A_C, dv=("list", "lst_TaskID")),
    col("النشاط", 16, "f", '=IF($B{r}="","",IFERROR(INDEX(%s,MATCH($B{r},%s,0)),"-"))' % (PL("B"), PL("A"))),
    col("رقم الاختبار المرتبط", 10, al=A_C, dv=("list", "lst_TestID")),
    col("عنوان ورقة العمل", 36),
    col("نوع الدليل", 15, al=A_C, dv=("list", "lst_EvType")),
    col("مصدر الدليل", 13, al=A_C, dv=("list", "lst_EvSource")),
    col("وصف الدليل والمستندات المرفقة", 36),
    col("مسار الحفظ الإلكتروني", 34),
    col("أعدّها", 16, dv=("list", "lst_Auditor")),
    col("تاريخ الإعداد", 11, fmt=FMT_DATE, al=A_C, dv=("date", None)),
    col("راجعها (الإشراف)", 16, dv=("list", "lst_Auditor")),
    col("تاريخ المراجعة", 11, fmt=FMT_DATE, al=A_C, dv=("date", None)),
    col("كفاية الدليل", 14, al=A_C, dv=("list", "lst_EvSuff")),
    col("حالة ورقة العمل", 14, "f", '=IF($A{r}="","",IF(N{r}="غير كافٍ - يحتاج استكمال","تحتاج استكمال",IF(AND(L{r}<>"",M{r}<>""),"مراجعة ومعتمدة",IF(K{r}<>"","بانتظار المراجعة","قيد الإعداد"))))', None, A_C),
    col("ملاحظات المراجعة", 28),
]
plan_status = {p[0]: p[14] for p in CC.PLAN}
step_task = {p[0]: p[1] for p in CP.PROGRAM}
wp_rows = []
for t in CE.TESTS:
    if t[11] is None:
        continue
    task = step_task[t[1]]
    n = t[0].split("-")[1]
    done = plan_status[task] == "مكتمل"
    reviewer = CC.A2 if t[10] == CC.A1 else CC.A1
    wp_rows.append(["WP-" + n, task, t[0], "ورقة عمل: " + t[2], t[13], t[14], t[15],
                    "\\\\IA-Server\\المراجعة الداخلية\\%d\\%s\\WP-%s.pdf" % (CC.PLAN_YEAR, task, n),
                    t[10], t[11], reviewer if done else None, (t[11] + timedelta(days=7)) if done else None,
                    "كافٍ وملائم" if t[16] else "غير كافٍ - يحتاج استكمال",
                    "" if t[16] else "تُستكمل الأدلة قبل إصدار التقرير"])
first, last = build_register(ws, wp_cols, wp_rows, CAP[S_WP])
cf_text(ws, "O%d:O%d" % (first, last), "$O%d" % first, [("مراجعة ومعتمدة", GRN_F, GRN_T), ("بانتظار المراجعة", BLU_F, BLU_T), ("تحتاج استكمال", RED_F, RED_T)])

# ================================================================== 10) سجل الملاحظات والمخالفات
ws = WS[S_FIND]
setup(ws, "سجل الملاحظات والمخالفات",
      "صياغة الملاحظة وفق عناصرها المهنية: الحالة القائمة، المعيار، السبب الجذري، الأثر، التوصية. درجة الخطورة = أعلى درجات الأثر (المالي المحتسب من المبلغ، والتشغيلي، والنظامي): 4-5 عالية، 3 متوسطة، 1-2 منخفضة. أعمدة التوصية والمعالجة تُستمد من ورقتي التوصيات والمتابعة.", 25)
legend(ws, 25)
FU = lambda c: R(S_FU, c)
m_fu = "MATCH($A{r},%s,0)" % FU("B")
find_cols = [
    col("رقم الملاحظة", 11, al=A_C, bold=True),
    col("رقم المهمة", 11, al=A_C, dv=("list", "lst_TaskID")),
    col("النشاط المعني", 16, "f", '=IF($B{r}="","",IFERROR(INDEX(%s,MATCH($B{r},%s,0)),"-"))' % (PL("B"), PL("A"))),
    col("رقم إجراء البرنامج", 10, al=A_C, dv=("list", "lst_StepID")),
    col("عنوان / وصف الملاحظة", 28, bold=True),
    col("الحالة القائمة (الوقائع)", 42),
    col("المعيار أو المتطلب غير الملتزم به", 40),
    col("طبيعة المعيار", 13, al=A_C, dv=("list", "lst_CritType")),
    col("السبب الجذري", 30),
    col("فئة السبب الجذري", 14, al=A_C, dv=("list", "lst_RootCat")),
    col("الأثر المالي التقديري (ريال)", 13, fmt=FMT_NUM, al=A_C, dv=("num", None)),
    col("وصف الأثر التشغيلي والنظامي", 28),
    col("درجة الأثر التشغيلي (1-5)", 9, fmt="0", al=A_C, dv=("score", None)),
    col("درجة الأثر النظامي (1-5)", 9, fmt="0", al=A_C, dv=("score", None)),
    col("درجة الأثر المالي (محتسبة)", 9, "f", '=IF($A{r}="","",IF(N(K{r})=0,1,INDEX(%s,MATCH(K{r},%s,1))))' % (SET_FS, SET_FT), "0", A_C),
    col("درجة الخطورة", 11, "f", '=IF($A{r}="","",IF(MAX(M{r},N{r},O{r})>=4,"عالية",IF(MAX(M{r},N{r},O{r})=3,"متوسطة","منخفضة")))', None, A_C),
    col("التوصية", 36, "f", '=IF($A{r}="","",IFERROR(INDEX(%s,MATCH($A{r},%s,0)),"لم تُعد بعد"))' % (RC("F"), RC("B"))),
    col("المسؤول عن المعالجة", 18, "f", '=IF($A{r}="","",IFERROR(INDEX(%s,MATCH($A{r},%s,0)),"-"))' % (RC("I"), RC("B"))),
    col("تاريخ الاستحقاق", 11, "f", '=IF($A{r}="","",IFERROR(INDEX(%s,MATCH($A{r},%s,0)),""))' % (RC("M"), RC("B")), FMT_DATE, A_C),
    col("حالة التنفيذ", 15, "f", '=IF($A{r}="","",IFERROR(IF(INDEX(%s,%s)="","لم يبدأ",INDEX(%s,%s)),"لا توجد متابعة"))' % (FU("G"), m_fu, FU("G"), m_fu), None, A_C),
    col("تاريخ الإغلاق", 11, "f", '=IF($A{r}="","",IFERROR(IF(INDEX(%s,%s)="مغلقة",IF(INDEX(%s,%s)="","",INDEX(%s,%s)),""),""))' % (FU("N"), m_fu, FU("K"), m_fu, FU("K"), m_fu), FMT_DATE, A_C),
    col("نتيجة التحقق من المعالجة", 15, "f", '=IF($A{r}="","",IFERROR(IF(INDEX(%s,%s)="","لم يتم التحقق بعد",INDEX(%s,%s)),"لم يتم التحقق بعد"))' % (FU("L"), m_fu, FU("L"), m_fu), None, A_C),
    col("حالة الملاحظة", 13, "f", '=IF($A{r}="","",IFERROR(IF(INDEX(%s,%s)="مغلقة","مغلقة",IF(INDEX(%s,%s)="متأخرة","مفتوحة - متأخرة","مفتوحة")),"مفتوحة"))' % (FU("N"), m_fu, FU("N"), m_fu), None, A_C),
    col("تاريخ الإصدار", 11, fmt=FMT_DATE, al=A_C, dv=("date", None)),
    col("مفتاح التقرير (تلقائي)", 12, "f", '=IF(OR($A{r}="",$B{r}=""),"",$B{r}&"#"&COUNTIF($B$%d:$B{r},$B{r}))' % F0, None, A_C),
]
find_rows = [[f[0], f[1], f[2], f[3], f[4], f[5], f[6], f[7], f[8], f[9], f[10], f[11], f[12], f[13]] for f in CE.FINDINGS]
first, last = build_register(ws, find_cols, find_rows, CAP[S_FIND], extra=lambda d: [(REC_BY_FIND.get(d[0], ""), 36)])
cf_text(ws, "P%d:P%d" % (first, last), "$P%d" % first, SEV_MAP)
cf_text(ws, "W%d:W%d" % (first, last), "$W%d" % first, [("متأخرة", RED_F, RED_T), ("مغلقة", GRN_F, GRN_T), ("مفتوحة", AMB_F, AMB_T)], mode="contains")
cf_text(ws, "V%d:V%d" % (first, last), "$V%d" % first, [("غير فعالة", RED_F, RED_T), ("فعالة - تمت", GRN_F, GRN_T)], mode="contains")
cf_text(ws, "H%d:H%d" % (first, last), "$H%d" % first, [("نظامي إلزامي", "F4B183", "843C0C")])

# ================================================================== 11) التوصيات والإجراءات التصحيحية
ws = WS[S_REC]
setup(ws, "التوصيات والإجراءات التصحيحية",
      "التوصية لكل ملاحظة مع رد الإدارة وخطة الإجراء التصحيحي والمسؤول والموعد. تاريخ الاستحقاق المعتمد = المعدّل إن وُجد وإلا الأصلي، ويُقارن بالمهلة القياسية حسب الخطورة.", 16)
legend(ws, 16)
rec_cols = [
    col("رقم التوصية", 11, al=A_C, bold=True),
    col("رقم الملاحظة", 11, al=A_C, dv=("list", "lst_FindID")),
    col("النشاط", 16, "f", '=IF($B{r}="","",IFERROR(INDEX(%s,MATCH($B{r},%s,0)),"-"))' % (FD("C"), FD("A"))),
    col("عنوان الملاحظة", 28, "f", '=IF($B{r}="","",IFERROR(INDEX(%s,MATCH($B{r},%s,0)),"ملاحظة غير مسجلة"))' % (FD("E"), FD("A"))),
    col("درجة الخطورة", 10, "f", '=IF($B{r}="","",IFERROR(INDEX(%s,MATCH($B{r},%s,0)),""))' % (FD("P"), FD("A")), None, A_C),
    col("نص التوصية", 44),
    col("رد الإدارة", 11, al=A_C, dv=("list", "lst_MgmtResp")),
    col("خطة الإجراء التصحيحي", 34),
    col("المسؤول عن المعالجة", 20),
    col("الإدارة المسؤولة", 22, dv=("list", "lst_Dept")),
    col("تاريخ الاستحقاق الأصلي", 11, fmt=FMT_DATE, al=A_C, dv=("date", None)),
    col("تاريخ الاستحقاق المعدّل", 11, fmt=FMT_DATE, al=A_C, dv=("date", None)),
    col("تاريخ الاستحقاق المعتمد", 11, "f", '=IF($A{r}="","",IF(L{r}<>"",L{r},IF(K{r}<>"",K{r},"")))', FMT_DATE, A_C),
    col("المهلة القياسية (يوم)", 9, "f", '=IF(OR($A{r}="",E{r}=""),"",IFERROR(INDEX(%s,MATCH(E{r},%s,0)),""))' % (SET_SD, SET_SL), "0", A_C),
    col("الالتزام بالمهلة القياسية", 14, "f", '=IF(OR($A{r}="",K{r}="",N{r}=""),"",IFERROR(IF(K{r}-INDEX(%s,MATCH($B{r},%s,0))<=N{r},"ضمن المهلة القياسية","تتجاوز المهلة القياسية"),""))' % (FD("X"), FD("A")), None, A_C),
    col("ملاحظات", 26),
]
rec_rows = [[x[0], x[1], x[2], x[3], x[4], x[5], x[6], x[7], x[8], x[9]] for x in CE.RECS]
first, last = build_register(ws, rec_cols, rec_rows, CAP[S_REC])
cf_text(ws, "E%d:E%d" % (first, last), "$E%d" % first, SEV_MAP)
cf_text(ws, "O%d:O%d" % (first, last), "$O%d" % first, [("تتجاوز", AMB_F, AMB_T)], mode="contains")
cf_text(ws, "G%d:G%d" % (first, last), "$G%d" % first, [("غير موافق", RED_F, RED_T), ("جزئياً", AMB_F, AMB_T)], mode="contains")

# ================================================================== 12) متابعة تنفيذ التوصيات
ws = WS[S_FU]
setup(ws, "متابعة تنفيذ التوصيات",
      "تُحدَّث في كل جولة متابعة. التوصية «مغلقة» فقط بعد تحقق المراجعة الداخلية من فعالية المعالجة؛ وإذا ثبت عدم فعاليتها تُعاد مفتوحة. حالة الاستحقاق وأيام التأخير تُحتسب آلياً من تاريخ القياس.", 16)
legend(ws, 16)
m_rec = "MATCH($A{r},%s,0)" % RC("A")
fu_cols = [
    col("رقم التوصية", 11, al=A_C, bold=True, dv=("list", "lst_RecID")),
    col("رقم الملاحظة", 11, "f", '=IF($A{r}="","",IFERROR(INDEX(%s,%s),"-"))' % (RC("B"), m_rec), None, A_C),
    col("النشاط", 16, "f", '=IF($A{r}="","",IFERROR(INDEX(%s,%s),"-"))' % (RC("C"), m_rec)),
    col("درجة الخطورة", 10, "f", '=IF($A{r}="","",IFERROR(INDEX(%s,%s),""))' % (RC("E"), m_rec), None, A_C),
    col("المسؤول عن المعالجة", 20, "f", '=IF($A{r}="","",IFERROR(INDEX(%s,%s),"-"))' % (RC("I"), m_rec)),
    col("تاريخ الاستحقاق المعتمد", 11, "f", '=IF($A{r}="","",IFERROR(INDEX(%s,%s),""))' % (RC("M"), m_rec), FMT_DATE, A_C),
    col("حالة التنفيذ", 17, al=A_C, dv=("list", "lst_ImplStatus")),
    col("نسبة الإنجاز", 9, fmt=FMT_PCT, al=A_C, dv=("pct", None)),
    col("تاريخ آخر متابعة", 11, fmt=FMT_DATE, al=A_C, dv=("date", None)),
    col("الإجراءات المتخذة / تحديث الإدارة", 36),
    col("تاريخ التنفيذ الفعلي", 11, fmt=FMT_DATE, al=A_C, dv=("date", None)),
    col("نتيجة التحقق من المعالجة", 17, al=A_C, dv=("list", "lst_Verify")),
    col("المتحقق (المراجع)", 16, dv=("list", "lst_Auditor")),
    col("حالة الاستحقاق", 15, "f",
        '=IF($A{r}="","",IF(AND(OR(G{r}="مغلق - تم التحقق",G{r}="مخاطر مقبولة من الإدارة"),L{r}<>"غير فعالة - إعادة فتح"),"مغلقة",'
        'IF(AND(G{r}="منفذ - بانتظار التحقق",L{r}<>"غير فعالة - إعادة فتح"),"منفذة - بانتظار التحقق",IF(F{r}="","بدون تاريخ استحقاق",'
        'IF(F{r}<%s,"متأخرة",IF(F{r}-%s<=%s,"مستحقة قريباً","ضمن المهلة"))))))' % (RD, RD, SOON), None, A_C),
    col("أيام التأخير", 9, "f", '=IF(OR($A{r}="",F{r}=""),"",IF(N{r}="مغلقة",IF(AND(K{r}<>"",K{r}>F{r}),K{r}-F{r},0),IF(K{r}<>"",MAX(0,K{r}-F{r}),MAX(0,%s-F{r}))))' % RD, "0", A_C),
    col("ملاحظات المراجع", 28),
]
fu_rows = [[x[0], x[1], x[2], x[3], x[4], x[5], x[6], x[7], x[8]] for x in CE.FOLLOWUP]
first, last = build_register(ws, fu_cols, fu_rows, CAP[S_FU])
cf_text(ws, "N%d:N%d" % (first, last), "$N%d" % first, [("متأخرة", RED_F, RED_T), ("مغلقة", GRN_F, GRN_T), ("بانتظار التحقق", BLU_F, BLU_T), ("قريباً", AMB_F, AMB_T)], mode="contains")
cf_text(ws, "D%d:D%d" % (first, last), "$D%d" % first, SEV_MAP)
cf_text(ws, "L%d:L%d" % (first, last), "$L%d" % first, [("غير فعالة", RED_F, RED_T), ("فعالة - تمت", GRN_F, GRN_T)], mode="contains")
ws.conditional_formatting.add("O%d:O%d" % (first, last), FormulaRule(formula=['AND(ISNUMBER($O%d),$O%d>0)' % (first, first)], font=Font(name=FONT, color=RED_T, bold=True)))

# ================================================================== 14) سجل الالتزام بالأنظمة السعودية
ws = WS[S_CMP]
setup(ws, "سجل الالتزام بالأنظمة واللوائح السعودية",
      "يميز بين المتطلبات النظامية الإلزامية والإرشادات الاسترشادية والسياسات الداخلية. أُدرجت أرقام المواد فقط حيث تم التحقق منها من المصادر الرسمية (آخر تحقق: ديسمبر 2026)؛ يجب إعادة التحقق دورياً من المصادر الرسمية الواردة في عمود المصدر قبل الاعتماد.", 17)
legend(ws, 17)
cmp_cols = [
    col("رقم المتطلب", 10, al=A_C, bold=True),
    col("المرجع النظامي / الإرشادي", 40, bold=True),
    col("الجهة المصدرة / المشرفة", 22),
    col("طبيعة المرجع", 13, al=A_C, dv=("list", "lst_RefNature")),
    col("النشاط المعني", 18, dv=("list", "lst_ActivityPlus")),
    col("المتطلب / الالتزام", 48),
    col("وسيلة التحقق والأدلة المطلوبة", 32),
    col("التكرار / الموعد", 14, al=A_C),
    col("المسؤول", 18),
    col("حالة الالتزام", 12, al=A_C, dv=("list", "lst_CmpStatus")),
    col("تاريخ آخر تقييم", 11, fmt=FMT_DATE, al=A_C, dv=("date", None)),
    col("تاريخ التقييم القادم", 11, fmt=FMT_DATE, al=A_C, dv=("date", None)),
    col("رقم الملاحظة المرتبطة", 11, al=A_C),
    col("مستوى المخاطر النظامية", 12, "f",
        '=IF($A{r}="","",IF(J{r}="غير ملتزم",IF(D{r}="إلزامي نظامي","مرتفع","متوسط"),IF(J{r}="ملتزم جزئياً",IF(D{r}="إلزامي نظامي","متوسط","منخفض"),IF(J{r}="لم يُقيّم","يتطلب تقييماً",IF(J{r}="غير منطبق","-","منخفض")))))',
        None, A_C),
    col("حالة موعد التقييم", 12, "f", '=IF(OR($A{r}="",L{r}=""),"",IF(L{r}<%s,"تقييم متأخر",IF(L{r}-%s<=%s,"مستحق قريباً","مجدول")))' % (RD, RD, SOON), None, A_C),
    col("المصدر الرسمي للتحقق", 34),
    col("ملاحظات", 28),
]
first, last = build_register(ws, cmp_cols, CM.COMPLIANCE, CAP[S_CMP])
cf_text(ws, "J%d:J%d" % (first, last), "$J%d" % first, [("ملتزم جزئياً", AMB_F, AMB_T), ("غير ملتزم", RED_F, RED_T), ("لم يُقيّم", LGRAY, "595959"), ("ملتزم", GRN_F, GRN_T)])
cf_text(ws, "N%d:N%d" % (first, last), "$N%d" % first, LEVEL_MAP + [("يتطلب", LGRAY, "595959")], mode="contains")
cf_text(ws, "O%d:O%d" % (first, last), "$O%d" % first, [("متأخر", RED_F, RED_T), ("قريباً", AMB_F, AMB_T)], mode="contains")
cf_text(ws, "D%d:D%d" % (first, last), "$D%d" % first, [("إلزامي نظامي", "F4B183", "843C0C"), ("إرشادي/استرشادي", LBLUE, NAVY), ("سياسة داخلية", LGRAY, "404040")])

# ------------------------------------------------------------------ مراجع مختصرة للمعادلات المجمعة
P_A, P_B, P_E, P_K, P_O, P_P, P_Q, P_R = (PL(c) for c in "ABEKOPQR")
K_B, K_G, K_K, K_M, K_Q, K_R, K_W = (RK(c) for c in "BGKMQRW")
C_A, C_C, C_M = CT("A"), CT("C"), CT("M")
T_A, T_C, T_D, T_K, T_M, T_Q = TS("A"), TS("C"), TS("D"), TS("K"), TS("M"), TS("Q")
W_A, W_O = WPR("A"), WPR("O")
F_A, F_C, F_P, F_W = FD("A"), FD("C"), FD("P"), FD("W")
RC_A, RC_C, RC_G = RC("A"), RC("C"), RC("G")
U_A, U_C, U_N, U_O = FU("A"), FU("C"), FU("N"), FU("O")
CMQ = lambda c: R(S_CMP, c)
M_D, M_E, M_J = CMQ("D"), CMQ("E"), CMQ("J")
TASKS_ACTIVE = '(COUNTA(%s)-COUNTIF(%s,"ملغى"))' % (P_A, P_Q)

def cmp_rate(extra=""):
    ok = 'COUNTIFS(%s,"ملتزم"%s)' % (M_J, extra)
    pa = 'COUNTIFS(%s,"ملتزم جزئياً"%s)' % (M_J, extra)
    no = 'COUNTIFS(%s,"غير ملتزم"%s)' % (M_J, extra)
    return "IFERROR((%s+0.5*%s)/(%s+%s+%s),\"\")" % (ok, pa, ok, pa, no)

# ================================================================== 15) مؤشرات الأداء
ws = WS[S_KPI]
setup(ws, "مؤشرات أداء المراجعة الداخلية", "تُحتسب جميع المؤشرات آلياً من أوراق النظام وتُقارن بالمستهدف (المستهدفات قابلة للتعديل في العمود E أو في ورقة الإعدادات).", 9)
kpi_head = ["م", "المؤشر", "طريقة الاحتساب", "الاتجاه المرغوب", "المستهدف", "الفعلي", "الانحراف", "التقييم", "مصدر البيانات"]
header_row(ws, 4, kpi_head, [5, 34, 52, 12, 11, 11, 11, 16, 26])
HIGHER, LOWER = "أعلى أفضل", "أقل أفضل"
KPIS = [
    ("نسبة إنجاز الخطة السنوية", "المهام المكتملة ÷ (إجمالي المهام − الملغاة)", HIGHER, "=" + SETQ + "$C$12", '=IFERROR(COUNTIF(%s,"مكتمل")/%s,0)' % (P_Q, TASKS_ACTIVE), FMT_PCT, S_PLAN),
    ("نسبة المهام المنجزة في موعدها", "المكتملة في الموعد ÷ المهام المكتملة", HIGHER, "=" + SETQ + "$C$15", '=IFERROR(COUNTIF(%s,"مكتملة في الموعد")/COUNTIF(%s,"مكتمل"),0)' % (P_R, P_Q), FMT_PCT, S_PLAN),
    ("عدد المهام المتأخرة", "المهام غير المكتملة التي تجاوزت تاريخ الانتهاء أو البدء المخطط", LOWER, 0, '=COUNTIF(%s,"متأخرة")+COUNTIF(%s,"متأخرة البدء")' % (P_R, P_R), "0", S_PLAN),
    ("نسبة استغلال الأيام المخططة", "الأيام الفعلية ÷ الأيام المخططة للمهام المكتملة", LOWER, 1.1, '=IFERROR(SUMIFS(%s,%s,"مكتمل")/SUMIFS(%s,%s,"مكتمل"),0)' % (P_O, P_Q, P_K, P_Q), FMT_PCT, S_PLAN),
    ("تغطية المخاطر المرتفعة بمهام مراجعة", "المخاطر المتبقية المرتفعة المرتبطة بمهمة ÷ إجمالي المرتفعة", HIGHER, 1, '=IFERROR(COUNTIFS(%s,"مرتفع",%s,"<>")/COUNTIF(%s,"مرتفع"),1)' % (K_R, K_W, K_R), FMT_PCT, S_RISK),
    ("نسبة الضوابط الفعالة", "الضوابط الفعالة ÷ الضوابط المقيّمة", HIGHER, "=" + SETQ + "$C$16", '=IFERROR(COUNTIF(%s,"فعالة")/(COUNTA(%s)-COUNTIF(%s,"لم تُقيّم")),0)' % (C_M, C_A, C_M), FMT_PCT, S_CTRL),
    ("نسبة الاختبارات المُرضية", "(المُرضية + ذات الاستثناءات الطفيفة) ÷ الاختبارات المنفذة", HIGHER, 0.8, '=IFERROR((COUNTIF(%s,"مُرضٍ")+COUNTIF(%s,"مُرضٍ مع استثناءات طفيفة"))/(COUNTA(%s)-COUNTIF(%s,"لم يُنفذ")),0)' % (T_Q, T_Q, T_A, T_Q), FMT_PCT, S_TEST),
    ("متوسط نسبة الاستثناءات في العينات", "متوسط نسب الاستثناءات للاختبارات المنفذة", LOWER, 0.05, '=IFERROR(AVERAGE(%s),0)' % T_M, FMT_PCT1, S_TEST),
    ("نسبة أوراق العمل المراجعة والمعتمدة", "أوراق العمل المعتمدة ÷ إجمالي أوراق العمل", HIGHER, 1, '=IFERROR(COUNTIF(%s,"مراجعة ومعتمدة")/COUNTA(%s),0)' % (W_O, W_A), FMT_PCT, S_WP),
    ("نسبة تنفيذ التوصيات (المغلقة بعد التحقق)", "التوصيات المغلقة ÷ إجمالي التوصيات", HIGHER, "=" + SETQ + "$C$13", '=IFERROR(COUNTIF(%s,"مغلقة")/COUNTA(%s),0)' % (U_N, U_A), FMT_PCT, S_FU),
    ("نسبة التوصيات المنفذة (شاملة بانتظار التحقق)", "(المغلقة + المنفذة بانتظار التحقق) ÷ إجمالي التوصيات", HIGHER, 0.9, '=IFERROR((COUNTIF(%s,"مغلقة")+COUNTIF(%s,"منفذة - بانتظار التحقق"))/COUNTA(%s),0)' % (U_N, U_N, U_A), FMT_PCT, S_FU),
    ("نسبة التوصيات المتأخرة", "التوصيات المتأخرة ÷ إجمالي التوصيات", LOWER, 0.1, '=IFERROR(COUNTIF(%s,"متأخرة")/COUNTA(%s),0)' % (U_N, U_A), FMT_PCT, S_FU),
    ("متوسط أيام التأخير للتوصيات المتأخرة", "متوسط أيام التأخير للتوصيات المتأخرة", LOWER, 30, '=IFERROR(AVERAGEIF(%s,"متأخرة",%s),0)' % (U_N, U_O), "0", S_FU),
    ("نسبة إغلاق الملاحظات عالية الخطورة", "الملاحظات العالية المغلقة ÷ إجمالي العالية", HIGHER, 0.8, '=IFERROR(COUNTIFS(%s,"عالية",%s,"مغلقة")/COUNTIF(%s,"عالية"),0)' % (F_P, F_W, F_P), FMT_PCT, S_FIND),
    ("نسبة موافقة الإدارة على التوصيات", "التوصيات الموافق عليها ÷ إجمالي التوصيات", HIGHER, 0.9, '=IFERROR(COUNTIF(%s,"موافق")/COUNTA(%s),0)' % (RC_G, RC_A), FMT_PCT, S_REC),
    ("نسبة الالتزام بالمتطلبات النظامية الإلزامية", "(ملتزم + 0.5 × ملتزم جزئياً) ÷ المتطلبات الإلزامية المقيّمة المنطبقة", HIGHER, "=" + SETQ + "$C$14", "=" + cmp_rate(',%s,"إلزامي نظامي"' % M_D), FMT_PCT, S_CMP),
    ("عدد حالات عدم الالتزام بمتطلبات إلزامية", "المتطلبات الإلزامية بحالة «غير ملتزم»", LOWER, 0, '=COUNTIFS(%s,"إلزامي نظامي",%s,"غير ملتزم")' % (M_D, M_J), "0", S_CMP),
]
for i, (name, how, dirn, target, actual, fmt, src) in enumerate(KPIS):
    r = 5 + i
    vals = [i + 1, name, how, dirn, target, actual,
            '=IF(F%d="","",F%d-E%d)' % (r, r, r),
            '=IF(F%d="","",IF(D%d="%s",IF(F%d>=E%d,"محقق",IF(F%d>=E%d*0.9,"قريب من المستهدف","غير محقق")),IF(F%d<=E%d,"محقق","غير محقق")))' % (r, r, HIGHER, r, r, r, r, r, r),
            src]
    for j, v in enumerate(vals):
        c = ws.cell(row=r, column=j + 1, value=v)
        kind = "in" if j == 4 else "f"
        style_cell(c, kind, fmt if j in (4, 5, 6) else None, A_C if j in (0, 3, 4, 5, 6, 7) else A_R, bold=(j == 1))
    ws.cell(row=r, column=9).hyperlink = Hyperlink(ref="I%d" % r, location="'%s'!A1" % src)
    ws.cell(row=r, column=9).font = F_LINK
    ws.row_dimensions[r].height = 30
kl = 4 + len(KPIS)
cf_text(ws, "H5:H%d" % kl, "$H5", [("غير محقق", RED_F, RED_T), ("قريب", AMB_F, AMB_T), ("محقق", GRN_F, GRN_T)], mode="contains")
# مؤشرات حسب النشاط
top = kl + 3
sec_title(ws, "A%d:I%d" % (top - 1, top - 1), "مؤشرات الأداء حسب النشاط")
act_head = ["#", "النشاط", "نسبة إنجاز المهام", "نسبة تنفيذ التوصيات", "نسبة الالتزام النظامي", "متوسط المخاطر المتبقية", "ملاحظات عالية مفتوحة", "ضوابط غير فعالة", "اختبارات غير مُرضية"]
for j, h in enumerate(act_head):
    c = ws.cell(row=top, column=j + 1, value=h)
    c.font = F_HEAD; c.fill = fill(BLUE); c.alignment = A_C; c.border = BORDER
ws.row_dimensions[top].height = 32
for i in range(8):
    r = top + 1 + i
    b = "$B%d" % r
    row_vals = [
        i + 1,
        '=IF(%s$B$%d="","",%s$B$%d)' % (q(S_MST), ACT_FIRST + i, q(S_MST), ACT_FIRST + i),
        '=IF(%s="","",IFERROR(COUNTIFS(%s,%s,%s,"مكتمل")/(COUNTIF(%s,%s)-COUNTIFS(%s,%s,%s,"ملغى")),""))' % (b, P_B, b, P_Q, P_B, b, P_B, b, P_Q),
        '=IF(%s="","",IFERROR(COUNTIFS(%s,%s,%s,"مغلقة")/COUNTIF(%s,%s),""))' % (b, U_C, b, U_N, U_C, b),
        '=IF(%s="","",%s)' % (b, cmp_rate(",%s,%s" % (M_E, b))),
        '=IF(%s="","",IFERROR(AVERAGEIF(%s,%s,%s),""))' % (b, K_B, b, K_Q),
        '=IF(%s="","",COUNTIFS(%s,%s,%s,"عالية",%s,"<>مغلقة"))' % (b, F_C, b, F_P, F_W),
        '=IF(%s="","",COUNTIFS(%s,%s,%s,"غير فعالة"))' % (b, C_C, b, C_M),
        '=IF(%s="","",COUNTIFS(%s,%s,%s,"غير مُرضٍ"))' % (b, T_D, b, T_Q),
    ]
    fmts = ["0", None, FMT_PCT, FMT_PCT, FMT_PCT, FMT_DEC, "0", "0", "0"]
    for j, v in enumerate(row_vals):
        style_cell(ws.cell(row=r, column=j + 1, value=v), "f", fmts[j], A_C if j != 1 else A_R, bold=(j == 1))
    ws.row_dimensions[r].height = 22
ws.freeze_panes = "C5"
ws.print_title_rows = "4:4"

# ================================================================== 2) الهيكل التنظيمي للمجموعة
ws = WS[S_ORG]
setup(ws, "الهيكل التنظيمي للمجموعة وخطوط الإشراف والصلاحيات",
      "يوضح الهيكل ارتباط الأنشطة الثلاثة والإدارة المالية والإدارية المركزية بإشراف المدير المالي، وموقع المراجعة الداخلية المستقل. يلي الهيكلَ جدولُ المناصب وحدود الصلاحيات ومصفوفةُ الفصل بين المهام مع فحص آلي للتعارض.", 13)
for c_ in "BCDEFGHIJKLM":
    ws.column_dimensions[c_].width = 13
ws.column_dimensions["A"].width = 12
ws.column_dimensions["N"].width = 12

def box(rng_, text, color, font_color=WHITE, size=10, bold=True):
    ws.merge_cells(rng_)
    c = ws[rng_.split(":")[0]]
    c.value = text
    c.fill = fill(color)
    c.font = Font(name=FONT, size=size, bold=bold, color=font_color)
    c.alignment = A_C
    a, b = rng_.split(":")
    from openpyxl.utils.cell import range_boundaries
    c1, r1, c2, r2 = range_boundaries(rng_)
    for rr_ in range(r1, r2 + 1):
        for cc_ in range(c1, c2 + 1):
            ws.cell(row=rr_, column=cc_).border = BOX

def arrow(cell, text="▼"):
    ws[cell].value = text
    ws[cell].font = Font(name=FONT, size=14, bold=True, color=NAVY)
    ws[cell].alignment = A_C

box("F5:I6", "الشركاء / مجلس العائلة", NAVY, size=12)
arrow("G7"); arrow("H7")
box("B8:D9", "لجنة المراجعة\n(موصى بها لتعزيز الاستقلالية)", "7F7F7F")
box("F8:I9", "مجلس المديرين / المدير العام", NAVY, size=11)
box("K8:M9", "المراجعة الداخلية\nوظيفياً: مجلس المديرين/لجنة المراجعة\nإدارياً: المدير العام", BLUE)
arrow("E8", "◄"); arrow("J8", "►")
arrow("G10"); arrow("H10")
box("B11:D12", "المدير المالي\n(الإدارة المالية والإدارية المركزية)", BLUE, size=11)
box("E11:G12", "مدير قطاع الذهب\n(النشاط الرئيسي)", "BF8F00")
box("H11:J12", "مدير مصنع الحديد", "595959")
box("K11:M12", "مدير قطاع العطور", "7030A0")
for cell in ("C13", "F13", "I13", "L13"):
    arrow(cell)
box("B14:D15", "المحاسبة العامة والتوحيد والتقارير المالية", LBLUE, NAVY)
box("E14:G15", "المعارض • الخزينة والعهد • المشتريات والتسعير • الالتزام ومكافحة غسل الأموال • الورشة", "FFF2CC", "7F6000", 9, False)
box("H14:J15", "المشتريات • المستودعات • الإنتاج • الجودة • الصيانة • المبيعات • شؤون العاملين", "E7E6E6", "262626", 9, False)
box("K14:M15", "المشتريات • المستودع • الفروع • التسويق والعروض", "E4DFEC", "3F1D5A", 9, False)
box("B16:D17", "محاسب الذهب • محاسب المصنع • محاسب العطور\n(إشراف فني من المدير المالي)", LBLUE, NAVY, 9)
box("B18:D19", "الخزينة والبنوك • الدائنون والمدفوعات • المدينون والتحصيل", LBLUE, NAVY, 9)
box("B20:D21", "الرواتب • الزكاة والضريبة • الشؤون الإدارية والعقود • تقنية المعلومات", LBLUE, NAVY, 9)
ws.merge_cells("E17:M19")
ws["E17"].value = ("◄ خط الإشراف المالي المتقاطع: يتبع محاسبو الأنشطة الثلاثة المدير المالي فنياً ويعملون مع مديري الأنشطة تشغيلياً؛ "
                   "ولذلك يلزم فصل مهام التسجيل المحاسبي عن حفظ العهدة والاعتماد والتنفيذ، ومراجعة دورية من المدير المالي لأعمالهم.")
ws["E17"].font = Font(name=FONT, size=9, italic=True, color="404040")
ws["E17"].alignment = A_R
for r in range(5, 22):
    ws.row_dimensions[r].height = 26
sec_title(ws, "A23:M23", "ملاحظات الحوكمة الرئيسية")
gov = [
    "1) استقلالية المراجعة الداخلية: يُوصى بأن ترفع المراجعة الداخلية تقاريرها وظيفياً إلى مجلس المديرين/لجنة المراجعة وليس إلى المدير المالي، لأن الإدارة المالية ضمن نطاق المراجعة (المعايير العالمية للمراجعة الداخلية - إرشادي).",
    "2) الميثاق العائلي: يُوصى بتنظيم توظيف أفراد العائلة وتعارض المصالح والتعاملات مع الأطراف ذات العلاقة وتوزيع الأرباح في ميثاق عائلي (المادة 11 من نظام الشركات تجيزه وتجعله ملزماً لأطرافه متى أُبرم).",
    "3) مصفوفة الصلاحيات: تُعتمد حدود الاعتماد المالي من الشركاء/مجلس المديرين، ويُطبق التوقيع المزدوج على المدفوعات التي تتجاوز حد المدير المالي.",
]
for i, t in enumerate(gov):
    r = 24 + i
    ws.merge_cells("A%d:M%d" % (r, r))
    ws["A%d" % r].value = t
    ws["A%d" % r].font = F_BODY
    ws["A%d" % r].alignment = A_R
    ws.row_dimensions[r].height = 30

sec_title(ws, "A28:M28", "جدول المناصب وحدود الصلاحيات المالية (بيانات تجريبية)")
pos_head = ["المنصب", "الاسم", "يتبع إدارياً", "يتبع وظيفياً/فنياً", "النشاط", "حد الاعتماد المالي (ريال)", "المسؤوليات الرئيسية", "ملاحظات الحوكمة"]
pos_cols = ["A", "B", "D", "F", "H", "I", "J", "L"]
pos_span = {"A": "A", "B": "C", "D": "E", "F": "G", "H": "H", "I": "I", "J": "K", "L": "M"}
for h, c_ in zip(pos_head, pos_cols):
    if pos_span[c_] != c_:
        ws.merge_cells("%s29:%s29" % (c_, pos_span[c_]))
    cell = ws["%s29" % c_]
    cell.value = h; cell.font = F_HEAD; cell.fill = fill(BLUE); cell.alignment = A_C; cell.border = BORDER
ws.row_dimensions[29].height = 32
POS = [
    ["المدير العام", "أ. ناصر العمري", "الشركاء", "مجلس المديرين", "المجموعة", 2000000, "الإدارة التنفيذية للمجموعة", "يعتمد ما يتجاوز حد المدير المالي"],
    ["رئيس المراجعة الداخلية", CC.A1, "المدير العام", "مجلس المديرين / لجنة المراجعة", "المجموعة", 50000, "تخطيط وتنفيذ المراجعة ورفع التقارير", "استقلالية وظيفية"],
    ["المدير المالي", "أ. إبراهيم المالكي", "المدير العام", "المدير العام", "الإدارة المركزية", 500000, "الإشراف على المحاسبين والخزينة والتقارير", "لا يعتمد مدفوعات يعدّها بنفسه"],
    ["مدير قطاع الذهب", "أ. فهد العتيبي", "المدير العام", "المدير العام", CC.GLD, 250000, "المبيعات والمشتريات والخزينة", "الرقابة المزدوجة على الخزائن"],
    ["مدير مصنع الحديد", "م. خالد الرشيدي", "المدير العام", "المدير العام", CC.STL, 250000, "الإنتاج والمشتريات والمبيعات", "اعتماد الهالك والتسويات"],
    ["مدير قطاع العطور", "أ. سلطان الشمري", "المدير العام", "المدير العام", CC.PRF, 150000, "الفروع والمشتريات والعروض", "اعتماد العروض والخصومات"],
    ["رئيس الحسابات", "أ. وليد الزهراني", "المدير المالي", "المدير المالي", CC.HQ, 50000, "القيود والإقفال والتوحيد", "مراجعة القيود اليدوية"],
    ["محاسب الذهب", "أ. محمد السبيعي", "المدير المالي", "مدير قطاع الذهب (تشغيلياً)", CC.GLD, 0, "التسجيل والمطابقات", "لا صلاحية اعتماد"],
    ["محاسب المصنع", "أ. ياسر البقمي", "المدير المالي", "مدير المصنع (تشغيلياً)", CC.STL, 0, "التكاليف والتسجيل", "لا صلاحية اعتماد"],
    ["محاسب العطور", "أ. عمر الجهني", "المدير المالي", "مدير قطاع العطور (تشغيلياً)", CC.PRF, 0, "التسجيل والمطابقات", "تعارض صلاحيات قائم (F-26-019)"],
    ["مسؤول الخزينة والبنوك", "أ. حسن العسيري", "المدير المالي", "المدير المالي", CC.HQ, 0, "تنفيذ المدفوعات وإدارة السيولة", "تُفصل عنه التسويات البنكية"],
    ["أمين الخزينة المركزية (الذهب)", "أ. بندر القرني", "مدير قطاع الذهب", "مدير قطاع الذهب", CC.GLD, 0, "حفظ الذهب والعهد", "رقابة مزدوجة وتدوير"],
]
for i, row in enumerate(POS):
    r = 30 + i
    for v, c_ in zip(row, pos_cols):
        if pos_span[c_] != c_:
            ws.merge_cells("%s%d:%s%d" % (c_, r, pos_span[c_], r))
        cell = ws["%s%d" % (c_, r)]
        cell.value = v
        style_cell(cell, "in", FMT_NUM if c_ == "I" else None, A_C if c_ == "I" else A_R, bold=(c_ == "A"))
    for c_ in range(1, 14):
        ws.cell(row=r, column=c_).border = BORDER
    ws.row_dimensions[r].height = 30

top = 30 + len(POS) + 2
sec_title(ws, "A%d:M%d" % (top, top), "مصفوفة الفصل بين المهام (ضع ✓ للمهمة الممنوحة؛ يُفحص التعارض آلياً)")
sod_head = ["المنصب", "إنشاء الموردين/العملاء", "إعداد أمر الشراء", "اعتماد الشراء", "استلام البضاعة", "حفظ العهدة/المخزون",
            "تسجيل القيود", "اعتماد الدفع", "تنفيذ الدفع", "التسوية البنكية", "التعارضات المكتشفة", "", "النتيجة"]
hr = top + 1
for j, h in enumerate(sod_head):
    c = ws.cell(row=hr, column=j + 1, value=h if h else None)
    c.font = F_HEAD; c.fill = fill(BLUE); c.alignment = A_C; c.border = BORDER
ws.merge_cells("K%d:L%d" % (hr, hr))
ws.row_dimensions[hr].height = 40
SOD = [
    ("محاسب الذهب", "F"), ("محاسب المصنع", "F"), ("محاسب العطور", "AFG"), ("مسؤول الخزينة والبنوك", "HI"),
    ("المدير المالي", "CG"), ("أمين الخزينة المركزية (الذهب)", "E"), ("أمين مستودع المصنع", "DE"),
    ("مشرف مشتريات المصنع", "B"), ("مدير المصنع", "C"), ("محاسب الدائنين", "F"),
]
# letters map: B=إنشاء(col2) C=إعداد(3) D=اعتماد الشراء(4) E=استلام(5) F=حفظ(6) G=تسجيل(7) H=اعتماد الدفع(8) I=تنفيذ(9) J=تسوية(10)
code_to_col = {"A": 2, "B": 3, "C": 4, "D": 5, "E": 6, "F": 7, "G": 8, "H": 9, "I": 10}
# SOD codes above use: A=إنشاء, B=إعداد, C=اعتماد شراء, D=استلام, E=حفظ, F=تسجيل, G=اعتماد دفع, H=تنفيذ, I=تسوية
sod_first = hr + 1
for i in range(14):
    r = sod_first + i
    name, codes = SOD[i] if i < len(SOD) else (None, "")
    c = ws.cell(row=r, column=1, value=name)
    style_cell(c, "in", bold=True)
    for cc_ in range(2, 11):
        cell = ws.cell(row=r, column=cc_, value=None)
        style_cell(cell, "in", None, A_C)
    for code in codes:
        ws.cell(row=r, column=code_to_col[code], value="✓")
    conf = ('=IF($A{r}="","",IF(AND(F{r}="✓",G{r}="✓"),"حفظ العهدة+التسجيل؛ ","")&IF(AND(H{r}="✓",I{r}="✓"),"اعتماد+تنفيذ الدفع؛ ","")'
            '&IF(AND(I{r}="✓",J{r}="✓"),"تنفيذ الدفع+التسوية البنكية؛ ","")&IF(AND(B{r}="✓",H{r}="✓"),"إنشاء الموردين+اعتماد الدفع؛ ","")'
            '&IF(AND(C{r}="✓",D{r}="✓"),"إعداد+اعتماد الشراء؛ ","")&IF(AND(E{r}="✓",G{r}="✓"),"الاستلام+التسجيل؛ ",""))').replace("{r}", str(r))
    ws.merge_cells("K%d:L%d" % (r, r))
    style_cell(ws.cell(row=r, column=11, value=conf), "f")
    style_cell(ws.cell(row=r, column=12), "f")
    style_cell(ws.cell(row=r, column=13, value='=IF($A%d="","",IF(K%d="","لا يوجد تعارض","يوجد تعارض"))' % (r, r)), "f", None, A_C)
    ws.row_dimensions[r].height = 24
sod_last = sod_first + 13
add_dv(ws, "B%d:J%d" % (sod_first, sod_last), "list", "lst_Check")
cf_text(ws, "M%d:M%d" % (sod_first, sod_last), "$M%d" % sod_first, [("يوجد تعارض", RED_F, RED_T), ("لا يوجد تعارض", GRN_F, GRN_T)])
ws.page_setup.orientation = "portrait"

# ================================================================== 13) التقارير النهائية
ws = WS[S_REP]
setup(ws, "تقرير المراجعة الداخلية", "اختر رقم المهمة من الخلية المظللة؛ يُبنى التقرير آلياً من أوراق النظام. للطباعة أو التحويل إلى PDF: ملف ← طباعة (منطقة الطباعة معدّة مسبقاً بحجم A4).", 10)
for c_, w_ in {"A": 12, "B": 6, "C": 13, "D": 34, "E": 11, "F": 26, "G": 34, "H": 18, "I": 12, "J": 16}.items():
    ws.column_dimensions[c_].width = w_
ws.merge_cells("B3:J3")
ws["B3"].value = "=" + SETQ + "$C$5"
ws["B3"].font = Font(name=FONT, size=11, bold=True, color=NAVY)
ws["B3"].alignment = A_C
ws.merge_cells("B4:C4")
ws["B4"].value = "رقم المهمة ◄"
ws["B4"].font = F_BOLD
ws["B4"].alignment = A_C
sel = ws["D4"]
sel.value = "IA-26-02"
sel.font = Font(name=FONT, size=12, bold=True, color=NAVY)
sel.fill = fill(MBLUE)
sel.alignment = A_C
sel.border = BOX
sel.protection = UNLOCK
add_dv(ws, "D4", "list", "lst_TaskID")
ws.merge_cells("E4:J4")
ws["E4"].value = "اختر المهمة من القائمة المنسدلة ويتحدث التقرير تلقائياً"
ws["E4"].font = F_SUB
ws.row_dimensions[4].height = 24
m = "MATCH($D$4,%s,0)" % P_A

def P(cl):
    return "INDEX(%s,%s)" % (PL(cl), m)

def labval(r, lab1, f1, lab2, f2, fmt2=None):
    ws.merge_cells("B%d:C%d" % (r, r))
    ws["B%d" % r].value = lab1
    ws.merge_cells("D%d:F%d" % (r, r))
    ws["D%d" % r].value = f1
    ws["G%d" % r].value = lab2
    ws.merge_cells("H%d:J%d" % (r, r))
    ws["H%d" % r].value = f2
    for c_ in "BCDEFGHIJ":
        cell = ws["%s%d" % (c_, r)]
        cell.border = BORDER
    for c_ in ("B", "G"):
        ws["%s%d" % (c_, r)].font = F_HEAD
        ws["%s%d" % (c_, r)].fill = fill(BLUE)
        ws["%s%d" % (c_, r)].alignment = A_C
    for c_ in ("D", "H"):
        ws["%s%d" % (c_, r)].font = F_BOLD
        ws["%s%d" % (c_, r)].fill = fill(CALC)
        ws["%s%d" % (c_, r)].alignment = A_R
    ws.row_dimensions[r].height = 24

sec_title(ws, "B6:J6", "أولاً: بيانات المهمة", NAVY)
labval(7, "عنوان المهمة", '=IFERROR(%s,"المهمة غير موجودة")' % P("D"), "رقم المهمة", "=$D$4")
labval(8, "النشاط", '=IFERROR(%s,"")' % P("B"), "نوع المراجعة", '=IFERROR(%s,"")' % P("E"))
labval(9, "الإدارة / العملية", '=IFERROR(%s,"")' % P("C"), "المراجع المسؤول", '=IFERROR(%s,"")' % P("L"))
labval(10, "فترة التنفيذ",
       '=IFERROR(TEXT(IF(%s="",%s,%s),"yyyy/mm/dd")&" إلى "&IF(%s="","(جارية)",TEXT(%s,"yyyy/mm/dd")),"")' % (P("M"), P("I"), P("M"), P("N"), P("N")),
       "حالة المهمة", '=IFERROR(%s,"")' % P("Q"))
labval(11, "مستوى المخاطر", '=IFERROR(%s,"")' % P("G"), "التقييم العام", '=IFERROR(%s,"")' % P("U"))
sec_title(ws, "B13:J13", "ثانياً: الملخص التنفيذي", NAVY)
stat_head = ["إجمالي الملاحظات", "عالية", "متوسطة", "منخفضة", "مغلقة", "متأخرة", "اختبارات منفذة", "اختبارات غير مُرضية"]
stat_f = [
    '=COUNTIF(%s,$D$4)' % FD("B"),
    '=COUNTIFS(%s,$D$4,%s,"عالية")' % (FD("B"), F_P),
    '=COUNTIFS(%s,$D$4,%s,"متوسطة")' % (FD("B"), F_P),
    '=COUNTIFS(%s,$D$4,%s,"منخفضة")' % (FD("B"), F_P),
    '=COUNTIFS(%s,$D$4,%s,"مغلقة")' % (FD("B"), F_W),
    '=COUNTIFS(%s,$D$4,%s,"مفتوحة - متأخرة")' % (FD("B"), F_W),
    '=COUNTIF(%s,$D$4)-COUNTIFS(%s,$D$4,%s,"لم يُنفذ")' % (T_C, T_C, T_Q),
    '=COUNTIFS(%s,$D$4,%s,"غير مُرضٍ")' % (T_C, T_Q),
]
for j, (h, f) in enumerate(zip(stat_head, stat_f)):
    c = ws.cell(row=14, column=3 + j, value=h)
    c.font = F_HEAD; c.fill = fill(BLUE); c.alignment = A_C; c.border = BORDER
    v = ws.cell(row=15, column=3 + j, value=f)
    v.font = Font(name=FONT, size=14, bold=True, color=NAVY); v.alignment = A_C; v.border = BORDER; v.fill = fill(CALC)
ws.row_dimensions[14].height = 30
ws.row_dimensions[15].height = 28
ws.merge_cells("B16:J18")
ws["B16"].value = ('=IFERROR("نفّذت إدارة المراجعة الداخلية مهمة «"&D7&"» على نشاط "&D8&" ("&D9&"). عدد الاختبارات المنفذة: "&I15&" بإجمالي عينات '
                   '"&TEXT(SUMIF(%s,$D$4,%s),"#,##0")&" بنداً، وعدد الملاحظات: "&C15&" (عالية: "&D15&"، متوسطة: "&E15&"، منخفضة: "&F15&"). '
                   'التقييم العام للمهمة: «"&H11&"». حالة المعالجة حتى تاريخ التقرير: مغلقة بعد التحقق "&G15&"، ومتأخرة عن موعدها "&H15&".","")') % (T_C, T_K)
ws["B16"].font = Font(name=FONT, size=11, color="262626")
ws["B16"].alignment = Alignment(horizontal="right", vertical="center", wrap_text=True, readingOrder=2)
ws["B16"].border = BOX
for r in (16, 17, 18):
    ws.row_dimensions[r].height = 26
sec_title(ws, "B20:J20", "ثالثاً: الملاحظات التفصيلية والتوصيات", NAVY)
det_head = ["م", "رقم الملاحظة", "الملاحظة والحالة القائمة", "الخطورة", "السبب الجذري", "التوصية", "المسؤول", "تاريخ الاستحقاق", "حالة المعالجة"]
for j, h in enumerate(det_head):
    c = ws.cell(row=21, column=2 + j, value=h)
    c.font = F_HEAD; c.fill = fill(BLUE); c.alignment = A_C; c.border = BORDER
ws.row_dimensions[21].height = 30
NDET = 15
for k in range(1, NDET + 1):
    r = 21 + k
    key = 'MATCH($D$4&"#"&%d,%s,0)' % (k, FD("Y"))
    m2 = "MATCH($C%d,%s,0)" % (r, F_A)
    vals = [
        '=IF(C%d="","",%d)' % (r, k),
        '=IFERROR(INDEX(%s,%s),"")' % (F_A, key),
        '=IF($C%d="","",INDEX(%s,%s)&": "&INDEX(%s,%s))' % (r, FD("E"), m2, FD("F"), m2),
        '=IF($C%d="","",INDEX(%s,%s))' % (r, F_P, m2),
        '=IF($C%d="","",INDEX(%s,%s))' % (r, FD("I"), m2),
        '=IF($C%d="","",INDEX(%s,%s))' % (r, FD("Q"), m2),
        '=IF($C%d="","",INDEX(%s,%s))' % (r, FD("R"), m2),
        '=IF($C%d="","",INDEX(%s,%s))' % (r, FD("S"), m2),
        '=IF($C%d="","",INDEX(%s,%s))' % (r, F_W, m2),
    ]
    for j, v in enumerate(vals):
        c = ws.cell(row=r, column=2 + j, value=v)
        c.border = BORDER
        c.font = Font(name=FONT, size=9, bold=(j == 1))
        c.alignment = A_CT if j in (0, 1, 3, 6, 7, 8) else A_R
        if j == 7:
            c.number_format = FMT_DATE
    ws.row_dimensions[r].height = 50
cf_text(ws, "E22:E%d" % (21 + NDET), "$E22", SEV_MAP)
cf_text(ws, "J22:J%d" % (21 + NDET), "$J22", [("متأخرة", RED_F, RED_T), ("مغلقة", GRN_F, GRN_T), ("مفتوحة", AMB_F, AMB_T)], mode="contains")
r0 = 21 + NDET + 2
sec_title(ws, "B%d:J%d" % (r0, r0), "رابعاً: الاعتماد والتوزيع", NAVY)
sign = [
    ("أعدّه", "=H9", "التوقيع: ....................", "التاريخ: ...................."),
    ("راجعه واعتمده", "=%s$B$%d&\" - رئيس المراجعة الداخلية\"" % (q(S_MST), AUD_FIRST), "التوقيع: ....................", "التاريخ: ...................."),
    ("يُرفع إلى", "مجلس المديرين / لجنة المراجعة", "", ""),
    ("نسخة إلى", "=\"المدير العام، المدير المالي، مدير \"&D8", "", ""),
]
for i, (a, b, c_, d_) in enumerate(sign):
    r = r0 + 1 + i
    ws.merge_cells("B%d:C%d" % (r, r))
    ws["B%d" % r].value = a
    ws["B%d" % r].font = F_HEAD
    ws["B%d" % r].fill = fill(BLUE)
    ws["B%d" % r].alignment = A_C
    ws.merge_cells("D%d:F%d" % (r, r))
    ws["D%d" % r].value = b
    ws["D%d" % r].font = F_BOLD
    ws["G%d" % r].value = c_
    ws.merge_cells("H%d:J%d" % (r, r))
    ws["H%d" % r].value = d_
    for cc_ in "BCDEFGHIJ":
        ws["%s%d" % (cc_, r)].border = BORDER
    ws.row_dimensions[r].height = 26
rn = r0 + 6
ws.merge_cells("B%d:J%d" % (rn, rn + 1))
ws["B%d" % rn].value = ("أُعد هذا التقرير وفق المعايير العالمية للمراجعة الداخلية (إرشادي) وميثاق المراجعة الداخلية المعتمد للمجموعة. "
                        "التقييم العام: «مُرضٍ» = لا ملاحظات عالية أو متوسطة؛ «يحتاج إلى تحسين» = ملاحظات متوسطة دون عالية؛ «غير مُرضٍ» = ملاحظة عالية الخطورة واحدة على الأقل.")
ws["B%d" % rn].font = Font(name=FONT, size=9, italic=True, color="595959")
ws["B%d" % rn].alignment = A_R
ws.print_area = "A1:J%d" % (rn + 1)
ws.page_setup.orientation = "portrait"
ws.freeze_panes = None

# ================================================================== 1) لوحة التحكم الرئيسية
ws = WS[S_DASH]
setup(ws, "لوحة التحكم الرئيسية | نظام إدارة المراجعة الداخلية", "", 13, back=False)
ws["B2"].value = '="المجموعة: "&%s$C$5&"     |     السنة المالية: "&%s$C$6&"     |     تاريخ التحديث: "&TEXT(%s$C$7,"yyyy/mm/dd")' % (SETQ, SETQ, SETQ)
ws["B2"].font = Font(name=FONT, size=11, bold=True, color=NAVY)
ws["B2"].alignment = A_C
ws["A1"].value = None
ws.column_dimensions["A"].width = 2
for c_ in "BCDEFGHIJKLM":
    ws.column_dimensions[c_].width = 13.5
ws.sheet_view.showGridLines = False
sec_title(ws, "B4:M4", "التنقل السريع بين أوراق النظام", NAVY)
nav_targets = [s for s in ORDER if s != S_DASH]
pairs = [("B", "C"), ("D", "E"), ("F", "G"), ("H", "I"), ("J", "K"), ("L", "M")]
for i, tgt in enumerate(nav_targets):
    r = 5 + i // 6
    a, b = pairs[i % 6]
    ws.merge_cells("%s%d:%s%d" % (a, r, b, r))
    c = ws["%s%d" % (a, r)]
    c.value = "%d. %s" % (i + 2, tgt)
    c.hyperlink = Hyperlink(ref="%s%d" % (a, r), location="'%s'!A1" % tgt, display=tgt)
    c.font = F_NAV
    c.fill = fill(BLUE)
    c.alignment = A_C
    for cc_ in (a, b):
        ws["%s%d" % (cc_, r)].border = Border(left=Side(style="thin", color=WHITE), right=Side(style="thin", color=WHITE), top=Side(style="thin", color=WHITE), bottom=Side(style="thin", color=WHITE))
for r in (5, 6, 7):
    ws.row_dimensions[r].height = 24

def card(r, pair, label, formula, fmt, note, color=NAVY):
    a, b = pair
    ws.merge_cells("%s%d:%s%d" % (a, r, b, r))
    ws.merge_cells("%s%d:%s%d" % (a, r + 1, b, r + 1))
    ws.merge_cells("%s%d:%s%d" % (a, r + 2, b, r + 2))
    c = ws["%s%d" % (a, r)]
    c.value = label; c.font = Font(name=FONT, size=10, bold=True, color=WHITE); c.fill = fill(color); c.alignment = A_C
    v = ws["%s%d" % (a, r + 1)]
    v.value = formula; v.font = Font(name=FONT, size=22, bold=True, color=color); v.alignment = A_C; v.fill = fill(LBLUE)
    if fmt:
        v.number_format = fmt
    n = ws["%s%d" % (a, r + 2)]
    n.value = note; n.font = Font(name=FONT, size=9, color="404040"); n.alignment = A_C; n.fill = fill(LBLUE)
    for rr_ in range(r, r + 3):
        for cc_ in (a, b):
            ws["%s%d" % (cc_, rr_)].border = Border(left=Side(style="thin", color=WHITE), right=Side(style="thin", color=WHITE), top=Side(style="thin", color=WHITE), bottom=Side(style="thin", color=WHITE))
    return "%s%d" % (a, r + 1)

sec_title(ws, "B9:M9", "مؤشرات المراجعة الرئيسية", NAVY)
CARDS1 = [
    ("إجمالي مهام المراجعة", "=COUNTA(%s)" % P_A, "0", '="منها ملغاة: "&COUNTIF(%s,"ملغى")' % P_Q, NAVY),
    ("المهام المكتملة", '=COUNTIF(%s,"مكتمل")' % P_Q, "0", '="اكتملت متأخرة: "&COUNTIF(%s,"مكتملة متأخرة")' % P_R, "548235"),
    ("قيد التنفيذ", '=COUNTIF(%s,"قيد التنفيذ")' % P_Q, "0", '="مخطط: "&COUNTIF(%s,"مخطط")&"  |  مؤجل: "&COUNTIF(%s,"مؤجل")' % (P_Q, P_Q), BLUE),
    ("المهام المتأخرة", '=COUNTIF(%s,"متأخرة")+COUNTIF(%s,"متأخرة البدء")' % (P_R, P_R), "0", "تجاوزت تاريخها المخطط", "C00000"),
    ("نسبة إنجاز الخطة السنوية", '=IFERROR(COUNTIF(%s,"مكتمل")/%s,0)' % (P_Q, TASKS_ACTIVE), FMT_PCT, '="المستهدف: "&TEXT(%s$C$12,"0%%")' % SETQ, NAVY),
    ("متوسط الإنجاز المرجح", "=IFERROR(SUMPRODUCT(%s,%s)/SUM(%s),0)" % (P_P, P_K, P_K), FMT_PCT, "مرجح بالأيام المخططة", NAVY),
]
CARDS2 = [
    ("مخاطر مرتفعة (متبقية)", '=COUNTIF(%s,"مرتفع")' % K_R, "0", '="الكامنة المرتفعة: "&COUNTIF(%s,"مرتفع")' % K_M, "C00000"),
    ("مخاطر متوسطة (متبقية)", '=COUNTIF(%s,"متوسط")' % K_R, "0", "تُراجع ضمن الخطة", "BF8F00"),
    ("مخاطر منخفضة (متبقية)", '=COUNTIF(%s,"منخفض")' % K_R, "0", "مراقبة دورية", "548235"),
    ("إجمالي الملاحظات", "=COUNTA(%s)" % F_A, "0", '="عالية الخطورة: "&COUNTIF(%s,"عالية")' % F_P, NAVY),
    ("الملاحظات المفتوحة", '=COUNTA(%s)-COUNTIF(%s,"مغلقة")' % (F_A, F_W), "0", "بما فيها المتأخرة", "BF8F00"),
    ("الملاحظات المغلقة", '=COUNTIF(%s,"مغلقة")' % F_W, "0", "بعد التحقق من المعالجة", "548235"),
]
CARDS3 = [
    ("الملاحظات المتأخرة", '=COUNTIF(%s,"مفتوحة - متأخرة")' % F_W, "0", "تجاوزت تاريخ الاستحقاق", "C00000"),
    ("نسبة تنفيذ التوصيات", '=IFERROR(COUNTIF(%s,"مغلقة")/COUNTA(%s),0)' % (U_N, U_A), FMT_PCT, '="منفذة بانتظار التحقق: "&COUNTIF(%s,"منفذة - بانتظار التحقق")' % U_N, NAVY),
    ("ملاحظات عالية مفتوحة", '=COUNTIFS(%s,"عالية",%s,"<>مغلقة")' % (F_P, F_W), "0", "تتطلب متابعة الإدارة العليا", "C00000"),
    ("نسبة الالتزام النظامي", "=" + cmp_rate().replace(',"")', ',0)'), FMT_PCT, "ملتزم + نصف الجزئي ÷ المقيّم", NAVY),
    ("ضوابط غير فعالة", '=COUNTIF(%s,"غير فعالة")' % C_M, "0", '="فعالة: "&COUNTIF(%s,"فعالة")&"  |  جزئياً: "&COUNTIF(%s,"فعالة جزئياً")' % (C_M, C_M), "BF8F00"),
    ("اختبارات غير مُرضية", '=COUNTIF(%s,"غير مُرضٍ")' % T_Q, "0", '="الاختبارات المنفذة: "&(COUNTA(%s)-COUNTIF(%s,"لم يُنفذ"))' % (T_A, T_Q), "BF8F00"),
]
for r0_, cards in ((10, CARDS1), (14, CARDS2), (18, CARDS3)):
    for i, (lab, f, fmt, note, color) in enumerate(cards):
        card(r0_, pairs[i], lab, f, fmt, note, color)
    ws.row_dimensions[r0_].height = 22
    ws.row_dimensions[r0_ + 1].height = 38
    ws.row_dimensions[r0_ + 2].height = 20

# جدول المقارنة أ
sec_title(ws, "B22:M22", "مقارنة نتائج المراجعة بين الأنشطة (تتحدث تلقائياً وتشمل أي نشاط جديد)", NAVY)
tA = ["النشاط", "المهام", "المكتملة", "نسبة الإنجاز", "مخاطر مرتفعة", "مخاطر متوسطة", "مخاطر منخفضة", "متوسط المخاطر المتبقية", "الملاحظات", "المفتوحة", "المتأخرة", "نسبة تنفيذ التوصيات"]
for j, h in enumerate(tA):
    c = ws.cell(row=23, column=2 + j, value=h)
    c.font = F_HEAD; c.fill = fill(BLUE); c.alignment = A_C; c.border = BORDER
ws.row_dimensions[23].height = 32
for i in range(8):
    r = 24 + i
    b = "$B%d" % r
    vals = [
        '=IF(%s$B$%d="","",%s$B$%d)' % (q(S_MST), ACT_FIRST + i, q(S_MST), ACT_FIRST + i),
        '=IF(%s="","",COUNTIF(%s,%s))' % (b, P_B, b),
        '=IF(%s="","",COUNTIFS(%s,%s,%s,"مكتمل"))' % (b, P_B, b, P_Q),
        '=IF(%s="","",IFERROR(D%d/(C%d-COUNTIFS(%s,%s,%s,"ملغى")),0))' % (b, r, r, P_B, b, P_Q),
        '=IF(%s="","",COUNTIFS(%s,%s,%s,"مرتفع"))' % (b, K_B, b, K_R),
        '=IF(%s="","",COUNTIFS(%s,%s,%s,"متوسط"))' % (b, K_B, b, K_R),
        '=IF(%s="","",COUNTIFS(%s,%s,%s,"منخفض"))' % (b, K_B, b, K_R),
        '=IF(%s="","",IFERROR(AVERAGEIF(%s,%s,%s),0))' % (b, K_B, b, K_Q),
        '=IF(%s="","",COUNTIF(%s,%s))' % (b, F_C, b),
        '=IF(%s="","",J%d-COUNTIFS(%s,%s,%s,"مغلقة"))' % (b, r, F_C, b, F_W),
        '=IF(%s="","",COUNTIFS(%s,%s,%s,"مفتوحة - متأخرة"))' % (b, F_C, b, F_W),
        '=IF(%s="","",IFERROR(COUNTIFS(%s,%s,%s,"مغلقة")/COUNTIF(%s,%s),0))' % (b, U_C, b, U_N, U_C, b),
    ]
    fm = [None, "0", "0", FMT_PCT, "0", "0", "0", FMT_DEC, "0", "0", "0", FMT_PCT]
    for j, v in enumerate(vals):
        c = ws.cell(row=r, column=2 + j, value=v)
        c.border = BORDER; c.font = F_BOLD if j == 0 else F_BODY; c.alignment = A_R1 if j == 0 else A_C
        c.fill = fill(WHITE if i % 2 == 0 else LGRAY)
        if fm[j]:
            c.number_format = fm[j]
    ws.row_dimensions[r].height = 20
tot = [
    "إجمالي المجموعة", "=SUM(C24:C31)", "=SUM(D24:D31)", "=IFERROR(D32/(C32-COUNTIF(%s,\"ملغى\")),0)" % P_Q,
    "=SUM(F24:F31)", "=SUM(G24:G31)", "=SUM(H24:H31)", "=IFERROR(AVERAGE(%s),0)" % K_Q, "=SUM(J24:J31)", "=SUM(K24:K31)", "=SUM(L24:L31)",
    '=IFERROR(COUNTIF(%s,"مغلقة")/COUNTA(%s),0)' % (U_N, U_A),
]
fm = [None, "0", "0", FMT_PCT, "0", "0", "0", FMT_DEC, "0", "0", "0", FMT_PCT]
for j, v in enumerate(tot):
    c = ws.cell(row=32, column=2 + j, value=v)
    c.font = F_HEAD; c.fill = fill(NAVY); c.alignment = A_C; c.border = BORDER
    if fm[j]:
        c.number_format = fm[j]
ws.row_dimensions[32].height = 22
ws.conditional_formatting.add("L24:L31", FormulaRule(formula=["AND(ISNUMBER($L24),$L24>0)"], fill=fill(RED_F), font=Font(name=FONT, color=RED_T, bold=True)))
ws.conditional_formatting.add("F24:F31", FormulaRule(formula=["AND(ISNUMBER($F24),$F24>0)"], fill=fill(RED_F), font=Font(name=FONT, color=RED_T, bold=True)))

# جدول المقارنة ب
sec_title(ws, "B34:M34", "توزيع الملاحظات والضوابط والالتزام النظامي حسب النشاط", NAVY)
tB = ["النشاط", "ملاحظات عالية", "ملاحظات متوسطة", "ملاحظات منخفضة", "ملاحظات مغلقة", "ضوابط فعالة", "ضوابط غير فعالة", "اختبارات غير مُرضية", "نسبة الالتزام النظامي", "متطلبات غير ملتزم بها", "إجراءات منفذة", "إجمالي الإجراءات"]
for j, h in enumerate(tB):
    c = ws.cell(row=35, column=2 + j, value=h)
    c.font = F_HEAD; c.fill = fill(BLUE); c.alignment = A_C; c.border = BORDER
ws.row_dimensions[35].height = 32
PG_C, PG_U = PG("C"), PG("U")
for i in range(8):
    r = 36 + i
    b = "$B%d" % r
    vals = [
        "=B%d" % (24 + i),
        '=IF(%s="","",COUNTIFS(%s,%s,%s,"عالية"))' % (b, F_C, b, F_P),
        '=IF(%s="","",COUNTIFS(%s,%s,%s,"متوسطة"))' % (b, F_C, b, F_P),
        '=IF(%s="","",COUNTIFS(%s,%s,%s,"منخفضة"))' % (b, F_C, b, F_P),
        '=IF(%s="","",COUNTIFS(%s,%s,%s,"مغلقة"))' % (b, F_C, b, F_W),
        '=IF(%s="","",COUNTIFS(%s,%s,%s,"فعالة"))' % (b, C_C, b, C_M),
        '=IF(%s="","",COUNTIFS(%s,%s,%s,"غير فعالة"))' % (b, C_C, b, C_M),
        '=IF(%s="","",COUNTIFS(%s,%s,%s,"غير مُرضٍ"))' % (b, T_D, b, T_Q),
        '=IF(%s="","",%s)' % (b, cmp_rate(",%s,%s" % (M_E, b))),
        '=IF(%s="","",COUNTIFS(%s,%s,%s,"غير ملتزم"))' % (b, M_E, b, M_J),
        '=IF(%s="","",COUNTIFS(%s,%s,%s,"منفذ"))' % (b, PG_C, b, PG_U),
        '=IF(%s="","",COUNTIF(%s,%s))' % (b, PG_C, b),
    ]
    fm = [None, "0", "0", "0", "0", "0", "0", "0", FMT_PCT, "0", "0", "0"]
    for j, v in enumerate(vals):
        c = ws.cell(row=r, column=2 + j, value=v)
        c.border = BORDER; c.font = F_BOLD if j == 0 else F_BODY; c.alignment = A_R1 if j == 0 else A_C
        c.fill = fill(WHITE if i % 2 == 0 else LGRAY)
        if fm[j]:
            c.number_format = fm[j]
    ws.row_dimensions[r].height = 20
totB = ["إجمالي المجموعة (يشمل متطلبات المجموعة العامة)"] + ["=SUM(%s36:%s43)" % (CL(3 + j), CL(3 + j)) for j in range(7)] + ["=" + cmp_rate().replace(',"")', ',0)'), '=COUNTIF(%s,"غير ملتزم")' % M_J, "=SUM(L36:L43)", "=SUM(M36:M43)"]
for j, v in enumerate(totB):
    c = ws.cell(row=44, column=2 + j, value=v)
    c.font = F_HEAD; c.fill = fill(NAVY); c.alignment = A_C; c.border = BORDER
    if j == 8:
        c.number_format = FMT_PCT
ws.row_dimensions[44].height = 30
ws.conditional_formatting.add("C36:C43", FormulaRule(formula=["AND(ISNUMBER($C36),$C36>0)"], fill=fill(RED_F), font=Font(name=FONT, color=RED_T, bold=True)))
ws.conditional_formatting.add("J36:J43", FormulaRule(formula=["AND(ISNUMBER($J36),$J36<%s$C$14)" % SETQ], fill=fill(AMB_F), font=Font(name=FONT, color=AMB_T, bold=True)))

# جداول صغيرة: حالة المهام، الخطورة، الخريطة الحرارية
sec_title(ws, "B46:D46", "حالة مهام الخطة", NAVY)
sec_title(ws, "E46:G46", "الملاحظات حسب الخطورة", NAVY)
sec_title(ws, "H46:M46", "خريطة المخاطر الحرارية (الكامنة)", NAVY)
for j, h in enumerate(["الحالة", "", "العدد"]):
    c = ws.cell(row=47, column=2 + j, value=h or None)
    c.font = F_HEAD; c.fill = fill(BLUE); c.alignment = A_C; c.border = BORDER
ws.merge_cells("B47:C47")
for i, st in enumerate(["مخطط", "قيد التنفيذ", "مكتمل", "مؤجل", "ملغى"]):
    r = 48 + i
    ws.merge_cells("B%d:C%d" % (r, r))
    ws["B%d" % r].value = st
    ws["D%d" % r].value = '=COUNTIF(%s,B%d)' % (P_Q, r)
    for cc_ in "BCD":
        ws["%s%d" % (cc_, r)].border = BORDER
        ws["%s%d" % (cc_, r)].font = F_BODY
        ws["%s%d" % (cc_, r)].alignment = A_C
for j, h in enumerate(["الخطورة", "", "العدد"]):
    c = ws.cell(row=47, column=5 + j, value=h or None)
    c.font = F_HEAD; c.fill = fill(BLUE); c.alignment = A_C; c.border = BORDER
ws.merge_cells("E47:F47")
for i, (st, fc, tc) in enumerate(SEV_MAP):
    r = 48 + i
    ws.merge_cells("E%d:F%d" % (r, r))
    ws["E%d" % r].value = st
    ws["E%d" % r].fill = fill(fc)
    ws["E%d" % r].font = Font(name=FONT, bold=True, color=tc)
    ws["G%d" % r].value = '=COUNTIF(%s,E%d)' % (F_P, r)
    for cc_ in "EFG":
        ws["%s%d" % (cc_, r)].border = BORDER
        ws["%s%d" % (cc_, r)].alignment = A_C
ws.merge_cells("E51:F51")
ws["E51"].value = "الإجمالي"
ws["G51"].value = "=SUM(G48:G50)"
for cc_ in "EFG":
    ws["%s51" % cc_].font = F_HEAD; ws["%s51" % cc_].fill = fill(NAVY); ws["%s51" % cc_].alignment = A_C; ws["%s51" % cc_].border = BORDER
ws["H47"].value = "الاحتمال ↓ / الأثر ←"
ws["H47"].font = F_HEAD; ws["H47"].fill = fill(BLUE); ws["H47"].alignment = A_C; ws["H47"].border = BORDER
for j in range(5):
    c = ws.cell(row=47, column=9 + j, value=j + 1)
    c.font = F_HEAD; c.fill = fill(BLUE); c.alignment = A_C; c.border = BORDER
for i in range(5):
    r = 48 + i
    c = ws.cell(row=r, column=8, value=5 - i)
    c.font = F_HEAD; c.fill = fill(BLUE); c.alignment = A_C; c.border = BORDER
    for j in range(5):
        cell = ws.cell(row=r, column=9 + j, value='=COUNTIFS(%s,$H%d,%s,%s$47)' % (K_G, r, K_K, CL(9 + j)))
        cell.alignment = A_C; cell.border = BORDER; cell.font = Font(name=FONT, size=11, bold=True)
        cell.number_format = '0;-0;;@'
    ws.row_dimensions[r].height = 24
hm = "I48:M52"
ws.conditional_formatting.add(hm, FormulaRule(formula=["$H48*I$47>=%s$C$8" % SETQ], fill=fill("F4B183"), font=Font(name=FONT, color=RED_T, bold=True)))
ws.conditional_formatting.add(hm, FormulaRule(formula=["$H48*I$47>=%s$C$9" % SETQ], fill=fill(AMB_F), font=Font(name=FONT, color=AMB_T, bold=True)))
ws.conditional_formatting.add(hm, FormulaRule(formula=["$H48*I$47<%s$C$9" % SETQ], fill=fill(GRN_F), font=Font(name=FONT, color=GRN_T, bold=True)))
ws.merge_cells("H53:M53")
ws["H53"].value = "الرقم في الخلية = عدد المخاطر؛ اللون حسب حدود المستويات في الإعدادات"
ws["H53"].font = Font(name=FONT, size=8, italic=True, color="595959")
ws["H53"].alignment = A_C

sec_title(ws, "B55:M55", "الرسوم البيانية (تتحدث تلقائياً)", NAVY)

def style_chart(ch, title, ytitle=None):
    ch.title = title
    ch.style = 10
    ch.height = 8.2
    ch.width = 15.5
    ch.roundedCorners = False
    if ch.legend is not None:
        ch.legend.position = "b"
        ch.legend.overlay = False
    try:
        ch.x_axis.delete = False
        ch.y_axis.delete = False
        ch.y_axis.majorGridlines = None
        if ytitle:
            ch.y_axis.title = ytitle
    except AttributeError:
        pass

cats = Reference(ws, min_col=2, min_row=24, max_row=27)
ch1 = BarChart(); ch1.type = "col"; ch1.grouping = "clustered"
ch1.add_data(Reference(ws, min_col=11, min_row=23, max_row=27), titles_from_data=True)
ch1.add_data(Reference(ws, min_col=12, min_row=23, max_row=27), titles_from_data=True)
ch1.add_data(Reference(ws, min_col=6, min_row=35, max_row=39), titles_from_data=True)
ch1.set_categories(cats)
style_chart(ch1, "الملاحظات حسب النشاط: المفتوحة والمتأخرة والمغلقة")
for s, colr in zip(ch1.series, ("BF8F00", "C00000", "548235")):
    s.graphicalProperties.solidFill = colr
    s.graphicalProperties.line.solidFill = colr
ws.add_chart(ch1, "B56")

ch2 = BarChart(); ch2.type = "col"; ch2.grouping = "stacked"; ch2.overlap = 100
ch2.add_data(Reference(ws, min_col=6, max_col=8, min_row=23, max_row=27), titles_from_data=True)
ch2.set_categories(cats)
style_chart(ch2, "المخاطر المتبقية حسب المستوى والنشاط")
for s, colr in zip(ch2.series, ("C00000", "FFC000", "70AD47")):
    s.graphicalProperties.solidFill = colr
    s.graphicalProperties.line.solidFill = colr
ws.add_chart(ch2, "H56")

ch3 = PieChart()
ch3.add_data(Reference(ws, min_col=4, min_row=48, max_row=52), titles_from_data=False)
ch3.set_categories(Reference(ws, min_col=2, min_row=48, max_row=52))
ch3.title = "حالة مهام الخطة السنوية"
ch3.height = 8.2; ch3.width = 15.5
ch3.legend.position = "r"; ch3.legend.overlay = False
ch3.dataLabels = DataLabelList(); ch3.dataLabels.showVal = True
ch3.dataLabels.showSerName = False; ch3.dataLabels.showCatName = False; ch3.dataLabels.showPercent = False; ch3.dataLabels.showLegendKey = False
from openpyxl.chart.series import DataPoint
for idx, colr in enumerate(("A5A5A5", "2E75B6", "548235", "FFC000", "C00000")):
    pt = DataPoint(idx=idx); pt.graphicalProperties.solidFill = colr
    ch3.series[0].dPt.append(pt)
ws.add_chart(ch3, "B73")

ch4 = BarChart(); ch4.type = "bar"; ch4.grouping = "clustered"
ch4.add_data(Reference(ws, min_col=5, min_row=23, max_row=27), titles_from_data=True)
ch4.add_data(Reference(ws, min_col=13, min_row=23, max_row=27), titles_from_data=True)
ch4.set_categories(cats)
style_chart(ch4, "نسبة إنجاز المهام ونسبة تنفيذ التوصيات حسب النشاط")
ch4.y_axis.number_format = "0%"
ch4.y_axis.scaling.min = 0
ch4.y_axis.scaling.max = 1
for s, colr in zip(ch4.series, (NAVY, "70AD47")):
    s.graphicalProperties.solidFill = colr
ws.add_chart(ch4, "H73")
ws.page_setup.orientation = "portrait"
ws.print_area = "A1:M90"

# ================================================================== 16) دليل استخدام النظام
ws = WS[S_GUIDE]
setup(ws, "دليل استخدام النظام", "إرشادات تشغيل النظام وتحديثه وتوسيعه، والمنهجيات المعتمدة في الاحتساب، والتمييز بين المتطلبات النظامية والإرشادية.", 3, tab="548235")
ws.column_dimensions["A"].width = 12
ws.column_dimensions["B"].width = 30
ws.column_dimensions["C"].width = 120
GUIDE = [
    ("#", "نبذة عن النظام", None),
    ("الغرض", "أداة عمل متكاملة لإدارة دورة المراجعة الداخلية لمجموعة تجارية عائلية سعودية تضم تجارة الذهب (النشاط الرئيسي) ومصنع الحديد وتجارة العطور والإدارة المالية والإدارية المركزية التي يشرف عليها المدير المالي: من التخطيط وتقييم المخاطر، إلى تنفيذ الاختبارات وتوثيق الأدلة، وانتهاءً بالتقارير ومتابعة التوصيات ولوحة التحكم.", None),
    ("البيانات", "جميع الأسماء والمبالغ والتواريخ الواردة بيانات تجريبية واقعية لأغراض العرض والتدريب. استبدلها ببيانات المجموعة الفعلية قبل الاستخدام (يمكن حذف الصفوف التجريبية من مدخلات كل سجل مع إبقاء المعادلات).", None),
    ("#", "دورة العمل المقترحة", None),
    ("1. الإعداد", "حدّث ورقة «الإعدادات والقوائم» (اسم المجموعة، السنة، الحدود والمستهدفات) وورقة «بيانات الأنشطة والإدارات» (الأنشطة، الإدارات، فريق المراجعة).", S_SET),
    ("2. تقييم المخاطر", "سجّل المخاطر في «سجل تقييم المخاطر» لكل نشاط وإدارة مع درجات الاحتمال والأثر المالي والتشغيلي والنظامي، واربط كل خطر بمهمة مراجعة.", S_RISK),
    ("3. تقييم الرقابة", "وثّق الضابط الرئيسي لكل خطر في «تقييم الرقابة الداخلية» وقيّم تصميمه وتشغيله؛ تنعكس النتيجة تلقائياً على المخاطر المتبقية.", S_CTRL),
    ("4. الخطة السنوية", "أعد الخطة في «الخطة السنوية للمراجعة»؛ تظهر أعلى درجة مخاطر لكل مهمة تلقائياً لترتيب الأولويات، ثم حدّث التواريخ الفعلية ونسبة الإنجاز والحالة أولاً بأول.", S_PLAN),
    ("5. برنامج المراجعة", "اختر إجراءات المراجعة من «برنامج المراجعة التفصيلي» (مكتبة جاهزة للأنشطة الأربعة) واربطها بالمهمة والخطر، وأضف إجراءات جديدة حسب الحاجة.", S_PROG),
    ("6. الاختبارات والعينات", "سجّل كل اختبار في «اختبارات المراجعة والعينات»: يقترح النظام حجم العينة، ثم أدخل العينة الفعلية والاستثناءات لتظهر النتيجة آلياً.", S_TEST),
    ("7. أوراق العمل", "فهرس كل ورقة عمل ودليل في «أوراق العمل والأدلة» مع مسار الحفظ، ووثّق مراجعة الإشراف.", S_WP),
    ("8. الملاحظات", "صغ الملاحظات في «سجل الملاحظات والمخالفات» بعناصرها (الحالة، المعيار، السبب، الأثر)؛ تُحتسب الخطورة آلياً.", S_FIND),
    ("9. التوصيات", "سجّل التوصية ورد الإدارة وخطة العمل والمسؤول والموعد في «التوصيات والإجراءات التصحيحية».", S_REC),
    ("10. المتابعة", "حدّث «متابعة تنفيذ التوصيات» في كل جولة؛ لا تُغلق التوصية إلا بعد التحقق من فعالية المعالجة.", S_FU),
    ("11. التقرير", "اختر رقم المهمة في «التقارير النهائية» ليُبنى التقرير تلقائياً، ثم اطبعه أو احفظه PDF.", S_REP),
    ("12. الالتزام والأداء", "حدّث «سجل الالتزام بالأنظمة السعودية» دورياً، وراجع «مؤشرات الأداء» و«لوحة التحكم الرئيسية» لرفع التقارير للإدارة العليا.", S_CMP),
    ("#", "شرح أوراق النظام", None),
    (S_DASH, "مؤشرات رئيسية (مهام، مخاطر، ملاحظات، توصيات، التزام)، ومقارنة بين الأنشطة، وخريطة حرارية، ورسوم بيانية؛ جميعها معادلات تتحدث تلقائياً عند تعديل أي ورقة. روابط التنقل في أعلى الورقة.", S_DASH),
    (S_ORG, "هيكل المجموعة وخطوط الإشراف، وجدول المناصب وحدود الصلاحيات، ومصفوفة الفصل بين المهام: ضع ✓ للمهام الممنوحة لكل منصب ليُظهر النظام التعارضات آلياً.", S_ORG),
    (S_MST, "البيانات الرئيسية: الأنشطة (حتى 12)، الإدارات (حتى 40)، فريق المراجعة (حتى 10). كل إضافة هنا تظهر فوراً في القوائم المنسدلة ولوحة التحكم.", S_MST),
    (S_PLAN, "سعة 60 مهمة. أدخل: الرقم، النشاط، الإدارة، العنوان، النوع، الربع، التواريخ، الأيام، المراجع، الحالة. المحسوب آلياً: درجة ومستوى المخاطر، حالة الجدول الزمني، عدد الملاحظات، تقييم المهمة.", S_PLAN),
    (S_RISK, "سعة 150 خطراً. المحسوب: الأثر الإجمالي، الدرجة والمستوى الكامن، الضابط وكفاءته (من ورقة الرقابة)، الدرجة والمستوى المتبقي، ترتيب الأولوية وأولوية المراجعة.", S_RISK),
    (S_CTRL, "سعة 150 ضابطاً. يُربط كل ضابط برقم خطر؛ التقييم الإجمالي: فعالة إذا كان التصميم والتشغيل فعالين، غير فعالة إذا كان أحدهما غير فعال، وإلا فعالة جزئياً.", S_CTRL),
    (S_PROG, "سعة 200 إجراء، مرقمة حسب النشاط (GLD/STL/PRF/HQ). تحوي جميع العناصر المطلوبة: المهمة، النشاط، الإدارة، الهدف، النطاق، المخاطر، الضوابط، الإجراءات، الأسئلة، المستندات، العينة، النتائج، الأدلة، الملاحظات، التوصيات، المراجع، التاريخ.", S_PROG),
    (S_TEST, "سعة 200 اختبار. حجم العينة المقترح والنتيجة وحد الاستثناء ومرجع ورقة العمل تُحتسب آلياً.", S_TEST),
    (S_WP, "سعة 200 ورقة عمل. حالة الورقة: قيد الإعداد ← بانتظار المراجعة ← مراجعة ومعتمدة (أو تحتاج استكمال إذا كان الدليل غير كافٍ).", S_WP),
    (S_FIND, "سعة 150 ملاحظة. يُحتسب: النشاط، درجة الأثر المالي، الخطورة، وتُستمد التوصية والمسؤول والاستحقاق وحالة التنفيذ والإغلاق ونتيجة التحقق من الورقتين التاليتين. عمود «مفتاح التقرير» داخلي لا يُعدّل.", S_FIND),
    (S_REC, "سعة 150 توصية. يُحتسب تاريخ الاستحقاق المعتمد ومقارنته بالمهلة القياسية حسب الخطورة (60/90/180 يوماً قابلة للتعديل).", S_REC),
    (S_FU, "سعة 150 سجل متابعة. حالة الاستحقاق: مغلقة / منفذة بانتظار التحقق / متأخرة / مستحقة قريباً / ضمن المهلة، مع أيام التأخير.", S_FU),
    (S_REP, "تقرير جاهز للطباعة لأي مهمة: بيانات المهمة، الملخص التنفيذي (نص آلي)، إحصاءات، حتى 15 ملاحظة تفصيلية، الاعتماد والتوزيع.", S_REP),
    (S_CMP, "سعة 100 متطلب. يحدد طبيعة المرجع (إلزامي/إرشادي/سياسة داخلية) والجهة والمصدر الرسمي، ويحتسب مستوى المخاطر النظامية وتأخر مواعيد التقييم.", S_CMP),
    (S_KPI, "17 مؤشر أداء مقارنة بالمستهدف مع تقييم آلي (محقق/قريب/غير محقق)، ومؤشرات حسب النشاط.", S_KPI),
    (S_SET, "المعلمات والجداول المرجعية والقوائم المنسدلة. تعديل الحدود والنسب هنا يعيد احتساب النظام بالكامل.", S_SET),
    ("#", "المنهجيات", None),
    ("تقييم المخاطر", "الأثر الإجمالي = أعلى قيمة بين الأثر المالي والتشغيلي والنظامي (1-5). الدرجة الكامنة = الاحتمال × الأثر الإجمالي (1-25). الدرجة المتبقية = الكامنة × (1 − نسبة التخفيض): فعالة 60%، فعالة جزئياً 30%، غير فعالة/لا توجد/لم تُقيّم 0%. المستوى: مرتفع ≥ 15، متوسط ≥ 8، منخفض < 8 (قابلة للتعديل). يُرتب السجل تنازلياً حسب الدرجة المتبقية لتحديد أولويات المراجعة.", None),
    ("حجم العينة", "إذا كان المجتمع ≤ 10 بنود أو اختيرت «كامل المجتمع» يُفحص بالكامل؛ وإلا العينة الأساسية حسب مستوى المخاطر المتبقية للخطر المرتبط (مرتفع 40، متوسط 25، منخفض 15) بحد أقصى حجم المجتمع. للمراجع تعديل العينة الفعلية بحكمه المهني مع التوثيق.", None),
    ("نتيجة الاختبار", "مُرضٍ = لا استثناءات؛ مُرضٍ مع استثناءات طفيفة = نسبة الاستثناءات ≤ الحد المقبول (مرتفع 2%، متوسط 5%، منخفض 10%)؛ غير مُرضٍ = تتجاوز الحد. لم يُنفذ = لم تُدخل العينة الفعلية.", None),
    ("خطورة الملاحظة", "درجة الأثر المالي تُحتسب من المبلغ (أقل من 10 آلاف = 1، 10 آلاف = 2، 50 ألفاً = 3، 200 ألف = 4، 500 ألف فأكثر = 5). الخطورة = أعلى درجات الأثر المالي والتشغيلي والنظامي: 4-5 عالية، 3 متوسطة، 1-2 منخفضة.", None),
    ("تقييم المهمة", "غير مُرضٍ = ملاحظة عالية واحدة على الأقل؛ يحتاج إلى تحسين = ملاحظات متوسطة دون عالية؛ مُرضٍ = لا ملاحظات عالية أو متوسطة.", None),
    ("نسبة الالتزام", "(عدد «ملتزم» + نصف عدد «ملتزم جزئياً») ÷ المتطلبات المقيّمة المنطبقة (تُستبعد «غير منطبق» و«لم يُقيّم»).", None),
    ("#", "التمييز بين المتطلبات", None),
    ("إلزامي نظامي", "متطلب وارد في نظام أو لائحة أو تعليمات صادرة عن جهة مختصة (مثل: نظام الشركات، نظام مكافحة غسل الأموال، نظام ضريبة القيمة المضافة، لائحة الفوترة الإلكترونية، نظام المعادن الثمينة والأحجار الكريمة). مخالفته تعرّض المجموعة لعقوبات.", None),
    ("إرشادي / استرشادي", "إرشادات مهنية أو نماذج استرشادية غير ملزمة بذاتها (مثل: المعايير العالمية للمراجعة الداخلية والإرشادات المهنية للهيئة السعودية للمراجعين الداخليين، والميثاق الاسترشادي للشركات العائلية). الميثاق العائلي اختياري، ويصبح ملزماً لأطرافه متى أُبرم وفق المادة 11 من نظام الشركات.", None),
    ("سياسة داخلية", "سياسات وإجراءات معتمدة من المجموعة (الصلاحيات، الجرد، المشتريات، الائتمان...). ملزمة داخلياً.", None),
    ("#", "التحديث والتوسع", None),
    ("إضافة نشاط أو إدارة", "اكتب النشاط في أول صف فارغ في جدول الأنشطة (ورقة «بيانات الأنشطة والإدارات»)؛ سيظهر في جميع القوائم المنسدلة وجداول المقارنة في لوحة التحكم ومؤشرات الأداء (حتى 8 أنشطة في جداول المقارنة). الرسوم البيانية مضبوطة على أول 4 أنشطة؛ لإضافة نشاط خامس للرسم: انقر الرسم ← تحديد البيانات ← وسّع النطاق.", S_MST),
    ("إضافة سجلات", "أدخل البيانات في أول صف فارغ من أي سجل؛ المعادلات والتحقق والتنسيق معدّة مسبقاً حتى نهاية السعة. لزيادة السعة: ألغِ الحماية، وانسخ آخر صف معادلات إلى الأسفل، ثم وسّع النطاقات في المعادلات المجمعة إن لزم.", None),
    ("الحماية", "خلايا المعادلات مقفلة والأوراق محمية بكلمة المرور: IA2026 (غيّرها بعد الاستلام من: مراجعة ← إلغاء حماية الورقة ثم حماية الورقة). التصفية وتغيير عرض الأعمدة متاحان أثناء الحماية.", None),
    ("الطباعة وPDF", "كل ورقة معدّة للطباعة على A4 بعرض صفحة واحدة مع تكرار صف العناوين وترقيم الصفحات. للتقرير: اختر المهمة ← ملف ← طباعة ← الطابعة: Microsoft Print to PDF أو «حفظ بتنسيق PDF».", S_REP),
    ("متطلبات التشغيل", "Microsoft Excel 2019 أو Microsoft 365 (يستخدم النظام الدالة MAXIFS)، والحساب التلقائي مفعّل (صيغ ← خيارات الحساب ← تلقائي). يعمل أيضاً على LibreOffice Calc. تاريخ القياس = TODAY() ويمكن تثبيته لإعداد تقرير بتاريخ محدد.", None),
    ("التطوير المستقبلي", "يمكن ربط السجلات بـ Power Query لاستيراد بيانات النظام المحاسبي، أو نشرها على SharePoint للعمل المشترك، أو ربط لوحة التحكم بـ Power BI. مولّد الملف (Python) متاح مع الملف لإعادة البناء والتخصيص.", None),
    ("#", "المراجع النظامية وإخلاء المسؤولية", None),
    ("التحقق من المراجع", "تم التحقق من المراجع الواردة في سجل الالتزام من المصادر الرسمية المتاحة حتى ديسمبر 2026 (هيئة الخبراء بمجلس الوزراء، وزارة التجارة، هيئة الزكاة والضريبة والجمارك، وزارة الصناعة والثروة المعدنية، الهيئة السعودية للمواصفات والمقاييس والجودة، هيئة الغذاء والدواء، وغيرها). لم تُذكر أرقام مواد إلا حيث أمكن التحقق منها. الأنظمة تتغير؛ راجع المصدر الرسمي قبل الاعتماد على أي متطلب.", S_CMP),
    ("مستجدات مهمة", "• نقل اختصاص الإشراف والترخيص لصناعة المعادن الثمينة إلى وزارة الصناعة والثروة المعدنية (قرار مجلس الوزراء رقم 269، نافذ 2025/10/11م) مع بقاء التجارة ومنافذ البيع لدى وزارة التجارة.\n• نظام السجل التجاري الجديد نافذ من 2025/04/03م ويستبدل التجديد بالتأكيد السنوي.\n• الفوترة الإلكترونية: تحقق من موجة الربط التي تبلغك بها الهيئة (أعلنت الهيئة الموجة 25 بحد إيرادات 187,500 ريال وموعد ربط من 2027/02/01م).", S_CMP),
    ("إخلاء مسؤولية", "هذا النظام أداة مساندة للعمل المهني ولا يغني عن الحكم المهني للمراجع أو الاستشارة النظامية المتخصصة.", None),
]
r = 4
for a, b, link in GUIDE:
    if a == "#":
        r += 1
        sec_title(ws, "A%d:C%d" % (r, r), b, NAVY)
        ws.row_dimensions[r].height = 22
    else:
        ws.merge_cells("A%d:B%d" % (r, r))
        ca = ws["A%d" % r]
        ca.value = a
        ca.font = F_LINK if link else F_BOLD
        ca.alignment = A_R
        ca.fill = fill(LBLUE)
        if link:
            ca.hyperlink = Hyperlink(ref="A%d" % r, location="'%s'!A1" % link, display=a)
        cb = ws["C%d" % r]
        cb.value = b
        cb.font = F_BODY
        cb.alignment = A_R
        for cc_ in "ABC":
            ws["%s%d" % (cc_, r)].border = BORDER
        ws.row_dimensions[r].height = max(20, 14 * est_lines(b, 120) + 8)
    r += 1
ws.page_setup.orientation = "portrait"

# ------------------------------------------------------------------ الحماية والإنهاء
for name in ORDER:
    protect(WS[name])
wb.active = 0
wb.calculation.fullCalcOnLoad = True
wb.save(OUT)
print("saved", OUT)
