# -*- coding: utf-8 -*-
"""النسخة 2: نظام محاسبي متكامل للاستثمارات — مولّد xlsx بالمكتبات الأساسية فقط."""
import zipfile, re
from xml.sax.saxutils import escape

OUT = "/tmp/claude-0/-home-user--/e87e47d2-6f77-5265-b93e-3bb71be3b9ed/scratchpad/النظام_المحاسبي_للاستثمارات.xlsx"

# ---------------- محرك xlsx ----------------
FONTS, FILLS, NUMFMTS, XFS = [], [None, "GRAY125"], {}, []
_xf_cache = {}

def font_id(name="Arial", size=10, bold=False, italic=False, color=None):
    key = (name, size, bold, italic, color)
    if key in FONTS:
        return FONTS.index(key)
    FONTS.append(key)
    return len(FONTS) - 1

def fill_id(rgb):
    if rgb is None:
        return 0
    if rgb not in FILLS:
        FILLS.append(rgb)
    return FILLS.index(rgb)

def numfmt_id(code):
    if code is None:
        return 0
    if code not in NUMFMTS:
        NUMFMTS[code] = 164 + len(NUMFMTS)
    return NUMFMTS[code]

def xf(font=0, fill=None, border=False, fmt=None, halign=None, wrap=False, valign=None):
    key = (font, fill_id(fill), 1 if border else 0, numfmt_id(fmt), halign, wrap, valign)
    if key not in _xf_cache:
        XFS.append(key)
        _xf_cache[key] = len(XFS) - 1
    return _xf_cache[key]

def colletter(n):
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s

class Sheet:
    def __init__(self, name, tab=None):
        self.name = name
        self.tab = tab
        self.cells = {}
        self.colspecs = []   # (min,max,width,hidden)
        self.merges = []
        self.validations = []
        self.freeze = None
        self.rowheights = {}

    def set(self, row, col, value, style=0):
        if isinstance(value, str) and value.startswith("="):
            kind, value = "f", value[1:]
        elif isinstance(value, (int, float)) and not isinstance(value, bool):
            kind = "n"
        elif value is None or value == "":
            kind = "e"
        else:
            kind = "s"
        self.cells[(row, col)] = (kind, value, style)

    def widthlist(self, ws):
        for i, w in enumerate(ws, 1):
            self.colspecs.append((i, i, w, False))

    def xml(self):
        out = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
               '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">']
        if self.tab:
            out.append(f'<sheetPr><tabColor rgb="FF{self.tab}"/></sheetPr>')
        pane = ""
        if self.freeze:
            m = re.fullmatch(r"([A-Z]+)([0-9]+)", self.freeze)
            x = sum((ord(c) - 64) * 26 ** i for i, c in enumerate(reversed(m.group(1)))) - 1
            y = int(m.group(2)) - 1
            pane = (f'<pane xSplit="{x}" ySplit="{y}" topLeftCell="{self.freeze}" state="frozen"/>'
                    if x else f'<pane ySplit="{y}" topLeftCell="{self.freeze}" state="frozen"/>')
        out.append(f'<sheetViews><sheetView rightToLeft="1" showGridLines="0" workbookViewId="0">{pane}</sheetView></sheetViews>')
        if self.colspecs:
            out.append("<cols>")
            for mn, mx, w, hid in self.colspecs:
                h = ' hidden="1"' if hid else ""
                out.append(f'<col min="{mn}" max="{mx}" width="{w}" customWidth="1"{h}/>')
            out.append("</cols>")
        out.append("<sheetData>")
        rows = {}
        for (r, c), v in self.cells.items():
            rows.setdefault(r, {})[c] = v
        for r in sorted(rows):
            ht = f' ht="{self.rowheights[r]}" customHeight="1"' if r in self.rowheights else ""
            out.append(f'<row r="{r}"{ht}>')
            for c in sorted(rows[r]):
                kind, val, st = rows[r][c]
                ref = f"{colletter(c)}{r}"
                s = f' s="{st}"' if st else ""
                if kind == "n":
                    out.append(f'<c r="{ref}"{s}><v>{val}</v></c>')
                elif kind == "f":
                    out.append(f'<c r="{ref}"{s}><f>{escape(val)}</f></c>')
                elif kind == "s":
                    out.append(f'<c r="{ref}"{s} t="inlineStr"><is><t xml:space="preserve">{escape(str(val))}</t></is></c>')
                else:
                    out.append(f'<c r="{ref}"{s}/>')
            out.append("</row>")
        out.append("</sheetData>")
        if self.merges:
            out.append(f'<mergeCells count="{len(self.merges)}">')
            for m in self.merges:
                out.append(f'<mergeCell ref="{m}"/>')
            out.append("</mergeCells>")
        if self.validations:
            out.append(f'<dataValidations count="{len(self.validations)}">')
            for sqref, f1 in self.validations:
                out.append(f'<dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="{sqref}"><formula1>{escape(f1)}</formula1></dataValidation>')
            out.append("</dataValidations>")
        out.append("</worksheet>")
        return "".join(out)

def styles_xml():
    out = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
           '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">']
    if NUMFMTS:
        out.append(f'<numFmts count="{len(NUMFMTS)}">')
        for code, fid in NUMFMTS.items():
            out.append(f'<numFmt numFmtId="{fid}" formatCode="{escape(code, {chr(34): "&quot;"})}"/>')
        out.append("</numFmts>")
    out.append(f'<fonts count="{len(FONTS)}">')
    for (name, size, bold, italic, color) in FONTS:
        s = f'<font><sz val="{size}"/>'
        if bold: s += "<b/>"
        if italic: s += "<i/>"
        if color: s += f'<color rgb="FF{color}"/>'
        s += f'<name val="{name}"/></font>'
        out.append(s)
    out.append("</fonts>")
    out.append(f'<fills count="{len(FILLS)}">')
    for f in FILLS:
        if f is None:
            out.append('<fill><patternFill patternType="none"/></fill>')
        elif f == "GRAY125":
            out.append('<fill><patternFill patternType="gray125"/></fill>')
        else:
            out.append(f'<fill><patternFill patternType="solid"><fgColor rgb="FF{f}"/><bgColor indexed="64"/></patternFill></fill>')
    out.append("</fills>")
    out.append('<borders count="2">')
    out.append("<border><left/><right/><top/><bottom/><diagonal/></border>")
    e = '<color rgb="FFB8C4CE"/>'
    out.append(f'<border><left style="thin">{e}</left><right style="thin">{e}</right><top style="thin">{e}</top><bottom style="thin">{e}</bottom><diagonal/></border>')
    out.append("</borders>")
    out.append('<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>')
    out.append(f'<cellXfs count="{len(XFS)}">')
    for (fo, fi, bo, nf, ha, wr, va) in XFS:
        attrs = f'numFmtId="{nf}" fontId="{fo}" fillId="{fi}" borderId="{bo}"'
        flags = []
        if nf: flags.append('applyNumberFormat="1"')
        if fo: flags.append('applyFont="1"')
        if fi: flags.append('applyFill="1"')
        if bo: flags.append('applyBorder="1"')
        if ha or wr or va:
            flags.append('applyAlignment="1"')
            a = "<alignment"
            if ha: a += f' horizontal="{ha}"'
            if va: a += f' vertical="{va}"'
            if wr: a += ' wrapText="1"'
            a += "/>"
            out.append(f"<xf {attrs} {' '.join(flags)}>{a}</xf>")
        else:
            out.append(f"<xf {attrs} {' '.join(flags)}/>")
    out.append("</cellXfs>")
    out.append('<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>')
    out.append("</styleSheet>")
    return "".join(out)

def save(sheets, path):
    ct = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
          '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">',
          '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
          '<Default Extension="xml" ContentType="application/xml"/>',
          '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
          '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>']
    for i in range(len(sheets)):
        ct.append(f'<Override PartName="/xl/worksheets/sheet{i+1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>')
    ct.append("</Types>")
    rels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
            "</Relationships>")
    wb = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
          '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
          'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">',
          "<sheets>"]
    wbrels = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
              '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">']
    for i, sh in enumerate(sheets, 1):
        wb.append(f'<sheet name="{escape(sh.name)}" sheetId="{i}" r:id="rId{i}"/>')
        wbrels.append(f'<Relationship Id="rId{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{i}.xml"/>')
    wb.append("</sheets>")
    wb.append('<calcPr calcId="171027" fullCalcOnLoad="1"/>')
    wb.append("</workbook>")
    wbrels.append(f'<Relationship Id="rId{len(sheets)+1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>')
    wbrels.append("</Relationships>")
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", "".join(ct))
        z.writestr("_rels/.rels", rels)
        z.writestr("xl/workbook.xml", "".join(wb))
        z.writestr("xl/_rels/workbook.xml.rels", "".join(wbrels))
        z.writestr("xl/styles.xml", styles_xml())
        for i, sh in enumerate(sheets, 1):
            z.writestr(f"xl/worksheets/sheet{i}.xml", sh.xml())

# ---------------- الأنماط ----------------
F_NORM = font_id()
F_BOLD = font_id(bold=True)
F_TITLE = font_id(size=15, bold=True, color="FFFFFF")
F_SUBT = font_id(size=10, bold=True, color="D9E6F2")
F_HDR = font_id(size=10, bold=True, color="FFFFFF")
F_BLUE = font_id(color="0000FF")
F_GREEN = font_id(color="008000")
F_BGREEN = font_id(bold=True, color="008000")
F_KPI = font_id(size=16, bold=True, color="1F4E5F")
F_KPI_S = font_id(size=9, bold=True, color="5B7A8C")
F_BAR = font_id(color="2E75B6")
F_BAR2 = font_id(color="C55A11")
F_ITAL = font_id(size=9, italic=True, color="666666")
F_SMALL = font_id(size=9)
F_SECT = font_id(size=11, bold=True, color="1F4E5F")
F_INS = font_id(size=10, color="333333")

NUM = '#,##0.00;(#,##0.00);"-"'
NUM0 = '#,##0;(#,##0);"-"'
PCT = "0.0%"
DEC2 = "0.00"
DATEF = "yyyy-mm-dd;@"

BAND = "F4F7FA"
S_TITLE = xf(F_TITLE, "1F4E5F", halign="center", valign="center")
S_SUBT = xf(F_SUBT, "2E5F75", halign="center", valign="center")
S_HDR = xf(F_HDR, "2E75B6", border=True, halign="center", valign="center", wrap=True)
S_NORM = xf(F_NORM)
S_BOLD = xf(F_BOLD)
S_SECT = xf(F_SECT, "DDEBF7", halign="right", valign="center")
S_INS = xf(F_INS, "FBFCFE", border=True, valign="center", wrap=True)

def rowpair(band):
    fill = BAND if band else None
    return (xf(F_NORM, fill, border=True),
            xf(F_NORM, fill, border=True, halign="center"),
            xf(F_NORM, fill, border=True, fmt=NUM))

S_TOT = xf(F_BOLD, "BDD7EE", border=True, fmt=NUM)
S_TOT_TXT = xf(F_BOLD, "BDD7EE", border=True)
S_TOT_PCT = xf(F_BOLD, "BDD7EE", border=True, fmt=PCT)
S_YEL_IN = xf(F_BLUE, "FFF2A8", border=True, fmt=NUM)
S_YEL_PCT = xf(F_BLUE, "FFF2A8", border=True, fmt=PCT)
S_YEL_TXT = xf(F_BLUE, "FFF2A8", border=True)
S_NUMB = xf(F_NORM, border=True, fmt=NUM)
S_NUM_BOLD = xf(F_BOLD, fmt=NUM)
S_PCTB = xf(F_NORM, border=True, fmt=PCT)
S_BLUEB = xf(F_BLUE, border=True)
S_BLUEB_NUM = xf(F_BLUE, border=True, fmt=NUM)
S_BLUEB_DATE = xf(F_BLUE, border=True, fmt=DATEF, halign="center")
S_GREEN_NUM = xf(F_GREEN, fmt=NUM)
S_GREEN_NUMB = xf(F_GREEN, border=True, fmt=NUM)
S_ITAL = xf(F_ITAL)
S_SMALL_W = xf(F_SMALL, border=True, wrap=True, valign="center")
S_KPI_LBL = xf(F_KPI_S, "EDF2F7", border=True, halign="center", valign="center", wrap=True)
S_KPI_VAL = xf(F_KPI, "EDF2F7", border=True, fmt=NUM0, halign="center", valign="center")
S_KPI_PCT = xf(F_KPI, "EDF2F7", border=True, fmt=PCT, halign="center", valign="center")
S_BAR = xf(F_BAR)
S_BAR2 = xf(F_BAR2)
S_STATUS = xf(F_BOLD, "E8F4E8", border=True, halign="center")

# ---------------- البيانات ----------------
JR_FIRST, JR_LAST = 4, 2003      # قيود بلا نهاية عمليًا
KS_N = 200                        # صفوف عرض كشف الحساب
COA = [
    (1100, "النقدية بالصندوق", "أصل"), (1200, "البنك", "أصل"), (1300, "مدينون", "أصل"),
    (2100, "دائنون", "خصم"), (2200, "قروض", "خصم"),
    (3100, "رأس المال - الشريك الأول", "حقوق ملكية"), (3200, "رأس المال - الشريك الثاني", "حقوق ملكية"),
    (3300, "مسحوبات شخصية - الشريك الأول", "حقوق ملكية"), (3400, "مسحوبات شخصية - الشريك الثاني", "حقوق ملكية"),
    (4110, "مبيعات ذهب", "إيراد"), (4120, "مبيعات فضة", "إيراد"), (4130, "مبيعات أسهم", "إيراد"),
    (4200, "عوائد توزيعات أرباح الأسهم", "إيراد"), (4300, "إيرادات أخرى", "إيراد"),
    (5110, "مشتريات ذهب", "مصروف"), (5120, "مشتريات فضة", "مصروف"), (5130, "مشتريات أسهم", "مصروف"),
    (5200, "عمولات وساطة", "مصروف"), (5300, "مصروفات بنكية", "مصروف"), (5400, "مصروفات عمومية وإدارية", "مصروف"),
]
CODE_ROW = {c[0]: i + 3 for i, c in enumerate(COA)}
coa_last = 2 + len(COA)
ENG = "أرصدة الأستاذ"
def bal(code):
    return f"'{ENG}'!$E${CODE_ROW[code]}"

sheets = []
def title(sh, text, span, subtitle=True):
    sh.set(1, 1, text, S_TITLE)
    sh.merges.append(f"A1:{colletter(span)}1")
    sh.rowheights[1] = 26
    if subtitle:
        sh.set(2, 1, "='لوحة التحكم'!$C$2&\"  —  \"&'لوحة التحكم'!$C$3", S_SUBT)
        sh.merges.append(f"A2:{colletter(span)}2")
        sh.rowheights[2] = 15

def headers(sh, row, cols, start=1):
    for j, h in enumerate(cols):
        sh.set(row, start + j, h, S_HDR)

# ============ 1) التعليمات ============
sh = Sheet("التعليمات", tab="808080"); sheets.append(sh)
title(sh, "نظام محاسبي متكامل — استثمارات الذهب والفضة والأسهم", 2, subtitle=False)
sh.widthlist([4, 115])
lines = [
    "اكتب اسم المنشأة والفترة في ورقة (لوحة التحكم) — تظهر تلقائيًا أعلى كل التقارير.",
    "أدخل عملياتك في ورقة (قيود اليومية) فقط — تتسع لـ 2000 سطر، وكل شيء بعدها يترحّل تلقائيًا.",
    "اختر رمز الحساب من القائمة المنسدلة، واسم الحساب يظهر تلقائيًا.",
    "مؤشر التوازن أعلى ورقة القيود يتحقق أن مجموع المدين = مجموع الدائن في كامل الدفتر.",
    "لعرض حركة حساب معيّن سطرًا سطرًا برصيد متحرك: افتح (كشف حساب الأستاذ) واختر الحساب من القائمة.",
    "في (محفظة الاستثمارات) حدّث: الكميات، تكاليف الشراء، الكميات المباعة، والسعر السوقي الحالي.",
    "تكلفة المتبقي في المحفظة تُستخدم تلقائيًا كبضاعة آخر المدة في القوائم المالية.",
    "في (توزيع الأرباح) عدّل نسبة الشريك الأول (الخلية الصفراء) والباقي يُحسب تلقائيًا.",
    "الخلايا الصفراء ذات الخط الأزرق = مدخلات يدوية. بقية الخلايا = صيغ تلقائية لا تعدّل عليها.",
    "القيود والأرقام الحالية أمثلة توضيحية — احذفها وأدخل بياناتك الفعلية.",
    "ألوان التبويبات: رمادي = تعليمات، أخضر = لوحة العرض والتقارير، أصفر = إدخال بيانات، أزرق = ترحيل تلقائي.",
]
for i, t in enumerate(lines, 3):
    sh.set(i, 1, "•", S_BOLD)
    sh.set(i, 2, t, S_NORM)
sh.set(len(lines) + 4, 2, "تسلسل الترحيل: قيود اليومية ← كشف حساب الأستاذ / أرصدة الأستاذ ← ميزان المراجعة ← القوائم المالية ← النسب المالية ← لوحة التحكم", S_BOLD)

# ============ مواقع مرجعية تُعرَّف لاحقًا ============
PF_TOT = 9
END_INV = f"'محفظة الاستثمارات'!$H${PF_TOT}"
MKT_VAL = f"'محفظة الاستثمارات'!$J${PF_TOT}"
UNREAL = f"'محفظة الاستثمارات'!$K${PF_TOT}"
FS = "'القوائم المالية'"
# صفوف قائمة الدخل (العمود B) وقائمة المركز المالي (العمود E) — تُحسب أدناه ويجب أن تطابق البناء
IS_SALES_R, IS_COGS_R, IS_GP_R, IS_OTH_R, IS_EXP_R, IS_NP_R = 8, 13, 15, 20, 26, 28
BS_TA_R, BS_TL_R, BS_TE_R, BS_TLE_R = 9, 14, 22, 24
IS_SALES = f"{FS}!$B${IS_SALES_R}"
IS_COGS = f"{FS}!$B${IS_COGS_R}"
IS_GP = f"{FS}!$B${IS_GP_R}"
IS_NP = f"{FS}!$B${IS_NP_R}"
BS_TA = f"{FS}!$E${BS_TA_R}"
BS_TL = f"{FS}!$E${BS_TL_R}"
BS_TE = f"{FS}!$E${BS_TE_R}"
CAP_TOT = f"(-{bal(3100)}-{bal(3200)})"
PS = "'توزيع الأرباح'"
PS_RATIO, PS_SHARE = 6, 7

# ============ 2) لوحة التحكم ============
sh = Sheet("لوحة التحكم", tab="2E9E5B"); sheets.append(sh)
title(sh, "لوحة التحكم — عرض الاستثمار", 8, subtitle=False)
sh.widthlist([21, 15, 21, 15, 21, 15, 21, 15])
sh.set(2, 1, "اسم المنشأة:", S_BOLD)
sh.set(2, 3, "شراكة الاستثمار في الذهب والفضة والأسهم", S_YEL_TXT)
sh.merges.append("C2:F2")
sh.set(3, 1, "الفترة:", S_BOLD)
sh.set(3, 3, "السنة المالية 2026", S_YEL_TXT)
kpis = [
    ("إجمالي رأس المال", f"={CAP_TOT}", S_KPI_VAL),
    ("صافي الربح", f"={IS_NP}", S_KPI_VAL),
    ("العائد على رأس المال", f"=IFERROR({IS_NP}/{CAP_TOT},0)", S_KPI_PCT),
    ("إجمالي الأصول", f"={BS_TA}", S_KPI_VAL),
    ("قيمة المحفظة السوقية", f"={MKT_VAL}", S_KPI_VAL),
    ("الربح غير المحقق", f"={UNREAL}", S_KPI_VAL),
    ("حصة الشريك الأول", f"={PS}!$B${PS_SHARE}", S_KPI_VAL),
    ("حصة الشريك الثاني", f"={PS}!$C${PS_SHARE}", S_KPI_VAL),
]
for i, (lab, f_, st) in enumerate(kpis):
    row = 5 if i < 4 else 8
    col = 1 + (i % 4) * 2
    sh.set(row, col, lab, S_KPI_LBL)
    sh.merges.append(f"{colletter(col)}{row}:{colletter(col+1)}{row}")
    sh.set(row + 1, col, f_, st)
    sh.merges.append(f"{colletter(col)}{row+1}:{colletter(col+1)}{row+1}")
    sh.rowheights[row + 1] = 24
sh.rowheights[5] = 16
sh.rowheights[8] = 16

sh.set(11, 1, "تحليل ذكي تلقائي", S_SECT)
sh.merges.append("A11:H11")
ins = [
    f'=IFERROR("أفضل أصل في المحفظة حاليًا: "&INDEX(\'محفظة الاستثمارات\'!$A$3:$A$8,MATCH(MAX(\'محفظة الاستثمارات\'!$K$3:$K$8),\'محفظة الاستثمارات\'!$K$3:$K$8,0))&" بربح غير محقق "&TEXT(MAX(\'محفظة الاستثمارات\'!$K$3:$K$8),"#,##0")&" وبنسبة "&TEXT(INDEX(\'محفظة الاستثمارات\'!$L$3:$L$8,MATCH(MAX(\'محفظة الاستثمارات\'!$K$3:$K$8),\'محفظة الاستثمارات\'!$K$3:$K$8,0)),"0.0%"),"أدخل بيانات المحفظة لعرض التحليل")',
    f'=IF(IFERROR({IS_NP}/{CAP_TOT},0)>=0.2,"العائد على رأس المال "&TEXT(IFERROR({IS_NP}/{CAP_TOT},0),"0.0%")&" — أداء ممتاز، حجة قوية أمام المستثمر",IF(IFERROR({IS_NP}/{CAP_TOT},0)>=0.08,"العائد على رأس المال "&TEXT(IFERROR({IS_NP}/{CAP_TOT},0),"0.0%")&" — أداء جيد وقابل للنمو",IF(IFERROR({IS_NP}/{CAP_TOT},0)>0,"العائد على رأس المال "&TEXT(IFERROR({IS_NP}/{CAP_TOT},0),"0.0%")&" — إيجابي لكن يحتاج تحسين هوامش الربح","لا يوجد ربح بعد — راجع التكاليف والعمولات")))',
    f'=IF(AND({IS_NP}>0,({bal(3300)}+{bal(3400)})>0.5*{IS_NP}),"تنبيه: المسحوبات الشخصية ("&TEXT({bal(3300)}+{bal(3400)},"#,##0")&") تجاوزت نصف صافي الربح — تقليلها يسرّع نمو رأس المال","المسحوبات الشخصية ضمن الحد الآمن ("&TEXT({bal(3300)}+{bal(3400)},"#,##0")&")")',
    f'=IF({UNREAL}>0,"لو بيعت المحفظة بأسعار السوق اليوم يُضاف ربح إضافي قدره "&TEXT({UNREAL},"#,##0")&" فوق صافي الربح المحقق","القيمة السوقية للمحفظة حاليًا عند التكلفة أو أقل — لا أرباح غير محققة")',
    f'="السيولة النقدية (صندوق + بنك) تمثل "&TEXT(IFERROR(({bal(1100)}+{bal(1200)})/{BS_TA},0),"0.0%")&" من إجمالي الأصول"',
]
for i, f_ in enumerate(ins):
    r = 12 + i
    sh.set(r, 1, f_, S_INS)
    sh.merges.append(f"A{r}:H{r}")
    sh.rowheights[r] = 18

sh.set(18, 1, "توزيع المحفظة حسب القيمة السوقية", S_SECT)
sh.merges.append("A18:D18")
sh.set(18, 5, "الإيرادات مقابل المصروفات", S_SECT)
sh.merges.append("E18:H18")
for i in range(4):  # أصول المحفظة صفوف 3..6
    pr = 3 + i
    r = 19 + i
    sh.set(r, 1, f"='محفظة الاستثمارات'!$A${pr}", S_NORM)
    sh.set(r, 2, f"='محفظة الاستثمارات'!$J${pr}", S_NUM_BOLD)
    sh.set(r, 3, f"=IFERROR(REPT(\"█\",ROUND(24*'محفظة الاستثمارات'!$J${pr}/MAX('محفظة الاستثمارات'!$J$3:$J$8),0)),\"\")", S_BAR)
    sh.merges.append(f"C{r}:D{r}")
rev_exp = [
    ("إجمالي المبيعات", IS_SALES, S_BAR),
    ("إيرادات أخرى وعوائد", f"{FS}!$B${IS_OTH_R}", S_BAR),
    ("تكلفة المبيعات", IS_COGS, S_BAR2),
    ("المصروفات التشغيلية", f"{FS}!$B${IS_EXP_R}", S_BAR2),
]
for i, (lab, ref, st) in enumerate(rev_exp):
    r = 19 + i
    sh.set(r, 5, lab, S_NORM)
    sh.set(r, 6, f"={ref}", S_NUM_BOLD)
    sh.set(r, 7, f"=IFERROR(REPT(\"█\",ROUND(24*{ref}/MAX({IS_SALES},{FS}!$B${IS_OTH_R},{IS_COGS},{FS}!$B${IS_EXP_R}),0)),\"\")", st)
    sh.merges.append(f"G{r}:H{r}")

sh.set(25, 1, "حالة النظام", S_SECT)
sh.merges.append("A25:H25")
sh.set(26, 1, "توازن القيود:", S_BOLD)
sh.set(26, 2, "='قيود اليومية'!$E$2", S_STATUS)
sh.merges.append("B26:C26")
sh.set(26, 5, "ميزان المراجعة:", S_BOLD)
sh.set(26, 6, "='ميزان المراجعة'!$C$25", S_STATUS)
sh.merges.append("F26:G26")
sh.set(27, 1, "المركز المالي:", S_BOLD)
sh.set(27, 2, f"={FS}!$E${BS_TLE_R+1}", S_STATUS)
sh.merges.append("B27:C27")
sh.set(27, 5, "نسبة التوزيع:", S_BOLD)
sh.set(27, 6, f'=TEXT({PS}!$B${PS_RATIO},"0%")&" / "&TEXT({PS}!$C${PS_RATIO},"0%")', S_STATUS)
sh.merges.append("F27:G27")

# ============ 3) قيود اليومية ============
sh = Sheet("قيود اليومية", tab="F2C744"); sheets.append(sh)
title(sh, "قيود اليومية", 7, subtitle=False)
sh.set(2, 4, "حالة التوازن:", S_BOLD)
sh.set(2, 5, f'=IF(ROUND(SUM(F{JR_FIRST}:F{JR_LAST}),2)=ROUND(SUM(G{JR_FIRST}:G{JR_LAST}),2),"القيود متوازنة ✓","القيود غير متوازنة ✗")', S_BOLD)
sh.set(2, 6, f"=SUM(F{JR_FIRST}:F{JR_LAST})", S_NUM_BOLD)
sh.set(2, 7, f"=SUM(G{JR_FIRST}:G{JR_LAST})", S_NUM_BOLD)
headers(sh, 3, ["رقم القيد", "التاريخ", "رمز الحساب", "اسم الحساب", "البيان", "مدين", "دائن"])
sample = [
    (1, "2026-01-01", 1200, "إيداع رأس المال - الشريك الأول", 50000, ""),
    (1, "2026-01-01", 1200, "إيداع رأس المال - الشريك الثاني", 50000, ""),
    (1, "2026-01-01", 3100, "رأس المال - الشريك الأول", "", 50000),
    (1, "2026-01-01", 3200, "رأس المال - الشريك الثاني", "", 50000),
    (2, "2026-01-10", 5110, "شراء 100 جرام ذهب", 30000, ""),
    (2, "2026-01-10", 1200, "سداد قيمة شراء الذهب", "", 30000),
    (3, "2026-01-15", 5130, "شراء 200 سهم", 20000, ""),
    (3, "2026-01-15", 1200, "سداد قيمة شراء الأسهم", "", 20000),
    (4, "2026-02-05", 1200, "بيع 40 جرام ذهب", 15000, ""),
    (4, "2026-02-05", 4110, "مبيعات ذهب", "", 15000),
    (5, "2026-02-20", 1200, "توزيعات أرباح أسهم مستلمة", 800, ""),
    (5, "2026-02-20", 4200, "عوائد توزيعات", "", 800),
    (6, "2026-02-20", 5200, "عمولة وساطة", 200, ""),
    (6, "2026-02-20", 1200, "سداد عمولة الوساطة", "", 200),
    (7, "2026-03-01", 3300, "مسحوبات الشريك الأول", 1000, ""),
    (7, "2026-03-01", 1200, "صرف مسحوبات", "", 1000),
]
for r in range(JR_FIRST, JR_LAST + 1):
    i = r - JR_FIRST
    row = sample[i] if i < len(sample) else None
    sh.set(r, 1, row[0] if row else "", S_BLUEB)
    sh.set(r, 2, row[1] if row else "", S_BLUEB_DATE)
    sh.set(r, 3, row[2] if row else "", S_BLUEB)
    sh.set(r, 4, f'=IFERROR(INDEX(\'دليل الحسابات\'!$B$3:$B${coa_last},MATCH(C{r},\'دليل الحسابات\'!$A$3:$A${coa_last},0)),"")', xf(F_NORM, border=True))
    sh.set(r, 5, row[3] if row else "", S_BLUEB)
    sh.set(r, 6, row[4] if row and row[4] != "" else "", S_BLUEB_NUM)
    sh.set(r, 7, row[5] if row and row[5] != "" else "", S_BLUEB_NUM)
sh.validations.append((f"C{JR_FIRST}:C{JR_LAST}", f"'دليل الحسابات'!$A$3:$A${coa_last}"))
sh.widthlist([10, 12, 12, 30, 34, 14, 14])
sh.freeze = "A4"

# ============ 4) كشف حساب الأستاذ ============
sh = Sheet("كشف حساب الأستاذ", tab="2E75B6"); sheets.append(sh)
title(sh, "كشف حساب الأستاذ — حركة الحساب بالتفصيل وبرصيد متحرك", 7, subtitle=False)
sh.set(2, 1, "اختر الحساب:", S_BOLD)
sh.set(2, 2, 1200, S_YEL_TXT)
sh.set(2, 3, f'=IFERROR(INDEX(\'دليل الحسابات\'!$B$3:$B${coa_last},MATCH($B$2,\'دليل الحسابات\'!$A$3:$A${coa_last},0)),"اختر رمز حساب")', xf(F_BOLD, "DDEBF7", border=True))
sh.merges.append("C2:E2")
sh.validations.append(("B2", f"'دليل الحسابات'!$A$3:$A${coa_last}"))
sh.set(3, 1, "إجمالي مدين:", S_BOLD)
sh.set(3, 2, f"=SUMIFS('قيود اليومية'!$F${JR_FIRST}:$F${JR_LAST},'قيود اليومية'!$C${JR_FIRST}:$C${JR_LAST},$B$2)", S_NUM_BOLD)
sh.set(3, 3, "إجمالي دائن:", S_BOLD)
sh.set(3, 4, f"=SUMIFS('قيود اليومية'!$G${JR_FIRST}:$G${JR_LAST},'قيود اليومية'!$C${JR_FIRST}:$C${JR_LAST},$B$2)", S_NUM_BOLD)
sh.set(3, 5, "الرصيد النهائي:", S_BOLD)
sh.set(3, 6, "=B3-D3", xf(F_BOLD, "BDD7EE", border=True, fmt=NUM))
headers(sh, 5, ["م", "التاريخ", "رقم القيد", "البيان", "مدين", "دائن", "الرصيد المتحرك"])
# أعمدة مساعدة: AA بمحاذاة صفوف القيود، AB أرقام الصفوف المطابقة بالترتيب
for jr in range(JR_FIRST, JR_LAST + 1):
    sh.set(jr, 27, f"=IF('قيود اليومية'!$C{jr}=$B$2,{jr},\"\")")
KS_FIRST = 6
for k in range(1, KS_N + 1):
    r = KS_FIRST + k - 1
    band = (k % 2 == 0)
    sA, sC, sN = rowpair(band)
    sh.set(r, 28, f"=IFERROR(SMALL($AA${JR_FIRST}:$AA${JR_LAST},{k}),\"\")")
    sh.set(r, 1, f"=IF($AB{r}=\"\",\"\",{k})", sC)
    sh.set(r, 2, f"=IF($AB{r}=\"\",\"\",INDEX('قيود اليومية'!$B$1:$B${JR_LAST},$AB{r}))", sC)
    sh.set(r, 3, f"=IF($AB{r}=\"\",\"\",INDEX('قيود اليومية'!$A$1:$A${JR_LAST},$AB{r}))", sC)
    sh.set(r, 4, f"=IF($AB{r}=\"\",\"\",INDEX('قيود اليومية'!$E$1:$E${JR_LAST},$AB{r}))", sA)
    sh.set(r, 5, f"=IF($AB{r}=\"\",\"\",N(INDEX('قيود اليومية'!$F$1:$F${JR_LAST},$AB{r})))", sN)
    sh.set(r, 6, f"=IF($AB{r}=\"\",\"\",N(INDEX('قيود اليومية'!$G$1:$G${JR_LAST},$AB{r})))", sN)
    sh.set(r, 7, f"=IF($AB{r}=\"\",\"\",N(G{r-1})+N(E{r})-N(F{r}))", sN)
sh.widthlist([6, 12, 10, 40, 14, 14, 16])
sh.colspecs.append((27, 28, 4, True))  # إخفاء الأعمدة المساعدة
sh.freeze = "A6"

# ============ 5) ميزان المراجعة ============
sh = Sheet("ميزان المراجعة", tab="2E75B6"); sheets.append(sh)
title(sh, "ميزان المراجعة بالأرصدة", 4)
headers(sh, 3, ["رمز الحساب", "اسم الحساب", "رصيد مدين", "رصيد دائن"])
for i, (code, name, typ) in enumerate(COA, 4):
    lr = CODE_ROW[code]
    sA, sC, sN = rowpair(i % 2 == 0)
    sh.set(i, 1, code, sC)
    sh.set(i, 2, name, sA)
    sh.set(i, 3, f"=IF('{ENG}'!E{lr}>0,'{ENG}'!E{lr},0)", sN)
    sh.set(i, 4, f"=IF('{ENG}'!E{lr}<0,-'{ENG}'!E{lr},0)", sN)
tb_last = 3 + len(COA)   # 23
tbr = tb_last + 1        # 24... مع صفي عنوان -> 25
tbr = tb_last + 1
sh.set(tbr, 2, "الإجمالي", S_TOT_TXT)
sh.set(tbr, 3, f"=SUM(C4:C{tb_last})", S_TOT)
sh.set(tbr, 4, f"=SUM(D4:D{tb_last})", S_TOT)
sh.set(tbr + 1, 2, "حالة الميزان:", S_BOLD)
sh.set(tbr + 1, 3, f'=IF(ROUND(C{tbr},2)=ROUND(D{tbr},2),"الميزان متوازن ✓","الميزان غير متوازن ✗")', S_BOLD)
sh.widthlist([12, 34, 16, 16])
TB_STATUS_ROW = tbr + 1  # يجب أن يطابق مرجع لوحة التحكم C26

# ============ 6) القوائم المالية (صفحة واحدة) ============
sh = Sheet("القوائم المالية", tab="2E9E5B"); sheets.append(sh)
title(sh, "القوائم المالية — قائمة الدخل وقائمة المركز المالي", 5)
sh.widthlist([40, 16, 3, 40, 16])
def srow(sh, r, label, formula, colL=1, tot=False, green=False, yel=False):
    st_l = S_TOT_TXT if tot else S_NORM
    st_v = S_TOT if tot else (xf(F_BOLD, "FFF2A8", fmt=NUM) if yel else (S_GREEN_NUM if green else xf(F_NORM, fmt=NUM)))
    sh.set(r, colL, label, st_l)
    sh.set(r, colL + 1, formula, st_v)
# ---- قائمة الدخل (A:B) ----
sh.set(3, 1, "قائمة الدخل", xf(F_SECT, "DDEBF7", halign="center")); sh.merges.append("A3:B3")
sh.set(4, 1, "الإيرادات", S_SECT)
r = 5
srow(sh, r, "مبيعات ذهب", f"=-{bal(4110)}"); r += 1
srow(sh, r, "مبيعات فضة", f"=-{bal(4120)}"); r += 1
srow(sh, r, "مبيعات أسهم", f"=-{bal(4130)}"); r += 1
assert r == IS_SALES_R
srow(sh, r, "إجمالي المبيعات", f"=SUM(B5:B7)", tot=True); r += 2
sh.set(r, 1, "تكلفة المبيعات", S_SECT); r += 1
srow(sh, r, "إجمالي المشتريات", f"={bal(5110)}+{bal(5120)}+{bal(5130)}"); r += 1
srow(sh, r, "يُطرح: بضاعة آخر المدة (من المحفظة)", f"=-{END_INV}", green=True); r += 1
assert r == IS_COGS_R
srow(sh, r, "تكلفة المبيعات", f"=B{r-2}+B{r-1}", tot=True); r += 2
assert r == IS_GP_R
srow(sh, r, "مجمل الربح", f"=B{IS_SALES_R}-B{IS_COGS_R}", tot=True); r += 2
sh.set(r, 1, "إيرادات أخرى", S_SECT); r += 1
srow(sh, r, "عوائد توزيعات أرباح الأسهم", f"=-{bal(4200)}"); r += 1
srow(sh, r, "إيرادات أخرى", f"=-{bal(4300)}"); r += 1
assert r == IS_OTH_R
srow(sh, r, "إجمالي الإيرادات الأخرى", f"=SUM(B{r-2}:B{r-1})", tot=True); r += 2
sh.set(r, 1, "المصروفات التشغيلية", S_SECT); r += 1
srow(sh, r, "عمولات وساطة", f"={bal(5200)}"); r += 1
srow(sh, r, "مصروفات بنكية", f"={bal(5300)}"); r += 1
srow(sh, r, "مصروفات عمومية وإدارية", f"={bal(5400)}"); r += 1
assert r == IS_EXP_R
srow(sh, r, "إجمالي المصروفات", f"=SUM(B{r-3}:B{r-1})", tot=True); r += 2
assert r == IS_NP_R
srow(sh, r, "صافي الربح (الخسارة)", f"=B{IS_GP_R}+B{IS_OTH_R}-B{IS_EXP_R}", yel=True)
# ---- قائمة المركز المالي (D:E) ----
sh.set(3, 4, "قائمة المركز المالي", xf(F_SECT, "DDEBF7", halign="center")); sh.merges.append("D3:E3")
sh.set(4, 4, "الأصول", S_SECT)
r = 5
srow(sh, r, "النقدية بالصندوق", f"={bal(1100)}", colL=4); r += 1
srow(sh, r, "البنك", f"={bal(1200)}", colL=4); r += 1
srow(sh, r, "مدينون", f"={bal(1300)}", colL=4); r += 1
srow(sh, r, "الاستثمارات بالتكلفة (من المحفظة)", f"={END_INV}", colL=4, green=True); r += 1
assert r == BS_TA_R
srow(sh, r, "إجمالي الأصول", f"=SUM(E5:E8)", colL=4, tot=True); r += 2
sh.set(r, 4, "الخصوم", S_SECT); r += 1
srow(sh, r, "دائنون", f"=-{bal(2100)}", colL=4); r += 1
srow(sh, r, "قروض", f"=-{bal(2200)}", colL=4); r += 1
assert r == BS_TL_R
srow(sh, r, "إجمالي الخصوم", f"=SUM(E{r-2}:E{r-1})", colL=4, tot=True); r += 2
sh.set(r, 4, "حقوق الملكية", S_SECT); r += 1
srow(sh, r, "رأس المال - الشريك الأول", f"=-{bal(3100)}", colL=4); r += 1
srow(sh, r, "رأس المال - الشريك الثاني", f"=-{bal(3200)}", colL=4); r += 1
srow(sh, r, "يُطرح: مسحوبات الشريك الأول", f"=-{bal(3300)}", colL=4); r += 1
srow(sh, r, "يُطرح: مسحوبات الشريك الثاني", f"=-{bal(3400)}", colL=4); r += 1
srow(sh, r, "صافي ربح الفترة (من قائمة الدخل)", f"=B{IS_NP_R}", colL=4, green=True); r += 1
assert r == BS_TE_R
srow(sh, r, "إجمالي حقوق الملكية", f"=SUM(E{r-5}:E{r-1})", colL=4, tot=True); r += 2
assert r == BS_TLE_R
srow(sh, r, "إجمالي الخصوم وحقوق الملكية", f"=E{BS_TL_R}+E{BS_TE_R}", colL=4, tot=True); r += 1
sh.set(r, 4, "التحقق (الأصول = الخصوم + الحقوق):", S_BOLD)
sh.set(r, 5, f'=IF(ROUND(E{BS_TA_R},2)=ROUND(E{BS_TLE_R},2),"متوازنة ✓","غير متوازنة ✗")', S_BOLD)

# ============ 7) محفظة الاستثمارات ============
sh = Sheet("محفظة الاستثمارات", tab="F2C744"); sheets.append(sh)
title(sh, "محفظة الاستثمارات (ذهب - فضة - أسهم)", 12, subtitle=False)
headers(sh, 2, ["الأصل", "الوحدة", "الكمية المشتراة", "تكلفة الوحدة", "إجمالي التكلفة",
                "الكمية المباعة", "الكمية المتبقية", "تكلفة المتبقي", "السعر السوقي الحالي",
                "القيمة السوقية", "الربح/الخسارة غير المحققة", "نسبة العائد غير المحقق"])
pf = [("ذهب", "جرام", 100, 300, 40, 320),
      ("فضة", "جرام", 0, 0, 0, 0),
      ("أسهم - شركة (أ)", "سهم", 200, 100, 0, 105),
      ("أسهم - شركة (ب)", "سهم", 0, 0, 0, 0),
      ("", "", "", "", "", ""), ("", "", "", "", "", "")]
PF_FIRST = 3
for i, (asset, unit, qty, cost, sold, price) in enumerate(pf):
    r = PF_FIRST + i
    sh.set(r, 1, asset, S_BLUEB)
    sh.set(r, 2, unit, S_BLUEB)
    sh.set(r, 3, qty if asset else "", S_YEL_IN)
    sh.set(r, 4, cost if asset else "", S_YEL_IN)
    sh.set(r, 5, f"=C{r}*D{r}", S_NUMB)
    sh.set(r, 6, sold if asset else "", S_YEL_IN)
    sh.set(r, 7, f"=C{r}-F{r}", S_NUMB)
    sh.set(r, 8, f"=G{r}*D{r}", S_NUMB)
    sh.set(r, 9, price if asset else "", S_YEL_IN)
    sh.set(r, 10, f"=G{r}*I{r}", S_NUMB)
    sh.set(r, 11, f"=J{r}-H{r}", S_NUMB)
    sh.set(r, 12, f"=IFERROR(K{r}/H{r},0)", S_PCTB)
PF_LAST = PF_FIRST + len(pf) - 1
assert PF_TOT == PF_LAST + 1
sh.set(PF_TOT, 1, "الإجمالي", S_TOT_TXT)
for col in (5, 8, 10, 11):
    L = colletter(col)
    sh.set(PF_TOT, col, f"=SUM({L}{PF_FIRST}:{L}{PF_LAST})", S_TOT)
sh.set(PF_TOT, 12, f"=IFERROR(K{PF_TOT}/H{PF_TOT},0)", S_TOT_PCT)
sh.set(PF_TOT + 2, 1, "ملاحظة: تكلفة المتبقي (الإجمالي) تُرحَّل تلقائيًا كبضاعة آخر المدة إلى القوائم المالية. الخلايا الصفراء مدخلات يدوية، والأرقام الحالية أمثلة توضيحية.", S_ITAL)
sh.widthlist([16, 8, 14, 12, 14, 13, 13, 14, 16, 14, 20, 18])

# ============ 8) توزيع الأرباح ============
sh = Sheet("توزيع الأرباح", tab="2E9E5B"); sheets.append(sh)
title(sh, "توزيع الأرباح بين الشركاء", 4)
sh.widthlist([34, 20, 20, 20])
sh.set(3, 1, "صافي ربح الفترة (من القوائم المالية)", S_BOLD)
sh.set(3, 2, f"={IS_NP}", xf(F_BGREEN, fmt=NUM))
headers(sh, 5, ["البند", "الشريك الأول", "الشريك الثاني", "الإجمالي"])
RATIO, SHARE, DRW, DUE = PS_RATIO, PS_SHARE, 8, 9
sh.set(RATIO, 1, "نسبة المشاركة في الربح", rowpair(False)[0])
sh.set(RATIO, 2, 0.5, S_YEL_PCT)
sh.set(RATIO, 3, f"=1-B{RATIO}", S_PCTB)
sh.set(RATIO, 4, f"=B{RATIO}+C{RATIO}", S_PCTB)
sh.set(SHARE, 1, "حصة الشريك من صافي الربح", rowpair(True)[0])
sh.set(SHARE, 2, f"=$B$3*B{RATIO}", S_NUMB)
sh.set(SHARE, 3, f"=$B$3*C{RATIO}", S_NUMB)
sh.set(SHARE, 4, f"=B{SHARE}+C{SHARE}", S_NUMB)
sh.set(DRW, 1, "يُطرح: المسحوبات الشخصية", rowpair(False)[0])
sh.set(DRW, 2, f"={bal(3300)}", S_GREEN_NUMB)
sh.set(DRW, 3, f"={bal(3400)}", S_GREEN_NUMB)
sh.set(DRW, 4, f"=B{DRW}+C{DRW}", S_NUMB)
sh.set(DUE, 1, "صافي المستحق للشريك", S_TOT_TXT)
for col in ("B", "C", "D"):
    sh.set(DUE, ord(col) - 64, f"={col}{SHARE}-{col}{DRW}", S_TOT)
sh.set(11, 1, "عدّل نسبة الشريك الأول في الخلية الصفراء، ونسبة الشريك الثاني والحصص تُحسب تلقائيًا (الاتفاق الحالي: مناصفة 50/50).", S_ITAL)

# ============ 9) النسب المالية ============
sh = Sheet("النسب المالية", tab="2E9E5B"); sheets.append(sh)
title(sh, "تحليل النسب المالية", 3)
sh.widthlist([36, 14, 64])
headers(sh, 3, ["النسبة", "القيمة", "الدلالة"])
S_RVAL_PCT = xf(F_BOLD, border=True, fmt=PCT, halign="center")
S_RVAL_DEC = xf(F_BOLD, border=True, fmt=DEC2, halign="center")
ratios = [
    ("نسبة مجمل الربح", f"=IFERROR({IS_GP}/{IS_SALES},0)", S_RVAL_PCT, "ربحية النشاط الأساسي: مجمل الربح ÷ المبيعات"),
    ("نسبة صافي الربح", f"=IFERROR({IS_NP}/{IS_SALES},0)", S_RVAL_PCT, "الربحية النهائية بعد كل المصروفات: صافي الربح ÷ المبيعات"),
    ("العائد على رأس المال المستثمر", f"=IFERROR({IS_NP}/{CAP_TOT},0)", S_RVAL_PCT, "أهم رقم للمستثمر: صافي الربح ÷ إجمالي رأس المال"),
    ("العائد على الأصول", f"=IFERROR({IS_NP}/{BS_TA},0)", S_RVAL_PCT, "كفاءة استخدام الأصول: صافي الربح ÷ إجمالي الأصول"),
    ("نسبة التداول", f"=IFERROR({BS_TA}/{BS_TL},0)", S_RVAL_DEC, "قدرة السداد: إجمالي الأصول ÷ إجمالي الخصوم (0 = لا توجد خصوم)"),
    ("معدل دوران الاستثمارات", f"=IFERROR({IS_COGS}/{END_INV},0)", S_RVAL_DEC, "سرعة تدوير المحفظة: تكلفة المبيعات ÷ الاستثمارات المتبقية"),
    ("العائد غير المحقق للمحفظة", f"=IFERROR({UNREAL}/{END_INV},0)", S_RVAL_PCT, "أرباح السوق غير المحققة ÷ تكلفة الاستثمارات المتبقية"),
    ("نسبة المسحوبات إلى صافي الربح", f"=IFERROR(({bal(3300)}+{bal(3400)})/{IS_NP},0)", S_RVAL_PCT, "كم يُسحب من الربح: كلما قلّت زاد نمو رأس المال"),
    ("نسبة حقوق الملكية إلى الأصول", f"=IFERROR({BS_TE}/{BS_TA},0)", S_RVAL_PCT, "متانة التمويل الذاتي: حقوق الملكية ÷ إجمالي الأصول"),
]
for i, (name, f_, st, note) in enumerate(ratios, 4):
    sA, _, _ = rowpair(i % 2 == 0)
    sh.set(i, 1, name, sA)
    sh.set(i, 2, f_, st)
    sh.set(i, 3, note, S_SMALL_W)

# ============ 10) دليل الحسابات ============
sh = Sheet("دليل الحسابات", tab="F2C744"); sheets.append(sh)
title(sh, "دليل الحسابات", 3, subtitle=False)
headers(sh, 2, ["رمز الحساب", "اسم الحساب", "نوع الحساب"])
for i, (code, name, typ) in enumerate(COA, 3):
    sA, sC, _ = rowpair(i % 2 == 0)
    sh.set(i, 1, code, sC)
    sh.set(i, 2, name, sA)
    sh.set(i, 3, typ, sC)
sh.widthlist([12, 34, 14])

# ============ 11) أرصدة الأستاذ (المحرك) ============
sh = Sheet(ENG, tab="8FAADC"); sheets.append(sh)
title(sh, "أرصدة الأستاذ (المحرك الحسابي — لا تعدّل عليه)", 6, subtitle=False)
headers(sh, 2, ["رمز الحساب", "اسم الحساب", "إجمالي مدين", "إجمالي دائن", "الرصيد (مدين + / دائن -)", "نوع الحساب"])
JC = f"'قيود اليومية'!$C${JR_FIRST}:$C${JR_LAST}"
JD = f"'قيود اليومية'!$F${JR_FIRST}:$F${JR_LAST}"
JCr = f"'قيود اليومية'!$G${JR_FIRST}:$G${JR_LAST}"
for i, (code, name, typ) in enumerate(COA, 3):
    sA, sC, sN = rowpair(i % 2 == 0)
    sh.set(i, 1, code, sC)
    sh.set(i, 2, name, sA)
    sh.set(i, 3, f"=SUMIFS({JD},{JC},A{i})", sN)
    sh.set(i, 4, f"=SUMIFS({JCr},{JC},A{i})", sN)
    sh.set(i, 5, f"=C{i}-D{i}", sN)
    sh.set(i, 6, typ, sC)
led_last = 2 + len(COA)
tr = led_last + 1
sh.set(tr, 2, "الإجمالي", S_TOT_TXT)
sh.set(tr, 3, f"=SUM(C3:C{led_last})", S_TOT)
sh.set(tr, 4, f"=SUM(D3:D{led_last})", S_TOT)
sh.widthlist([12, 34, 16, 16, 20, 14])

save(sheets, OUT)
print("saved", OUT)
import xml.dom.minidom, zipfile as zf
with zf.ZipFile(OUT) as z:
    for n in z.namelist():
        try:
            xml.dom.minidom.parseString(z.read(n))
        except Exception as ex:
            print("XML ERROR in", n, ex)
            raise
print("xml ok:", len(sheets), "sheets")
assert TB_STATUS_ROW == 25, TB_STATUS_ROW
