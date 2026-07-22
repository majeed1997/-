# -*- coding: utf-8 -*-
"""مولّد xlsx بالمكتبات الأساسية فقط: نظام محاسبي متكامل للاستثمارات."""
import zipfile, re
from xml.sax.saxutils import escape

OUT = "/tmp/claude-0/-home-user--/e87e47d2-6f77-5265-b93e-3bb71be3b9ed/scratchpad/النظام_المحاسبي_للاستثمارات.xlsx"

# ---------------- محرك xlsx مصغّر ----------------
FONTS = []   # (name, size, bold, italic, color)
FILLS = [None, "GRAY125"]  # fill 0/1 محجوزة
BORDERS = [None, "thin"]
NUMFMTS = {}  # code -> id (>=164)
XFS = []      # (fontId, fillId, borderId, numFmtId, halign, wrap)
_xf_cache = {}

def font_id(name="Arial", size=10, bold=False, italic=False, color=None):
    key = (name, size, bold, italic, color)
    for i, f in enumerate(FONTS):
        if f == key:
            return i
    FONTS.append(key)
    return len(FONTS) - 1

def fill_id(rgb):
    if rgb is None:
        return 0
    for i, f in enumerate(FILLS):
        if f == rgb:
            return i
    FILLS.append(rgb)
    return len(FILLS) - 1

def numfmt_id(code):
    if code is None:
        return 0
    if code in NUMFMTS:
        return NUMFMTS[code]
    NUMFMTS[code] = 164 + len(NUMFMTS)
    return NUMFMTS[code]

def xf(font=0, fill=None, border=False, fmt=None, halign=None, wrap=False, valign=None):
    key = (font, fill_id(fill), 1 if border else 0, numfmt_id(fmt), halign, wrap, valign)
    if key in _xf_cache:
        return _xf_cache[key]
    XFS.append(key)
    _xf_cache[key] = len(XFS) - 1
    return _xf_cache[key]

def colletter(n):  # 1-based
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s

class Sheet:
    def __init__(self, name):
        self.name = name
        self.cells = {}      # (row,col) -> (kind, value, style)
        self.widths = []     # قائمة عروض الأعمدة
        self.merges = []
        self.validations = []  # (sqref, formula1)
        self.freeze = None   # "A4"
        self.rowheights = {}

    def set(self, row, col, value, style=0):
        if isinstance(value, str) and value.startswith("="):
            kind = "f"
            value = value[1:]
        elif isinstance(value, (int, float)) and not isinstance(value, bool):
            kind = "n"
        elif value is None or value == "":
            kind = "e"
        else:
            kind = "s"
        self.cells[(row, col)] = (kind, value, style)

    def xml(self):
        out = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>']
        out.append('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">')
        pane = ""
        if self.freeze:
            m = re.fullmatch(r"([A-Z]+)([0-9]+)", self.freeze)
            x = sum((ord(c) - 64) * 26 ** i for i, c in enumerate(reversed(m.group(1)))) - 1
            y = int(m.group(2)) - 1
            pane = f'<pane xSplit="{x}" ySplit="{y}" topLeftCell="{self.freeze}" state="frozen"/>' if x else \
                   f'<pane ySplit="{y}" topLeftCell="{self.freeze}" state="frozen"/>'
        out.append(f'<sheetViews><sheetView rightToLeft="1" workbookViewId="0">{pane}</sheetView></sheetViews>')
        if self.widths:
            out.append("<cols>")
            for i, w in enumerate(self.widths, 1):
                out.append(f'<col min="{i}" max="{i}" width="{w}" customWidth="1"/>')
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
    out.append(f'<borders count="{len(BORDERS)}">')
    out.append("<border><left/><right/><top/><bottom/><diagonal/></border>")
    e = '<color rgb="FF999999"/>'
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
        aln = ""
        if ha or wr or va:
            flags.append('applyAlignment="1"')
            a = "<alignment"
            if ha: a += f' horizontal="{ha}"'
            if va: a += f' vertical="{va}"'
            if wr: a += ' wrapText="1"'
            a += "/>"
            aln = a
            out.append(f"<xf {attrs} {' '.join(flags)}>{aln}</xf>")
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
F_TITLE = font_id(size=14, bold=True, color="FFFFFF")
F_HDR = font_id(size=11, bold=True, color="FFFFFF")
F_BLUE = font_id(color="0000FF")
F_GREEN = font_id(color="008000")
F_BGREEN = font_id(bold=True, color="008000")
F_DARK = font_id(size=12, bold=True, color="1F4E5F")
F_ITAL = font_id(size=9, italic=True)
F_SMALL = font_id(size=9)

NUM = '#,##0.00;(#,##0.00);"-"'
PCT = "0.0%"
DEC2 = "0.00"

S_TITLE = xf(F_TITLE, "1F4E5F", halign="center", valign="center")
S_HDR = xf(F_HDR, "2E75B6", border=True, halign="center", valign="center", wrap=True)
S_NORM = xf(F_NORM)
S_NORMB = xf(F_NORM, border=True)
S_NORMB_C = xf(F_NORM, border=True, halign="center")
S_BOLD = xf(F_BOLD)
S_NUMB = xf(F_NORM, border=True, fmt=NUM)
S_NUM = xf(F_NORM, fmt=NUM)
S_NUM_BOLD = xf(F_BOLD, fmt=NUM)
S_PCTB = xf(F_NORM, border=True, fmt=PCT)
S_TOT = xf(F_BOLD, "BDD7EE", border=True, fmt=NUM)
S_TOT_TXT = xf(F_BOLD, "BDD7EE", border=True)
S_TOT_PCT = xf(F_BOLD, "BDD7EE", border=True, fmt=PCT)
S_SUB = xf(F_BOLD, "DDEBF7")
S_YEL_IN = xf(F_BLUE, "FFFF00", border=True, fmt=NUM)
S_YEL_PCT = xf(F_BLUE, "FFFF00", border=True, fmt=PCT)
S_YEL_TOT = xf(F_BOLD, "FFFF00", fmt=NUM)
S_BLUEB = xf(F_BLUE, border=True)
S_BLUEB_NUM = xf(F_BLUE, border=True, fmt=NUM)
S_GREEN_NUM = xf(F_GREEN, fmt=NUM)
S_GREEN_NUMB = xf(F_GREEN, border=True, fmt=NUM)
S_ITAL = xf(F_ITAL)
S_SMALL_W = xf(F_SMALL, border=True, wrap=True, valign="center")
S_DARKV = xf(F_DARK, fmt=NUM)
S_DARKV_PCT = xf(F_DARK, fmt=PCT)
S_DARKV_TXT = xf(F_DARK)
S_GRAYLBL = xf(F_BOLD, "F2F2F2", border=True)
S_BOLD_C = xf(F_BOLD, halign="center")

# ---------------- البيانات ----------------
JR_FIRST, JR_LAST = 4, 303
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
def bal(code):
    return f"'دفتر الأستاذ'!$E${CODE_ROW[code]}"

sheets = []
def title(sh, text, span):
    sh.set(1, 1, text, S_TITLE)
    sh.merges.append(f"A1:{colletter(span)}1")
    sh.rowheights[1] = 22

def headers(sh, row, cols):
    for j, h in enumerate(cols, 1):
        sh.set(row, j, h, S_HDR)

# ---- التعليمات ----
sh = Sheet("التعليمات"); sheets.append(sh)
title(sh, "نظام محاسبي متكامل - استثمارات الذهب والفضة والأسهم", 2)
sh.widths = [4, 115]
lines = [
    "أدخل عملياتك في ورقة (قيود اليومية) فقط — كل شيء بعدها يترحّل تلقائيًا.",
    "اختر رمز الحساب من القائمة المنسدلة في عمود (رمز الحساب)، واسم الحساب يظهر تلقائيًا.",
    "كل قيد لازم مجموع المدين = مجموع الدائن، ومؤشر التوازن أعلى ورقة القيود يتحقق من كامل القيود.",
    "دفتر الأستاذ وميزان المراجعة والقوائم المالية والنسب: كلها صيغ تلقائية — لا تعدّل عليها.",
    "في ورقة (محفظة الاستثمارات) حدّث: الكميات، تكاليف الشراء، الكميات المباعة، والسعر السوقي الحالي.",
    "تكلفة المتبقي في المحفظة تُستخدم تلقائيًا كبضاعة آخر المدة في قائمة الدخل والمركز المالي.",
    "في ورقة (توزيع الأرباح) عدّل نسبة الشريك الأول (الخلية الصفراء) والباقي يُحسب تلقائيًا.",
    "الخلايا الصفراء ذات الخط الأزرق = مدخلات يدوية. بقية الخلايا = صيغ محسوبة تلقائيًا.",
    "القيود والأرقام الموجودة حاليًا أمثلة توضيحية من إعداد المساعد — احذفها وأدخل بياناتك الفعلية.",
]
for i, t in enumerate(lines, 3):
    sh.set(i, 1, "•", S_BOLD)
    sh.set(i, 2, t, S_NORM)
sh.set(len(lines) + 4, 2, "تسلسل الترحيل: قيود اليومية ← دفتر الأستاذ ← ميزان المراجعة ← قائمة الدخل والمركز المالي ← النسب المالية ← الملخص", S_BOLD)

# ---- دليل الحسابات ----
sh = Sheet("دليل الحسابات"); sheets.append(sh)
title(sh, "دليل الحسابات", 3)
headers(sh, 2, ["رمز الحساب", "اسم الحساب", "نوع الحساب"])
for i, (code, name, typ) in enumerate(COA, 3):
    sh.set(i, 1, code, S_NORMB_C)
    sh.set(i, 2, name, S_NORMB)
    sh.set(i, 3, typ, S_NORMB_C)
sh.widths = [12, 34, 14]

# ---- قيود اليومية ----
sh = Sheet("قيود اليومية"); sheets.append(sh)
title(sh, "قيود اليومية", 7)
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
    sh.set(r, 2, row[1] if row else "", S_BLUEB)
    sh.set(r, 3, row[2] if row else "", S_BLUEB)
    sh.set(r, 4, f'=IFERROR(INDEX(\'دليل الحسابات\'!$B$3:$B${coa_last},MATCH(C{r},\'دليل الحسابات\'!$A$3:$A${coa_last},0)),"")', S_NORMB)
    sh.set(r, 5, row[3] if row else "", S_BLUEB)
    sh.set(r, 6, row[4] if row and row[4] != "" else "", S_BLUEB_NUM)
    sh.set(r, 7, row[5] if row and row[5] != "" else "", S_BLUEB_NUM)
sh.validations.append((f"C{JR_FIRST}:C{JR_LAST}", f"'دليل الحسابات'!$A$3:$A${coa_last}"))
sh.widths = [10, 12, 12, 30, 34, 14, 14]
sh.freeze = "A4"

# ---- دفتر الأستاذ ----
sh = Sheet("دفتر الأستاذ"); sheets.append(sh)
title(sh, "دفتر الأستاذ العام (ترحيل تلقائي من قيود اليومية)", 6)
headers(sh, 2, ["رمز الحساب", "اسم الحساب", "إجمالي مدين", "إجمالي دائن", "الرصيد (مدين + / دائن -)", "نوع الحساب"])
JC = f"'قيود اليومية'!$C${JR_FIRST}:$C${JR_LAST}"
JD = f"'قيود اليومية'!$F${JR_FIRST}:$F${JR_LAST}"
JCr = f"'قيود اليومية'!$G${JR_FIRST}:$G${JR_LAST}"
for i, (code, name, typ) in enumerate(COA, 3):
    sh.set(i, 1, code, S_NORMB_C)
    sh.set(i, 2, name, S_NORMB)
    sh.set(i, 3, f"=SUMIFS({JD},{JC},A{i})", S_NUMB)
    sh.set(i, 4, f"=SUMIFS({JCr},{JC},A{i})", S_NUMB)
    sh.set(i, 5, f"=C{i}-D{i}", S_NUMB)
    sh.set(i, 6, typ, S_NORMB_C)
led_last = 2 + len(COA)
tr = led_last + 1
sh.set(tr, 2, "الإجمالي", S_TOT_TXT)
sh.set(tr, 3, f"=SUM(C3:C{led_last})", S_TOT)
sh.set(tr, 4, f"=SUM(D3:D{led_last})", S_TOT)
sh.widths = [12, 34, 16, 16, 20, 14]

# ---- ميزان المراجعة ----
sh = Sheet("ميزان المراجعة"); sheets.append(sh)
title(sh, "ميزان المراجعة بالأرصدة", 4)
headers(sh, 2, ["رمز الحساب", "اسم الحساب", "رصيد مدين", "رصيد دائن"])
for i, (code, name, typ) in enumerate(COA, 3):
    lr = CODE_ROW[code]
    sh.set(i, 1, code, S_NORMB_C)
    sh.set(i, 2, name, S_NORMB)
    sh.set(i, 3, f"=IF('دفتر الأستاذ'!E{lr}>0,'دفتر الأستاذ'!E{lr},0)", S_NUMB)
    sh.set(i, 4, f"=IF('دفتر الأستاذ'!E{lr}<0,-'دفتر الأستاذ'!E{lr},0)", S_NUMB)
tb_last = 2 + len(COA)
tbr = tb_last + 1
sh.set(tbr, 2, "الإجمالي", S_TOT_TXT)
sh.set(tbr, 3, f"=SUM(C3:C{tb_last})", S_TOT)
sh.set(tbr, 4, f"=SUM(D3:D{tb_last})", S_TOT)
sh.set(tbr + 1, 2, "حالة الميزان:", S_BOLD)
sh.set(tbr + 1, 3, f'=IF(ROUND(C{tbr},2)=ROUND(D{tbr},2),"الميزان متوازن ✓","الميزان غير متوازن ✗")', S_BOLD)
sh.widths = [12, 34, 16, 16]
TB_STATUS = f"'ميزان المراجعة'!$C${tbr+1}"

# ---- محفظة الاستثمارات ----
sh = Sheet("محفظة الاستثمارات"); sheets.append(sh)
title(sh, "محفظة الاستثمارات (ذهب - فضة - أسهم)", 12)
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
PF_TOT = PF_LAST + 1
sh.set(PF_TOT, 1, "الإجمالي", S_TOT_TXT)
for col in (5, 8, 10, 11):
    L = colletter(col)
    sh.set(PF_TOT, col, f"=SUM({L}{PF_FIRST}:{L}{PF_LAST})", S_TOT)
sh.set(PF_TOT, 12, f"=IFERROR(K{PF_TOT}/H{PF_TOT},0)", S_TOT_PCT)
sh.set(PF_TOT + 2, 1, "ملاحظة: تكلفة المتبقي (الإجمالي) تُرحَّل تلقائيًا كبضاعة آخر المدة إلى قائمة الدخل والمركز المالي. الخلايا الصفراء مدخلات يدوية، والكميات والأسعار الحالية أمثلة توضيحية.", S_ITAL)
sh.widths = [16, 8, 14, 12, 14, 13, 13, 14, 16, 14, 20, 18]
END_INV = f"'محفظة الاستثمارات'!$H${PF_TOT}"
MKT_VAL = f"'محفظة الاستثمارات'!$J${PF_TOT}"
UNREAL = f"'محفظة الاستثمارات'!$K${PF_TOT}"

# ---- قائمة الدخل ----
sh = Sheet("قائمة الدخل"); sheets.append(sh)
title(sh, "قائمة الدخل عن الفترة", 2)
sh.widths = [42, 18]
r = 3
def srow(sh, r, label, formula, tot=False, green=False, yel=False):
    sh.set(r, 1, label, S_TOT_TXT if tot else (S_YEL_TOT if yel else S_NORM))
    sh.set(r, 2, formula, S_TOT if tot else (S_YEL_TOT if yel else (S_GREEN_NUM if green else S_NUM)))
sh.set(3, 1, "الإيرادات", S_SUB); r = 4
srow(sh, r, "مبيعات ذهب", f"=-{bal(4110)}"); r += 1
srow(sh, r, "مبيعات فضة", f"=-{bal(4120)}"); r += 1
srow(sh, r, "مبيعات أسهم", f"=-{bal(4130)}"); r += 1
SALES = r; srow(sh, r, "إجمالي المبيعات", f"=SUM(B{r-3}:B{r-1})", tot=True); r += 2
sh.set(r, 1, "تكلفة المبيعات", S_SUB); r += 1
srow(sh, r, "إجمالي المشتريات (ذهب + فضة + أسهم)", f"={bal(5110)}+{bal(5120)}+{bal(5130)}"); r += 1
srow(sh, r, "يُطرح: بضاعة آخر المدة (من المحفظة)", f"=-{END_INV}", green=True); r += 1
COGS = r; srow(sh, r, "تكلفة المبيعات", f"=B{r-2}+B{r-1}", tot=True); r += 2
GP = r; srow(sh, r, "مجمل الربح", f"=B{SALES}-B{COGS}", tot=True); r += 2
sh.set(r, 1, "إيرادات أخرى", S_SUB); r += 1
srow(sh, r, "عوائد توزيعات أرباح الأسهم", f"=-{bal(4200)}"); r += 1
srow(sh, r, "إيرادات أخرى", f"=-{bal(4300)}"); r += 1
OTH = r; srow(sh, r, "إجمالي الإيرادات الأخرى", f"=SUM(B{r-2}:B{r-1})", tot=True); r += 2
sh.set(r, 1, "المصروفات التشغيلية", S_SUB); r += 1
srow(sh, r, "عمولات وساطة", f"={bal(5200)}"); r += 1
srow(sh, r, "مصروفات بنكية", f"={bal(5300)}"); r += 1
srow(sh, r, "مصروفات عمومية وإدارية", f"={bal(5400)}"); r += 1
EXP = r; srow(sh, r, "إجمالي المصروفات", f"=SUM(B{r-3}:B{r-1})", tot=True); r += 2
NP = r; srow(sh, r, "صافي الربح (الخسارة)", f"=B{GP}+B{OTH}-B{EXP}", yel=True)
IS = "'قائمة الدخل'"
IS_SALES, IS_COGS, IS_GP, IS_NP = (f"{IS}!$B${x}" for x in (SALES, COGS, GP, NP))

# ---- قائمة المركز المالي ----
sh = Sheet("قائمة المركز المالي"); sheets.append(sh)
title(sh, "قائمة المركز المالي", 2)
sh.widths = [44, 18]
sh.set(3, 1, "الأصول", S_SUB); r = 4
srow(sh, r, "النقدية بالصندوق", f"={bal(1100)}"); r += 1
srow(sh, r, "البنك", f"={bal(1200)}"); r += 1
srow(sh, r, "مدينون", f"={bal(1300)}"); r += 1
srow(sh, r, "الاستثمارات بالتكلفة (من المحفظة)", f"={END_INV}", green=True); r += 1
TA = r; srow(sh, r, "إجمالي الأصول", f"=SUM(B{r-4}:B{r-1})", tot=True); r += 2
sh.set(r, 1, "الخصوم", S_SUB); r += 1
srow(sh, r, "دائنون", f"=-{bal(2100)}"); r += 1
srow(sh, r, "قروض", f"=-{bal(2200)}"); r += 1
TL = r; srow(sh, r, "إجمالي الخصوم", f"=SUM(B{r-2}:B{r-1})", tot=True); r += 2
sh.set(r, 1, "حقوق الملكية", S_SUB); r += 1
srow(sh, r, "رأس المال - الشريك الأول", f"=-{bal(3100)}"); r += 1
srow(sh, r, "رأس المال - الشريك الثاني", f"=-{bal(3200)}"); r += 1
srow(sh, r, "يُطرح: مسحوبات الشريك الأول", f"=-{bal(3300)}"); r += 1
srow(sh, r, "يُطرح: مسحوبات الشريك الثاني", f"=-{bal(3400)}"); r += 1
srow(sh, r, "صافي ربح الفترة (من قائمة الدخل)", f"={IS_NP}", green=True); r += 1
TE = r; srow(sh, r, "إجمالي حقوق الملكية", f"=SUM(B{r-5}:B{r-1})", tot=True); r += 2
TLE = r; srow(sh, r, "إجمالي الخصوم وحقوق الملكية", f"=B{TL}+B{TE}", tot=True); r += 1
sh.set(r, 1, "التحقق (الأصول = الخصوم + حقوق الملكية):", S_BOLD)
sh.set(r, 2, f'=IF(ROUND(B{TA},2)=ROUND(B{TLE},2),"متوازنة ✓","غير متوازنة ✗")', S_BOLD)
BS = "'قائمة المركز المالي'"
BS_TA, BS_TL, BS_TE = f"{BS}!$B${TA}", f"{BS}!$B${TL}", f"{BS}!$B${TE}"
CAP_TOT = f"(-{bal(3100)}-{bal(3200)})"

# ---- توزيع الأرباح ----
sh = Sheet("توزيع الأرباح"); sheets.append(sh)
title(sh, "توزيع الأرباح بين الشركاء", 4)
sh.widths = [34, 20, 20, 20]
sh.set(3, 1, "صافي ربح الفترة (من قائمة الدخل)", S_BOLD)
sh.set(3, 2, f"={IS_NP}", xf(F_BGREEN, fmt=NUM))
headers(sh, 5, ["البند", "الشريك الأول", "الشريك الثاني", "الإجمالي"])
RATIO, SHARE, DRW, DUE = 6, 7, 8, 9
sh.set(RATIO, 1, "نسبة المشاركة في الربح", S_NORMB)
sh.set(RATIO, 2, 0.5, S_YEL_PCT)
sh.set(RATIO, 3, f"=1-B{RATIO}", S_PCTB)
sh.set(RATIO, 4, f"=B{RATIO}+C{RATIO}", S_PCTB)
sh.set(SHARE, 1, "حصة الشريك من صافي الربح", S_NORMB)
sh.set(SHARE, 2, f"=$B$3*B{RATIO}", S_NUMB)
sh.set(SHARE, 3, f"=$B$3*C{RATIO}", S_NUMB)
sh.set(SHARE, 4, f"=B{SHARE}+C{SHARE}", S_NUMB)
sh.set(DRW, 1, "يُطرح: المسحوبات الشخصية", S_NORMB)
sh.set(DRW, 2, f"={bal(3300)}", S_GREEN_NUMB)
sh.set(DRW, 3, f"={bal(3400)}", S_GREEN_NUMB)
sh.set(DRW, 4, f"=B{DRW}+C{DRW}", S_NUMB)
sh.set(DUE, 1, "صافي المستحق للشريك", S_TOT_TXT)
for col in ("B", "C", "D"):
    sh.set(DUE, ord(col) - 64, f"={col}{SHARE}-{col}{DRW}", S_TOT)
sh.set(11, 1, "عدّل نسبة الشريك الأول في الخلية الصفراء، ونسبة الشريك الثاني والحصص تُحسب تلقائيًا (الاتفاق الحالي: مناصفة 50/50 حسب طلبك).", S_ITAL)
PS = "'توزيع الأرباح'"

# ---- النسب المالية ----
sh = Sheet("النسب المالية"); sheets.append(sh)
title(sh, "تحليل النسب المالية", 3)
sh.widths = [36, 14, 64]
headers(sh, 2, ["النسبة", "القيمة", "الدلالة"])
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
for i, (name, f_, st, note) in enumerate(ratios, 3):
    sh.set(i, 1, name, S_NORMB)
    sh.set(i, 2, f_, st)
    sh.set(i, 3, note, S_SMALL_W)

# ---- الملخص ----
sh = Sheet("الملخص"); sheets.append(sh)
title(sh, "لوحة الملخص - عرض الاستثمار على الشريك", 4)
sh.widths = [36, 20, 36, 20]
items_l = [
    ("إجمالي رأس المال المستثمر", f"={CAP_TOT}", S_DARKV),
    ("إجمالي الأصول", f"={BS_TA}", S_DARKV),
    ("إجمالي المبيعات", f"={IS_SALES}", S_DARKV),
    ("مجمل الربح", f"={IS_GP}", S_DARKV),
    ("صافي الربح", f"={IS_NP}", S_DARKV),
    ("العائد على رأس المال", f"=IFERROR({IS_NP}/{CAP_TOT},0)", S_DARKV_PCT),
]
items_r = [
    ("قيمة المحفظة السوقية الحالية", f"={MKT_VAL}", S_DARKV),
    ("تكلفة الاستثمارات المتبقية", f"={END_INV}", S_DARKV),
    ("الربح غير المحقق (فرق السوق)", f"={UNREAL}", S_DARKV),
    ("حصة الشريك الأول من الربح", f"={PS}!$B${SHARE}", S_DARKV),
    ("حصة الشريك الثاني من الربح", f"={PS}!$C${SHARE}", S_DARKV),
    ("نسبة التوزيع", f'=TEXT({PS}!$B${RATIO},"0%")&" / "&TEXT({PS}!$C${RATIO},"0%")', S_DARKV_TXT),
]
for i, (lab, f_, st) in enumerate(items_l):
    rr = 3 + i * 2
    sh.set(rr, 1, lab, S_GRAYLBL)
    sh.set(rr, 2, f_, st)
for i, (lab, f_, st) in enumerate(items_r):
    rr = 3 + i * 2
    sh.set(rr, 3, lab, S_GRAYLBL)
    sh.set(rr, 4, f_, st)
sh.set(15, 1, "حالة القيود:", S_BOLD)
sh.set(15, 2, "='قيود اليومية'!$E$2", S_BOLD)
sh.set(16, 1, "حالة ميزان المراجعة:", S_BOLD)
sh.set(16, 2, f"={TB_STATUS}", S_BOLD)

save(sheets, OUT)
print("saved", OUT)

# فحص سلامة XML
import xml.dom.minidom, zipfile as zf
with zf.ZipFile(OUT) as z:
    for n in z.namelist():
        xml.dom.minidom.parseString(z.read(n))
print("xml ok:", len(sheets), "sheets")
