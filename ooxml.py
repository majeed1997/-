# -*- coding: utf-8 -*-
"""Minimal pure-stdlib OOXML (.xlsx) writer with formulas+cached values,
styles, merges, RTL sheets, and charts. Tailored for the accounting workbook."""
import zipfile, os, html

def esc(s):
    return html.escape(str(s), quote=True)

def col_letter(c):  # 1-indexed -> letters
    s = ""
    while c > 0:
        c, r = divmod(c-1, 26)
        s = chr(65+r) + s
    return s

def col_index(letters):
    c = 0
    for ch in letters:
        c = c*26 + (ord(ch)-64)
    return c

def parse(coord):
    i = 0
    while coord[i].isalpha(): i += 1
    return int(coord[i:]), col_index(coord[:i])  # (row, col) 1-indexed

# ---------------- Styles ----------------
class Styles:
    def __init__(self):
        self.numfmts = {}      # code -> id
        self.next_numfmt = 164
        self.fonts = []        # xml strings
        self.font_map = {}
        self.fills = ['<fill><patternFill patternType="none"/></fill>',
                      '<fill><patternFill patternType="gray125"/></fill>']
        self.fill_map = {}
        self.borders = ['<border><left/><right/><top/><bottom/><diagonal/></border>']
        self.border_map = {}
        self.xfs = []
        self.xf_map = {}
        # default font 0
        self._font(11, False, "FF000000", "Arial")

    def _numfmt(self, code):
        if code is None: return 0
        if code not in self.numfmts:
            self.numfmts[code] = self.next_numfmt
            self.next_numfmt += 1
        return self.numfmts[code]

    def _font(self, size, bold, argb, name="Arial"):
        key = (size, bold, argb, name)
        if key in self.font_map: return self.font_map[key]
        b = "<b/>" if bold else ""
        xml = (f'<font>{b}<sz val="{size}"/><color rgb="{argb}"/>'
               f'<name val="{name}"/></font>')
        self.fonts.append(xml)
        idx = len(self.fonts)-1
        self.font_map[key] = idx
        return idx

    def _fill(self, argb):
        if argb is None: return 0
        if argb in self.fill_map: return self.fill_map[argb]
        xml = (f'<fill><patternFill patternType="solid">'
               f'<fgColor rgb="{argb}"/><bgColor indexed="64"/></patternFill></fill>')
        self.fills.append(xml)
        idx = len(self.fills)-1
        self.fill_map[argb] = idx
        return idx

    def _border(self, on):
        if not on: return 0
        key = "thin"
        if key in self.border_map: return self.border_map[key]
        c = "FFBFBFBF"
        side = f'<{{t}} style="thin"><color rgb="{c}"/></{{t}}>'
        xml = ("<border>"
               + side.format(t="left") + side.format(t="right")
               + side.format(t="top") + side.format(t="bottom")
               + "<diagonal/></border>")
        self.borders.append(xml)
        idx = len(self.borders)-1
        self.border_map[key] = idx
        return idx

    def register(self, *, size=11, bold=False, color="FF000000", fill=None,
                 border=True, numfmt=None, align="center", valign="center",
                 wrap=False):
        fid = self._font(size, bold, color)
        flid = self._fill(fill)
        bid = self._border(border)
        nid = self._numfmt(numfmt)
        key = (fid, flid, bid, nid, align, valign, wrap)
        if key in self.xf_map: return self.xf_map[key]
        halign = {"center":"center","right":"right","left":"left"}.get(align)
        al = f' horizontal="{halign}"' if halign else ""
        al += f' vertical="{valign}"' if valign else ""
        al += ' wrapText="1"' if wrap else ""
        alist = f'<alignment{al}/>' if al else '<alignment vertical="center"/>'
        applyfmt = ' applyNumberFormat="1"' if nid else ''
        xf = (f'<xf numFmtId="{nid}" fontId="{fid}" fillId="{flid}" borderId="{bid}" '
              f'xfId="0"{applyfmt} applyFont="1" applyFill="1" applyBorder="1" '
              f'applyAlignment="1">{alist}</xf>')
        self.xfs.append(xf)
        idx = len(self.xfs)-1
        self.xf_map[key] = idx
        return idx

    def xml(self):
        nf = "".join(f'<numFmt numFmtId="{i}" formatCode="{esc(c)}"/>'
                     for c, i in self.numfmts.items())
        numfmts = f'<numFmts count="{len(self.numfmts)}">{nf}</numFmts>' if self.numfmts else ""
        fonts = f'<fonts count="{len(self.fonts)}">' + "".join(self.fonts) + "</fonts>"
        fills = f'<fills count="{len(self.fills)}">' + "".join(self.fills) + "</fills>"
        borders = f'<borders count="{len(self.borders)}">' + "".join(self.borders) + "</borders>"
        csx = '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        cx = f'<cellXfs count="{len(self.xfs)}">' + "".join(self.xfs) + "</cellXfs>"
        cs = '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
        return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
                + numfmts + fonts + fills + borders + csx + cx + cs + "</styleSheet>")

# ---------------- Sheet ----------------
class Sheet:
    def __init__(self, name, rtl=True):
        self.name = name
        self.rtl = rtl
        self.cells = {}     # (r,c) -> dict
        self.merges = []
        self.colw = {}      # col idx -> width chars
        self.rowh = {}      # row idx -> height pts
        self.drawing_rid = None

    def _set(self, coord, **kw):
        r, c = parse(coord)
        self.cells[(r, c)] = kw

    def num(self, coord, value, s):
        self._set(coord, v=value, s=s, kind="n")
    def text(self, coord, value, s):
        self._set(coord, v=value, s=s, kind="s")
    def blank(self, coord, s):
        self._set(coord, s=s, kind="b")
    def formula(self, coord, f, cached, s, is_str=False):
        self._set(coord, f=f, v=cached, s=s, kind=("fstr" if is_str else "fnum"))

    def merge(self, rng):
        self.merges.append(rng)

    def xml(self):
        # group by row
        rows = {}
        for (r, c), d in self.cells.items():
            rows.setdefault(r, {})[c] = d
        maxr = max(rows) if rows else 1
        maxc = max((c for r in rows.values() for c in r), default=1)
        dim = f"A1:{col_letter(maxc)}{maxr}"
        # sheetViews
        rtl = ' rightToLeft="1"' if self.rtl else ''
        views = (f'<sheetViews><sheetView{rtl} showGridLines="0" workbookViewId="0"/>'
                 f'</sheetViews>')
        # cols
        colxml = ""
        if self.colw:
            parts = []
            for ci, w in sorted(self.colw.items()):
                parts.append(f'<col min="{ci}" max="{ci}" width="{w}" customWidth="1"/>')
            colxml = "<cols>" + "".join(parts) + "</cols>"
        # rows
        body = []
        for r in sorted(rows):
            attr = ""
            if r in self.rowh:
                attr = f' ht="{self.rowh[r]}" customHeight="1"'
            cellxml = []
            for c in sorted(rows[r]):
                d = rows[r][c]
                ref = f"{col_letter(c)}{r}"
                s = d.get("s", 0)
                kind = d["kind"]
                if kind == "b":
                    cellxml.append(f'<c r="{ref}" s="{s}"/>')
                elif kind == "n":
                    cellxml.append(f'<c r="{ref}" s="{s}"><v>{d["v"]}</v></c>')
                elif kind == "s":
                    cellxml.append(f'<c r="{ref}" s="{s}" t="inlineStr"><is>'
                                   f'<t xml:space="preserve">{esc(d["v"])}</t></is></c>')
                elif kind == "fnum":
                    cellxml.append(f'<c r="{ref}" s="{s}"><f>{esc(d["f"])}</f>'
                                   f'<v>{d["v"]}</v></c>')
                elif kind == "fstr":
                    cellxml.append(f'<c r="{ref}" s="{s}" t="str"><f>{esc(d["f"])}</f>'
                                   f'<v>{esc(d["v"])}</v></c>')
            body.append(f'<row r="{r}"{attr}>' + "".join(cellxml) + "</row>")
        sheetdata = "<sheetData>" + "".join(body) + "</sheetData>"
        merges = ""
        if self.merges:
            merges = (f'<mergeCells count="{len(self.merges)}">'
                      + "".join(f'<mergeCell ref="{m}"/>' for m in self.merges)
                      + "</mergeCells>")
        drawing = f'<drawing r:id="{self.drawing_rid}"/>' if self.drawing_rid else ""
        rns = ('xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
               'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"')
        return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                f'<worksheet {rns}>'
                f'<dimension ref="{dim}"/>{views}{colxml}{sheetdata}{merges}{drawing}'
                '</worksheet>')

# ---------------- Workbook / packaging ----------------
class Workbook:
    def __init__(self):
        self.styles = Styles()
        self.sheets = []          # Sheet objects in order
        self.charts = []          # list of chart xml strings
        self.drawing_xml = None

    def add_sheet(self, sheet):
        self.sheets.append(sheet)

    def save(self, path):
        files = {}
        # content types
        overrides = [
            '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
            '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>',
        ]
        for i, _ in enumerate(self.sheets, 1):
            overrides.append(f'<Override PartName="/xl/worksheets/sheet{i}.xml" '
                             'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>')
        if self.charts:
            overrides.append('<Override PartName="/xl/drawings/drawing1.xml" '
                             'ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>')
            for i in range(1, len(self.charts)+1):
                overrides.append(f'<Override PartName="/xl/charts/chart{i}.xml" '
                                 'ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>')
        files["[Content_Types].xml"] = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            + "".join(overrides) + "</Types>")
        # root rels
        files["_rels/.rels"] = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
            '</Relationships>')
        # workbook.xml
        sheets_xml = ""
        for i, sh in enumerate(self.sheets, 1):
            sheets_xml += (f'<sheet name="{esc(sh.name)}" sheetId="{i}" r:id="rId{i}"/>')
        files["xl/workbook.xml"] = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            '<workbookPr/><sheets>' + sheets_xml + '</sheets>'
            '<calcPr calcId="0" fullCalcOnLoad="1"/></workbook>')
        # workbook rels
        wbrels = ""
        for i, _ in enumerate(self.sheets, 1):
            wbrels += (f'<Relationship Id="rId{i}" '
                       'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
                       f'Target="worksheets/sheet{i}.xml"/>')
        styles_rid = len(self.sheets)+1
        wbrels += (f'<Relationship Id="rId{styles_rid}" '
                   'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" '
                   'Target="styles.xml"/>')
        files["xl/_rels/workbook.xml.rels"] = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            + wbrels + '</Relationships>')
        # styles
        files["xl/styles.xml"] = self.styles.xml()
        # worksheets
        for i, sh in enumerate(self.sheets, 1):
            files[f"xl/worksheets/sheet{i}.xml"] = sh.xml()
        # drawings + charts
        if self.charts:
            # dashboard is sheet1; its rels -> drawing1
            files["xl/worksheets/_rels/sheet1.xml.rels"] = (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" '
                'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" '
                'Target="../drawings/drawing1.xml"/></Relationships>')
            files["xl/drawings/drawing1.xml"] = self.drawing_xml
            drels = ""
            for i in range(1, len(self.charts)+1):
                drels += (f'<Relationship Id="rId{i}" '
                          'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" '
                          f'Target="../charts/chart{i}.xml"/>')
            files["xl/drawings/_rels/drawing1.xml.rels"] = (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                + drels + '</Relationships>')
            for i, cx in enumerate(self.charts, 1):
                files[f"xl/charts/chart{i}.xml"] = cx
        # write zip
        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
            for name, data in files.items():
                z.writestr(name, data)
        return files

# ---------------- chart builders ----------------
CNS = ('xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" '
       'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
       'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"')

def _cat(ref, cats):
    pts = "".join(f'<c:pt idx="{i}"><c:v>{esc(v)}</c:v></c:pt>' for i, v in enumerate(cats))
    return (f'<c:cat><c:strRef><c:f>{esc(ref)}</c:f><c:strCache>'
            f'<c:ptCount val="{len(cats)}"/>{pts}</c:strCache></c:strRef></c:cat>')

def _val(ref, vals):
    pts = "".join(f'<c:pt idx="{i}"><c:v>{v}</c:v></c:pt>' for i, v in enumerate(vals))
    return (f'<c:val><c:numRef><c:f>{esc(ref)}</c:f><c:numCache>'
            f'<c:formatCode>General</c:formatCode>'
            f'<c:ptCount val="{len(vals)}"/>{pts}</c:numCache></c:numRef></c:val>')

def _title(t):
    return (f'<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr>'
            f'<a:defRPr sz="1100" b="1"/></a:pPr><a:r><a:rPr lang="ar-SA" sz="1100" b="1"/>'
            f'<a:t>{esc(t)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>')

def pie_chart(title, catref, cats, valref, vals):
    ser = (f'<c:ser><c:idx val="0"/><c:order val="0"/>'
           + _cat(catref, cats) + _val(valref, vals) + '</c:ser>')
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<c:chartSpace {CNS}><c:chart>'
            + _title(title) +
            '<c:autoTitleDeleted val="0"/><c:plotArea><c:layout/>'
            '<c:pieChart><c:varyColors val="1"/>' + ser +
            '<c:firstSliceAng val="0"/></c:pieChart></c:plotArea>'
            '<c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend>'
            '<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart></c:chartSpace>')

def bar_chart(title, catref, cats, valref, vals):
    ser = (f'<c:ser><c:idx val="0"/><c:order val="0"/>'
           + _cat(catref, cats) + _val(valref, vals) + '</c:ser>')
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<c:chartSpace {CNS}><c:chart>'
            + _title(title) +
            '<c:autoTitleDeleted val="0"/><c:plotArea><c:layout/>'
            '<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>'
            '<c:varyColors val="1"/>' + ser +
            '<c:axId val="111"/><c:axId val="222"/></c:barChart>'
            '<c:catAx><c:axId val="111"/><c:scaling><c:orientation val="minMax"/></c:scaling>'
            '<c:delete val="0"/><c:axPos val="b"/><c:crossAx val="222"/></c:catAx>'
            '<c:valAx><c:axId val="222"/><c:scaling><c:orientation val="minMax"/></c:scaling>'
            '<c:delete val="0"/><c:axPos val="l"/><c:crossAx val="111"/></c:valAx>'
            '</c:plotArea><c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/>'
            '</c:chart></c:chartSpace>')

def drawing_xml(anchors):
    # anchors: list of (from_col,from_row,to_col,to_row,rid,cnvid,name)
    XNS = ('xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
           'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
           'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"')
    body = ""
    for (fc, fr, tc, tr, rid, cid, name) in anchors:
        body += (
            '<xdr:twoCellAnchor editAs="oneCell">'
            f'<xdr:from><xdr:col>{fc}</xdr:col><xdr:colOff>0</xdr:colOff>'
            f'<xdr:row>{fr}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>'
            f'<xdr:to><xdr:col>{tc}</xdr:col><xdr:colOff>0</xdr:colOff>'
            f'<xdr:row>{tr}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>'
            '<xdr:graphicFrame macro="">'
            f'<xdr:nvGraphicFramePr><xdr:cNvPr id="{cid}" name="{esc(name)}"/>'
            '<xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>'
            '<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>'
            '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">'
            f'<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" '
            f'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="{rid}"/>'
            '</a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/>'
            '</xdr:twoCellAnchor>')
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<xdr:wsDr {XNS}>' + body + '</xdr:wsDr>')
