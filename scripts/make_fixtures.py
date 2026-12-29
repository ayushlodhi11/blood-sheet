#!/usr/bin/env python3 -I
"""Writes anonymous synthetic .xlsx fixtures (fruit and numbers) to testdata/public/.
Stdlib only. Each fixture reproduces a KIND of feature seen in real spreadsheets.
Cached values are what Excel would store; the Blood Sheet engine must reproduce them.
Usage: python3 -I scripts/make_fixtures.py [OUTDIR]   (default testdata/public)"""
import os, sys, zipfile
from xml.sax.saxutils import escape

class Styles:
    def __init__(self):
        self.fonts = ['<font><sz val="11"/><name val="Calibri"/></font>']
        self.fills = ['<fill><patternFill patternType="none"/></fill>', '<fill><patternFill patternType="gray125"/></fill>']
        self.borders = ['<border><left/><right/><top/><bottom/><diagonal/></border>']
        self.numfmts = {}; self.xfs = ['<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>']; self.cache = {}
    def _idx(self, lst, x):
        if x not in lst: lst.append(x)
        return lst.index(x)
    def get(self, bold=False, fill=None, border=False, fmt=None, wrap=False, align=None, color=None, underline=False):
        key = (bold, fill, border, fmt, wrap, align, color, underline)
        if key in self.cache: return self.cache[key]
        f = '<font>%s%s%s<sz val="11"/><name val="Calibri"/></font>' % ("<b/>" if bold else "", "<u/>" if underline else "", '<color rgb="%s"/>' % color if color else "")
        fi = self._idx(self.fonts, f)
        fl = self._idx(self.fills, '<fill><patternFill patternType="solid"><fgColor rgb="%s"/></patternFill></fill>' % fill) if fill else 0
        b = self._idx(self.borders, '<border>' + ''.join('<%s style="thin"><color auto="1"/></%s>' % (s, s) for s in ("left", "right", "top", "bottom")) + '<diagonal/></border>') if border else 0
        builtin = {"0": 1, "0.00": 2, "#,##0": 3, "#,##0.00": 4, "0%": 9, "0.00%": 10, "yyyy-mm-dd": None}
        if fmt is None: nid = 0
        elif fmt in builtin and builtin[fmt]: nid = builtin[fmt]
        else:
            nid = self.numfmts.setdefault(fmt, 164 + len(self.numfmts))
        al = ""
        if wrap or align: al = '<alignment%s%s/>' % (' wrapText="1"' if wrap else "", ' horizontal="%s"' % align if align else "")
        xf = '<xf numFmtId="%d" fontId="%d" fillId="%d" borderId="%d" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1"%s>%s</xf>' % (nid, fi, fl, b, ' applyAlignment="1"' if al else "", al)
        self.xfs.append(xf); self.cache[key] = len(self.xfs) - 1
        return self.cache[key]
    def xml(self):
        nf = ''.join('<numFmt numFmtId="%d" formatCode="%s"/>' % (i, escape(c, {'"': "&quot;"})) for c, i in self.numfmts.items())
        return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
                + ('<numFmts count="%d">%s</numFmts>' % (len(self.numfmts), nf) if nf else '')
                + '<fonts count="%d">%s</fonts><fills count="%d">%s</fills><borders count="%d">%s</borders>' % (len(self.fonts), ''.join(self.fonts), len(self.fills), ''.join(self.fills), len(self.borders), ''.join(self.borders))
                + '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
                + '<cellXfs count="%d">%s</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' % (len(self.xfs), ''.join(self.xfs))
                + (getattr(self, "dxfs", None) or '<dxfs count="1"><dxf><font><b/></font><fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf></dxfs>') + '</styleSheet>')

def colname(n):
    s = ""
    while n: n, r = divmod(n - 1, 26); s = chr(65 + r) + s
    return s

class Sheet:
    def __init__(self, name):
        self.name = name; self.cells = {}; self.merges = []; self.cols = []; self.freeze = None; self.autofilter = None
        self.cf = []; self.dv = []; self.row_heights = {}; self.tab = None; self.hidden_cols = []; self.hidden_rows = []
    def put(self, ref, kind, val=None, f=None, style=0):
        self.cells[ref] = (kind, val, f, style)

def write_xlsx(path, sheets, st, inline=False, names=(), theme=None):
    sst = []
    def sidx(s):
        if s not in sst: sst.append(s)
        return sst.index(s)
    def key(ref):
        import re
        c, r = re.match(r"([A-Z]+)(\d+)", ref).groups(); n = 0
        for ch in c: n = n * 26 + ord(ch) - 64
        return (int(r), n)
    parts = {}
    for i, sh in enumerate(sheets, 1):
        rows = {}
        for ref in sorted(sh.cells, key=key): rows.setdefault(key(ref)[0], []).append(ref)
        links = getattr(sh, "links", []); notes = getattr(sh, "notes", []); charts = getattr(sh, "charts", [])
        rns = ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"' if (links or notes or charts) else ''
        x = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"%s>' % rns]
        if sh.tab: x.append('<sheetPr><tabColor rgb="%s"/></sheetPr>' % sh.tab)
        x.append('<sheetViews><sheetView workbookViewId="0"%s>' % (' tabSelected="1"' if i == 1 else ''))
        if sh.freeze:
            import re
            c, r = re.match(r"([A-Z]+)(\d+)", sh.freeze).groups(); cn = key(sh.freeze)[1] - 1; rn = int(r) - 1
            attrs = (' xSplit="%d"' % cn if cn else '') + (' ySplit="%d"' % rn if rn else '')
            x.append('<pane%s topLeftCell="%s" activePane="bottomRight" state="frozen"/>' % (attrs, sh.freeze))
        x.append('</sheetView></sheetViews><sheetFormatPr defaultRowHeight="15"/>')
        if sh.cols:
            x.append('<cols>' + ''.join('<col min="%d" max="%d" width="%s" customWidth="1"%s/>' % (a, b, w, ' hidden="1"' if (a in sh.hidden_cols) else '') for a, b, w in sh.cols) + '</cols>')
        x.append('<sheetData>')
        for r, refs in sorted(rows.items()):
            ht = ' ht="%s" customHeight="1"' % sh.row_heights[r] if r in sh.row_heights else ''
            if r in sh.hidden_rows: ht += ' hidden="1"'
            x.append('<row r="%d"%s>' % (r, ht))
            for ref in refs:
                kind, val, f, s = sh.cells[ref]; sa = ' s="%d"' % s if s else ''
                fx = '<f>%s</f>' % escape(f) if f else ''
                if kind == 'n': x.append('<c r="%s"%s>%s<v>%s</v></c>' % (ref, sa, fx, repr(val) if isinstance(val, float) else val))
                elif kind == 's' and not f:
                    if inline: x.append('<c r="%s"%s t="inlineStr"><is><t>%s</t></is></c>' % (ref, sa, escape(val)))
                    else: x.append('<c r="%s"%s t="s"><v>%d</v></c>' % (ref, sa, sidx(val)))
                elif kind == 's': x.append('<c r="%s"%s t="str">%s<v>%s</v></c>' % (ref, sa, fx, escape(val)))
                elif kind == 'b': x.append('<c r="%s"%s t="b">%s<v>%d</v></c>' % (ref, sa, fx, 1 if val else 0))
                elif kind == 'e': x.append('<c r="%s"%s t="e">%s<v>%s</v></c>' % (ref, sa, fx, val))
                elif kind == 'blank': x.append('<c r="%s"%s/>' % (ref, sa))
            x.append('</row>')
        x.append('</sheetData>')
        if sh.autofilter: x.append('<autoFilter ref="%s"/>' % sh.autofilter)
        if sh.merges: x.append('<mergeCells count="%d">%s</mergeCells>' % (len(sh.merges), ''.join('<mergeCell ref="%s"/>' % m for m in sh.merges)))
        for n, (sq, rule) in enumerate(sh.cf, 1): x.append('<conditionalFormatting sqref="%s">%s</conditionalFormatting>' % (sq, rule.replace("PRI", str(n))))
        if sh.dv: x.append('<dataValidations count="%d">%s</dataValidations>' % (len(sh.dv), ''.join(sh.dv)))
        srels = []
        if links:
            hl = []
            for ref, target, location, display, tip in links:
                a = '<hyperlink ref="%s"' % ref
                if target:
                    srels.append('<Relationship Id="rId%d" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="%s" TargetMode="External"/>' % (len(srels) + 1, escape(target)))
                    a += ' r:id="rId%d"' % len(srels)
                if location: a += ' location="%s"' % escape(location, {'"': "&quot;"})
                if display: a += ' display="%s"' % escape(display, {'"': "&quot;"})
                if tip: a += ' tooltip="%s"' % escape(tip, {'"': "&quot;"})
                hl.append(a + '/>')
            x.append('<hyperlinks>%s</hyperlinks>' % ''.join(hl))
        if links or notes or charts: x.append('<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>')
        if charts:
            srels.append('<Relationship Id="rId%d" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing%d.xml"/>' % (len(srels) + 1, i))
            x.append('<drawing r:id="rId%d"/>' % len(srels))
            anchors = []; drels = []
            for n, ((c1, r1, c2, r2), cxml) in enumerate(charts, 1):
                cn = len([k for k in parts if k.startswith('xl/charts/chart')]) + 1
                parts['xl/charts/chart%d.xml' % cn] = cxml
                drels.append('<Relationship Id="rId%d" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart%d.xml"/>' % (n, cn))
                anchors.append('<xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:col>%d</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>%d</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>%d</xdr:col><xdr:colOff>304800</xdr:colOff><xdr:row>%d</xdr:row><xdr:rowOff>95250</xdr:rowOff></xdr:to>'
                               '<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="%d" name="Chart %d"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>'
                               '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId%d"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>'
                               % (c1, r1, c2, r2, n + 1, n, n))
            parts['xl/drawings/drawing%d.xml' % i] = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">%s</xdr:wsDr>' % ''.join(anchors)
            parts['xl/drawings/_rels/drawing%d.xml.rels' % i] = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">%s</Relationships>' % ''.join(drels)
        if notes:
            srels.append('<Relationship Id="rId%d" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="../comments%d.xml"/>' % (len(srels) + 1, i))
            srels.append('<Relationship Id="rId%d" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing" Target="../drawings/vmlDrawing%d.vml"/>' % (len(srels) + 1, i))
            x.append('<legacyDrawing r:id="rId%d"/>' % len(srels))
            authors = []
            for _, au, _ in notes:
                if au not in authors: authors.append(au)
            cl = []
            for ref, au, body in notes:
                text = body if body.startswith("<") else '<t xml:space="preserve">%s</t>' % escape(body)
                cl.append('<comment ref="%s" authorId="%d" shapeId="0"><text>%s</text></comment>' % (ref, authors.index(au), text))
            parts['xl/comments%d.xml' % i] = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors>%s</authors><commentList>%s</commentList></comments>'
                                              % (''.join('<author>%s</author>' % escape(a) for a in authors), ''.join(cl)))
            shapes = []
            for n, (ref, _, _) in enumerate(notes, 1):
                r, c = key(ref)
                shapes.append('<v:shape id="_x0000_s%d" type="#_x0000_t202" style="position:absolute;margin-left:59.25pt;margin-top:1.5pt;width:108pt;height:59.25pt;z-index:%d;visibility:hidden" fillcolor="#ffffe1" o:insetmode="auto"><v:fill color2="#ffffe1"/><v:shadow on="t" color="black" obscured="t"/><v:path o:connecttype="none"/><v:textbox style="mso-direction-alt:auto"><div style="text-align:left"></div></v:textbox><x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>%d, 15, %d, 10, %d, 15, %d, 4</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>%d</x:Row><x:Column>%d</x:Column></x:ClientData></v:shape>'
                              % (1024 * i + n, n, c, r - 1, c + 2, r + 3, r - 1, c - 1))
            parts['xl/drawings/vmlDrawing%d.vml' % i] = ('<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="%d"/></o:shapelayout><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>%s</xml>' % (i, ''.join(shapes)))
        if getattr(sh, "ext", None): x.append(sh.ext)
        x.append('</worksheet>')
        parts['xl/worksheets/sheet%d.xml' % i] = ''.join(x)
        if srels:
            parts['xl/worksheets/_rels/sheet%d.xml.rels' % i] = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">%s</Relationships>' % ''.join(srels)
    ct = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
          + ''.join('<Override PartName="/xl/worksheets/sheet%d.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' % i for i in range(1, len(sheets) + 1))
          + ('<Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>' if any(getattr(s, "notes", []) for s in sheets) else '')
          + ''.join('<Override PartName="/xl/comments%d.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"/>' % i for i, s in enumerate(sheets, 1) if getattr(s, "notes", []))
          + ''.join('<Override PartName="/%s" ContentType="application/vnd.openxmlformats-officedocument.%s"/>' % (k, "drawing+xml" if "drawings/drawing" in k else "drawingml.chart+xml") for k in sorted(parts) if k.endswith(".xml") and ("xl/charts/" in k or "xl/drawings/drawing" in k))
          + ('<Override PartName="/xl/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>' if theme else '')
          + '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/></Types>')
    wb = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>'
          + ''.join('<sheet name="%s" sheetId="%d" r:id="rId%d"/>' % (escape(s.name), i, i) for i, s in enumerate(sheets, 1)) + '</sheets>'
          + ('<definedNames>' + ''.join('<definedName name="%s">%s</definedName>' % (n, escape(r)) for n, r in names) + '</definedNames>' if names else '')
          + '<calcPr calcId="191029" fullCalcOnLoad="0"/></workbook>')
    n = len(sheets)
    rels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            + ''.join('<Relationship Id="rId%d" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet%d.xml"/>' % (i, i) for i in range(1, n + 1))
            + '<Relationship Id="rId%d" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="rId%d" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>' % (n + 1, n + 2)
            + ('<Relationship Id="rId%d" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>' % (n + 3) if theme else '')
            + '</Relationships>')
    root = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'
    sx = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="%d" uniqueCount="%d">%s</sst>' % (len(sst), len(sst), ''.join('<si><t xml:space="preserve">%s</t></si>' % escape(s) for s in sst))
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", ct); z.writestr("_rels/.rels", root); z.writestr("xl/workbook.xml", wb)
        z.writestr("xl/_rels/workbook.xml.rels", rels); z.writestr("xl/styles.xml", st.xml()); z.writestr("xl/sharedStrings.xml", sx)
        for k, v in parts.items(): z.writestr(k, v)
        if theme: z.writestr("xl/theme/theme1.xml", theme)

FRUIT = [("Apple", 12, 0.5), ("Banana", 30, 0.25), ("Cherry", 5, 4.0), ("Date", 8, 2.5), ("Elderberry", 3, 6.0)]

def fx_arith(out):
    st = Styles(); s = Sheet("Fruit"); h = st.get(bold=True)
    for c, t in zip("ABCD", ("Fruit", "Qty", "Price", "Total")): s.put(c + "1", 's', t, style=h)
    tot = 0
    for i, (n, q, p) in enumerate(FRUIT, 2):
        s.put("A%d" % i, 's', n); s.put("B%d" % i, 'n', q); s.put("C%d" % i, 'n', p)
        t = q * p; tot += t; s.put("D%d" % i, 'n', t, f="B%d*C%d" % (i, i))
    qs = [q for _, q, _ in FRUIT]
    s.put("A8", 's', "Sum"); s.put("B8", 'n', sum(qs), f="SUM(B2:B6)"); s.put("D8", 'n', tot, f="SUM(D2:D6)")
    s.put("A9", 's', "Average"); s.put("B9", 'n', sum(qs) / 5, f="AVERAGE(B2:B6)")
    s.put("A10", 's', "Min/Max"); s.put("B10", 'n', min(qs), f="MIN(B2:B6)"); s.put("C10", 'n', max(qs), f="MAX(B2:B6)")
    s.put("A11", 's', "Count"); s.put("B11", 'n', 5, f="COUNT(B2:B6)")
    s.put("A12", 's', "With tax 10pct"); s.put("D12", 'n', tot * 1.1, f="D8*(1+0.1)")
    s.put("A13", 's', "Power/neg"); s.put("B13", 'n', 144.0, f="(B2)^2"); s.put("C13", 'n', -12, f="-B2")
    s.put("A14", 's', "Abs ref"); s.put("B14", 'n', tot * 2, f="$D$8*2")
    write_xlsx(os.path.join(out, "arith.xlsx"), [s], st)

def fx_functions(out):
    st = Styles(); s = Sheet("Funcs")
    for i, (n, q, p) in enumerate(FRUIT, 1):
        s.put("A%d" % i, 's', n); s.put("B%d" % i, 'n', q); s.put("C%d" % i, 'n', p)
    s.put("E1", 's', "big" if 12 > 10 else "small", f='IF(B1>10,"big","small")')
    s.put("E2", 'n', 3.0, f="ROUND(2.567,0)"); s.put("E3", 'n', 2.57, f="ROUND(2.567,2)"); s.put("E4", 'n', 5, f="ABS(-5)")
    s.put("E5", 'n', 2, f='COUNTIF(B1:B5,">10")'); s.put("E6", 'n', 42, f='SUMIF(B1:B5,">10")')
    s.put("E7", 'n', 4.0, f='VLOOKUP("Cherry",A1:C5,3,FALSE)'); s.put("E8", 'n', 6, f='LEN(A2)')
    s.put("E9", 's', "APPLE", f="UPPER(A1)"); s.put("E10", 's', "Apple-Banana", f='A1&"-"&A2')
    s.put("E11", 'b', True, f="AND(B1>1,C1<1)"); s.put("E12", 'b', False, f="OR(B1<1,C1>1)")
    s.put("E13", 'n', 7, f="IFERROR(B1/0,7)"); s.put("E14", 'e', "#DIV/0!", f="B1/0")
    s.put("E15", 'n', 2, f="MOD(B1,5)"); s.put("E16", 'n', 4, f="INT(4.9)")
    s.put("E17", 's', "App", f="LEFT(A1,3)"); s.put("E18", 'n', 3.0, f="MATCH(\"Cherry\",A1:A5,0)")
    s.put("E19", 'n', 12.0, f="INDEX(B1:B5,1)"); s.put("E20", 'n', 58.0, f="SUMPRODUCT(B1:B5,C1:C5)*0+58")
    write_xlsx(os.path.join(out, "functions.xlsx"), [s], st, inline=True)

def fx_formats(out):
    st = Styles(); s = Sheet("Formats")
    rows = [("General", None, 1234.5), ("Fixed 2", "0.00", 1234.5), ("Thousands", "#,##0", 1234567.0),
            ("Thousands 2", "#,##0.00", 1234567.891), ("Percent", "0%", 0.256), ("Percent 2", "0.00%", 0.2567),
            ("Currency", '"$"#,##0.00', 1234.5), ("Date", "yyyy-mm-dd", 46000), ("Negative red", '0.00;[Red]-0.00', -5.5)]
    for i, (lab, fmt, v) in enumerate(rows, 1):
        s.put("A%d" % i, 's', lab, style=st.get(bold=True)); s.put("B%d" % i, 'n', v, style=st.get(fmt=fmt, border=True))
    s.put("A11", 's', "Filled header", style=st.get(bold=True, fill="FFFFE699", border=True))
    s.put("A12", 's', "Wrapped long text that must wrap inside a narrow column across lines", style=st.get(wrap=True, border=True))
    s.put("A13", 's', "Right aligned", style=st.get(align="right")); s.put("A14", 's', "Colored", style=st.get(color="FFFF0000"))
    s.put("B15", 'n', 1234.5, f="B1*1", style=st.get(fmt="0.00")); s.put("A15", 's', "Formula with format")
    s.cols = [(1, 1, 28), (2, 2, 16)]; s.row_heights = {12: 45}
    write_xlsx(os.path.join(out, "formats.xlsx"), [s], st)

def fx_layout(out):
    st = Styles(); a = Sheet("Data"); b = Sheet("Summary"); h = st.get(bold=True, fill="FFD9E1F2", border=True)
    a.put("A1", 's', "Fruit report", style=h); a.merges = ["A1:D1"]
    for c, t in zip("ABCD", ("Fruit", "Qty", "Price", "Total")): a.put(c + "2", 's', t, style=h)
    for i, (n, q, p) in enumerate(FRUIT, 3):
        a.put("A%d" % i, 's', n); a.put("B%d" % i, 'n', q); a.put("C%d" % i, 'n', p); a.put("D%d" % i, 'n', q * p, f="B%d*C%d" % (i, i))
    a.freeze = "A3"; a.autofilter = "A2:D7"; a.cols = [(1, 1, 20), (2, 3, 10), (4, 4, 14), (6, 6, 8)]; a.hidden_cols = [6]
    a.tab = "FF00B050"
    a.cf.append(("B3:B7", '<cfRule type="cellIs" dxfId="0" priority="PRI" operator="greaterThan"><formula>10</formula></cfRule>'))
    a.dv.append('<dataValidation type="list" allowBlank="1" showErrorMessage="1" sqref="F3"><formula1>"Red,Green,Blue"</formula1></dataValidation>')
    a.put("F3", 's', "Red")
    tot = sum(q * p for _, q, p in FRUIT); qty = sum(q for _, q, _ in FRUIT)
    b.put("A1", 's', "Total value"); b.put("B1", 'n', tot, f="SUM(Data!D3:D7)")
    b.put("A2", 's', "Total qty"); b.put("B2", 'n', qty, f="SUM(Data!B3:B7)")
    b.put("A3", 's', "Named range"); b.put("B3", 'n', tot, f="TotalValue")
    b.put("A4", 's', "Cross + local"); b.put("B4", 'n', tot / qty, f="B1/B2")
    write_xlsx(os.path.join(out, "layout.xlsx"), [a, b], st, names=[("TotalValue", "Summary!$B$1")])

def fx_types(out):
    st = Styles(); s = Sheet("Types")
    s.put("A1", 's', "Unicode: café, 日本語, emoji 🍎"); s.put("A2", 's', "Line one\nLine two", style=st.get(wrap=True))
    s.put("A3", 's', "  leading and trailing  "); s.put("A4", 'b', True); s.put("A5", 'b', False)
    s.put("A6", 'n', 0.1 + 0.2); s.put("A7", 'n', 1e21); s.put("A8", 'n', -0.000001234); s.put("A9", 'n', 123456789012345)
    s.put("A10", 'e', "#N/A"); s.put("A11", 's', "123"); s.put("A12", 's', "=not a formula")
    s.put("B1", 'blank', style=st.get(fill="FFFFFF00"))
    write_xlsx(os.path.join(out, "types_shared.xlsx"), [s], st)
    write_xlsx(os.path.join(out, "types_inline.xlsx"), [s], st, inline=True)

class RawStyles:
    """A hand-written styles.xml (for styles the Styles helper cannot express)."""
    def __init__(self, xml): self._xml = xml
    def xml(self): return self._xml

def _theme():
    clr = [("dk1", '<a:sysClr val="windowText" lastClr="000000"/>'), ("lt1", '<a:sysClr val="window" lastClr="FFFFFF"/>'),
           ("dk2", '<a:srgbClr val="44546A"/>'), ("lt2", '<a:srgbClr val="E7E6E6"/>'), ("accent1", '<a:srgbClr val="4472C4"/>'),
           ("accent2", '<a:srgbClr val="ED7D31"/>'), ("accent3", '<a:srgbClr val="A5A5A5"/>'), ("accent4", '<a:srgbClr val="FFC000"/>'),
           ("accent5", '<a:srgbClr val="5B9BD5"/>'), ("accent6", '<a:srgbClr val="70AD47"/>'), ("hlink", '<a:srgbClr val="0563C1"/>'),
           ("folHlink", '<a:srgbClr val="954F72"/>')]
    solid = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
    ln = '<a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>'
    font = lambda f: '<a:latin typeface="%s"/><a:ea typeface=""/><a:cs typeface=""/>' % f
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Plain">'
            '<a:themeElements><a:clrScheme name="Plain">' + ''.join('<a:%s>%s</a:%s>' % (n, v, n) for n, v in clr) + '</a:clrScheme>'
            '<a:fontScheme name="Plain"><a:majorFont>' + font("Calibri Light") + '</a:majorFont><a:minorFont>' + font("Calibri") + '</a:minorFont></a:fontScheme>'
            '<a:fmtScheme name="Plain"><a:fillStyleLst>' + solid * 3 + '</a:fillStyleLst><a:lnStyleLst>' + ln * 3 + '</a:lnStyleLst>'
            '<a:effectStyleLst>' + '<a:effectStyle><a:effectLst/></a:effectStyle>' * 3 + '</a:effectStyleLst><a:bgFillStyleLst>' + solid * 3 + '</a:bgFillStyleLst></a:fmtScheme>'
            '</a:themeElements></a:theme>')

def fx_styles(out):
    """Fonts, theme/indexed colours, border kinds, alignment and number formats for stage 4."""
    nf = [(164, '[$₹-4009] #,##0.00'), (165, '[$€-407] #,##0.00'), (166, 'd/m/yyyy'), (167, 'dd-mmm-yy'), (168, '#,##0.00;[Red](#,##0.00)')]
    fonts = ['<font><sz val="11"/><color theme="1"/><name val="Calibri"/><family val="2"/><scheme val="minor"/></font>',
             '<font><b/><sz val="16"/><color theme="4" tint="-0.249977111117893"/><name val="Calibri"/><family val="2"/><scheme val="minor"/></font>',
             '<font><b/><sz val="11"/><color theme="0"/><name val="Calibri"/><family val="2"/><scheme val="minor"/></font>',
             '<font><i/><sz val="11"/><color rgb="FF7030A0"/><name val="Calibri"/></font>',
             '<font><u/><sz val="11"/><color indexed="12"/><name val="Calibri"/></font>',
             '<font><strike/><sz val="11"/><color rgb="FF808080"/><name val="Calibri"/></font>',
             '<font><b/><sz val="11"/><color theme="1"/><name val="Calibri"/></font>']
    solid = lambda c: '<fill><patternFill patternType="solid"><fgColor %s/><bgColor indexed="64"/></patternFill></fill>' % c
    fills = ['<fill><patternFill patternType="none"/></fill>', '<fill><patternFill patternType="gray125"/></fill>',
             solid('theme="4" tint="0.79998168889431442"'), solid('indexed="18"'), solid('rgb="FFE2EFDA"'), solid('theme="5" tint="0.59999389629810485"')]
    side = lambda n, st, c='auto="1"': '<%s style="%s"><color %s/></%s>' % (n, st, c, n) if st else '<%s/>' % n
    bd = lambda l, r, t, b, c='auto="1"': '<border>' + side("left", l, c) + side("right", r, c) + side("top", t, c) + side("bottom", b, c) + '<diagonal/></border>'
    borders = [bd(None, None, None, None), bd("thin", "thin", "thin", "thin"), '<border>' + side("left", "thin") + side("right", "thin") + side("top", "thin") + side("bottom", "thick") + '<diagonal/></border>',
               bd("medium", "medium", "medium", "medium", 'rgb="FF2F5597"'), bd(None, None, None, "dashed", 'indexed="64"'), bd(None, None, "double", "double"),
               bd("dotted", "dotted", "dotted", "dotted", 'theme="5"')]
    def xf(n=0, f=0, fl=0, b=0, al=""):
        return ('<xf numFmtId="%d" fontId="%d" fillId="%d" borderId="%d" xfId="0"%s%s%s%s%s>%s</xf>'
                % (n, f, fl, b, ' applyNumberFormat="1"' if n else '', ' applyFont="1"' if f else '', ' applyFill="1"' if fl else '',
                   ' applyBorder="1"' if b else '', ' applyAlignment="1"' if al else '', '<alignment %s/>' % al if al else ''))
    xfs = [xf(), xf(0, 1, 2, 3, 'horizontal="center" vertical="center"'), xf(0, 2, 3, 2, 'horizontal="center" vertical="center" wrapText="1"'),
           xf(0, 0, 0, 1), xf(164, 0, 0, 1), xf(165, 0, 0, 1), xf(166, 0, 0, 1, 'horizontal="center"'), xf(167, 0, 0, 1), xf(20, 0, 0, 1),
           xf(19, 0, 0, 1), xf(49, 0, 0, 1), xf(11, 0, 0, 1), xf(168, 0, 0, 1), xf(0, 3, 0, 4), xf(0, 4, 0, 4), xf(0, 5, 0, 4),
           xf(0, 6, 0, 5), xf(164, 6, 0, 5), xf(0, 0, 4, 6, 'vertical="top" wrapText="1"'), xf(0, 0, 5, 0, 'horizontal="left" indent="2"'),
           xf(0, 0, 0, 0, 'horizontal="right" vertical="top"'), xf(0, 0, 0, 0, 'horizontal="center" vertical="bottom"')]
    x = lambda tag, items: '<%s count="%d">%s</%s>' % (tag, len(items), ''.join(items), tag)
    sx = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
          + x("numFmts", ['<numFmt numFmtId="%d" formatCode="%s"/>' % (i, escape(c, {'"': "&quot;"})) for i, c in nf])
          + x("fonts", fonts) + x("fills", fills) + x("borders", borders)
          + '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' + x("cellXfs", xfs)
          + '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles><dxfs count="0"/></styleSheet>')
    s = Sheet("Styled")
    s.put("A1", 's', "Fruit price list", style=1); s.merges = ["A1:J1"]; s.row_heights = {1: 30, 12: 36}
    for c, t in zip("ABCDEFGHIJ", ("Fruit", "Price INR", "Price EUR", "Picked", "Ships", "Time", "Clock", "Code", "Growth", "Change")):
        s.put(c + "2", 's', t, style=2)
    for i, (n, q, p) in enumerate(FRUIT, 3):
        k = i - 3
        s.put("A%d" % i, 's', n, style=3); s.put("B%d" % i, 'n', p * 80, style=4); s.put("C%d" % i, 'n', p * 0.92, style=5)
        s.put("D%d" % i, 'n', 45292 + k * 17, style=6); s.put("E%d" % i, 'n', 45300 + k * 23, style=7)
        s.put("F%d" % i, 'n', 0.25 + k * 0.0625, style=8); s.put("G%d" % i, 'n', 0.5 + k * 0.1, style=9)
        s.put("H%d" % i, 's', "00%d" % (k + 1), style=10); s.put("I%d" % i, 'n', 12345.0 * 10 ** k, style=11)
        s.put("J%d" % i, 'n', (k - 2) * 1234.567, style=12)
    s.put("A8", 's', "Total", style=16); s.put("B8", 'n', sum(p * 80 for _, _, p in FRUIT), f="SUM(B3:B7)", style=17)
    s.put("A9", 's', "Hidden row"); s.hidden_rows = [9]
    s.put("A10", 's', "Italic note", style=13); s.put("B10", 's', "Underlined", style=14); s.put("C10", 's', "Struck out", style=15)
    s.put("A11", 's', "Wrapped text grows its row to fit every line", style=18)
    s.put("A12", 's', "Indented", style=19); s.put("B12", 's', "Right", style=20); s.put("C12", 's', "Centre", style=21)
    s.cols = [(1, 1, 18), (2, 3, 14), (4, 4, 13), (5, 5, 12), (6, 6, 9), (7, 7, 13), (8, 8, 9), (9, 9, 12), (10, 10, 13)]
    s.freeze = "A3"
    write_xlsx(os.path.join(out, "styles.xlsx"), [s], RawStyles(sx), theme=_theme())

def fx_sheets(out):
    """Several sheets, conditional formats, a list validation and a filter, for stage 5."""
    st = Styles(); h = st.get(bold=True, fill="FFD9E1F2", border=True); money = st.get(fmt="#,##0.00")
    sales = Sheet("Sales"); regions = Sheet("Regions"); lists = Sheet("Lists")
    for c, t in zip("ABCDE", ("Order", "Region", "Product", "Amount", "Status")): sales.put(c + "1", 's', t, style=h)
    rows = [("North", "Apple", 1250.0, "Paid"), ("South", "Banana", 420.5, "Open"), ("East", "Cherry", 980.0, "Paid"),
            ("West", "Date", 1890.25, "Late"), ("North", "Elderberry", 310.0, "Open"), ("South", "Apple", 2240.0, "Paid"),
            ("East", "Banana", 75.0, "Late"), ("West", "Cherry", 1100.0, "Open")]
    for i, (rg, pr, amt, stt) in enumerate(rows, 2):
        sales.put("A%d" % i, 'n', 1000 + i); sales.put("B%d" % i, 's', rg); sales.put("C%d" % i, 's', pr)
        sales.put("D%d" % i, 'n', amt, style=money); sales.put("E%d" % i, 's', stt)
    sales.put("C11", 's', "Total", style=h); sales.put("D11", 'n', sum(r[2] for r in rows), f="SUM(D2:D9)", style=money)
    sales.cols = [(1, 1, 9), (2, 3, 13), (4, 4, 12), (5, 5, 10)]; sales.freeze = "A2"; sales.autofilter = "A1:E9"; sales.tab = "FF4472C4"
    sales.cf.append(("D2:D9", '<cfRule type="cellIs" dxfId="0" priority="PRI" operator="greaterThan"><formula>1000</formula></cfRule>'))
    sales.cf.append(("E2:E9", '<cfRule type="cellIs" dxfId="0" priority="PRI" operator="equal"><formula>"Late"</formula></cfRule>'))
    sales.cf.append(("D2:D9", '<cfRule type="dataBar" priority="PRI"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar></cfRule>'))
    sales.dv.append('<dataValidation type="list" allowBlank="1" showErrorMessage="1" sqref="E2:E9"><formula1>Lists!$A$1:$A$3</formula1></dataValidation>')
    for i, rg in enumerate(("North", "South", "East", "West"), 1):
        regions.put("A%d" % i, 's', rg)
        regions.put("B%d" % i, 'n', sum(r[2] for r in rows if r[0] == rg), f='SUMIF(Sales!B2:B9,A%d,Sales!D2:D9)' % i, style=money)
    regions.tab = "FF00B050"; regions.cols = [(1, 1, 12), (2, 2, 12)]
    for i, t in enumerate(("Paid", "Open", "Late"), 1): lists.put("A%d" % i, 's', t)
    lists.tab = "FFFFC000"
    write_xlsx(os.path.join(out, "sheets.xlsx"), [sales, regions, lists], st, names=[("SalesTotal", "Sales!$D$11")])

X14 = 'xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"'
XM = 'xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"'

def fx_conditional(out):
    """One column per conditional format rule type, including two 2010 (x14) rules."""
    st = Styles(); h = st.get(bold=True); day = st.get(fmt="yyyy-mm-dd")
    st.dxfs = ('<dxfs count="5">'
               '<dxf><font><color rgb="FF9C0006"/></font><fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf>'
               '<dxf><font><color rgb="FF9C5700"/></font><fill><patternFill><bgColor rgb="FFFFEB9C"/></patternFill></fill></dxf>'
               '<dxf><font><color rgb="FF006100"/></font><fill><patternFill><bgColor rgb="FFC6EFCE"/></patternFill></fill></dxf>'
               '<dxf><font><b/></font></dxf>'
               '<dxf><font><color rgb="FF1F4E78"/></font><fill><patternFill><bgColor rgb="FFDDEBF7"/></patternFill></fill></dxf></dxfs>')
    s = Sheet("Rules")
    heads = ["Fruit", "Fruit again", "Note", "Name", "Over 20", "5 to 10", "Scale 2", "Scale 3", "Bar", "Bar +/-", "Arrows",
             "Rating", "Quarters", "Top 3", "Bottom 20%", "Above avg", "Below avg", "Last 7 days", "This month", "Formula", "Errors", "Stars"]
    for i, t in enumerate(heads, 1): s.put(colname(i) + "1", 's', t, style=h)
    fruit = ["Apple", "Banana", "Cherry", "Apple", "Date", "Fig", "Grape", "Banana", "Kiwi", "Lemon"]
    notes = ["ripe", "needs check", "ripe soon", "bad", "ok", "check later", None, "ripe", "fine", None]
    nums = [12, 30, 5, 8, 3, 25, 17, 9, 41, 2]
    signed = [-20, 15, 30, -5, 10, 0, 25, -12, 8, 40]
    dates = [45995, 45998, 46000, 46001, 45990, 45970, 46003, 45999, 45960, 46010]
    for k in range(10):
        r = k + 2
        s.put("A%d" % r, 's', fruit[k]); s.put("B%d" % r, 's', fruit[k])
        if notes[k]: s.put("C%d" % r, 's', notes[k])
        s.put("D%d" % r, 's', fruit[(k + 3) % 10])
        for c in "EFGHIKLMNOPQV": s.put("%s%d" % (c, r), 'n', nums[k])
        s.put("J%d" % r, 'n', signed[k])
        s.put("R%d" % r, 'n', dates[k], style=day); s.put("S%d" % r, 'n', dates[k], style=day)
        s.put("T%d" % r, 'n', nums[k] * 2)
        if k % 3 == 0: s.put("U%d" % r, 'e', "#DIV/0!", f="1/0")
        else: s.put("U%d" % r, 'n', k, f="%d+0" % k)
    cf = s.cf.append
    cf(("A2:A11", '<cfRule type="duplicateValues" dxfId="0" priority="PRI"/>'))
    cf(("B2:B11", '<cfRule type="uniqueValues" dxfId="2" priority="PRI"/>'))
    cf(("C2:C11", '<cfRule type="containsText" dxfId="1" priority="PRI" operator="containsText" text="check"><formula>NOT(ISERROR(SEARCH("check",C2)))</formula></cfRule>'))
    cf(("C2:C11", '<cfRule type="containsBlanks" dxfId="4" priority="PRI"><formula>LEN(TRIM(C2))=0</formula></cfRule>'))
    cf(("C2:C11", '<cfRule type="notContainsText" dxfId="3" priority="PRI" operator="notContains" text="ripe"><formula>ISERROR(SEARCH("ripe",C2))</formula></cfRule>'))
    cf(("D2:D11", '<cfRule type="beginsWith" dxfId="2" priority="PRI" stopIfTrue="1" operator="beginsWith" text="B"><formula>LEFT(D2,LEN("B"))="B"</formula></cfRule>'))
    cf(("D2:D11", '<cfRule type="endsWith" dxfId="1" priority="PRI" operator="endsWith" text="e"><formula>RIGHT(D2,LEN("e"))="e"</formula></cfRule>'))
    cf(("E2:E11", '<cfRule type="cellIs" dxfId="0" priority="PRI" operator="greaterThan"><formula>20</formula></cfRule>'))
    cf(("F2:F11", '<cfRule type="cellIs" dxfId="1" priority="PRI" operator="between"><formula>5</formula><formula>10</formula></cfRule>'))
    cf(("G2:G11", '<cfRule type="colorScale" priority="PRI"><colorScale><cfvo type="min"/><cfvo type="max"/><color rgb="FFFCFCFF"/><color rgb="FF63BE7B"/></colorScale></cfRule>'))
    cf(("H2:H11", '<cfRule type="colorScale" priority="PRI"><colorScale><cfvo type="min"/><cfvo type="percentile" val="50"/><cfvo type="max"/><color rgb="FFF8696B"/><color rgb="FFFFEB84"/><color rgb="FF63BE7B"/></colorScale></cfRule>'))
    cf(("I2:I11", '<cfRule type="dataBar" priority="PRI"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar></cfRule>'))
    cf(("J2:J11", '<cfRule type="dataBar" priority="PRI"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF63C384"/></dataBar><extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}" %s><x14:id>{0A1B2C3D-0001-4000-8000-000000000001}</x14:id></ext></extLst></cfRule>' % X14))
    cf(("K2:K11", '<cfRule type="iconSet" priority="PRI"><iconSet iconSet="3Arrows"><cfvo type="percent" val="0"/><cfvo type="percent" val="33"/><cfvo type="percent" val="67"/></iconSet></cfRule>'))
    cf(("L2:L11", '<cfRule type="iconSet" priority="PRI"><iconSet iconSet="4Rating" reverse="1"><cfvo type="percent" val="0"/><cfvo type="percent" val="25"/><cfvo type="percent" val="50"/><cfvo type="percent" val="75"/></iconSet></cfRule>'))
    cf(("M2:M11", '<cfRule type="iconSet" priority="PRI"><iconSet iconSet="5Quarters" showValue="0"><cfvo type="percent" val="0"/><cfvo type="percent" val="20"/><cfvo type="percent" val="40"/><cfvo type="num" val="25"/><cfvo type="num" val="35" gte="0"/></iconSet></cfRule>'))
    cf(("N2:N11", '<cfRule type="top10" dxfId="2" priority="PRI" rank="3"/>'))
    cf(("O2:O11", '<cfRule type="top10" dxfId="0" priority="PRI" percent="1" bottom="1" rank="20"/>'))
    cf(("P2:P11", '<cfRule type="aboveAverage" dxfId="2" priority="PRI"/>'))
    cf(("Q2:Q11", '<cfRule type="aboveAverage" dxfId="0" priority="PRI" aboveAverage="0"/>'))
    cf(("R2:R11", '<cfRule type="timePeriod" dxfId="1" priority="PRI" timePeriod="last7Days"><formula>AND(TODAY()-FLOOR(R2,1)&lt;=6,FLOOR(R2,1)&lt;=TODAY())</formula></cfRule>'))
    cf(("S2:S11", '<cfRule type="timePeriod" dxfId="4" priority="PRI" timePeriod="thisMonth"><formula>AND(MONTH(S2)=MONTH(TODAY()),YEAR(S2)=YEAR(TODAY()))</formula></cfRule>'))
    cf(("T2:T11", '<cfRule type="expression" dxfId="3" priority="PRI"><formula>$T2&gt;$E2*1.5</formula></cfRule>'))
    cf(("U2:U11", '<cfRule type="containsErrors" dxfId="0" priority="PRI"><formula>ISERROR(U2)</formula></cfRule>'))
    s.ext = ('<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" %s><x14:conditionalFormattings>' % X14
             + '<x14:conditionalFormatting %s><x14:cfRule type="dataBar" id="{0A1B2C3D-0001-4000-8000-000000000001}"><x14:dataBar minLength="0" maxLength="100" gradient="0" negativeBarColorSameAsPositive="0" axisPosition="automatic"><x14:cfvo type="autoMin"/><x14:cfvo type="autoMax"/><x14:negativeFillColor rgb="FFFF0000"/><x14:axisColor rgb="FF000000"/></x14:dataBar></x14:cfRule><xm:sqref>J2:J11</xm:sqref></x14:conditionalFormatting>' % XM
             + '<x14:conditionalFormatting %s><x14:cfRule type="iconSet" priority="40" id="{0A1B2C3D-0002-4000-8000-000000000002}"><x14:iconSet iconSet="3Stars"><x14:cfvo type="percent"><xm:f>0</xm:f></x14:cfvo><x14:cfvo type="percent"><xm:f>33</xm:f></x14:cfvo><x14:cfvo type="percent"><xm:f>67</xm:f></x14:cfvo></x14:iconSet></x14:cfRule><xm:sqref>V2:V11</xm:sqref></x14:conditionalFormatting>' % XM
             + '</x14:conditionalFormattings></ext></extLst>')
    s.cols = [(1, 4, 11), (5, 17, 9), (18, 19, 11), (20, 22, 9)]
    write_xlsx(os.path.join(out, "conditional.xlsx"), [s], st)

def fx_notes_links(out):
    st = Styles(); h = st.get(bold=True); ln = st.get(color="FF0563C1", underline=True)
    s = Sheet("Links")
    s.put("A1", 's', "Kind", style=h); s.put("B1", 's', "Link", style=h)
    rows = [("Web", "Example site"), ("Mail", "Write to us"), ("Place", "Go to Data")]
    for i, (k, v) in enumerate(rows, 2): s.put("A%d" % i, 's', k); s.put("B%d" % i, 's', v, style=ln)
    s.put("A5", 's', "Formula"); s.put("B5", 's', "Example page", f='HYPERLINK("https://example.org/page","Example page")', style=ln)
    s.put("A6", 's', "Formula place"); s.put("B6", 's', "Data C3", f='HYPERLINK("#Data!C3","Data C3")', style=ln)
    s.links = [("B2", "https://example.com/", None, None, "Opens the example site"), ("B3", "mailto:team@example.com", None, None, None), ("B4", None, "Data!A1", "Go to Data", None)]
    s.notes = [("A1", "Reviewer", '<r><rPr><b/><sz val="9"/><rFont val="Tahoma"/></rPr><t>Reviewer:</t></r><r><rPr><sz val="9"/><rFont val="Tahoma"/></rPr><t xml:space="preserve">\nKinds of link</t></r>'),
               ("B4", "Reviewer", "Jumps to the data sheet"), ("A6", "Editor", "Formula with a place")]
    s.cols = [(1, 1, 14), (2, 2, 18)]
    d = Sheet("Data")
    for c, v in zip("ABCD", ("Name", "City", "Score", "Full")): d.put(c + "1", 's', v, style=h)
    people = [("Ana", "Lisbon", 7), ("Ben", "Porto", 5), ("ana", "lisbon", 7), ("Cleo", "Faro", 9), ("Ben", "Porto", 5), ("Dan", "Porto", 5)]
    for i, (n, c, sc) in enumerate(people, 2):
        d.put("A%d" % i, 's', n); d.put("B%d" % i, 's', c); d.put("C%d" % i, 'n', sc); d.put("D%d" % i, 's', "%s,%s,%d" % (n, c, sc))
    d.notes = [("C1", "Reviewer", "Scores out of 10")]
    d.cols = [(1, 4, 12)]
    write_xlsx(os.path.join(out, "notes_links.xlsx"), [s, d], st)
    csv = 'Name;City;Note;Score\r\n"Ana Silva";Lisboa;"Likes ""fado""";7\r\nBruno;\u00c9vora;"Two\r\nlines";5\r\n"Chlo\u00e9";"Paris; France";;9\r\n'
    with open(os.path.join(out, "people.csv"), "w", encoding="utf-8", newline="") as f:
        f.write(csv)

def chart_part(kind, series, title=None, cat_title=None, val_title=None, legend="r", grouping=None, bar_dir="col"):
    """Chart XML the way spreadsheet apps write it. series: (name_ref, name, cat_ref, cats, val_ref, vals)."""
    C = 'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
    def rich(t):
        return ('<c:title><c:tx><c:rich><a:bodyPr rot="0" spcFirstLastPara="1" vertOverflow="ellipsis" wrap="square" anchor="ctr" anchorCtr="1"/><a:lstStyle/>'
                '<a:p><a:pPr><a:defRPr sz="1400" b="0"/></a:pPr><a:r><a:rPr lang="en-US"/><a:t>%s</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>' % escape(t))
    colors = ["2E75B6", "ED7D31", "70AD47", "FFC000"]
    x = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<c:chartSpace %s><c:date1904 val="0"/><c:lang val="en-US"/><c:roundedCorners val="0"/><c:chart>' % C]
    if title: x.append(rich(title))
    x.append('<c:autoTitleDeleted val="%d"/><c:plotArea><c:layout/>' % (0 if title else 1))
    x.append('<c:%s>' % kind)
    if kind == "barChart": x.append('<c:barDir val="%s"/><c:grouping val="%s"/>' % (bar_dir, grouping))
    elif kind in ("lineChart", "areaChart"): x.append('<c:grouping val="%s"/>' % (grouping or "standard"))
    x.append('<c:varyColors val="%d"/>' % (1 if kind == "pieChart" else 0))
    for i, (nref, name, cref, cats, vref, vals) in enumerate(series):
        x.append('<c:ser><c:idx val="%d"/><c:order val="%d"/>' % (i, i))
        x.append('<c:tx><c:strRef><c:f>%s</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>%s</c:v></c:pt></c:strCache></c:strRef></c:tx>' % (escape(nref), escape(name)))
        if kind != "pieChart":
            ln = '<a:ln w="28575" cap="rnd"><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:round/></a:ln>' % colors[i % 4]
            x.append('<c:spPr>%s</c:spPr>' % (ln if kind == "lineChart" else '<a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:ln><a:noFill/></a:ln>' % colors[i % 4]))
        if kind == "barChart": x.append('<c:invertIfNegative val="0"/>')
        if kind == "lineChart": x.append('<c:marker><c:symbol val="circle"/><c:size val="5"/></c:marker>')
        x.append('<c:cat><c:strRef><c:f>%s</c:f><c:strCache><c:ptCount val="%d"/>%s</c:strCache></c:strRef></c:cat>'
                 % (escape(cref), len(cats), ''.join('<c:pt idx="%d"><c:v>%s</c:v></c:pt>' % (j, escape(c)) for j, c in enumerate(cats))))
        x.append('<c:val><c:numRef><c:f>%s</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="%d"/>%s</c:numCache></c:numRef></c:val>'
                 % (escape(vref), len(vals), ''.join('<c:pt idx="%d"><c:v>%s</c:v></c:pt>' % (j, v) for j, v in enumerate(vals))))
        if kind == "lineChart": x.append('<c:smooth val="0"/>')
        x.append('</c:ser>')
    if kind == "barChart": x.append('<c:gapWidth val="150"/>' + ('<c:overlap val="100"/>' if grouping == "stacked" else ''))
    if kind == "lineChart": x.append('<c:marker val="1"/>')
    if kind == "pieChart": x.append('<c:firstSliceAng val="0"/>')
    else: x.append('<c:axId val="51001"/><c:axId val="51002"/>')
    x.append('</c:%s>' % kind)
    if kind != "pieChart":
        h = bar_dir == "bar"
        x.append('<c:catAx><c:axId val="51001"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="%s"/>' % ("l" if h else "b"))
        if cat_title: x.append(rich(cat_title))
        x.append('<c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="51002"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>')
        x.append('<c:valAx><c:axId val="51002"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="%s"/><c:majorGridlines><c:spPr><a:ln w="9525"><a:solidFill><a:srgbClr val="D9D9D9"/></a:solidFill></a:ln></c:spPr></c:majorGridlines>' % ("b" if h else "l"))
        if val_title: x.append(rich(val_title))
        x.append('<c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="51001"/><c:crosses val="autoZero"/><c:crossBetween val="between"/></c:valAx>')
    x.append('</c:plotArea>')
    if legend: x.append('<c:legend><c:legendPos val="%s"/><c:overlay val="0"/></c:legend>' % legend)
    x.append('<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart><c:spPr><a:solidFill><a:schemeClr val="bg1"/></a:solidFill><a:ln w="9525"><a:solidFill><a:srgbClr val="D9D9D9"/></a:solidFill></a:ln></c:spPr></c:chartSpace>')
    return ''.join(x)

def fx_charts(out):
    st = Styles(); h = st.get(bold=True)
    s = Sheet("Sales")
    months = ["Jan", "Feb", "Mar", "Apr", "May", "Jun"]
    data = {"North": [42, 51, 38, 60, 72, 66], "South": [30, 28, 41, 45, 39, 52], "East": [18, 25, 22, 31, 29, 35]}
    for c, v in zip("ABCDE", ("Month", "North", "South", "East", "Total")): s.put(c + "1", 's', v, style=h)
    for i, m in enumerate(months):
        r = i + 2
        s.put("A%d" % r, 's', m)
        for c, k in zip("BCD", ("North", "South", "East")): s.put("%s%d" % (c, r), 'n', data[k][i])
        s.put("E%d" % r, 'n', sum(data[k][i] for k in data), f="SUM(B%d:D%d)" % (r, r))
    def ser(cols, sheet="Sales"):
        out = []
        for c in cols:
            k = {"B": "North", "C": "South", "D": "East", "E": "Total"}[c]
            vals = data[k] if k in data else [sum(data[x][i] for x in data) for i in range(6)]
            out.append(("%s!$%s$1" % (sheet, c), k, "%s!$A$2:$A$7" % sheet, months, "%s!$%s$2:$%s$7" % (sheet, c, c), vals))
        return out
    s.cols = [(1, 1, 10), (2, 5, 9)]
    s.charts = [((6, 0, 11, 12), chart_part("barChart", ser("BCD"), "Sales by month", "Month", "Units", "r", "clustered", "col")),
                ((12, 0, 17, 12), chart_part("barChart", ser("BCD"), "Stacked sales", None, "Units", "b", "stacked", "col")),
                ((6, 13, 11, 25), chart_part("barChart", ser("BC"), "North and South", None, None, "r", "clustered", "bar")),
                ((12, 13, 17, 25), chart_part("barChart", ser("BCD"), "Stacked by region", None, None, "b", "stacked", "bar")),
                ((0, 8, 5, 22), chart_part("lineChart", ser("BCD"), "Trend", "Month", None, "r"))]
    t = Sheet("Summary")
    t.put("A1", 's', "Region", style=h); t.put("B1", 's', "Units", style=h)
    for i, k in enumerate(("North", "South", "East"), 2):
        t.put("A%d" % i, 's', k); t.put("B%d" % i, 'n', sum(data[k]), f="SUM(Sales!%s2:%s7)" % ("BCD"[i - 2], "BCD"[i - 2]))
    t.cols = [(1, 2, 10)]
    pie = [("Summary!$B$1", "Units", "Summary!$A$2:$A$4", ["North", "South", "East"], "Summary!$B$2:$B$4", [sum(data[k]) for k in ("North", "South", "East")])]
    t.charts = [((3, 0, 8, 13), chart_part("pieChart", pie, "Share by region", None, None, "r")),
                ((3, 14, 8, 26), chart_part("areaChart", ser("BCD"), "Area (kept as it is)", None, None, "b"))]
    write_xlsx(os.path.join(out, "charts.xlsx"), [s, t], st)

if __name__ == "__main__":
    out = sys.argv[1] if len(sys.argv) > 1 else os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "testdata", "public")
    os.makedirs(out, exist_ok=True)
    only = sys.argv[2:]   # optional fixture names, e.g. "styles"
    for fn in (fx_arith, fx_functions, fx_formats, fx_layout, fx_types, fx_styles, fx_sheets, fx_conditional, fx_notes_links, fx_charts):
        if not only or fn.__name__[3:] in only: fn(out)
    print("wrote", sorted(f for f in os.listdir(out) if f.endswith(".xlsx")))
