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
    def get(self, bold=False, fill=None, border=False, fmt=None, wrap=False, align=None, color=None):
        key = (bold, fill, border, fmt, wrap, align, color)
        if key in self.cache: return self.cache[key]
        f = '<font>%s%s<sz val="11"/><name val="Calibri"/></font>' % ("<b/>" if bold else "", '<color rgb="%s"/>' % color if color else "")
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
                + '<cellXfs count="%d">%s</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
                  '<dxfs count="1"><dxf><font><b/></font><fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf></dxfs></styleSheet>' % (len(self.xfs), ''.join(self.xfs)))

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
        x = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">']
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
        x.append('</worksheet>')
        parts['xl/worksheets/sheet%d.xml' % i] = ''.join(x)
    ct = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
          + ''.join('<Override PartName="/xl/worksheets/sheet%d.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' % i for i in range(1, len(sheets) + 1))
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

if __name__ == "__main__":
    out = sys.argv[1] if len(sys.argv) > 1 else os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "testdata", "public")
    os.makedirs(out, exist_ok=True)
    only = sys.argv[2:]   # optional fixture names, e.g. "styles"
    for fn in (fx_arith, fx_functions, fx_formats, fx_layout, fx_types, fx_styles, fx_sheets):
        if not only or fn.__name__[3:] in only: fn(out)
    print("wrote", sorted(f for f in os.listdir(out) if f.endswith(".xlsx")))
