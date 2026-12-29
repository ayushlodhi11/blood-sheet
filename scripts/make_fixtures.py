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
        self.cf = []; self.dv = []; self.row_heights = {}; self.tab = None; self.hidden_cols = []
    def put(self, ref, kind, val=None, f=None, style=0):
        self.cells[ref] = (kind, val, f, style)

def write_xlsx(path, sheets, st, inline=False, names=()):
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
          + '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/></Types>')
    wb = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>'
          + ''.join('<sheet name="%s" sheetId="%d" r:id="rId%d"/>' % (escape(s.name), i, i) for i, s in enumerate(sheets, 1)) + '</sheets>'
          + ('<definedNames>' + ''.join('<definedName name="%s">%s</definedName>' % (n, escape(r)) for n, r in names) + '</definedNames>' if names else '')
          + '<calcPr calcId="191029" fullCalcOnLoad="0"/></workbook>')
    n = len(sheets)
    rels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            + ''.join('<Relationship Id="rId%d" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet%d.xml"/>' % (i, i) for i in range(1, n + 1))
            + '<Relationship Id="rId%d" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="rId%d" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/></Relationships>' % (n + 1, n + 2))
    root = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'
    sx = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="%d" uniqueCount="%d">%s</sst>' % (len(sst), len(sst), ''.join('<si><t xml:space="preserve">%s</t></si>' % escape(s) for s in sst))
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", ct); z.writestr("_rels/.rels", root); z.writestr("xl/workbook.xml", wb)
        z.writestr("xl/_rels/workbook.xml.rels", rels); z.writestr("xl/styles.xml", st.xml()); z.writestr("xl/sharedStrings.xml", sx)
        for k, v in parts.items(): z.writestr(k, v)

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

if __name__ == "__main__":
    out = sys.argv[1] if len(sys.argv) > 1 else os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "testdata", "public")
    os.makedirs(out, exist_ok=True)
    for fn in (fx_arith, fx_functions, fx_formats, fx_layout, fx_types): fn(out)
    print("wrote", sorted(f for f in os.listdir(out) if f.endswith(".xlsx")))
