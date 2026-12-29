#!/usr/bin/env python3 -I
"""Excel-fidelity harness for Blood Sheet. Generic: contains no data from any real file.

Usage:
  python3 -I scripts/real_xlsx_check.py FOLDER [--phase inventory|expected|open|formula|edit|save|reopen|all]
                                          [--saved SAVED_FOLDER]
FOLDER holds *.xlsx (real private files or testdata/public). Outputs go to FOLDER/inventory.json,
FOLDER/expected/<name>.json, and a scorecard on stdout.

Phases (OPEN / FORMULA / EDIT / SAVE / REOPEN):
  inventory  parse every part of every file, write inventory.json
  expected   per-file JSON: every formula cell + Excel's cached value + edit pairs (input -> dependents)
  open       load file in Blood Sheet; compare cells vs Excel cache
  formula    recalc every formula; compare vs Excel cache
  edit       apply each edit pair on its own, compare dependents vs expected_after
  save       app writes FOLDER/saved/<name>.xlsx
  reopen     compare FOLDER/saved/<name>.xlsx (or --saved dir) to the original: values, formulas,
             formats, merges, widths; plus zip-part / XML feature diff ("what was lost").
             This phase is REAL (no engine needed) once saved files exist.

Engine hook: set BLOOD_SHEET_ENGINE to a command; it is called as
  $CMD open|recalc|edit|save <in.xlsx> <out.json-or-xlsx> [edits.json]
and must write JSON {sheet_index: {A1: value}} (open/recalc/edit) or an .xlsx (save).
Without it the engine phases print STUB and count as UNPROVEN (never as pass).
"""
import json, os, re, subprocess, sys, zipfile
import xml.etree.ElementTree as ET
from collections import Counter

NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
      "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships"}
M = "{%s}" % NS["m"]
RID = "{%s}id" % NS["r"]

def col2n(c):
    n = 0
    for ch in c: n = n * 26 + ord(ch) - 64
    return n

def split_ref(ref):
    m = re.match(r"([A-Z]+)(\d+)$", ref)
    return m.group(1), int(m.group(2))

def read_xml(z, name):
    try: return ET.fromstring(z.read(name))
    except KeyError: return None

def rel_targets(z, relpath):
    root = read_xml(z, relpath)
    out = {}
    if root is not None:
        for r in root:
            out[r.get("Id")] = r.get("Target")
    return out

def norm_target(base_dir, t):
    if t.startswith("/"): return t[1:]
    parts = (base_dir + "/" + t).split("/")
    res = []
    for p in parts:
        if p == "..": res and res.pop()
        elif p and p != ".": res.append(p)
    return "/".join(res)

def parse(path):
    z = zipfile.ZipFile(path)
    wb = read_xml(z, "xl/workbook.xml")
    rels = rel_targets(z, "xl/_rels/workbook.xml.rels")
    ss = []
    sst = read_xml(z, "xl/sharedStrings.xml")
    if sst is not None:
        for si in sst.findall(M + "si"):
            ss.append("".join(t.text or "" for t in si.iter(M + "t")))
    # styles
    st = read_xml(z, "xl/styles.xml")
    numfmts, xfs, fonts, fills, borders = {}, [], [], [], []
    if st is not None:
        nf = st.find(M + "numFmts")
        if nf is not None:
            for n in nf: numfmts[int(n.get("numFmtId"))] = n.get("formatCode")
        def ser(e): return ET.tostring(e, encoding="unicode") if e is not None else ""
        for tag, lst in (("fonts", fonts), ("fills", fills), ("borders", borders)):
            e = st.find(M + tag)
            if e is not None: lst.extend(ser(c) for c in e)
        cx = st.find(M + "cellXfs")
        if cx is not None:
            for x in cx:
                xfs.append({"numFmtId": int(x.get("numFmtId", 0)), "fontId": int(x.get("fontId", 0)),
                            "fillId": int(x.get("fillId", 0)), "borderId": int(x.get("borderId", 0)),
                            "align": ({k: v for k, v in x.find(M + "alignment").attrib.items()}
                                      if x.find(M + "alignment") is not None else {})})
    def style_of(sid):
        if sid is None or sid >= len(xfs): return None
        x = xfs[sid]
        return {"numFmt": numfmts.get(x["numFmtId"], "builtin:%d" % x["numFmtId"]),
                "font": fonts[x["fontId"]] if x["fontId"] < len(fonts) else "",
                "fill": fills[x["fillId"]] if x["fillId"] < len(fills) else "",
                "border": borders[x["borderId"]] if x["borderId"] < len(borders) else "",
                "align": x["align"]}
    sheets = []
    for i, s in enumerate(wb.find(M + "sheets")):
        target = norm_target("xl", rels[s.get(RID)])
        sh = read_xml(z, target)
        d = {"index": i, "name": s.get("name"), "part": target, "cells": {}, "merges": [], "cols": [],
             "rows_custom_height": 0, "freeze": None, "cf": [], "dv": [], "hyperlinks": 0,
             "tables": 0, "drawings": 0, "charts": 0, "images": 0, "comments": False,
             "autofilter": False, "protection": False, "tabColor": False}
        for c in sh.iter(M + "c"):
            ref = c.get("r"); t = c.get("t"); v = c.find(M + "v"); f = c.find(M + "f")
            val = None
            if t == "s" and v is not None: val = ss[int(v.text)]
            elif t == "inlineStr": val = "".join(x.text or "" for x in c.iter(M + "t"))
            elif t in ("str", "e") and v is not None: val = v.text
            elif t == "b" and v is not None: val = bool(int(v.text))
            elif v is not None and v.text is not None:
                try: val = float(v.text)
                except ValueError: val = v.text
            cell = {"v": val, "t": t or "n"}
            if f is not None:
                cell["f"] = f.text or ""
                if f.get("t"): cell["ftype"] = f.get("t")      # shared / array
                if f.get("t") == "shared" and not f.text: cell["shared_child"] = True
                if f.get("si") is not None: cell["si"] = f.get("si")
                if f.get("ref"): cell["fref"] = f.get("ref")
            if c.get("s"): cell["style"] = style_of(int(c.get("s")))
            if val is not None or f is not None or c.get("s"): d["cells"][ref] = cell
        for mc in sh.iter(M + "mergeCell"): d["merges"].append(mc.get("ref"))
        for col in sh.iter(M + "col"):
            d["cols"].append({"min": int(col.get("min")), "max": int(col.get("max")),
                              "width": col.get("width"), "hidden": col.get("hidden") == "1"})
        d["rows_custom_height"] = sum(1 for r in sh.iter(M + "row") if r.get("customHeight") == "1")
        d["rows_hidden"] = sum(1 for r in sh.iter(M + "row") if r.get("hidden") == "1")
        pane = sh.find(".//" + M + "pane")
        if pane is not None and pane.get("state", "").startswith("frozen"):
            d["freeze"] = pane.get("topLeftCell")
        for cf in sh.iter(M + "conditionalFormatting"):
            d["cf"].append({"sqref": cf.get("sqref"), "rules": [r.get("type") for r in cf]})
        for dv in sh.iter(M + "dataValidation"):
            d["dv"].append({"sqref": dv.get("sqref"), "type": dv.get("type")})
        d["hyperlinks"] = len(list(sh.iter(M + "hyperlink")))
        d["autofilter"] = sh.find(M + "autoFilter") is not None
        d["protection"] = sh.find(M + "sheetProtection") is not None
        d["tabColor"] = sh.find(".//" + M + "tabColor") is not None
        srel = rel_targets(z, "xl/worksheets/_rels/%s.rels" % os.path.basename(target))
        for t in srel.values():
            if "table" in t and "tables/" in t: d["tables"] += 1
            if "drawing" in t: d["drawings"] += 1
            if "comments" in t: d["comments"] = True
        sheets.append(d)
    # drawings -> charts / images
    names = z.namelist()
    charts = [n for n in names if re.match(r"xl/charts/chart\d+\.xml", n)]
    images = [n for n in names if n.startswith("xl/media/")]
    dn = []
    dnode = wb.find(M + "definedNames")
    if dnode is not None: dn = [{"name": n.get("name"), "ref": n.text} for n in dnode]
    return {"sheets": sheets, "defined_names": dn, "charts": len(charts), "images": len(images),
            "parts": sorted(names), "part_sizes": {n: z.getinfo(n).file_size for n in names},
            "numFmts": sorted(set(numfmts.values())), "styles_xf_count": len(xfs),
            "calcChain": "xl/calcChain.xml" in names,
            "pivot": any("pivot" in n for n in names), "vba": "xl/vbaProject.bin" in names,
            "externalLinks": any("externalLink" in n for n in names)}

FUNC_RE = re.compile(r"\b([A-Z][A-Z0-9\.]*)\(")

def functions_in(f):
    f2 = re.sub(r'"[^"]*"', '""', f)
    return FUNC_RE.findall(f2.upper())

def summarize(p):
    nfunc = Counter(); ncell = nform = nshared = narray = nerr = ncross = nabs = 0
    fmts = Counter(); bold = fill = border = wrap = 0
    for s in p["sheets"]:
        for ref, c in s["cells"].items():
            ncell += 1
            if "style" in c and c["style"]:
                fmts[c["style"]["numFmt"]] += 1
                if re.search(r"<(\w+:)?b[ />]", c["style"]["font"]): bold += 1
                if "patternFill" in c["style"]["fill"] and "solid" in c["style"]["fill"]: fill += 1
                if re.search(r'style="(?!none)', c["style"]["border"]): border += 1
                if c["style"]["align"].get("wrapText"): wrap += 1
            if "f" in c:
                nform += 1
                f = c["f"]
                for fn in functions_in(f): nfunc[fn] += 1
                if c.get("ftype") == "shared": nshared += 1
                if c.get("ftype") == "array": narray += 1
                if "!" in f: ncross += 1
                if "$" in f: nabs += 1
            if c["t"] == "e": nerr += 1
    return {"sheets": len(p["sheets"]), "cells": ncell, "formulas": nform, "shared_formula_cells": nshared,
            "array_formulas": narray, "cross_sheet_formulas": ncross, "formulas_with_abs_refs": nabs,
            "error_cells": nerr, "functions": dict(nfunc), "numFmts": dict(fmts),
            "bold_cells": bold, "filled_cells": fill, "bordered_cells": border, "wrapped_cells": wrap,
            "merged_ranges": sum(len(s["merges"]) for s in p["sheets"]),
            "sheets_with_col_widths": sum(1 for s in p["sheets"] if s["cols"]),
            "sheets_frozen": sum(1 for s in p["sheets"] if s["freeze"]),
            "cf_blocks": sum(len(s["cf"]) for s in p["sheets"]),
            "dv_blocks": sum(len(s["dv"]) for s in p["sheets"]),
            "tables": sum(s["tables"] for s in p["sheets"]), "charts": p["charts"], "images": p["images"],
            "defined_names": len(p["defined_names"]), "autofilter_sheets": sum(1 for s in p["sheets"] if s["autofilter"]),
            "hyperlinks": sum(s["hyperlinks"] for s in p["sheets"]),
            "comments_sheets": sum(1 for s in p["sheets"] if s["comments"]),
            "hidden_rows": sum(s.get("rows_hidden", 0) for s in p["sheets"]),
            "custom_row_heights": sum(s["rows_custom_height"] for s in p["sheets"]),
            "pivot": p["pivot"], "vba": p["vba"], "external_links": p["externalLinks"]}

# ---- tiny evaluator for edit-pair expectations (SUM/AVERAGE/MIN/MAX/COUNT + arithmetic only) -------
REF_RE = re.compile(r"(?<![A-Za-z!'\.])\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?(?![\w\(])")

def refs_of(f, sheet_has_prefix_ok=False):
    if "!" in f: return None  # cross-sheet: leave to engine
    out = []
    for m in REF_RE.finditer(re.sub(r'"[^"]*"', '""', f)):
        c1, r1, c2, r2 = m.groups()
        if c2:
            for c in range(col2n(c1), col2n(c2) + 1):
                for r in range(int(r1), int(r2) + 1): out.append((c, r))
        else: out.append((col2n(c1), int(r1)))
    return out

def n2col(n):
    s = ""
    while n: n, r = divmod(n - 1, 26); s = chr(65 + r) + s
    return s

def mini_eval(f, getv):
    """returns number or None if unsupported."""
    if "!" in f or '"' in f: return None
    for fn in functions_in(f):
        if fn not in ("SUM", "AVERAGE", "MIN", "MAX", "COUNT"): return None
    def rng(m):
        c1, r1, c2, r2 = m.groups()
        vals = [getv(n2col(c) + str(r)) for c in range(col2n(c1), col2n(c2) + 1) for r in range(int(r1), int(r2) + 1)]
        return "[" + ",".join(repr(v) for v in vals if isinstance(v, (int, float))) + "]"
    e = re.sub(r"\$?([A-Z]{1,3})\$?(\d+):\$?([A-Z]{1,3})\$?(\d+)", rng, f)
    def one(m):
        v = getv(m.group(1) + m.group(2))
        return repr(v if isinstance(v, (int, float)) else 0)
    e = re.sub(r"(?<![A-Za-z\[,])\$?([A-Z]{1,3})\$?(\d+)(?![\w\(])", one, e)
    e = e.replace("^", "**").replace("<>", "!=")
    try:
        env = {"SUM": lambda *a: sum(sum(x) if isinstance(x, list) else x for x in a),
               "AVERAGE": lambda *a: (lambda l: sum(l) / len(l))([y for x in a for y in (x if isinstance(x, list) else [x])]),
               "MIN": lambda *a: min(y for x in a for y in (x if isinstance(x, list) else [x])),
               "MAX": lambda *a: max(y for x in a for y in (x if isinstance(x, list) else [x])),
               "COUNT": lambda *a: sum(len(x) if isinstance(x, list) else 1 for x in a)}
        return float(eval(e, {"__builtins__": {}}, env))
    except Exception:
        return None

def edit_pairs(p, limit=3):
    """pick numeric input cells that formulas depend on; list direct+transitive dependents and the
    value after bumping the input by +1, where the mini-evaluator can compute it."""
    pairs = []
    for s in p["sheets"]:
        cells = s["cells"]
        deps = {}   # input ref -> formula refs
        for ref, c in cells.items():
            if "f" not in c or not c["f"]: continue
            rs = refs_of(c["f"])
            if not rs: continue
            for (col, row) in rs[:400]:
                deps.setdefault(n2col(col) + str(row), []).append(ref)
        inputs = [r for r in deps if r in cells and "f" not in cells[r] and isinstance(cells[r]["v"], float)]
        inputs.sort(key=lambda r: -len(deps[r]))
        for inp in inputs[:limit]:
            newv = cells[inp]["v"] + 1
            vals = {r: c["v"] for r, c in cells.items()}
            vals[inp] = newv
            affected, queue = [], list(deps[inp])
            while queue and len(affected) < 50:
                r = queue.pop(0)
                if r in affected: continue
                affected.append(r); queue.extend(deps.get(r, []))
            res = []
            for r in affected:   # naive order; repeat to settle chains
                pass
            for _ in range(3):
                for r in affected:
                    v = mini_eval(cells[r]["f"], lambda a: vals.get(a))
                    if v is not None: vals[r] = v
            for r in affected:
                ok = mini_eval(cells[r]["f"], lambda a: vals.get(a)) is not None
                res.append({"cell": r, "formula": cells[r]["f"], "before": cells[r]["v"],
                            "expected_after": vals[r] if ok else None, "needs_engine": not ok})
            pairs.append({"sheet": s["index"], "input": inp, "old": cells[inp]["v"], "new": newv, "dependents": res})
    return pairs[:limit * 2]

def num_eq(a, b):
    if isinstance(a, (int, float)) and isinstance(b, (int, float)) and not isinstance(a, bool):
        return abs(a - b) <= 1e-9 * max(1, abs(a), abs(b))
    return a == b

def write_expected(path, outdir, p):
    exp = {"sheets": [], "edit_pairs": edit_pairs(p)}
    for s in p["sheets"]:
        fl = []
        for ref, c in s["cells"].items():
            if "f" in c:
                fl.append({"sheet": s["index"], "ref": ref, "formula": c["f"], "ftype": c.get("ftype"),
                           "shared_child": c.get("shared_child", False), "cached": c["v"], "cached_type": c["t"]})
        exp["sheets"].append({"index": s["index"], "formulas": fl,
                              "values": {r: c["v"] for r, c in s["cells"].items() if "f" not in c and c["v"] is not None}})
    os.makedirs(outdir, exist_ok=True)
    json.dump(exp, open(os.path.join(outdir, os.path.basename(path)[:-5] + ".json"), "w"), indent=1)
    return exp

# ---- engine hook ------------------------------------------------------------------------------
def engine(kind, src, out, extra=None):
    cmd = os.environ.get("BLOOD_SHEET_ENGINE")
    if not cmd: return None
    args = cmd.split() + [kind, src, out] + ([extra] if extra else [])
    r = subprocess.run(args, capture_output=True, text=True)
    return r.returncode == 0

def compare_engine_values(exp, got, formulas_only):
    tot = ok = 0
    for s in exp["sheets"]:
        g = got.get(str(s["index"]), {})
        for f in s["formulas"]:
            tot += 1; ok += num_eq(g.get(f["ref"]), f["cached"])
        if not formulas_only:
            for r, v in s["values"].items():
                tot += 1; ok += num_eq(g.get(r), v)
    return ok, tot

def run_edits(pairs, src, tmp, ep):
    """Apply each recorded edit on its own; compare every dependent the mini-evaluator could
    compute. Dependents it could not compute (needs_engine) are counted, not passed."""
    if not pairs: return "n/a (no input->dependent sets)"
    if not os.environ.get("BLOOD_SHEET_ENGINE"): return "%d sets recorded; STUB(stage 2) UNPROVEN" % len(pairs)
    ok = tot = unchecked = 0
    for i, pair in enumerate(pairs):
        one = ep[:-5] + ".%d.json" % i
        json.dump([pair], open(one, "w"), indent=1)
        if not engine("edit", src, tmp, one): return "engine failed on set %d" % i
        got = json.load(open(tmp)).get(str(pair["sheet"]), {})
        tot += 1; ok += num_eq(got.get(pair["input"]), pair["new"])
        for d in pair["dependents"]:
            if d["needs_engine"]: unchecked += 1; continue
            tot += 1; ok += num_eq(got.get(d["cell"]), d["expected_after"])
        os.remove(one)
    return "%s (%d/%d)%s" % (pct(ok, tot), ok, tot, "; %d dependents need the engine (UNPROVEN)" % unchecked if unchecked else "")

# ---- reopen: compare saved vs original --------------------------------------------------------
def diff_files(orig, saved):
    a, b = parse(orig), parse(saved)
    r = {"cells_total": 0, "value_match": 0, "formulas_total": 0, "formula_roundtrip": 0, "format_match": 0,
         "format_total": 0, "merges_equal": [], "widths_equal": [], "lost": []}
    for sa, sb in zip(a["sheets"], b["sheets"]):
        for ref, c in sa["cells"].items():
            d = sb["cells"].get(ref, {})
            r["cells_total"] += 1
            r["value_match"] += num_eq(c["v"], d.get("v"))
            if "f" in c:
                r["formulas_total"] += 1
                r["formula_roundtrip"] += (norm_f(c.get("f")) == norm_f(d.get("f")))
            if c.get("style"):
                r["format_total"] += 1
                r["format_match"] += (c["style"] == d.get("style"))
        r["merges_equal"].append(sorted(sa["merges"]) == sorted(sb["merges"]))
        wa = {(x["min"], x["max"]): x["width"] for x in sa["cols"]}
        wb_ = {(x["min"], x["max"]): x["width"] for x in sb["cols"]}
        r["widths_equal"].append(wa == wb_)
    sa_, sb_ = summarize(a), summarize(b)
    for k, v in sa_.items():
        if k in ("functions", "numFmts"): continue
        if v and sb_.get(k) != v: r["lost"].append("%s: %s -> %s" % (k, v, sb_.get(k)))
    r["parts_lost"] = sorted(set(re.sub(r"\d+", "N", n) for n in a["parts"]) - set(re.sub(r"\d+", "N", n) for n in b["parts"]))
    r["parts_added"] = sorted(set(re.sub(r"\d+", "N", n) for n in b["parts"]) - set(re.sub(r"\d+", "N", n) for n in a["parts"]))
    return r

def structure_problems(path):
    """Package checks a spreadsheet app does before it offers to repair a file: every part has a
    content type, every internal relationship points at a part that exists, XML parses."""
    z = zipfile.ZipFile(path); names = set(z.namelist()); probs = []
    ct = read_xml(z, "[Content_Types].xml")
    if ct is None: return ["no [Content_Types].xml"]
    CT = "{http://schemas.openxmlformats.org/package/2006/content-types}"
    defaults = {e.get("Extension").lower() for e in ct.iter(CT + "Default")}
    overrides = {e.get("PartName").lstrip("/") for e in ct.iter(CT + "Override")}
    for n in names:
        if n.endswith("/"): continue
        if n not in overrides and n.rsplit(".", 1)[-1].lower() not in defaults: probs.append("no content type: part")
    for o in overrides:
        if o not in names: probs.append("content type for a missing part")
    for n in names:
        if n.endswith(".xml") or n.endswith(".rels"):
            try: ET.fromstring(z.read(n))
            except ET.ParseError: probs.append("XML does not parse")
        if not n.endswith(".rels"): continue
        base = os.path.dirname(os.path.dirname(n))
        for r in ET.fromstring(z.read(n)):
            if r.get("TargetMode") == "External": continue
            if norm_target(base, r.get("Target")) not in names: probs.append("relationship to a missing part")
    return sorted(set(probs))

def norm_f(f): return re.sub(r"\s+", "", (f or "")).upper().lstrip("=")

def pct(a, b): return "n/a" if not b else "%.1f%%" % (100.0 * a / b)

def main():
    args = sys.argv[1:]
    if not args or args[0] in ("-h", "--help"): print(__doc__); return
    folder = args[0]
    phase = args[args.index("--phase") + 1] if "--phase" in args else "all"
    saved = args[args.index("--saved") + 1] if "--saved" in args else os.path.join(folder, "saved")
    files = sorted(f for f in os.listdir(folder) if f.endswith(".xlsx"))
    inv, card = {}, []
    for f in files:
        p = parse(os.path.join(folder, f)); inv[f] = {"summary": summarize(p), "parse": p}
    if phase in ("inventory", "all"):
        json.dump(inv, open(os.path.join(folder, "inventory.json"), "w"), indent=1, default=str)
        print("inventory.json written for %d files" % len(files))
    for f in files:
        p = inv[f]["parse"]; row = {"file": f, "formulas": inv[f]["summary"]["formulas"]}
        exp = None
        if phase in ("expected", "all", "open", "formula", "edit", "save", "reopen"):
            exp = write_expected(os.path.join(folder, f), os.path.join(folder, "expected"), p)
        src = os.path.join(folder, f)
        os.makedirs(saved, exist_ok=True)
        tmp = os.path.join(folder, "expected", f[:-5] + ".engine.json")
        for ph, kind, stage, formulas_only in (("open", "open", 3, False), ("formula", "recalc", 2, True)):
            if phase in (ph, "all"):
                if engine(kind, src, tmp):
                    ok, tot = compare_engine_values(exp, json.load(open(tmp)), formulas_only)
                    row[ph] = "%s (%d/%d)" % (pct(ok, tot), ok, tot)
                else: row[ph] = "STUB(stage %d) UNPROVEN" % stage
        if phase in ("edit", "all"):
            ep = os.path.join(folder, "expected", f[:-5] + ".edits.json")
            json.dump(exp["edit_pairs"], open(ep, "w"), indent=1)
            row["edit"] = run_edits(exp["edit_pairs"], src, tmp, ep)
        if phase in ("save", "all"):
            out = os.path.join(saved, f)
            if os.environ.get("BLOOD_SHEET_ENGINE"): engine("save", src, out)
            row["save"] = "written" if os.path.exists(out) else "STUB(stage 3) UNPROVEN"
        if phase in ("reopen", "all"):
            out = os.path.join(saved, f)
            if os.path.exists(out):
                d = diff_files(src, out)
                row["reopen"] = {"value_match": pct(d["value_match"], d["cells_total"]),
                                 "formula_roundtrip": pct(d["formula_roundtrip"], d["formulas_total"]),
                                 "format_match": pct(d["format_match"], d["format_total"]),
                                 "merges_all_equal": all(d["merges_equal"]), "widths_all_equal": all(d["widths_equal"]),
                                 "lost": d["lost"], "parts_lost": d["parts_lost"], "parts_added": d["parts_added"],
                                 "structure_problems": structure_problems(out)}
            else: row["reopen"] = "no saved file (needs stage 3)"
        card.append(row)
    print("\nFIDELITY SCORECARD")
    for r in card:
        print(json.dumps(r, default=str))
    return card

if __name__ == "__main__":
    main()
