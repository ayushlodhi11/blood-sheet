#!/usr/bin/env python3
"""Style round-trip check with openpyxl (an independent reader).

  python3 scripts/style_check.py <dir-of-xlsx> [--engine ./sheet] [--edits]

For every .xlsx in the folder: save it through `sheet --headless save`, reread
both files with openpyxl and compare, per cell, the font (bold, italic,
underline, strike, size, colour), fill, borders (style and colour per side),
number format and alignment; plus merges, column widths (2 decimals), row
heights, hidden rows and columns, frozen panes, autofilter and tab colour.

With --edits it also applies toolbar commands through `sheet --headless style`
to a copy and checks that the edited cells got the new style, every other cell
kept its style, and the style table grew by at most one entry per command
(identical styles share one entry).

Prints one JSON line per file and a summary line. Only counts are printed for
files outside testdata/public, so it is safe to run on private files.
"""
import json
import os
import subprocess
import sys
import tempfile
import zipfile
import re

import openpyxl


def color_key(c):
    if c is None:
        return None
    t = c.type
    if t == "rgb":
        v = c.rgb if isinstance(c.rgb, str) else None
        return ("rgb", v)
    if t == "theme":
        return ("theme", c.theme, round(c.tint or 0.0, 6))
    if t == "indexed":
        return ("indexed", c.indexed)
    return (t,)


def side_key(s):
    return (s.style, color_key(s.color) if s.style else None)


def cell_style(c):
    f = c.font
    fl = c.fill
    b = c.border
    a = c.alignment
    return {
        "font": (bool(f.b), bool(f.i), f.u or None, bool(f.strike), float(f.sz) if f.sz else None, color_key(f.color)),
        "fill": (fl.fill_type, color_key(fl.fgColor) if fl.fill_type else None, color_key(fl.bgColor) if fl.fill_type else None),
        "border": tuple(side_key(x) for x in (b.left, b.right, b.top, b.bottom)),
        "numfmt": c.number_format,
        "align": (a.horizontal, a.vertical, bool(a.wrap_text), int(a.indent or 0)),
    }


def sheet_layout(ws):
    widths = {}
    hidden_cols = set()
    for k, d in ws.column_dimensions.items():
        if d.customWidth or d.width:
            for col in range(d.min or 0, (d.max or 0) + 1):
                widths[col] = round(d.width, 2) if d.width else None
        if d.hidden:
            for col in range(d.min or 0, (d.max or 0) + 1):
                hidden_cols.add(col)
    heights = {}
    hidden_rows = set()
    for r, d in ws.row_dimensions.items():
        if d.ht is not None and d.customHeight:
            heights[r] = round(d.ht, 2)
        if d.hidden:
            hidden_rows.add(r)
    return {
        "merges": sorted(str(m) for m in ws.merged_cells.ranges),
        "widths": widths,
        "hidden_cols": sorted(hidden_cols),
        "heights": heights,
        "hidden_rows": sorted(hidden_rows),
        "freeze": ws.freeze_panes,
        "filter": ws.auto_filter.ref,
        "tab": color_key(ws.sheet_properties.tabColor),
    }


def xf_count(path):
    with zipfile.ZipFile(path) as z:
        names = z.namelist()
        if "xl/styles.xml" not in names:
            return 0
        x = z.read("xl/styles.xml").decode("utf-8", "replace")
    m = re.search(r"<cellXfs[^>]*>(.*?)</cellXfs>", x, re.S)
    return len(re.findall(r"<xf\b", m.group(1))) if m else 0


def styles_of(path):
    wb = openpyxl.load_workbook(path)
    out = {}
    lay = {}
    for i, ws in enumerate(wb.worksheets):
        for row in ws.iter_rows():
            for c in row:
                if c.has_style or c.value is not None:
                    out[(i, c.coordinate)] = cell_style(c)
        lay[i] = sheet_layout(ws)
    return out, lay


def compare(a, b):
    """Fields that differ between two cell->style maps (missing = default style)."""
    default = None
    diffs = {}
    keys = set(a) | set(b)
    same = 0
    for k in keys:
        sa = a.get(k)
        sb = b.get(k)
        if sa is None or sb is None:
            if default is None:
                default = cell_style(openpyxl.Workbook().active["A1"])
            sa = sa or default
            sb = sb or default
        bad = [f for f in sa if sa[f] != sb[f]]
        if bad:
            for f in bad:
                diffs.setdefault(f, []).append(k)
        else:
            same += 1
    return same, len(keys), diffs


def run(engine, *args):
    r = subprocess.run([engine, "--headless", *args], capture_output=True, text=True)
    if r.returncode != 0:
        raise RuntimeError(r.stderr.strip() or f"exit {r.returncode}")


def edit_ops(styles, lay):
    """Toolbar commands for the first sheet, chosen from cells that exist."""
    merged = set()
    for m in lay.get(0, {}).get("merges", []):
        for row in openpyxl.utils.cell.rows_from_range(m):
            merged.update(row)
    cells = sorted(k[1] for k in styles if k[0] == 0 and k[1] not in merged)
    if not cells:
        return [], {}
    first = cells[0]
    ops = [
        {"sheet": 0, "range": first, "op": "bold", "arg": ""},
        {"sheet": 0, "range": first, "op": "fill", "arg": "FFFFE699"},
        {"sheet": 0, "range": first, "op": "format", "arg": "#,##0.00"},
        {"sheet": 0, "range": first, "op": "align", "arg": "center"},
        {"sheet": 0, "range": first, "op": "border", "arg": "all:thin"},
    ]
    return ops, {"cell": first}


def main():
    args = sys.argv[1:]
    folder = args[0]
    engine = os.path.abspath(args[args.index("--engine") + 1]) if "--engine" in args else os.path.abspath("sheet")
    do_edits = "--edits" in args
    public = os.path.basename(os.path.normpath(folder)) == "public"
    files = sorted(f for f in os.listdir(folder) if f.lower().endswith(".xlsx") and not f.startswith("~$"))
    tmp = tempfile.mkdtemp()
    total_same = total_cells = 0
    layout_ok = 0
    edit_ok = 0
    problems = []
    for n, name in enumerate(files):
        label = name if public else f"file{n + 1}"
        src = os.path.join(folder, name)
        out = os.path.join(tmp, f"saved{n}.xlsx")
        rec = {"file": label}
        try:
            run(engine, "save", src, out)
            sa, la = styles_of(src)
            sb, lb = styles_of(out)
            same, cells, diffs = compare(sa, sb)
            total_same += same
            total_cells += cells
            rec["styles"] = f"{same}/{cells}"
            rec["diff_fields"] = {f: len(v) for f, v in diffs.items()}
            if public and diffs:
                rec["diff_cells"] = {f: [c for _, c in v[:5]] for f, v in diffs.items()}
            lay_diff = [f"{i}.{k}" for i in la for k in la[i] if la[i][k] != lb.get(i, {}).get(k)]
            rec["layout"] = "equal" if not lay_diff else (lay_diff if public else len(lay_diff))
            if not lay_diff:
                layout_ok += 1
            rec["xfs"] = [xf_count(src), xf_count(out)]
            if do_edits:
                ops, info = edit_ops(sa, la)
                if ops:
                    opsf = os.path.join(tmp, f"ops{n}.json")
                    with open(opsf, "w") as fh:
                        json.dump(ops, fh, separators=(",", ":"))
                    edited = os.path.join(tmp, f"edited{n}.xlsx")
                    run(engine, "style", src, edited, opsf)
                    se, le = styles_of(edited)
                    key = (0, info["cell"])
                    got = se.get(key)
                    # Bold toggles, like the toolbar button.
                    want_ok = bool(got) and got["font"][0] != sa[key]["font"][0] and got["fill"][1] == ("rgb", "FFFFE699") and got["numfmt"] == "#,##0.00" and got["align"][0] == "center" and all(s[0] == "thin" for s in got["border"])
                    others = {k: v for k, v in sa.items() if k != key}
                    rest = {k: v for k, v in se.items() if k != key}
                    s2, c2, d2 = compare(others, rest)
                    grow = xf_count(edited) - xf_count(src)
                    lay_e = [f"{i}.{k}" for i in la for k in la[i] if la[i][k] != le.get(i, {}).get(k)]
                    ok = want_ok and not d2 and grow <= len(ops) and not lay_e
                    edit_ok += 1 if ok else 0
                    rec["edit"] = {"applied": want_ok, "others_kept": f"{s2}/{c2}", "xfs_added": grow, "layout": "equal" if not lay_e else len(lay_e)}
        except Exception as e:  # noqa: BLE001
            rec["error"] = str(e)[:200] if public else type(e).__name__
            problems.append(label)
        print(json.dumps(rec, ensure_ascii=False))
    pct = 100.0 * total_same / total_cells if total_cells else 100.0
    summary = {"files": len(files), "cell_styles_equal": f"{total_same}/{total_cells} ({pct:.1f}%)", "layout_equal": f"{layout_ok}/{len(files)}", "errors": len(problems)}
    if do_edits:
        summary["edits_ok"] = f"{edit_ok}/{len(files)}"
    print(json.dumps({"summary": summary}))


if __name__ == "__main__":
    main()
