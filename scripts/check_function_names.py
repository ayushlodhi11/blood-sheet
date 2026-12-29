"""Checks that formula_names.blood lists exactly the functions in docs/FUNCTIONS.md.

Run: python3 -I scripts/check_function_names.py   (prints "ok" or the differences)
"""
import os, re, sys
root = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..")
doc = set(re.findall(r"`([A-Z][A-Z0-9.]*)`", open(os.path.join(root, "docs", "FUNCTIONS.md"), encoding="utf-8").read()))
src = open(os.path.join(root, "formula_names.blood"), encoding="utf-8").read()
body = src[src.index("pub fn function_names"):src.index("pub fn names_starting")]
listed = set(re.findall(r'"([A-Z][A-Z0-9.]*)"', body))
if doc == listed:
    print("ok", len(doc))
else:
    print("missing:", sorted(doc - listed)); print("extra:", sorted(listed - doc)); sys.exit(1)
