#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""بازتولیدپذیر شمارش متن پروندهٔ رایتل.

قرارداد شمارش (ثابت و قابل بازتولید):
  token = len(text.split())  روی متن خام UTF-8 سند

تفکیک:
  total    : کل سند
  body     : کل منهای سطرهای عنوان، جدول‌های Markdown و کتابنامه
  table    : توکن‌های سطرهای جدول Markdown
  heading  : توکن‌های سطرهای عنوان (#)
  biblio   : توکن‌های بخش کتابنامه
"""
import re
import sys

PATH = sys.argv[1] if len(sys.argv) > 1 else (
    "/home/user/market-research/_rightel/RIGHTEL_RESEARCH_WORKING_DOSSIER_2026-10-21.md"
)

BIB_START = re.compile(r"^##\s+۱۲\)\s+فهرست منابع")

raw = open(PATH, encoding="utf-8").read()
lines = raw.split("\n")

heading_tok = table_tok = biblio_tok = 0
in_biblio = False
n_tables = 0
table_rows = []

for ln in lines:
    if BIB_START.match(ln):
        in_biblio = True
    if ln.startswith("#"):
        heading_tok += len(ln.split())
        continue
    if ln.strip().startswith("|"):
        table_tok += len(ln.split())
        table_rows.append(ln)
        continue
    if in_biblio:
        biblio_tok += len(ln.split())

total = len(raw.split())
body = total - heading_tok - table_tok - biblio_tok

# ---- ساختار جدول‌ها -------------------------------------------------------
tables = []
cur = None
for ln in lines:
    if ln.strip().startswith("|"):
        if cur is None:
            cur = []
        cur.append(ln)
    else:
        if cur:
            tables.append(cur)
            cur = None
if cur:
    tables.append(cur)

bad_cols = []
for ti, tb in enumerate(tables, 1):
    widths = set()
    for r in tb:
        cells = r.strip()
        if cells.startswith("|"):
            cells = cells[1:]
        if cells.endswith("|"):
            cells = cells[:-1]
        widths.add(len(cells.split("|")))
    if len(widths) > 1:
        bad_cols.append((ti, sorted(widths)))

# ---- تیترها ---------------------------------------------------------------
heads = [(len(m.group(1)), m.group(2)) for m in
         (re.match(r"^(#{1,6})\s+(.*)$", l) for l in lines) if m]
jump = []
for i in range(1, len(heads)):
    if heads[i][0] > heads[i - 1][0] + 1:
        jump.append((i, heads[i - 1][0], heads[i][0], heads[i][1][:50]))

print(f"file            : {PATH}")
print(f"lines           : {len(lines)}")
print(f"bytes           : {len(raw.encode('utf-8'))}")
print(f"total tokens    : {total:,}")
print(f"body tokens     : {body:,}")
print(f"table tokens    : {table_tok:,}")
print(f"heading tokens  : {heading_tok:,}")
print(f"biblio tokens   : {biblio_tok:,}")
print(f"markdown tables : {len(tables)}  (rows={sum(len(t) for t in tables)})")
print(f"tables w/ inconsistent columns: {bad_cols if bad_cols else 'none'}")
print(f"heading level jumps           : {jump if jump else 'none'}")
lv = {}
for h, _ in heads:
    lv[h] = lv.get(h, 0) + 1
print(f"heading level histogram       : {dict(sorted(lv.items()))}")
