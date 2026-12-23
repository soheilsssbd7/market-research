#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""ممیزی ساختاریِ سند Word گزارش رایتل.

اجرا:  .venv/bin/python _rightel/qa_report.py
خروجی: فهرست بررسی‌ها با وضعیت PASS/FAIL و شمارنده‌ها.
"""
from __future__ import annotations

import csv
import re
import sys
import zipfile
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn

HERE = Path(__file__).resolve().parent
DOCX = HERE / "RIGHTEL_RESEARCH_REPORT_2026-10-21.docx"
SOURCE = HERE / "RIGHTEL_RESEARCH_WORKING_DOSSIER_2026-10-21.md"
REGISTER = HERE / "RIGHTEL_SOURCE_REGISTER_2026-10-21.csv"

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

results = []


def check(name, ok, detail=""):
    results.append((name, bool(ok), detail))


def main() -> int:
    if not DOCX.is_file():
        print("DOCX not found:", DOCX)
        return 2

    # ---------------------------------------------------------- ZIP integrity
    with zipfile.ZipFile(DOCX) as z:
        bad = z.testzip()
        check("ZIP integrity", bad is None, f"first bad entry: {bad}" if bad else "ok")
        names = set(z.namelist())
        required = ["[Content_Types].xml", "word/document.xml", "word/styles.xml",
                    "word/settings.xml", "word/fontTable.xml",
                    "word/_rels/fontTable.xml.rels"]
        missing = [n for n in required if n not in names]
        check("required parts present", not missing, f"missing: {missing}" if missing else "ok")

        parts = {n: z.read(n) for n in names}

        # --------------------------------------------------- embedded fonts
        ft_xml = parts["word/fontTable.xml"].decode("utf-8")
        rels_xml = parts["word/_rels/fontTable.xml.rels"].decode("utf-8")
        font_parts = sorted(n for n in names if n.startswith("word/fonts/"))
        check("font parts present", len(font_parts) == 2, ", ".join(font_parts))
        check("fontTable declares Vazirmatn", f'w:name="{ "Vazirmatn" }"' in ft_xml)
        check("fontTable declares embedRegular", "w:embedRegular" in ft_xml)
        check("fontTable declares embedBold", "w:embedBold" in ft_xml)

        rel_targets = dict(re.findall(r'Id="(rId\d+)"[^>]*Target="([^"]+)"', rels_xml))
        keys = dict(re.findall(r'r:id="(rId\d+)"[^>]*w:fontKey="(\{[^"]+\})"', ft_xml))
        check("font relationship ids resolve", len(keys) == 2, f"ids={list(keys)}")

        # de-obfuscate and validate the faces
        def deobfuscate(data: bytes, guid: str) -> bytes:
            key = bytes.fromhex(guid.strip("{}").replace("-", ""))[::-1]
            out = bytearray(data)
            for i in range(min(32, len(out))):
                out[i] ^= key[i % 16]
            return bytes(out)

        try:
            from fontTools.ttLib import TTFont
            import io
            for rid, guid in keys.items():
                target = "word/" + rel_targets[rid]
                raw = deobfuscate(parts[target], guid)
                ok_magic = raw[:4] in (b"\x00\x01\x00\x00", b"OTTO", b"true")
                tt = TTFont(io.BytesIO(raw), lazy=True)
                family = tt["name"].getDebugName(1)
                check(f"embedded face {target} valid", ok_magic and family == "Vazirmatn",
                      f"magic={raw[:4]!r} family={family}")
        except ImportError:
            print("  (fontTools not installed — skipping face validation)")

        settings = parts["word/settings.xml"].decode("utf-8")
        check("settings embedTrueTypeFonts", "<w:embedTrueTypeFonts/>" in settings)
        ctypes = parts["[Content_Types].xml"].decode("utf-8")
        check("content-type for odttf", "obfuscatedFont" in ctypes)
        check("header/footer parts",
              any("header" in n for n in names) and any("footer" in n for n in names),
              ", ".join(sorted(n for n in names if "header" in n or "footer" in n)))

    # ------------------------------------------------------------- document
    doc = Document(DOCX)
    body = doc.element.body
    paragraphs = doc.paragraphs
    tables = doc.tables

    # text of everything
    all_text = "\n".join(p.text for p in paragraphs)
    for t in tables:
        for row in t.rows:
            for cell in row.cells:
                all_text += "\n" + cell.text

    words = sum(len(p.text.split()) for p in paragraphs)
    for t in tables:
        for row in t.rows:
            for cell in row.cells:
                words += len(cell.text.split())

    check("paragraph count", len(paragraphs) > 900, f"{len(paragraphs):,}")
    check("table count", len(tables) >= 11, f"{len(tables)}")

    # markdown leftovers
    leftovers = []
    for pattern, label in ((r"\*\*", "bold marker **"),
                           (r"(?m)^\|---", "table separator"),
                           (r"`[^`\n]+`", "inline code"),
                           (r"\[[^\]]+\]\(https?://", "markdown link")):
        hits = re.findall(pattern, all_text)
        if hits:
            leftovers.append(f"{label}×{len(hits)}")
    check("no markdown leftovers", not leftovers, ", ".join(leftovers) or "clean")

    # heading hierarchy
    levels = []
    for p in paragraphs:
        if p.style.name.startswith("Heading "):
            levels.append(int(p.style.name.split()[-1]))
    check("headings present", len(levels) >= 100, f"{len(levels)} headings")
    jumps = [(i, levels[i - 1], levels[i]) for i in range(1, len(levels))
             if levels[i] > levels[i - 1] + 1]
    check("heading hierarchy monotonic", not jumps, f"jumps={jumps[:5]}")

    # RTL
    rtl_paragraphs = 0
    for p in body.iter(qn("w:p")):
        ppr = p.find(qn("w:pPr"))
        if ppr is not None and ppr.find(qn("w:bidi")) is not None:
            rtl_paragraphs += 1
    total_p = len(list(body.iter(qn("w:p"))))
    check("RTL applied to paragraphs", rtl_paragraphs / total_p > 0.9,
          f"{rtl_paragraphs}/{total_p}")

    # tables structure
    bad_tables = []
    for idx, t in enumerate(tables, 1):
        widths = {len(r.cells) for r in t.rows}
        if len(widths) > 1:
            bad_tables.append((idx, sorted(widths)))
    check("table column consistency", not bad_tables, str(bad_tables))

    empty_headers = []
    for idx, t in enumerate(tables, 1):
        if len(t.columns) > 1 and len(t.rows) > 1:
            head = [c.text.strip() for c in t.rows[0].cells]
            if not any(head):
                empty_headers.append(idx)
    check("table headers non-empty", not empty_headers, str(empty_headers))

    # images
    media = [n for n in names if n.startswith("word/media/")]
    check("charts embedded", len(media) == 6, f"{len(media)} media parts")

    # hyperlinks
    ext_links = re.findall(r'Target="(https?://[^"]+)"', rels_xml)
    doc_rels = parts["word/_rels/document.xml.rels"].decode("utf-8")
    ext_links = re.findall(r'Target="(https?://[^"]+)"', doc_rels)
    check("external hyperlinks recorded", len(ext_links) >= 40, f"{len(ext_links)} links")

    # references vs register
    with REGISTER.open(encoding="utf-8-sig", newline="") as fh:
        rows = list(csv.DictReader(fh))
    register_ids = {r["source_id"] for r in rows}
    # شناسه‌هایی که در ردیف‌های دفتر به ادغامِ تکراری‌ها اشاره دارند
    register_blob = " ".join(" ".join(r.values()) for r in rows)
    merged_ids = set(re.findall(r"the former row (R\d{3})", register_blob))
    merged_ids |= set(re.findall(r"(R\d{3}) duplicate URL entry merged", register_blob))
    cited = set()
    for group in re.findall(r"\[((?:R\d{3})(?:\s*,\s*R\d{3})*)\]", all_text):
        cited.update(re.findall(r"R\d{3}", group))
    missing = sorted(cited - register_ids)
    check("all cited ids exist in register", not missing, f"missing={missing[:10]}")
    stray = sorted(set(re.findall(r"\bR\d{3}\b", all_text)) - register_ids - merged_ids)
    check("no unregistered id appears in the document", not stray, f"stray={stray[:10]}")
    check("merged-duplicate ids are documented", merged_ids == {"R013", "R019", "R027"},
          f"merged={sorted(merged_ids)}")

    appendix_ids = set(re.findall(r"\bR\d{3}\b", "\n".join(p.text for p in paragraphs)))
    check("register rows rendered in appendix",
          len(appendix_ids & register_ids) >= 115,
          f"{len(appendix_ids & register_ids)}/{len(register_ids)} ids in document")

    # source coverage: every paragraph of the markdown body is represented
    src_lines = [l.strip() for l in SOURCE.read_text(encoding="utf-8").splitlines()]
    src_paras = [l for l in src_lines if l and not l.startswith(("#", "|"))]
    missing_paras = []
    norm = re.sub(r"\s+", " ", all_text)
    for sp in src_paras:
        body = re.sub(r"^([-*]\s+|\d+[.)]\s+)", "", sp)
        body = re.sub(r"\*\*|`|\*", "", body)
        probe = re.sub(r"\s+", " ", body)[:60]
        if len(probe) > 25 and probe not in norm:
            missing_paras.append(probe)
    check("all markdown paragraphs rendered", not missing_paras,
          f"missing={len(missing_paras)} e.g. {missing_paras[:2]}")

    # metadata
    cp = doc.core_properties
    check("core properties set", bool(cp.title and cp.author and cp.subject),
          f"title={cp.title!r}")

    # ------------------------------------------------------- word accounting
    src_words = len(SOURCE.read_text(encoding="utf-8").split())
    check("word volume consistent with source",
          words > src_words * 0.9,
          f"docx≈{words:,} words vs source {src_words:,} tokens (docx adds cover/TOC/appendix)")

    # ------------------------------------------------------------- report
    print(f"QA: {DOCX.name}")
    print(f"  size={DOCX.stat().st_size:,} bytes | paragraphs={len(paragraphs):,} | "
          f"tables={len(tables)} | words≈{words:,}")
    print(f"  register: {len(rows)} rows | ids cited in docx: {len(cited)} | "
          f"missing: {len(missing)}")
    print()
    failed = 0
    for name, ok, detail in results:
        mark = "PASS" if ok else "FAIL"
        if not ok:
            failed += 1
        print(f"  [{mark}] {name}" + (f" — {detail}" if detail else ""))
    print()
    print(f"{len(results) - failed}/{len(results)} checks passed")
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
