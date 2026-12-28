# -*- coding: utf-8 -*-
"""Structural and formatting audit for the generated Word report."""

from __future__ import annotations

import json
import re
import sys
import zipfile
from pathlib import Path

import fitz
from docx import Document
from docx.oxml.ns import qn

from report_content import EXPERIMENTS, SECTION_TITLES


HERE = Path(__file__).resolve().parent
BASE = HERE.parent
DOCX = BASE / "06-数值计算-自动化2403-高子明.docx"
OUTPUT = BASE / "结果" / "run_all_output.txt"


def main(pdf_path: str):
    doc = Document(DOCX)
    paragraphs = doc.paragraphs
    errors = []

    # Formal black-and-white layout: two sections, logo on cover, empty header
    # on cover/TOC, centered header on body pages, and centered page numbers.
    formal_header = "武汉理工大学《数值计算A》实验报告"
    if len(doc.sections) != 2:
        errors.append(f"Section count {len(doc.sections)} != 2")
    if len(doc.inline_shapes) < 1:
        errors.append("Cover calligraphy logo missing")
    if doc.sections[0].header.paragraphs[0].text.strip():
        errors.append("Header should be empty before the body")
    if formal_header not in doc.sections[1].header.paragraphs[0].text:
        errors.append("Formal report header missing on body section")
    if not doc.sections[0].different_first_page_header_footer:
        errors.append("Cover header/footer should be suppressed")
    for idx in (0, 1):
        if not doc.sections[idx].footer.paragraphs[0].text.strip():
            errors.append(f"Page-number footer missing on section {idx}")
    cover_title = [p for p in paragraphs if p.text == "数值计算实验"]
    if not cover_title or not cover_title[0].runs or abs(cover_title[0].runs[0].font.size.pt - 42) > 0.01:
        errors.append("Cover title size is not 42 pt")

    h1 = [p for p in paragraphs if p.style.name == "Heading 1"]
    h2 = [p for p in paragraphs if p.style.name == "Heading 2"]
    h3 = [p for p in paragraphs if p.style.name == "Heading 3"]

    if [p.text for p in h1] != [e["title"] for e in EXPERIMENTS]:
        errors.append("H1 titles/order mismatch")
    if len(h2) != 24:
        errors.append(f"H2 count {len(h2)} != 24")
    if len(h3) != 21:
        errors.append(f"H3 count {len(h3)} != 21")

    for i, p in enumerate(h1):
        expected = SECTION_TITLES * 0  # keep linter quiet about unused patterns
        runs = [r for r in p.runs if r.text.strip()]
        if not runs or abs(runs[0].font.size.pt - 16) > 0.01 or not runs[0].bold:
            errors.append(f"H1 font mismatch at experiment {i + 1}")
    for p in h2 + h3:
        runs = [r for r in p.runs if r.text.strip()]
        if not runs or abs(runs[0].font.size.pt - 12) > 0.01 or not runs[0].bold:
            errors.append(f"Subheading font mismatch: {p.text}")

    # Every subsection heading must belong to the expected experiment and order.
    titles = []
    current = None
    for p in paragraphs:
        if p.style.name == "Heading 1":
            current = [p.text]
            titles.append(current)
        elif p.style.name == "Heading 2" and current is not None:
            current.append(p.text)
    expected_sections = [SECTION_TITLES] * len(EXPERIMENTS)
    if [t[1:] for t in titles] != expected_sections:
        errors.append("H2 sequence mismatch")

    # Labels: exactly one of each for all 21 examples.
    label_counts = {
        "题目：": 0,
        "Matlab 窗口命令：": 0,
        "answer：": 0,
    }
    for p in paragraphs:
        for label in label_counts:
            if p.text.startswith(label):
                label_counts[label] += 1
    if label_counts != {"题目：": 21, "Matlab 窗口命令：": 21, "answer：": 21}:
        errors.append(f"Label counts mismatch: {label_counts}")

    # Source files must appear verbatim as monospaced paragraphs.
    code_paras = [
        p
        for p in paragraphs
        if p.runs
        and p.runs[0].font.size is not None
        and abs(p.runs[0].font.size.pt - 8.5) < 0.01
        and p.runs[0].font.name == "Consolas"
    ]
    code_texts = [p.text for p in code_paras]
    all_texts = [p.text for p in paragraphs]
    for exp in EXPERIMENTS:
        src = (BASE / "代码" / exp["file"]).read_text(encoding="utf-8-sig").splitlines()
        found = False
        for i in range(0, len(all_texts) - len(src) + 1):
            if all_texts[i : i + len(src)] == src:
                found = True
                break
        if not found:
            errors.append(f"Source not found verbatim: {exp['file']}")

    # No unrendered markup in prose (code blocks are excluded).
    for p in paragraphs:
        if p in code_paras:
            continue
        if re.search(r"\*\*|_\{|\^\{", p.text):
            errors.append(f"Unrendered markup: {p.text[:80]}")

    # Body text size: all non-code body runs must be 10.5 pt (5号).
    bad_body = []
    for p in paragraphs:
        if p in code_paras or p.style.name.startswith("Heading"):
            continue
        if p.text.startswith("实验") and "\t" in p.text:
            continue  # TOC level-1 entry
        if p.text.startswith("目录"):
            continue
        if not p.text.strip():
            continue
        # Cover and TOC use their own sizes; they are before the first H1.
        first_h1_index = paragraphs.index(h1[0])
        if paragraphs.index(p) < first_h1_index:
            continue
        for r in p.runs:
            if not r.text.strip():
                continue
            if r.font.size is None or abs(r.font.size.pt - 10.5) > 0.01:
                bad_body.append((p.text[:30], r.text[:20], r.font.size.pt if r.font.size else None))
    if bad_body:
        errors.append(f"Non-10.5pt body runs: {bad_body[:5]}")

    # Bookmarks, PAGEREF fields and updateFields.
    with zipfile.ZipFile(DOCX) as zf:
        xml = zf.read("word/document.xml").decode("utf-8")
        settings = zf.read("word/settings.xml").decode("utf-8")
    bookmark_names = re.findall(r'w:bookmarkStart[^>]*w:name="([^"]+)"', xml)
    if len(bookmark_names) != 32 or len(set(bookmark_names)) != 32:
        errors.append(f"Bookmark count/name issue: {len(bookmark_names)}")
    if xml.count("PAGEREF ") != 32:
        errors.append(f"PAGEREF count {xml.count('PAGEREF ')} != 32")
    if 'w:name="bmExp1"' not in xml or 'w:name="bmExp8Sec3"' not in xml:
        errors.append("Expected bookmarks missing")
    if "<w:updateFields" not in settings:
        errors.append("updateFields not enabled")

    # PDF-side checks: 18 pages, page 1 cover, page 2 TOC, content starts page 3.
    pdf = fitz.open(pdf_path)
    page_texts = [page.get_text("text") for page in pdf]
    if len(page_texts) != 18:
        errors.append(f"PDF page count {len(page_texts)} != 18")
    cover_blob = page_texts[0]
    for needle in [
        "数值计算实验",
        "数值计算A",
        "人工智能学院",
        "自动化2403",
        "高子明",
        "1024003765",
        "高秉建",
    ]:
        if needle not in cover_blob:
            errors.append(f"Cover missing: {needle}")
    if formal_header in cover_blob:
        errors.append("Header should be hidden on the cover")
    if formal_header in page_texts[1]:
        errors.append("Header should be hidden on the TOC page")
    if formal_header not in page_texts[2]:
        errors.append("Formal header missing on body page 3")
    if page_texts[1].strip().splitlines()[0].strip() != "2":
        errors.append("TOC page number is not 2")
    if "3" not in [line.strip() for line in page_texts[2].splitlines()[:3]]:
        errors.append("First body page number is not 3")
    if "目录" not in page_texts[1]:
        errors.append("TOC missing on page 2")
    if "实验一" not in page_texts[2] or "算法的数学原理" not in page_texts[2]:
        errors.append("Content does not start on page 3")

    # No blue text anywhere (formal black/gray/white report).
    blue_spans = []
    for page in pdf:
        for block in page.get_text("dict")["blocks"]:
            for line in block.get("lines", []):
                for span in line.get("spans", []):
                    color = span.get("color", 0)
                    red = (color >> 16) & 255
                    green = (color >> 8) & 255
                    blue = color & 255
                    if blue > red + 20 and blue > green + 20 and blue > 80:
                        blue_spans.append((page.number + 1, span.get("text", ""), color))
    if blue_spans:
        errors.append(f"Blue text found: {blue_spans[:5]}")

    # Every TOC entry printed on page 2 with the resolved page number.
    toc_map = json.loads((HERE / "toc_pages.json").read_text(encoding="utf-8"))
    toc_plain = page_texts[1]
    for idx, entry in enumerate(toc_map):
        exp = EXPERIMENTS[idx]
        # Title line ends with its page number.
        if not re.search(re.escape(exp["title"]) + r"[.\s]+" + str(entry["title"]) + r"\b", toc_plain):
            errors.append(f"TOC title line mismatch: {exp['title']}")
        for j, sec_title in enumerate(SECTION_TITLES):
            if not re.search(
                re.escape(sec_title) + r"[.\s]+" + str(entry["sections"][j]) + r"\b",
                toc_plain,
            ):
                errors.append(f"TOC section line mismatch: {exp['title']} / {sec_title}")

    # Output file and code checks.
    out_text = OUTPUT.read_text(encoding="utf-8")
    required_raw_tokens = [
        "0.5671407633", "0.6411840320", "1.4655751022", "1.4655771837",
        "0.500000+0.866025i", "1.466", "3.631980805566", "0.904788217873",
        "0.351262533523", "12.000000 -46.000000 -58.000000",
        "-91520.987466 -142902.170800 -91519.987466",
        "-2.999710 7.999680 -1.999985",
        "27169268065750028662865720955109376.000000",
        "10.714286", "10.722756", "0.330374", "0.980195", "0.697461",
        "71.093750", "0.790616", "0.651785", "1.492422", "0.11140235",
        "0.83466962", "1.493650", "0.94608331", "0.11157238", "0.83565941",
    ]
    for token in required_raw_tokens:
        if token not in out_text:
            errors.append(f"Missing in run_all_output: {token}")

    forbidden = re.compile(
        r"\b(fzero|polyfit|integral|quad|quadl|trapz|cumtrapz|interp1|roots|vpasolve|fsolve)\b",
        re.I,
    )
    for exp in EXPERIMENTS:
        src = (BASE / "代码" / exp["file"]).read_text(encoding="utf-8-sig")
        if forbidden.search(src):
            errors.append(f"Forbidden builtin in {exp['file']}")
    run_all = (BASE / "代码" / "run_all.m").read_text(encoding="utf-8-sig")
    if forbidden.search(run_all):
        errors.append("Forbidden builtin in run_all.m")
    for exp in EXPERIMENTS:
        func = exp["file"].replace(".m", "")
        if func not in run_all:
            errors.append(f"{func} not called in run_all.m")
    if "inline(" not in run_all:
        errors.append("inline() not used in run_all.m")

    print("Pages:", len(page_texts))
    print("Headings H1/H2/H3:", len(h1), len(h2), len(h3))
    print("Examples label counts:", label_counts)
    print("Consolas code paragraphs:", len(code_paras))
    print("Bookmarks:", len(bookmark_names), "PAGEREF fields:", xml.count("PAGEREF "))
    print("Body runs checked: OK" if not bad_body else f"Bad body runs: {len(bad_body)}")
    if errors:
        print("ERRORS:")
        for e in errors:
            print(" -", e)
        raise SystemExit(1)
    print("ALL CHECKS PASSED")


if __name__ == "__main__":
    if len(sys.argv) != 2:
        raise SystemExit("usage: validate_report.py <report.pdf>")
    main(sys.argv[1])
