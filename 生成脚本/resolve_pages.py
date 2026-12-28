# -*- coding: utf-8 -*-
"""Read heading page numbers from the rendered PDF and write toc_pages.json."""

from __future__ import annotations

import json
import re
import sys
from pathlib import Path

import fitz

from report_content import EXPERIMENTS, SECTION_TITLES


HERE = Path(__file__).resolve().parent
OUT = HERE / "toc_pages.json"


def norm(text: str) -> str:
    return re.sub(r"\s+", "", text)


def main(pdf_path: str):
    doc = fitz.open(pdf_path)
    pages = [norm(page.get_text("text")) for page in doc]

    starts = []
    for exp in EXPERIMENTS:
        needle = norm(exp["title"])
        found = None
        for i in range(2, len(pages)):
            if needle in pages[i]:
                found = i
                break
        if found is None:
            raise RuntimeError(f"Heading not found: {exp['title']}")
        starts.append(found)

    entries = []
    for idx, exp in enumerate(EXPERIMENTS):
        start = starts[idx]
        end = starts[idx + 1] if idx + 1 < len(starts) else len(pages)
        section_pages = []
        for sec_title in SECTION_TITLES:
            needle = norm(sec_title)
            found = None
            for i in range(start, end):
                if needle in pages[i]:
                    found = i + 1
                    break
            if found is None:
                raise RuntimeError(
                    f"Section not found: {exp['title']} / {sec_title}"
                )
            section_pages.append(found)
        entries.append(
            {
                "experiment": exp["title"],
                "title": start + 1,
                "sections": section_pages,
            }
        )

    OUT.write_text(
        json.dumps(entries, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
    )
    print(f"Pages: {len(pages)}")
    for entry in entries:
        print(entry["title"], entry["sections"], entry["experiment"])
    print(f"Wrote {OUT}")


if __name__ == "__main__":
    if len(sys.argv) != 2:
        raise SystemExit("usage: resolve_pages.py <report.pdf>")
    main(sys.argv[1])
