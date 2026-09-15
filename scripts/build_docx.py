#!/usr/bin/env python3
"""Build the green/orange reference list .docx from docx_data.json.

Usage:
    python build_docx.py docx_data.json references_checked.docx

JSON shape: {"verified": [...], "corrections": [...], "web_only": [...], "style_notes": [...], "unresolved": [...]}
Each reference is {"pre": "...", "italic": "...", "post": "...", "note": "..."}. Only "pre" is required.
The italic part is the journal and volume (or a book title).
"""
from __future__ import annotations

import json
import sys
from dataclasses import dataclass
from pathlib import Path

try:
    from docx import Document
    from docx.shared import Inches, Pt, RGBColor
except ImportError:
    sys.exit("python-docx is not installed. Run: pip install python-docx")

GREEN = RGBColor(0x1B, 0x7F, 0x3A)
ORANGE = RGBColor(0xC0, 0x52, 0x0A)
RED = RGBColor(0xB0, 0x1C, 0x1C)
GREY = RGBColor(0x55, 0x55, 0x55)


@dataclass
class Ref:
    pre: str
    italic: str = ""
    post: str = ""
    note: str = ""


def make_doc() -> Document:
    doc = Document()
    style = doc.styles["Normal"]
    style.font.name = "Calibri"
    style.font.size = Pt(11)
    style.paragraph_format.line_spacing = 1.15
    return doc


def add_small_italic(doc: Document, text: str, color: RGBColor = GREY) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.italic = True
    r.font.size = Pt(9)
    r.font.color.rgb = color


def add_title(doc: Document) -> None:
    h = doc.add_heading("Reference list: verified and reviewed", level=0)
    h.runs[0].font.color.rgb = RGBColor(0x1F, 0x2A, 0x44)
    add_small_italic(doc, "Checked against CrossRef, OpenAlex and Semantic Scholar, with a web search for sources "
                          "those databases do not index. Formatted in APA 7.")


def add_section_header(doc: Document, text: str, color: RGBColor, subtitle: str) -> None:
    h = doc.add_heading(text, level=1)
    h.runs[0].font.color.rgb = color
    add_small_italic(doc, subtitle)


def add_ref(doc: Document, ref: Ref, marker: str = "") -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.5)
    p.paragraph_format.first_line_indent = Inches(-0.5)
    p.paragraph_format.space_after = Pt(4)
    if marker:
        run = p.add_run(marker + " ")
        run.font.color.rgb = ORANGE
        run.bold = True
    p.add_run(ref.pre)
    if ref.italic:
        p.add_run(ref.italic).italic = True
    if ref.post:
        p.add_run(ref.post)
    if ref.note:
        p.paragraph_format.keep_with_next = True
        n = doc.add_paragraph()
        n.paragraph_format.left_indent = Inches(0.75)
        n.paragraph_format.space_after = Pt(8)
        nr = n.add_run("↳ " + ref.note)
        nr.italic = True
        nr.font.size = Pt(9)
        nr.font.color.rgb = RGBColor(0x80, 0x4A, 0x07)


def add_group(doc: Document, heading: str, refs: list[Ref], marker: str, color: RGBColor | None = None) -> None:
    if not refs:
        return
    p = doc.add_paragraph()
    p.paragraph_format.keep_with_next = True
    run = p.add_run(f"{heading} ({len(refs)})")
    run.bold = True
    if color:
        run.font.color.rgb = color
    for r in refs:
        add_ref(doc, r, marker)


def build(data: dict, out_path: Path) -> None:
    refs = {k: [Ref(**r) for r in data.get(k, [])] for k in ("verified", "corrections", "web_only", "style_notes", "unresolved")}
    doc = make_doc()
    add_title(doc)
    add_section_header(doc, f"Verified references ({len(refs['verified'])})", GREEN,
                       "Confirmed against a scholarly database record. APA 7, in alphabetical order.")
    for r in refs["verified"]:
        add_ref(doc, r)
    if any(refs[k] for k in ("corrections", "web_only", "style_notes", "unresolved")):
        add_section_header(doc, "Manual review recommended", ORANGE,
                           "Entries that were changed or could not be fully confirmed. Each note says what was found.")
        add_group(doc, "Corrections applied", refs["corrections"], "✎")
        add_group(doc, "Verified through a web search, not in the databases", refs["web_only"], "?")
        add_group(doc, "Judgment calls for you", refs["style_notes"], "!")
        add_group(doc, "Could not verify, please check", refs["unresolved"], "⚠", RED)
    doc.save(out_path)
    print(f"Wrote {out_path}: " + ", ".join(f"{len(v)} {k}" for k, v in refs.items()))


if __name__ == "__main__":
    if len(sys.argv) != 3:
        sys.exit(__doc__)
    out = Path(sys.argv[2])
    out.parent.mkdir(parents=True, exist_ok=True)
    build(json.loads(Path(sys.argv[1]).read_text(encoding="utf-8")), out)
