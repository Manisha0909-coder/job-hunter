#!/usr/bin/env python3
"""Build an ATS-friendly single-column resume (DOCX + PDF) from content.json.

Usage: python3 build_resume.py content.json output/Name_Company_Role
Creates output/Name_Company_Role.docx and .pdf (PDF via LibreOffice if available).
"""
import json
import re
import os
import shutil
import subprocess
import sys

try:
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Pt, Inches, RGBColor, Mm
except ImportError:
    subprocess.check_call([sys.executable, "-m", "pip", "install", "python-docx", "-q",
                           "--break-system-packages"])
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Pt, Inches, RGBColor, Mm

FONT = "Calibri"
BODY = Pt(10.5)
COMPACT = False


def set_font(run, size=None, bold=False, italic=False):
    size = size or BODY
    run.font.name = FONT
    run._element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
    run.font.size = size
    run.bold = bold
    run.italic = italic
    run.font.color.rgb = RGBColor(0, 0, 0)


def add(p, text, **fmt):
    """Add text keeping word-hyphen-word compounds (event-driven, sub-200ms) unbroken, so a
    line wrap never splits them into 'eventdriven' / 'sub200ms' in ATS text extraction."""
    parts = re.split(r"(?<=\w)-(?=\w)", text)
    for i, part in enumerate(parts):
        if i:
            r = p.add_run()
            r._r.append(OxmlElement("w:noBreakHyphen"))
            set_font(r, **fmt)
        if part:
            set_font(p.add_run(part), **fmt)


def tight(p, before=0, after=2):
    pf = p.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    pf.line_spacing = 1.0 if COMPACT else 1.05


def bottom_border(p):
    pPr = p._p.get_or_add_pPr()
    bdr = OxmlElement("w:pBdr")
    b = OxmlElement("w:bottom")
    for k, v in (("w:val", "single"), ("w:sz", "6"), ("w:space", "1"), ("w:color", "000000")):
        b.set(qn(k), v)
    bdr.append(b)
    pPr.append(bdr)


def heading(doc, text):
    p = doc.add_paragraph()
    tight(p, before=4 if COMPACT else 8, after=1 if COMPACT else 3)
    add(p, text.upper(), size=Pt(11 if COMPACT else 12), bold=True)
    bottom_border(p)


def para(doc, text, bold=False, italic=False, after=2):
    p = doc.add_paragraph()
    tight(p, after=after)
    add(p, text, bold=bold, italic=italic)
    return p


def bullet(doc, text):
    # literal U+2022 bullet: symbol-font list bullets extract as private-use junk (U+F0B7) in ATS
    p = doc.add_paragraph()
    tight(p, after=0 if COMPACT else 1)
    pf = p.paragraph_format
    pf.left_indent = Inches(0.2)
    pf.first_line_indent = Inches(-0.15)
    pf.tab_stops.add_tab_stop(Inches(0.2))
    add(p, "\u2022\t" + text)


def build(data, out_base):
    H = {"summary": "Professional Summary", "skills": "Skills", "experience": "Professional Experience",
         "projects": "Projects", "certifications": "Certifications", "education": "Education",
         "achievements": "Achievements & Awards"}
    H.update(data.get("headings", {}))
    global BODY, COMPACT
    COMPACT = bool(data.get("compact"))
    BODY = Pt(data.get("body_pt", 9.5 if COMPACT else 10.5))
    doc = Document()
    for s in doc.sections:
        s.top_margin = s.bottom_margin = Inches(0.35 if COMPACT else 0.6)
        s.page_width, s.page_height = Mm(210), Mm(297)  # A4, standard in India
        s.left_margin = s.right_margin = Inches(0.5 if COMPACT else 0.7)
    global TEXT_WIDTH
    TEXT_WIDTH = doc.sections[0].page_width - doc.sections[0].left_margin - doc.sections[0].right_margin
    st = doc.styles["Normal"]
    st.font.name = FONT
    st.font.size = BODY

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    tight(p, after=1)
    add(p, data["name"], size=Pt(17), bold=True)
    if data.get("headline"):
        p = para(doc, data["headline"], bold=True, after=1)
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p = para(doc, " | ".join(data.get("contact", [])), after=4)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER

    if data.get("summary"):
        heading(doc, H["summary"])
        para(doc, data["summary"])

    if data.get("skills"):
        heading(doc, H["skills"])
        for sk in data["skills"]:
            p = doc.add_paragraph()
            tight(p, after=1)
            add(p, f"{sk['label']}: ", bold=True)
            add(p, sk["items"])

    if data.get("experience"):
        heading(doc, H["experience"])
        for job in data["experience"]:
            p = doc.add_paragraph()
            tight(p, before=2 if COMPACT else 4, after=0 if COMPACT else 1)
            p.paragraph_format.tab_stops.add_tab_stop(TEXT_WIDTH, WD_TAB_ALIGNMENT.RIGHT)
            add(p, f"{job['title']} | {job['company']}", bold=True)
            loc = f"{job['location']} | " if job.get("location") else ""
            add(p, f"\t{loc}{job.get('dates', '')}", bold=True)
            for b in job.get("bullets", []):
                bullet(doc, b)

    if data.get("projects"):
        heading(doc, H["projects"])
        for pr in data["projects"]:
            p = doc.add_paragraph()
            tight(p, before=1 if COMPACT else 3, after=0)
            add(p, pr["name"], bold=True)
            if pr.get("tech"):
                add(p, f" | {pr['tech']}", italic=True)
            for b in pr.get("bullets", []):
                bullet(doc, b)

    if data.get("certifications"):
        heading(doc, H["certifications"])
        for c in data["certifications"]:
            bullet(doc, c)

    if data.get("education"):
        heading(doc, H["education"])
        for ed in data["education"]:
            if isinstance(ed, str):
                bullet(doc, ed)
                continue
            p = doc.add_paragraph()
            tight(p, after=0)
            add(p, f"{ed['degree']}, {ed['school']}", bold=True)
            extra = " | ".join(x for x in (ed.get("dates"), ed.get("details")) if x)
            if extra:
                para(doc, extra, after=2)

    if data.get("achievements"):
        heading(doc, H["achievements"])
        for a in data["achievements"]:
            bullet(doc, a)

    os.makedirs(os.path.dirname(os.path.abspath(out_base)), exist_ok=True)
    docx_path = out_base + ".docx"
    doc.save(docx_path)
    print(f"DOCX: {docx_path}")

    office = shutil.which("soffice") or shutil.which("libreoffice")
    if office:
        subprocess.run([office, "--headless", "--convert-to", "pdf", "--outdir",
                        os.path.dirname(os.path.abspath(out_base)), docx_path],
                       check=False, capture_output=True, timeout=120)
        pdf_path = out_base + ".pdf"
        print(f"PDF: {pdf_path}" if os.path.exists(pdf_path) else "PDF: conversion failed")
    else:
        print("PDF: LibreOffice not found - convert with the pdf skill instead")


if __name__ == "__main__":
    if len(sys.argv) != 3:
        sys.exit(__doc__)
    with open(sys.argv[1], encoding="utf-8") as f:
        build(json.load(f), sys.argv[2])
