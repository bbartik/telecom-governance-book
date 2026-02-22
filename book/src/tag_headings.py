"""
tag_headings.py

Post-processes all 26 chapter .docx files to apply Word Heading styles:
  - Part subtitle  (16pt bold centered)  → Heading 1   (TOC level 1)
  - Chapter title  (24pt bold left)      → Heading 2   (TOC level 2)

Run AFTER generating chapters, BEFORE assembling.
The generate scripts are left untouched; this is a non-destructive overlay.

Usage: python tag_headings.py
"""

import os
from docx import Document
from docx.shared import Emu, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH

BASE_DIR = os.path.dirname(os.path.abspath(__file__))

CHAPTER_FILES = [
    "Chapter_01_The_Infrastructure_No_One_Owns.docx",
    "Chapter_02_When_Connectivity_Operates_Without_Governance.docx",
    "Chapter_03_The_Cost_of_Fragmentation.docx",
    "Chapter_04_Why_Tools_TEM_and_SDWAN_Are_Not_Control_Planes.docx",
    "Chapter_05_The_Case_for_an_Enterprise_Control_Plane.docx",
    "Chapter_06_The_Multi-Carrier_Enterprise_Reality.docx",
    "Chapter_07_Why_Circuits_Are_Not_Commodities.docx",
    "Chapter_08_The_Lifecycle_of_a_Circuit.docx",
    "Chapter_09_Aggregators_TEM_and_Vendor_Illusions.docx",
    "Chapter_10_Where_Architecture_Quietly_Drifts.docx",
    "Chapter_11_Operational_Intelligence_The_Source_of_Truth.docx",
    "Chapter_12_Financial_Governance_The_Discipline_of_Cost.docx",
    "Chapter_13_Lifecycle_and_Renewal_Signals.docx",
    "Chapter_14_Systems_Integration_and_Data_Integrity.docx",
    "Chapter_15_From_Dashboards_to_Decisions.docx",
    "Chapter_16_Architecture_Governance_as_a_Discipline.docx",
    "Chapter_17_Vendor_Neutrality_and_Strategic_Leverage.docx",
    "Chapter_18_Risk_Mitigation_and_Resiliency_Validation.docx",
    "Chapter_19_Executive_Accountability.docx",
    "Chapter_20_The_Governance_Cadence.docx",
    "Chapter_21_The_Executive_Dashboard.docx",
    "Chapter_22_The_30-Day_Assessment.docx",
    "Chapter_23_The_90-Day_Stabilization.docx",
    "Chapter_24_The_Enterprise_Control_Plane_Maturity_Model.docx",
    "Chapter_25_Case_Study_A_12-Month_Reset.docx",
    "Chapter_26_The_Future_of_Telecom_Governance.docx",
]


def configure_heading_styles(doc):
    """Redefine Heading 1 and Heading 2 in-document to match book design."""

    # Heading 1: Part subtitle — 16pt bold Garamond centered
    h1 = doc.styles['Heading 1']
    h1.font.name = 'Garamond'
    h1.font.size = Emu(203200)   # 16pt
    h1.font.bold = True
    h1.font.italic = False
    h1.font.color.rgb = RGBColor(0, 0, 0)
    h1.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    h1.paragraph_format.space_before = Emu(0)
    h1.paragraph_format.space_after  = Emu(50800)   # 4pt
    h1.paragraph_format.first_line_indent = Emu(0)

    # Heading 2: Chapter title — 24pt bold Garamond left
    h2 = doc.styles['Heading 2']
    h2.font.name = 'Garamond'
    h2.font.size = Emu(304800)   # 24pt
    h2.font.bold = True
    h2.font.italic = False
    h2.font.color.rgb = RGBColor(0, 0, 0)
    h2.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
    h2.paragraph_format.space_before = Emu(0)
    h2.paragraph_format.space_after  = Emu(457200)  # 36pt
    h2.paragraph_format.first_line_indent = Emu(0)


def tag_file(path):
    doc = Document(path)
    configure_heading_styles(doc)

    tagged = {"H1": 0, "H2": 0}

    for para in doc.paragraphs:
        # Only look at paragraphs that have at least one non-empty run
        runs = [r for r in para.runs if r.text.strip()]
        if not runs:
            continue

        r0 = runs[0]
        size = r0.font.size   # Length in EMU, or None
        bold = r0.font.bold   # True / False / None
        align = para.alignment

        if size is None or not bold:
            continue

        size_emu = int(size)

        # Chapter title: 24pt (304800 EMU), bold, LEFT (or None = default LEFT)
        if size_emu == 304800 and align in (WD_ALIGN_PARAGRAPH.LEFT, None):
            para.style = doc.styles['Heading 2']
            tagged["H2"] += 1
            print(f"    -> H2: {para.text[:60]}")

        # Part subtitle: 16pt (203200 EMU), bold, CENTER
        elif size_emu == 203200 and align == WD_ALIGN_PARAGRAPH.CENTER:
            para.style = doc.styles['Heading 1']
            tagged["H1"] += 1
            print(f"    -> H1: {para.text[:60]}")

    doc.save(path)
    return tagged


def main():
    total_h1 = total_h2 = 0
    for fname in CHAPTER_FILES:
        path = os.path.join(BASE_DIR, fname)
        print(f"\n{fname}")
        result = tag_file(path)
        total_h1 += result["H1"]
        total_h2 += result["H2"]

    print(f"\nDone. Heading 1 (Parts): {total_h1}   Heading 2 (Chapters): {total_h2}")


if __name__ == "__main__":
    main()
