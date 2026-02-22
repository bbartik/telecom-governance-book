"""
assemble_book.py

Assembles cover, front matter, and all 26 chapters into a single
Word document for Kindle Direct Publishing (KDP).

- Applies centered Garamond 10pt page numbers in the footer.
- Page numbers are suppressed on the cover (section 0).
- The Word TOC field in Front_Matter.docx will auto-populate from
  Heading 1 (Part subtitles) and Heading 2 (Chapter titles) when the
  assembled file is opened in Word (Ctrl+A, F9 to update).

Usage: python assemble_book.py

Output: The_Enterprise_Control_Plane_COMPLETE.docx
"""

import os
from docx import Document
from docx.shared import Emu, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docxcompose.composer import Composer

BASE_DIR = os.path.dirname(os.path.abspath(__file__))

FILES = [
    os.path.join("covers", "cover2.docx"),
    "Front_Matter.docx",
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

OUTPUT = os.path.join(BASE_DIR, "The_Enterprise_Control_Plane_COMPLETE.docx")


def _add_page_field(para):
    """Insert a centered { PAGE } field into a footer paragraph."""
    para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    para.paragraph_format.space_before = Emu(0)
    para.paragraph_format.space_after  = Emu(0)

    # Clear any existing runs
    for child in list(para._p):
        tag = child.tag.split('}')[-1] if '}' in child.tag else child.tag
        if tag in ('r', 'hyperlink', 'del', 'ins'):
            para._p.remove(child)

    def run_with_field(fld_type, instr=None):
        r = para.add_run()
        r.font.name = 'Garamond'
        r.font.size = Emu(127000)   # 10pt
        r.font.color.rgb = RGBColor(0x78, 0x78, 0x78)
        fc = OxmlElement('w:fldChar')
        fc.set(qn('w:fldCharType'), fld_type)
        r._r.append(fc)
        if instr is not None:
            ri = para.add_run()
            ri.font.name = 'Garamond'
            ri.font.size = Emu(127000)
            ri.font.color.rgb = RGBColor(0x78, 0x78, 0x78)
            it = OxmlElement('w:instrText')
            it.set(qn('xml:space'), 'preserve')
            it.text = instr
            ri._r.append(it)

    run_with_field('begin', ' PAGE ')
    run_with_field('separate')
    # placeholder digit shown before update
    r_ph = para.add_run()
    r_ph.font.name = 'Garamond'
    r_ph.font.size = Emu(127000)
    r_ph.font.color.rgb = RGBColor(0x78, 0x78, 0x78)
    r_ph.text = '1'
    run_with_field('end')


def add_page_numbers(doc):
    """
    Add centered page numbers (Garamond 10pt, gray) to every section footer.
    Section 0 is the cover — its footer is left blank (no number on cover).
    """
    for i, section in enumerate(doc.sections):
        footer = section.footer

        if i == 0:
            # Cover page: ensure footer exists but leave it empty
            section.footer_distance = Emu(457200)
            continue

        section.footer_distance = Emu(457200)   # ~0.36 in from bottom edge

        if footer.paragraphs:
            p = footer.paragraphs[0]
        else:
            p = footer.add_paragraph()

        _add_page_field(p)

        # Remove any extra paragraphs that may have been in the source footer
        for extra in footer.paragraphs[1:]:
            extra._element.getparent().remove(extra._element)


def assemble():
    full_paths = [os.path.join(BASE_DIR, f) for f in FILES]

    # Verify all files exist before starting
    missing = [p for p in full_paths if not os.path.exists(p)]
    if missing:
        print("ERROR: Missing files:")
        for m in missing:
            print(f"  {m}")
        return

    print(f"Assembling {len(full_paths)} files...")

    master = Document(full_paths[0])
    composer = Composer(master)

    for i, path in enumerate(full_paths[1:], start=2):
        filename = os.path.basename(path)
        print(f"  [{i:02d}/{len(full_paths)}] {filename}")
        doc = Document(path)
        composer.append(doc)

    print("Adding page numbers...")
    add_page_numbers(composer.doc)

    composer.save(OUTPUT)
    print(f"\nDone: {OUTPUT}")


if __name__ == "__main__":
    assemble()
