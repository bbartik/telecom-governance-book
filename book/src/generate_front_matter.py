"""
Front Matter generator for:
  The Enterprise Control Plane: Governing Telecom in a Multi-Carrier World

Produces (in one document, page-broken):
  1. Title Page
  2. Copyright Page
  3. Dedication
  4. Table of Contents
  5. Foreword (placeholder page)
  6. Preface

Formatting matches the chapter generation template (generate_ch2.py).
Page size: 6x9 inches, 1-inch margins.
"""

from docx import Document
from docx.shared import RGBColor, Emu, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

doc = Document()


def setup_heading_styles(doc):
    """Define Heading 1/2 in the master document so the TOC field resolves correctly."""
    h1 = doc.styles['Heading 1']
    h1.font.name = 'Garamond'
    h1.font.size = Emu(203200)   # 16pt — Part subtitle
    h1.font.bold = True
    h1.font.italic = False
    h1.font.color.rgb = RGBColor(0, 0, 0)
    h1.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    h1.paragraph_format.space_before = Emu(0)
    h1.paragraph_format.space_after  = Emu(50800)
    h1.paragraph_format.first_line_indent = Emu(0)

    h2 = doc.styles['Heading 2']
    h2.font.name = 'Garamond'
    h2.font.size = Emu(304800)   # 24pt — Chapter title
    h2.font.bold = True
    h2.font.italic = False
    h2.font.color.rgb = RGBColor(0, 0, 0)
    h2.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
    h2.paragraph_format.space_before = Emu(0)
    h2.paragraph_format.space_after  = Emu(457200)
    h2.paragraph_format.first_line_indent = Emu(0)


setup_heading_styles(doc)

# -- Page setup (6x9, 1-inch margins) -----------------------------------------
section = doc.sections[0]
section.page_width    = Inches(6)
section.page_height   = Inches(9)
section.left_margin   = Inches(1)
section.right_margin  = Inches(1)
section.top_margin    = Inches(1)
section.bottom_margin = Inches(1)

# -- Core helper (matched to generate_ch2.py) ----------------------------------

def para(doc, text, font_size_emu, bold=False, italic=False,
         color=None, align=WD_ALIGN_PARAGRAPH.LEFT,
         space_before=0, space_after=0,
         left_indent=None, first_line_indent=None):
    p = doc.add_paragraph()
    p.alignment = align
    pf = p.paragraph_format
    pf.space_before = Emu(space_before)
    pf.space_after  = Emu(space_after)
    if left_indent is not None:
        pf.left_indent = Emu(left_indent)
    if first_line_indent is not None:
        pf.first_line_indent = Emu(first_line_indent)
    run = p.add_run(text)
    run.font.name   = "Garamond"
    run.font.size   = Emu(font_size_emu)
    run.font.bold   = bold
    run.font.italic = italic
    if color:
        run.font.color.rgb = RGBColor(*color)
    return p

def body(doc, text, first=False):
    """12pt justified body paragraph. first=True => no first-line indent."""
    indent = 0 if first else 228600
    para(doc, text,
         font_size_emu=152400,
         align=WD_ALIGN_PARAGRAPH.JUSTIFY,
         space_after=127000,
         first_line_indent=indent)

def section_heading(doc, text):
    para(doc, text,
         font_size_emu=165100,
         bold=True,
         align=WD_ALIGN_PARAGRAPH.LEFT,
         space_before=228600,
         space_after=101600,
         first_line_indent=0)

def divider(doc):
    para(doc, "\u2022  \u2022  \u2022",
         font_size_emu=127000,
         color=(0x96, 0x96, 0x96),
         align=WD_ALIGN_PARAGRAPH.CENTER,
         space_before=101600,
         space_after=0)

def small_text(doc, text, italic=False, space_before=0, space_after=76200):
    """10pt body text for copyright page."""
    para(doc, text,
         font_size_emu=127000,
         italic=italic,
         align=WD_ALIGN_PARAGRAPH.LEFT,
         space_before=space_before,
         space_after=space_after,
         first_line_indent=0)

def toc_part(doc, text):
    """Part label line in TOC — 11pt bold gray, space above."""
    para(doc, text,
         font_size_emu=139700,
         bold=True,
         color=(0x78, 0x78, 0x78),
         align=WD_ALIGN_PARAGRAPH.LEFT,
         space_before=228600,
         space_after=63500,     # 5pt
         first_line_indent=0)

def toc_chapter(doc, num, title):
    """Chapter entry in TOC — 12pt, number + en-spaces + title, indented."""
    if num:
        num_str = str(num).rjust(2)
        text = f"{num_str}\u2002\u2002\u2002{title}"   # en-spaces as separator
    else:
        text = f"    {title}"                            # no-number items (Preface)
    para(doc, text,
         font_size_emu=152400,
         align=WD_ALIGN_PARAGRAPH.LEFT,
         space_before=0,
         space_after=76200,     # 6pt between entries
         first_line_indent=0)


# =============================================================================
# 1. TITLE PAGE
# =============================================================================

# Spacer (~2 inches from top margin)
para(doc, "",
     font_size_emu=152400,
     space_before=1828800,
     space_after=0)

# Main title
para(doc, "The Enterprise Control Plane",
     font_size_emu=457200,          # 36pt
     bold=True,
     align=WD_ALIGN_PARAGRAPH.CENTER,
     space_before=0,
     space_after=152400,            # 12pt gap
     first_line_indent=0)

# Subtitle
para(doc, "Governing Telecom in a Multi-Carrier World",
     font_size_emu=228600,          # 18pt
     italic=True,
     align=WD_ALIGN_PARAGRAPH.CENTER,
     space_before=0,
     space_after=0,
     first_line_indent=0)

# Spacer (push author to lower third of page)
para(doc, "",
     font_size_emu=152400,
     space_before=1828800,
     space_after=0)

# Author name
para(doc, "Bryan Bartik",
     font_size_emu=177800,          # 14pt
     align=WD_ALIGN_PARAGRAPH.CENTER,
     space_before=0,
     space_after=0,
     first_line_indent=0)

doc.add_page_break()


# =============================================================================
# 2. COPYRIGHT PAGE
# =============================================================================

# Push block toward bottom third of page
para(doc, "",
     font_size_emu=114300,
     space_before=3657600,          # ~4 inches
     space_after=0)

small_text(doc, "Copyright \u00a9 2026 Bryan Bartik", space_after=76200)
small_text(doc, "All rights reserved.", space_after=228600)

small_text(doc,
    "No part of this publication may be reproduced, distributed, or transmitted in any form or "
    "by any means, including photocopying, recording, or other electronic or mechanical methods, "
    "without the prior written permission of the publisher, except in the case of brief quotations "
    "embodied in critical reviews and certain other noncommercial uses permitted by copyright law.",
    space_after=228600)

small_text(doc, "Published by Control Plane Press.", space_after=228600)

small_text(doc, "For permission requests, contact:", space_after=76200)
small_text(doc, "[Your email or website]", space_after=228600)

small_text(doc,
    "This book is intended for informational and educational purposes only. The author makes no "
    "representations or warranties with respect to the accuracy or completeness of the contents "
    "and specifically disclaims any implied warranties of merchantability or fitness for a "
    "particular purpose.",
    space_after=228600)

small_text(doc,
    "Names of companies and products mentioned herein may be trademarks of their respective owners.",
    space_after=228600)

small_text(doc, "First Edition", italic=True, space_after=0)

doc.add_page_break()


# =============================================================================
# 3. DEDICATION
# =============================================================================

# Vertical centering (~3 inches from top)
para(doc, "",
     font_size_emu=152400,
     space_before=2743200,
     space_after=0)

para(doc, "For every engineer who asked, \u201cWho owns this circuit?\u201d",
     font_size_emu=152400,
     italic=True,
     align=WD_ALIGN_PARAGRAPH.CENTER,
     space_before=0,
     space_after=127000,
     first_line_indent=0)

para(doc, "And for the organizations still waiting for a clear answer.",
     font_size_emu=152400,
     italic=True,
     align=WD_ALIGN_PARAGRAPH.CENTER,
     space_before=0,
     space_after=0,
     first_line_indent=0)

doc.add_page_break()


# =============================================================================
# 4. TABLE OF CONTENTS
# =============================================================================

para(doc, "Table of Contents",
     font_size_emu=304800,          # 24pt
     bold=True,
     align=WD_ALIGN_PARAGRAPH.LEFT,
     space_before=0,
     space_after=457200,            # 36pt gap before entries
     first_line_indent=0)

# Live Word TOC field — auto-populates from Heading 1 (Parts) and Heading 2 (Chapters)
# Word will update this when the document is opened or when the user presses Ctrl+A, F9.
p = doc.add_paragraph()
p.paragraph_format.space_before = Emu(0)
p.paragraph_format.space_after  = Emu(0)
p.paragraph_format.first_line_indent = Emu(0)

# fldChar: begin (dirty=true forces Word to update on open)
r1 = p.add_run()
fc1 = OxmlElement('w:fldChar')
fc1.set(qn('w:fldCharType'), 'begin')
fc1.set(qn('w:dirty'), 'true')
r1._r.append(fc1)

# instrText: TOC switches
#   \o "1-2"  = Heading 1 through Heading 2
#   \h        = hyperlink entries (useful for ebook navigation)
#   \z        = hide page numbers in web layout (shows them in print layout)
r2 = p.add_run()
instr = OxmlElement('w:instrText')
instr.set(qn('xml:space'), 'preserve')
instr.text = ' TOC \\o "1-2" \\h \\z '
r2._r.append(instr)

# fldChar: separate (content between here and end is shown until field updates)
r3 = p.add_run()
fc2 = OxmlElement('w:fldChar')
fc2.set(qn('w:fldCharType'), 'separate')
r3._r.append(fc2)

# Placeholder text shown before field is updated
r4 = p.add_run()
r4.text = '[Table of contents will appear here. Open in Word and press Ctrl+A then F9 to update.]'
r4.font.name = 'Garamond'
r4.font.size = Emu(139700)   # 11pt
r4.font.italic = True
r4.font.color.rgb = RGBColor(0x96, 0x96, 0x96)

# fldChar: end
r5 = p.add_run()
fc3 = OxmlElement('w:fldChar')
fc3.set(qn('w:fldCharType'), 'end')
r5._r.append(fc3)

doc.add_page_break()


# =============================================================================
# 5. FOREWORD (placeholder)
# =============================================================================

para(doc, "Foreword",
     font_size_emu=304800,          # 24pt
     bold=True,
     align=WD_ALIGN_PARAGRAPH.LEFT,
     space_before=0,
     space_after=457200,
     first_line_indent=0)

para(doc, "[Foreword text to be provided.]",
     font_size_emu=152400,
     italic=True,
     color=(0x96, 0x96, 0x96),
     align=WD_ALIGN_PARAGRAPH.LEFT,
     space_before=0,
     space_after=0,
     first_line_indent=0)

doc.add_page_break()


# =============================================================================
# 6. PREFACE
# =============================================================================

para(doc, "Preface",
     font_size_emu=304800,          # 24pt
     bold=True,
     align=WD_ALIGN_PARAGRAPH.LEFT,
     space_before=0,
     space_after=457200,
     first_line_indent=0)

body(doc,
    "This book began as a question I could not stop asking: why does enterprise telecom governance "
    "receive so little serious attention?",
    first=True)

body(doc,
    "The problem is not obscure. Every organization of meaningful scale operates a distributed "
    "network of circuits, contracts, and carrier relationships that represents millions of dollars "
    "in annual commitment. Every one of those organizations has experienced the contract that "
    "auto-renewed at an above-market rate, the circuit retained for a location that no longer "
    "required it, the architecture that drifted from its intended design because no governing "
    "function held the standard. These are not edge cases. They are the operational default of an "
    "industry that has treated telecom as a utility to be consumed rather than an estate to be governed.")

body(doc,
    "I spent years as an enterprise network architect, designing and deploying infrastructure "
    "across multi-carrier environments. I learned early that the technical work\u2014the "
    "engineering\u2014was the straightforward part. What was difficult, and what no tool or "
    "platform fully addressed, was the governing work: maintaining a true inventory of what "
    "existed, ensuring financial discipline across a portfolio of carrier relationships, managing "
    "architectural standards through the full lifecycle of every service, and providing executive "
    "leadership with a signal about the estate\u2019s condition that went beyond whether the "
    "circuits were carrying traffic.")

body(doc,
    "The difficulty was not technical. It was organizational. Telecom responsibility was "
    "distributed across functions that each performed their work competently but did not share a "
    "governing perspective. The network team engineered the infrastructure. Operations managed its "
    "performance. Procurement negotiated the contracts. Finance processed the invoices. Each "
    "function did what it was chartered to do. What no function was chartered to do was govern the "
    "estate as a whole\u2014to ask the standing questions about what the enterprise owned, whether "
    "it was appropriately priced, whether it was architecturally sound, whether it aligned with "
    "where the enterprise intended to go.")

body(doc, "That absence is what this book addresses.")

body(doc,
    "The term I use for the solution is the Enterprise Control Plane. It is not a product, not a "
    "platform, not a vendor relationship. It is an operating model\u2014the layer of the "
    "organization that holds authority over the telecom estate as a whole, maintains the signals "
    "required for governed decision-making, and ensures that the estate reflects the enterprise\u2019s "
    "architectural, financial, and strategic intent across time.")

body(doc,
    "The Enterprise Control Plane is not a new concept dressed in new language. It is a direct "
    "response to a real and persistent gap in how enterprises manage their most critical "
    "infrastructure. The gap exists because telecom governance has been fragmented across "
    "functions that were never designed to govern together, because tools have been marketed as "
    "substitutes for the organizational function they are meant to support, and because the "
    "sustained absence of visible failure has consistently been mistaken for the presence of "
    "sound governance.")

body(doc,
    "This book makes the case that those conditions are changing\u2014and must change. As "
    "multi-carrier environments grow more complex, as enterprises increase their dependency on "
    "distributed connectivity, and as the financial stakes of ungoverned telecom estates rise, "
    "the cost of operating without a governing control plane becomes increasingly concrete. The "
    "goal of this book is to make that cost visible, to describe the governing function that "
    "addresses it, and to provide a practical framework for building one.")

section_heading(doc, "How This Book Is Organized")

body(doc,
    "The book is organized in five parts, each addressing a distinct dimension of the governance "
    "challenge.",
    first=True)

body(doc,
    "Part I establishes the problem. It describes what an ungoverned telecom estate looks like "
    "from the inside\u2014not as a crisis, but as a condition\u2014and examines why that "
    "condition persists. It accounts for the cost of fragmentation in concrete terms and "
    "distinguishes the Enterprise Control Plane from the tools and functions commonly mistaken "
    "for it.")

body(doc,
    "Part II examines the telecom estate itself. Before governance can be applied, the estate "
    "must be understood. This section addresses the multi-carrier enterprise reality, the "
    "economics of circuits, the dynamics of the circuit lifecycle, the role of aggregators and "
    "TEM providers, and the mechanisms by which architectural drift accumulates over time.")

body(doc,
    "Part III describes the signal layers that feed the control plane. Governance requires "
    "structured inputs: operational intelligence about the estate\u2019s condition, financial "
    "signals about its cost posture, and lifecycle signals about its renewal exposure. This "
    "section examines each of those signal layers and the systems integration and data discipline "
    "required to make them reliable.")

body(doc,
    "Part IV develops the Enterprise Control Plane as a discipline. This is the intellectual "
    "core of the book. It addresses architecture governance, vendor neutrality, resiliency "
    "validation, executive accountability, governance cadence, and the executive dashboard that "
    "makes the estate\u2019s condition visible to organizational leadership.")

body(doc,
    "Part V provides activation frameworks. Governance does not emerge fully formed; it is built "
    "in stages. This section offers a 30-day assessment framework, a 90-day stabilization plan, "
    "a maturity model for tracking governance development over time, a case study illustrating a "
    "12-month governance reset, and a concluding view of where telecom governance is headed as "
    "the enterprise network continues to evolve.")

section_heading(doc, "Who This Is For")

body(doc,
    "This book is written for the people who carry responsibility for enterprise "
    "connectivity\u2014CIOs and infrastructure directors who need language to articulate the "
    "governance gap, network operations leaders who see the problem from inside the estate, and "
    "enterprise architects who understand the structural dynamics but have not yet had a framework "
    "for addressing them at the governance level.",
    first=True)

body(doc,
    "It is not a technical manual. It does not evaluate specific carriers, platforms, or vendors. "
    "It is a governance argument, written from the perspective of someone who has observed, "
    "built, and repaired enterprise telecom estates across a range of industries and "
    "scales\u2014and who has seen, consistently, that the infrastructure problem is rarely the "
    "circuit. It is the absence of the governing layer above it.")

body(doc, "The infrastructure already exists. The question is whether it will be governed.")

# Author signature
para(doc, "\u2014 Bryan Bartik",
     font_size_emu=152400,
     italic=True,
     align=WD_ALIGN_PARAGRAPH.LEFT,
     space_before=304800,           # 24pt gap above signature
     space_after=0,
     first_line_indent=0)

divider(doc)


# -- Save ----------------------------------------------------------------------

doc.save("c:/projects/personal/telecom_book/Front_Matter.docx")
print("Saved successfully.")
