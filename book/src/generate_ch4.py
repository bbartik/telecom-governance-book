"""
Chapter 4 generator — formatting matched exactly to Chapters 1–3.

Measured values (all in EMU; 1pt = 12700 EMU):
  Font: Garamond throughout

  Chapter label:     11pt bold, color #787878,    LEFT,   space_before=0, space_after=76200(6pt), indent=0
  Chapter title:     24pt bold, inherited color,  LEFT,   space_before=0, space_after=457200(36pt)
  Section heading:   13pt bold, inherited color,  LEFT,   space_before=228600(18pt), space_after=101600(8pt), indent=0
  Body (first para): 12pt,      inherited color,  JUSTIFY, space_before=0, space_after=127000(10pt), first_line_indent=0
  Body (subsequent): 12pt,      inherited color,  JUSTIFY, space_before=0, space_after=127000(10pt), first_line_indent=228600(18pt)
  Field Note:        11pt bold+italic / italic, color #505050, LEFT, left_indent=320040(25pt), space_before=177800(14pt), space_after=177800(14pt)
  Divider:           10pt, color #969696,          CENTER, space_before=101600(8pt), space_after=0

Note: No PART header block — Chapter 4 is not the first chapter of Part I.
"""

from docx import Document
from docx.shared import Pt, RGBColor, Emu
from docx.enum.text import WD_ALIGN_PARAGRAPH

doc = Document()

# ── helpers ──────────────────────────────────────────────────────────────────

def para(doc, text, font_size_emu, bold=False, italic=False,
         color=None, align=WD_ALIGN_PARAGRAPH.LEFT,
         space_before=0, space_after=0,
         left_indent=None, first_line_indent=None):
    p = doc.add_paragraph()
    p.alignment = align
    pf = p.paragraph_format
    pf.space_before  = Emu(space_before)
    pf.space_after   = Emu(space_after)
    if left_indent is not None:
        pf.left_indent = Emu(left_indent)
    if first_line_indent is not None:
        pf.first_line_indent = Emu(first_line_indent)
    run = p.add_run(text)
    run.font.name  = "Garamond"
    run.font.size  = Emu(font_size_emu)
    run.font.bold  = bold
    run.font.italic = italic
    if color:
        run.font.color.rgb = RGBColor(*color)
    return p

def body(doc, text, first=False):
    """12pt justified body paragraph. first=True → no first-line indent."""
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

def field_note(doc, note_text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pf = p.paragraph_format
    pf.space_before  = Emu(177800)
    pf.space_after   = Emu(177800)
    pf.left_indent   = Emu(320040)
    pf.first_line_indent = Emu(0)
    # "Field Note:  " — bold italic
    r1 = p.add_run("Field Note:  ")
    r1.font.name   = "Garamond"
    r1.font.size   = Emu(139700)
    r1.font.bold   = True
    r1.font.italic = True
    r1.font.color.rgb = RGBColor(0x50, 0x50, 0x50)
    # body text — italic only
    r2 = p.add_run(note_text)
    r2.font.name   = "Garamond"
    r2.font.size   = Emu(139700)
    r2.font.bold   = False
    r2.font.italic = True
    r2.font.color.rgb = RGBColor(0x50, 0x50, 0x50)

def divider(doc):
    para(doc, "\u2022  \u2022  \u2022",
         font_size_emu=127000,
         color=(0x96, 0x96, 0x96),
         align=WD_ALIGN_PARAGRAPH.CENTER,
         space_before=101600,
         space_after=0)

# ── Chapter label + title ─────────────────────────────────────────────────────

para(doc, "Chapter 4",
     font_size_emu=139700, bold=True, color=(0x78, 0x78, 0x78),
     align=WD_ALIGN_PARAGRAPH.LEFT,
     space_before=0, space_after=76200, first_line_indent=0)

para(doc, "Why Tools, TEM, and SD-WAN Are Not Control Planes",
     font_size_emu=304800, bold=True,
     align=WD_ALIGN_PARAGRAPH.LEFT,
     space_before=0, space_after=457200, first_line_indent=0)

# ── Opening ───────────────────────────────────────────────────────────────────

body(doc, "When an organization recognizes that its telecom estate is not managed as well as it should be, it typically does not reach for a governance framework. It reaches for a tool.", first=True)

body(doc, "This is not a failure of instinct. Tools are tangible, procurable, and deliverable on a timeline that satisfies the organizational pressure to act. A monitoring platform can be deployed in weeks. A Telecom Expense Management engagement can be initiated with a statement of work. A Software-Defined WAN migration can be scoped as a project with milestones and a completion date. These solutions have the virtue of being visible: they produce reports, dashboards, and deliverables that demonstrate progress and justify investment.")

body(doc, "They are also, in each case, insufficient substitutes for the governing function they are often expected to replace. Understanding why requires clarity about what each of these solutions actually does \u2014 and what it does not do. This is not a critique of the solutions themselves. Each represents a legitimate response to a real operational or financial problem. The critique is categorical, not qualitative: none of these solutions is a control plane, and the distinction matters because organizations that acquire them in lieu of a governing function typically discover, in time, that the problem they were intended to solve has not been resolved. It has merely been instrumented.")

# ── Section 1 ─────────────────────────────────────────────────────────────────

section_heading(doc, "What Tools Do")

body(doc, "Operational tooling in the enterprise telecom environment covers a broad spectrum: network monitoring platforms, service inventory systems, ticketing and workflow tools, configuration management databases, performance analytics engines, and carrier portal integrations. Each addresses a genuine operational need. Taken together, they form an operational capability of real value. They are not, individually or collectively, a governance function.", first=True)

body(doc, "The distinction is straightforward: tools surface data. They do not govern decisions. A monitoring platform that identifies a circuit\u2019s utilization trend is providing data. The question of what to do with that data \u2014 whether the utilization pattern warrants a reconfiguration, a contract renegotiation, a technology migration, or simply ongoing observation \u2014 is a governance question. It requires not just the data, but authority to act on it, a framework for evaluating the options, and accountability for the decision. Tools do not provide these things. They provide the input to a process that governance must define and own.")

body(doc, "This distinction is well understood in most enterprise domains. A financial system that produces revenue data is not the same as a financial governance function that establishes accounting standards, enforces them, and produces reporting that leadership can act on. An HR system that tracks headcount is not the same as a workforce planning function that aligns staffing to organizational strategy. The system provides data. The function governs it. In most enterprise domains, this distinction is reflected in how organizations are structured: there are systems, and there are the functions that govern what those systems produce.")

body(doc, "In telecom, the distinction is frequently collapsed. Organizations invest in tooling and expect the investment to produce governance outcomes. The tools are deployed. The dashboards are built. The reports are circulated. And the governance questions \u2014 Is the estate financially disciplined? Is the architecture consistent with current standards? Are the carrier relationships well-managed? \u2014 remain unanswered, because the tools were never designed to answer them.")

field_note(doc, "A global logistics company implemented a comprehensive network monitoring and analytics platform following a series of carrier performance incidents. The platform provided real-time visibility into circuit performance, historical trending, and SLA compliance tracking across all sites. Eighteen months after deployment, the operations team had resolved every incident the platform flagged, and had negotiated three SLA credits based on its performance records. What the platform had not produced was any reduction in the estate\u2019s above-market contract pricing, any identification of orphaned circuits, or any structured view of the estate\u2019s architectural direction. The platform did exactly what it was designed to do. The governance outcomes that were never designed into it were never produced by it.")

# ── Section 2 ─────────────────────────────────────────────────────────────────

section_heading(doc, "The TEM Misunderstanding")

body(doc, "Telecom Expense Management is the solution that organizations most consistently confuse with telecom governance. The confusion is understandable. TEM engagements address financial problems in the telecom estate, and financial discipline is one of the outcomes governance is expected to produce. But TEM is a financial processing function. Its core capability is the validation of telecom invoices against contracted rates, the recovery of billing errors, and the allocation of telecom costs to appropriate cost centers. These are valuable capabilities. They are not governance.", first=True)

body(doc, "The boundary of TEM\u2019s mandate is billing accuracy. TEM asks whether the enterprise was billed correctly for the services it has contracted. It does not ask whether those services are the right services at the right price in the right configuration for the enterprise\u2019s current requirements. It does not ask whether the contracts that produced the invoices were negotiated at market. It does not ask whether the services that were billed are still operationally necessary. These questions require a view of the estate that extends well beyond the invoice \u2014 into the architecture, the carrier relationship strategy, the renewal calendar, and the operational requirement \u2014 that TEM is not structured to maintain.")

body(doc, "The financial governance function of the Enterprise Control Plane does what TEM does not: it maintains a continuous view of the estate\u2019s financial posture relative to market, structures the renewal process to produce competitive outcomes, and manages the carrier portfolio as a financial asset rather than a collection of billing relationships. TEM processes what has already been contracted. The control plane governs what gets contracted and whether those contracts reflect the enterprise\u2019s financial interests.")

body(doc, "Organizations that implement TEM as their primary telecom governance function typically observe a consistent pattern: billing errors are recovered, costs are allocated correctly, and the invoicing relationship with carriers becomes more orderly. What does not change is the underlying financial condition of the estate \u2014 the above-market contracts, the orphaned services, the unexamined renewal cycles \u2014 because TEM\u2019s mandate does not extend to those conditions. The financial exposure that fragmentation creates persists below the invoice validation layer, and TEM\u2019s instruments are not calibrated to measure it.")

# ── Section 3 ─────────────────────────────────────────────────────────────────

section_heading(doc, "The SD-WAN Architecture Confusion")

body(doc, "Software-Defined Wide Area Networking has been among the most significant architectural developments in enterprise networking over the past decade. It has delivered real value: reduced costs at many locations, application-aware traffic management, simplified branch network operations, and meaningful consolidation of carrier relationships in many environments. It has also been positioned, sometimes explicitly and sometimes by implication, as a solution to the enterprise telecom governance problem. It is not.", first=True)

body(doc, "SD-WAN is a network architecture. Its governance over the network is technical \u2014 it manages traffic, enforces policies, and monitors performance at the layer it is designed to govern. It does not govern the contractual relationships with the carriers whose circuits it manages. It does not govern the financial posture of the estate. It does not govern the lifecycle of the circuits beneath it. It does not produce the structured signals about the estate\u2019s condition \u2014 financial, architectural, or operational \u2014 that governance requires.")

body(doc, "The confusion arises in part from a genuine benefit: SD-WAN does simplify carrier management in certain respects. By abstracting the network from the underlying transport, it reduces architectural dependency on any single carrier\u2019s protocol or platform, which creates real optionality at the physical layer. This optionality is valuable. But it is not governance. Optionality at the architectural layer does not automatically produce governed decisions about which carriers provide the underlying transport, at what cost, under what contractual terms, and with what lifecycle management. Those decisions still require a governing function.")

body(doc, "There is also a subtler confusion: some organizations treat SD-WAN adoption as evidence that the telecom estate has been modernized and therefore no longer requires intensive governance. The architecture is newer. The technology is more flexible. The carrier relationships appear cleaner. These are genuine improvements. They do not produce governance, and they do not diminish the need for it. An SD-WAN estate without a governing control plane is a more modern ungoverned estate. The circuits it relies on still require lifecycle management. The carrier contracts still require structured oversight. The financial posture of the estate still requires continuous measurement. SD-WAN changes the architecture of the network. It does not change the governance requirement.")

field_note(doc, "A retail chain completed an SD-WAN deployment across its 340 locations over eighteen months, replacing a legacy MPLS architecture with a dual-carrier broadband design. The deployment was well-executed and the operational benefits were substantial: circuit costs declined at many locations, branch management simplified, and carrier concentration risk was reduced. Two years later, the organization conducted a governance assessment in preparation for a network refresh. The assessment found that fourteen percent of circuits in the SD-WAN environment had not been reconciled against billing records following the migration \u2014 in some cases, legacy circuits from the previous architecture were still billing. The carrier contracts underlying the SD-WAN deployment had been negotiated during the migration program without a post-deployment market benchmark; rates competitive at signing were above market at the time of the assessment. The SD-WAN architecture had not produced the ongoing governance the estate required. It had changed the architecture. The governance function still needed to be built.")

# ── Section 4 ─────────────────────────────────────────────────────────────────

section_heading(doc, "The Data-to-Decision Gap")

body(doc, "The common failure mode across all three approaches \u2014 tooling, TEM, and SD-WAN \u2014 is that they produce inputs without producing the governing function that translates those inputs into decisions. They create data, reduce costs at the invoice layer, or modernize the architecture, but they do not create the structure within which that data, those costs, and that architecture are continuously governed.", first=True)

body(doc, "This distinction matters because it is frequently misunderstood in the organizational conversation about telecom management. When a CIO asks whether the telecom estate is well-managed, the answer offered is often an account of the solutions in place: a monitoring platform, a TEM engagement, an SD-WAN environment. These are the evidence presented for the proposition that the estate is governed. And they are not false evidence \u2014 these capabilities are real and valuable. But they do not constitute a governing function, and the questions governance answers are still not being answered.")

body(doc, "The Enterprise Control Plane is defined precisely by what fills this gap. It is not a tool that surfaces data. It is the function that establishes what data is required, maintains the systems that produce it, and exercises authority over the decisions that data informs. It is not a billing validation service. It is the function that governs the financial posture of the estate \u2014 including the contracts that produce the invoices that TEM validates. It is not a network architecture. It is the function that governs the architectural direction of the estate \u2014 including the SD-WAN environment that the architecture team manages.")

body(doc, "This layering is important. The control plane does not replace the monitoring tools, the TEM function, or the SD-WAN architecture. It governs them. It establishes what the tools should be measuring and whether those measurements are being acted on. It establishes what financial governance standard TEM should be operating against and whether the resulting posture is acceptable. It establishes what the architectural principles of the SD-WAN environment are and whether the network reflects them. The control plane is the governing layer above the tools and technologies that implement its intent.")

# ── Section 5 ─────────────────────────────────────────────────────────────────

section_heading(doc, "Why the Distinction Is Consequential")

body(doc, "Organizations that understand tools, TEM, and SD-WAN as governance solutions do not build governance functions. This is the practical consequence of the confusion \u2014 not a theoretical point about categories, but a structural outcome about what gets chartered and funded.", first=True)

body(doc, "When the CIO believes that the monitoring platform provides the governance signal, the question of whether a governing function should be chartered does not arise. The signal appears to be produced, the reports are being distributed, and the organization has evidence that it is managing the estate. The structural question \u2014 whether the estate is actually governed, whether the financial posture is disciplined, whether the carrier relationships are strategically managed, whether lifecycle decisions are being made on a governed basis \u2014 is not asked because the answer appears to be yes.")

body(doc, "The cost of this confusion compounds over the same timeline as the financial costs of fragmentation described in the preceding chapter. Each year in which the organization believes it is governed because it has tools, TEM, and SD-WAN is a year in which the governing function is not being built. The contracts renew without market assessment. The orphaned circuits accumulate. The architectural drift continues. The carrier leverage imbalance widens. None of the tools, the TEM provider, or the SD-WAN platform is responsible for these outcomes \u2014 they are not designed to prevent them. The organization is responsible, in the specific sense that it chose not to build the function that would.")

body(doc, "There is a second-order consequence worth naming. Organizations that have invested significantly in tools, TEM platforms, and SD-WAN infrastructure sometimes find it difficult to acknowledge that the governance problem remains unsolved. The investment has been real. The improvements have been genuine. The argument that something fundamental is still missing can feel like a repudiation of decisions that were reasonable and well-intentioned. It is not. The tools are useful. The TEM function adds value. The SD-WAN architecture may represent the right direction for the network. The governance function is simply a different category of investment, addressing a different category of problem, and its absence is not a commentary on the quality of the investments that preceded it.")

body(doc, "The following chapter makes the affirmative case for that function. What the Enterprise Control Plane is, what it contains, what it requires to operate, and what it changes for an organization that builds it \u2014 these are the subjects of Chapter Five. The diagnostic work of Part One is nearly complete. The condition has been described. The costs have been established. The inadequacy of the common substitutes has been examined. What remains is to define the solution \u2014 precisely, and on its own terms.")

# ── Divider ───────────────────────────────────────────────────────────────────

divider(doc)

# ── Save ──────────────────────────────────────────────────────────────────────

doc.save("c:/projects/personal/telecom_book/Chapter_04_Why_Tools_TEM_and_SDWAN_Are_Not_Control_Planes.docx")
print("Saved successfully.")
