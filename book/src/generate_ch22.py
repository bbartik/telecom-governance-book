"""
Chapter 22 generator — formatting matched exactly to Chapter 1/2 reference.

Measured values (all in EMU; 1pt = 12700 EMU):
  Font: Garamond throughout

  PART label:        11pt bold, color #787878, CENTER, space_before=609600(48pt), space_after=50800(4pt), indent=0
  Part subtitle:     16pt bold, inherited color,  CENTER, space_before=0, space_after=50800(4pt)
  Part tagline:      11pt italic, color #646464,  CENTER, space_before=0, space_after=812800(64pt)
  Chapter label:     11pt bold, color #787878,    LEFT,   space_before=0, space_after=76200(6pt), indent=0
  Chapter title:     24pt bold, inherited color,  LEFT,   space_before=0, space_after=457200(36pt)
  Section heading:   13pt bold, inherited color,  LEFT,   space_before=228600(18pt), space_after=101600(8pt), indent=0
  Body (first para): 12pt,      inherited color,  JUSTIFY, space_before=0, space_after=127000(10pt), first_line_indent=0
  Body (subsequent): 12pt,      inherited color,  JUSTIFY, space_before=0, space_after=127000(10pt), first_line_indent=228600(18pt)
  Field Note:        11pt bold+italic / italic, color #505050, LEFT, left_indent=320040(25pt), space_before=177800(14pt), space_after=177800(14pt)
  Divider:           10pt, color #969696,          CENTER, space_before=101600(8pt), space_after=0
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

# ── PART header block (first chapter of Part V) ───────────────────────────────

para(doc, "PART V",
     font_size_emu=139700, bold=True, color=(0x78, 0x78, 0x78),
     align=WD_ALIGN_PARAGRAPH.CENTER,
     space_before=609600, space_after=50800, first_line_indent=0)

para(doc, "Activation & Maturity",
     font_size_emu=203200, bold=True,
     align=WD_ALIGN_PARAGRAPH.CENTER,
     space_before=0, space_after=50800, first_line_indent=0)

para(doc, "Putting the Enterprise Control Plane into Practice",
     font_size_emu=139700, italic=True, color=(0x64, 0x64, 0x64),
     align=WD_ALIGN_PARAGRAPH.CENTER,
     space_before=0, space_after=812800, first_line_indent=0)

# ── Chapter label + title ─────────────────────────────────────────────────────

para(doc, "Chapter 22",
     font_size_emu=139700, bold=True, color=(0x78, 0x78, 0x78),
     align=WD_ALIGN_PARAGRAPH.LEFT,
     space_before=0, space_after=76200, first_line_indent=0)

para(doc, "The 30-Day Assessment",
     font_size_emu=304800, bold=True,
     align=WD_ALIGN_PARAGRAPH.LEFT,
     space_before=0, space_after=457200, first_line_indent=0)

# ── Opening ───────────────────────────────────────────────────────────────────

body(doc, "Governance does not begin with transformation. It begins with a clear-eyed account of what exists.", first=True)

body(doc, "The Enterprise Control Plane described in the preceding chapters is not assembled from theoretical materials. It is built on top of a real estate, managed by a real organization, operating under real contracts with real carriers. Before any governing structure can be established, that reality must be understood \u2014 not approximately, not from memory, not from the last system-of-record export that someone ran eighteen months ago. It must be understood precisely, as of now, with enough fidelity to support the decisions that governance will require.")

body(doc, "The 30-Day Assessment is the mechanism for producing that understanding. It is not a discovery project in the conventional sense. It does not begin with the assumption that the organization knows nothing about its estate. Most organizations know a great deal. What they typically lack is a governing view of what they know \u2014 a structured synthesis of inventory, financial posture, architectural alignment, lifecycle exposure, and organizational accountability that can serve as the foundation for a governing program.")

body(doc, "Thirty days is a deliberately bounded window. It is long enough to produce genuine depth across the estate\u2019s major dimensions. It is short enough to maintain organizational focus, prevent the assessment from becoming its own open-ended program, and produce a usable output within a timeframe that sustains executive attention. The discipline of the 30-day boundary is itself a governance discipline. It forces prioritization. It requires the organization to distinguish between what must be understood now and what can be developed over the stabilization period that follows.")

body(doc, "This chapter describes the purpose, structure, and method of the 30-Day Assessment. It is a practical guide, not a theoretical one. Every element of it has been shaped by the reality that organizations encounter when they begin the work of governance in earnest.")

# ── Section 1 ─────────────────────────────────────────────────────────────────

section_heading(doc, "The Purpose of the Assessment")

body(doc, "The 30-Day Assessment serves three purposes that are distinct and must be held separately, because conflating them produces a different and less useful kind of work.", first=True)

body(doc, "The first purpose is inventory. Before the enterprise can govern its telecom estate, it must know what the estate contains. This sounds obvious. In practice, it is rarely simple. Most enterprises have some form of inventory \u2014 a CMDB, a TEM platform export, a spreadsheet maintained by someone on the network team, or some combination of all three. What they rarely have is a single authoritative record of services, locations, carriers, contract terms, and cost that is current, complete, and trusted by everyone who needs to use it. The assessment\u2019s inventory work is not about rebuilding what already exists. It is about establishing what is reliable and filling the gaps that prevent the existing records from serving as a governing foundation.")

body(doc, "The second purpose is diagnosis. Once the inventory exists \u2014 even in provisional form \u2014 it can be examined against a set of governing questions. Where is the estate financially exposed? Which contracts are within twelve months of a renewal trigger? Which locations carry services that predate their current operational function? Which carrier relationships have grown disproportionate to the enterprise\u2019s strategic intent? Where has architectural drift accumulated beyond the threshold that normal operational management would surface? Diagnosis is the work of asking these questions systematically and recording the answers with enough specificity to inform action.")

body(doc, "The third purpose is prioritization. Not all findings from a 30-day assessment warrant immediate action. The assessment must produce a ranked view of what matters most \u2014 where financial exposure is largest, where lifecycle risk is most acute, where architectural inconsistency is most consequential, where organizational gaps are most directly obstructing governance. Prioritization is what transforms a diagnostic document into an activation plan. Without it, the assessment becomes a repository of findings that no one acts on systematically.")

body(doc, "These three purposes \u2014 inventory, diagnosis, prioritization \u2014 map directly onto the outputs the assessment must produce. An organization that completes the 30 days with all three outputs in hand is ready to enter the 90-Day Stabilization. An organization that has completed only inventory and diagnosis, without the discipline of prioritization, has done valuable work but has not yet produced the foundation that governance requires.")

# ── Section 2 ─────────────────────────────────────────────────────────────────

section_heading(doc, "What the Assessment Examines")

body(doc, "The 30-Day Assessment is organized around five domains. Each domain corresponds to a dimension of the estate that the Enterprise Control Plane must govern. Together, they constitute a comprehensive view of the estate\u2019s current condition.", first=True)

body(doc, "The first domain is the service inventory. This encompasses every telecommunications service the enterprise pays for \u2014 circuits, access services, managed services, mobility, UCaaS, and any other connectivity-related contract. The inventory goal is not perfection. It is coverage and structure: a record that identifies each service by location, carrier, service type, monthly recurring charge, and contract term, organized in a form that supports analysis. Services discovered mid-assessment that cannot be fully characterized should be flagged as requiring follow-up, not excluded from the count.")

body(doc, "The second domain is the financial posture. This examines how the enterprise\u2019s telecom spending is distributed across carriers, service types, and locations; where contract terms are favorable, at-market, or above-market relative to available benchmarks; what the enterprise\u2019s total cost of ownership looks like when invoiced charges are reconciled against contracted rates; and where billing errors, credits, or unexplained charges exist within the current invoice cycle. Financial posture is not a full billing audit \u2014 that is 90-day work \u2014 but it must surface the major concentrations and the most significant exposures.")

body(doc, "The third domain is the contract and renewal landscape. Every service in the inventory exists within a contractual relationship. The assessment maps those relationships: contract terms, auto-renewal provisions, minimum purchase commitments, termination liability, and, most critically, the calendar of renewal events in the coming twelve to thirty-six months. The renewal calendar is among the most important outputs of the 30-day work, because it defines the governance timeline. Decisions about carrier relationships, architecture, and cost can only be acted on within windows that the contract calendar defines. Understanding that calendar is prerequisite to planning around it.")

body(doc, "The fourth domain is the architectural alignment review. This compares the current estate against the enterprise\u2019s most recent architectural standard \u2014 if one exists \u2014 and documents where the estate conforms, where it deviates, and where no standard was ever applied. For enterprises without a formal architectural standard, this domain focuses on identifying patterns of inconsistency: locations where service design varies without apparent reason, where redundancy is documented but unvalidated, where technology generations have accumulated without consolidation, and where carrier relationships reflect historical inertia rather than deliberate selection. Architecture review in the assessment is not remediation. It is documentation of the gap between intent and reality.")

body(doc, "The fifth domain is the organizational assessment. This examines who currently holds responsibility for the telecom estate and how that responsibility is distributed. It identifies which functions own contracts, which own architecture, which own financial governance, and which \u2014 if any \u2014 hold a governing view of the whole. It documents the gaps between where responsibility is held and where it needs to be held for the Enterprise Control Plane to function. And it identifies the stakeholders whose engagement will be necessary for governance to be established: executives who must provide mandate, functional leaders who must define scope agreements, and operational teams whose current workflows will be affected by a governing overlay.")

# ── Section 3 ─────────────────────────────────────────────────────────────────

section_heading(doc, "The Assessment Framework: Week by Week")

body(doc, "The 30 days divide naturally into four weeks, each with a distinct focus. The sequence matters. Later weeks build on the outputs of earlier ones, and the final week\u2019s prioritization work can only be done well if the preceding weeks have produced genuine inventory and diagnosis.", first=True)

body(doc, "Week One is devoted to inventory assembly. The work begins not by collecting new data but by auditing what already exists. The organization\u2019s current inventory sources \u2014 CMDB, TEM platform, billing records, carrier portals, network engineering spreadsheets \u2014 are identified, evaluated for currency and completeness, and consolidated into a working service register. This register does not need to be perfect at the end of Week One. It needs to be structured, gap-identified, and comprehensive enough that the gaps are known quantities rather than unknown unknowns. The team also conducts initial carrier account reviews during Week One, confirming which services appear in billing that do not appear in the working register, and flagging them for reconciliation.")

body(doc, "Week Two focuses on financial and contract analysis. Using the working service register as a foundation, the team maps contracted rates against invoiced charges for the highest-spend carriers, identifying billing discrepancies at a gross level. Market benchmarks are applied where available to characterize the enterprise\u2019s rates as favorable, at-market, or above-market by service category. The contract landscape is documented in detail: every contract\u2019s term dates, auto-renewal provisions, minimum commitments, and termination liability. The renewal calendar is drafted, identifying every service with a renewal event in the next twenty-four months and flagging those that require action within the next twelve. The financial concentration analysis \u2014 what percentage of spend is held by which carriers \u2014 is completed by the end of Week Two.")

body(doc, "Week Three addresses architecture and lifecycle. For each location or service cluster identified in the inventory, the team documents the design pattern in use, notes its consistency with any enterprise standard, and identifies technology generation. Services that have operated for more than five years without a documented lifecycle review are flagged as lifecycle exposure. Redundancy configurations are documented and, where possible, characterized as validated or unvalidated \u2014 meaning whether they have been tested under failure conditions within a reasonable recent timeframe. The architecture review produces a map of the estate\u2019s design patterns, inconsistencies, and drift concentrations that will inform both the 90-day plan and the longer governance roadmap.")

body(doc, "Week Four is the synthesis and prioritization week. The outputs of the first three weeks are reviewed as an integrated whole: inventory completeness, financial exposure, contract risk, architectural drift, and lifecycle age. The team applies a consistent prioritization framework \u2014 financial materiality, time sensitivity, and operational risk \u2014 to rank findings. The assessment document is drafted. An executive briefing is prepared. The team identifies the three to five findings that constitute the enterprise\u2019s most significant governance risks and that will anchor the 90-Day Stabilization plan.")

field_note(doc, "A financial services firm undertaking its first structured telecom assessment discovered during Week One that its service register held 847 active circuit records while carrier billing reconciliation revealed 1,103 billed services. The gap of 256 services \u2014 representing nearly $400,000 in annualized spend \u2014 had accumulated over seven years of organic growth and acquisition activity. No single event had caused the discrepancy; it had grown incrementally as services were provisioned without corresponding CMDB updates and as acquired entities were absorbed without inventory integration. Week Two\u2019s financial analysis found that 34 of those unregistered services carried auto-renewal clauses that had already triggered in the prior eighteen months. The 30-day assessment did not resolve the discrepancy \u2014 that was 90-day work \u2014 but it produced the first accurate count of the problem\u2019s scale, which was the necessary precondition for addressing it.")

# ── Section 4 ─────────────────────────────────────────────────────────────────

section_heading(doc, "Conducting the Organizational Inventory")

body(doc, "The organizational inventory is the element of the 30-Day Assessment that organizations most frequently underweight. It is tempting to treat the assessment as a purely technical and financial exercise \u2014 counting services, reviewing contracts, mapping architecture \u2014 and to defer the organizational questions until the governance structure is being designed. This is a mistake.", first=True)

body(doc, "Governance cannot be designed in the abstract and then imposed on an organization. It must be designed around the organization\u2019s actual accountability structure, with a clear understanding of where current responsibilities lie, where they overlap, where they are absent, and what changes the introduction of a governing function will require. An assessment that does not produce this organizational map cannot produce a governance design that the organization can actually implement.")

body(doc, "The organizational inventory involves structured conversations with the leaders of each function that currently touches the telecom estate: network engineering, IT operations, procurement, vendor management, finance, and any regional or business-unit functions that hold local telecom responsibility. These conversations are not audits. They are listening exercises with a structured agenda. Each conversation covers four questions: What does this function currently own in the telecom domain? What decisions does it make? What information does it currently rely on? And what is missing from that information that would change how it makes decisions?")

body(doc, "The answers to these questions produce a functional accountability map \u2014 a document that shows who holds what, where accountabilities overlap or conflict, and where the governing questions identified throughout this book \u2014 the ones that require the whole estate to be viewed as a whole \u2014 currently have no owner. The gaps on that map are the organizational findings of the assessment. They are as important as any financial or architectural finding, because an Enterprise Control Plane cannot function if the organizational substrate for governance does not exist.")

body(doc, "The organizational inventory also surfaces the question of executive mandate. The Enterprise Control Plane requires authority, not just capability. That authority must come from executive leadership. The assessment should identify who in the organization has both the organizational standing and the genuine interest to provide that mandate \u2014 and should document any organizational barriers \u2014 jurisdictional conflicts, budget constraints, political dynamics \u2014 that will need to be navigated before governance can be established.")

# ── Section 5 ─────────────────────────────────────────────────────────────────

section_heading(doc, "Reading Your Findings")

body(doc, "A 30-Day Assessment does not produce a single verdict about the estate\u2019s condition. It produces a set of findings across multiple dimensions, each requiring interpretation in context. Understanding how to read the findings \u2014 what they mean, what they do not mean, and what they require \u2014 is as important as producing them.", first=True)

body(doc, "Financial findings should be characterized by materiality and time horizon. An above-market rate on a contract with three years remaining is a different problem than an above-market rate on a contract renewing in four months. Both are findings. Only the latter requires immediate action. The assessment\u2019s financial section should be organized not merely by the size of the exposure but by when action is available to address it. Financial findings that cannot be acted on within the current renewal window belong in the governance roadmap, not the 90-day plan.")

body(doc, "Architectural findings should be characterized by risk concentration and remediation complexity. An inconsistent design pattern at a single low-criticality location is a different problem than the same inconsistency replicated across forty locations serving critical operations. The assessment should produce a heat map of architectural risk that distinguishes between widespread low-severity drift and concentrated high-severity exposure. The latter drives 90-day prioritization. The former informs the longer-term governance standard.")

body(doc, "Lifecycle findings should be characterized by proximity to end-of-support and proximity to contractual flexibility. A service running on end-of-life technology under a contract with two years remaining is constrained \u2014 the lifecycle risk is real but the remediation path requires contract-cycle planning. A service running on end-of-life technology under a month-to-month arrangement is immediately actionable. The assessment should distinguish between these cases clearly, so that the 90-day plan addresses what can actually be addressed in 90 days, and the governance roadmap captures what cannot.")

body(doc, "Organizational findings should be characterized by governance criticality. Some organizational gaps are significant but can be addressed through process design without structural change \u2014 for instance, establishing a renewal review process that bridges procurement and engineering without requiring either function to report to a new authority. Other gaps require structural decisions: the creation of a new function, the redefinition of a reporting relationship, or the establishment of a governance committee with genuine cross-functional authority. The assessment should be honest about which organizational changes are in the first category and which are in the second, because the second category requires executive sponsorship that the assessment itself should be designed to generate.")

# ── Section 6 ─────────────────────────────────────────────────────────────────

section_heading(doc, "The Assessment Output")

body(doc, "The 30-Day Assessment concludes with two deliverables: the assessment document and the executive briefing. These are distinct in format and audience but must be consistent in content.", first=True)

body(doc, "The assessment document is the working record of everything the assessment produced. It contains the service inventory in its current state of completeness, with gap documentation. It contains the financial analysis: spend distribution, rate characterization, billing discrepancy summary, and renewal calendar. It contains the architectural alignment review with the heat map of design patterns and drift concentrations. It contains the organizational accountability map with governance gap analysis. And it contains the prioritized finding set that will anchor the 90-day plan. The assessment document is an internal governance artifact. It will be referenced, updated, and built upon throughout the stabilization period and beyond.")

body(doc, "The executive briefing is a purpose-built communication for the leaders whose mandate is required to establish the Enterprise Control Plane. It does not replicate the assessment document. It synthesizes it into the form that executive decision-makers need: the size and concentration of financial exposure, the three to five highest-priority findings, the organizational changes required for governance, and the recommended structure for the 90-Day Stabilization. The executive briefing should be prepared with the same discipline that the assessment itself required. It is not a summary of what was discovered. It is the governance case, made with precision, to the audience that must act on it.")

body(doc, "The executive briefing typically covers four topics. The first is the scope of the estate: how many services, how many locations, how many carrier relationships, and what the total annualized spend represents. Many executives are surprised by these numbers. The estate is often larger than organizational memory suggests. The second topic is the financial exposure: the portion of spend that the assessment has characterized as above-market, at-risk of auto-renewal without review, or subject to billing discrepancy. The third topic is the governance gap: the specific organizational accountability failures that are producing the financial and architectural findings, stated without blame and with precision. The fourth topic is the path forward: the proposed structure of the 90-Day Stabilization and the executive decisions required to authorize it.")

body(doc, "Together, the assessment document and the executive briefing mark the end of the diagnostic phase and the beginning of the governing one. The enterprise that completes a rigorous 30-Day Assessment knows its estate with a precision it has not previously achieved. It has named its exposures, mapped its gaps, and ranked its priorities. What it has not yet done is change anything. That work begins in the ninety days that follow.")

# ── Section 7 ─────────────────────────────────────────────────────────────────

section_heading(doc, "Preparing for the Next Ninety Days")

body(doc, "The 30-Day Assessment is not a stand-alone exercise. Its value is realized in what comes after it. An assessment that produces a thorough document and a compelling executive briefing but does not trigger a structured stabilization program is a wasted investment \u2014 both of organizational effort and of leadership attention that, once lost, is difficult to reclaim.", first=True)

body(doc, "The transition from assessment to stabilization should be planned during Week Four, not after the assessment is complete. The team that conducted the assessment should leave Week Four with a proposed 90-day charter: the scope of the stabilization work, the resourcing required, the governance decisions that need to be made before the work begins, and the calendar of milestones that will define progress. This charter becomes the subject of the executive briefing and the basis for the organizational decisions that the briefing must generate.")

body(doc, "The most important of those decisions is the question of authority. The 90-Day Stabilization will require the organization to take actions \u2014 initiating contract renegotiations, conducting billing audits, implementing architectural standards, establishing governance processes \u2014 that cross functional boundaries and may generate internal resistance. None of that work can proceed without a clear source of organizational authority. The executive briefing must make an explicit request: who will sponsor the stabilization program, what authority will that sponsor hold, and how will disputes about scope and accountability be resolved? The answer to that question determines whether the 90 days produce durable governance or merely another set of findings that no one acts on.")

body(doc, "The 30-Day Assessment is the beginning of a governance program, not the end of a project. Organizations that treat it as a one-time diagnostic \u2014 something to be done and then filed \u2014 will find that its findings decay in relevance as the estate continues to evolve without a governing function. Organizations that treat it as the foundation for an ongoing operating model \u2014 a baseline against which the estate is continuously measured and managed \u2014 will find that its value compounds with each governance cycle that follows. The Enterprise Control Plane is built on that baseline. The 90-Day Stabilization is where the building begins.")

# ── Divider ───────────────────────────────────────────────────────────────────

divider(doc)

# ── Save ──────────────────────────────────────────────────────────────────────

doc.save("c:/projects/personal/telecom_book/Chapter_22_The_30-Day_Assessment.docx")
print("Saved successfully.")
