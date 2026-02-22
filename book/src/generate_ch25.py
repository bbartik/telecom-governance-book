"""
Chapter 25 generator — formatting matched exactly to Chapter 1/2 reference.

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

NOTE: No Part header block — Chapter 25 is the fourth chapter of Part V.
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

para(doc, "Chapter 25",
     font_size_emu=139700, bold=True, color=(0x78, 0x78, 0x78),
     align=WD_ALIGN_PARAGRAPH.LEFT,
     space_before=0, space_after=76200, first_line_indent=0)

para(doc, "Case Study: A 12-Month Reset",
     font_size_emu=304800, bold=True,
     align=WD_ALIGN_PARAGRAPH.LEFT,
     space_before=0, space_after=457200, first_line_indent=0)

# ── Opening ───────────────────────────────────────────────────────────────────

body(doc, "The frameworks described in the preceding chapters are not theoretical. They have been activated, in various combinations and at various levels of completeness, across enterprises that recognized the same fundamental condition: a telecom estate that functioned operationally but had never been governed. What follows is a composite account of that activation \u2014 drawn from multiple engagements, simplified for clarity, and structured to show what a twelve-month governance reset looks like when it is executed with discipline.", first=True)

body(doc, "The organization in this account is a composite. It resembles no single enterprise, but it reflects conditions that are common across industries. The specifics \u2014 the financial figures, the carrier counts, the architectural findings \u2014 are representative of what governance work surfaces when it is done rigorously. The sequence is real. The outcomes are realistic. The lessons are durable.")

body(doc, "The purpose of this chapter is not to provide a template to copy. It is to illustrate what the Enterprise Control Plane looks like in operation \u2014 what it finds, what it resolves, what it builds, and what it leaves behind when the twelve months are complete. Governance of this kind does not end at month twelve. But it begins to sustain itself, and the difference between month zero and month twelve is the difference between an estate that is managed and one that is governed.")

# ── Section 1 ─────────────────────────────────────────────────────────────────

section_heading(doc, "The Starting Condition")

body(doc, "The enterprise in this account operates 140 locations across four regions. It maintains relationships with six carriers, three of which are primary providers holding the majority of contracted spend. Its annual telecom expenditure is approximately $8.4 million. It has no dedicated telecom governance function. Network operations manages circuits and incidents. IT procurement handles carrier contracts, typically with sixty days of lead time before renewal. Finance processes invoices through a telecom expense management platform. No single function holds a current, reconciled inventory of the estate.", first=True)

body(doc, "This is not a troubled organization. Its network runs. Its locations are connected. Its incidents are resolved. Its invoices are paid. By every operational measure available to leadership, the telecom estate is functioning. What leadership does not know \u2014 and has no structured mechanism to discover \u2014 is the condition of the estate beneath the operational surface.")

body(doc, "The governance initiative begins not with a crisis but with a question. The organization\u2019s infrastructure director, preparing for an annual planning cycle, asks whether the enterprise is spending appropriately on telecom. The question is reasonable. The answer is not available. Procurement can provide total spend by carrier. Finance can provide invoice history. Network operations can describe the circuit portfolio at a high level. No one can answer the question as asked: given the current estate, the current market, and the current architectural standard, is the organization spending what it should be spending?")

body(doc, "That gap \u2014 between the question asked and the answer available \u2014 is the entry point for the governance initiative. It is also the most reliable diagnostic signal available. When an organization cannot answer its own questions about its telecom estate, governance is absent. The initiative does not begin with a problem. It begins with an absence.")

field_note(doc, "The absence of a clean answer to a basic financial question is itself a finding. Organizations that have governed their telecom estates can produce, within a working day, a reconciled view of spend, inventory, contract status, and market comparison. Organizations that have not governed their estates cannot. The inability to answer the question is the first deliverable of the 30-day assessment: a precise characterization of what the organization does not know, and why.")

# ── Section 2 ─────────────────────────────────────────────────────────────────

section_heading(doc, "Month One: The Assessment")

body(doc, "The 30-day assessment, as described in Chapter 22, has a single governing objective: to establish what is true about the estate. Not what the organization believes is true, not what the systems show in aggregate, but what is verifiably true when inventory, billing, contracts, and architecture are reconciled against one another.", first=True)

body(doc, "The assessment team begins with the three primary data sources: the carrier billing records for the prior twenty-four months, the contract documents on file with procurement, and the network inventory as maintained by operations. These three sources, in most enterprises, do not agree. They do not agree in this one.")

body(doc, "Billing shows 312 active billing identifiers across the six carriers. The network inventory shows 271 active circuits. Contracts account for 289 service agreements. The discrepancy is not the result of error in any one system. It is the result of three systems maintained independently for different operational purposes, none of which was designed to reconcile with the others. Billing tracks invoiceable items. Inventory tracks operational circuits. Contracts track executed agreements. The gaps between them contain the first set of governance findings.")

body(doc, "Over thirty days, the assessment team works through the reconciliation. Forty-one billing identifiers appear in the billing records but not in the active circuit inventory \u2014 services that are being billed but are not operationally documented. Of these, twenty-two are confirmed as active circuits that were never added to the inventory. Eleven are legacy billing items for services that were disconnected but never removed from carrier billing. Eight cannot be confirmed in either direction without carrier engagement.")

body(doc, "The contract gap is equally instructive. Of the 289 contracted service agreements, sixty-four have no corresponding renewal date in any system the organization maintains. Thirty-seven are operating month-to-month, having passed their contract term without a documented renewal decision. Twenty-one are within ninety days of their contract end date, a fact that procurement\u2019s current process would surface only when the renewal notice arrived.")

body(doc, "The architectural findings are structural rather than numerical. The assessment identifies four distinct MPLS architectures operating simultaneously across the estate \u2014 the product of design decisions made under three different infrastructure directors, each of whom established standards that were applied to new deployments without retiring the prior generation. SD-WAN overlays have been added at nineteen locations, but seventeen of those locations retain the underlying MPLS circuits they were intended to augment or replace. The redundancy posture varies significantly by region: the eastern region has documented failover for 91 percent of locations; the western region has documented failover for 44 percent.")

body(doc, "By the end of month one, the assessment has produced a governed inventory: a reconciled record of what the estate actually contains, distinct from what any individual system reports. It has also produced the first governance deliverable: a prioritized findings register, organized by financial exposure, lifecycle risk, and architectural variance. The enterprise now knows what it did not know thirty days earlier. That knowledge is the foundation on which the stabilization will be built.")

# ── Section 3 ─────────────────────────────────────────────────────────────────

section_heading(doc, "Months Two Through Four: Stabilization")

body(doc, "The 90-day stabilization, as described in Chapter 23, does not attempt to resolve everything the assessment found. It addresses the conditions that are actively generating risk or cost, that can be resolved within the stabilization window, and that will compound if deferred. The findings register from month one provides the sequencing logic.", first=True)

body(doc, "The first stabilization priority is the eleven confirmed billing items for disconnected services. These are services the organization has already stopped using but continues to pay for \u2014 a category of financial exposure that has no operational justification and no resolution complexity beyond carrier notification and billing correction. The eleven items represent $34,700 in monthly recurring spend. The process of recovering this spend requires billing disputes and, in some cases, contractual review, but the outcome is not in doubt. By the end of month two, eight of the eleven disputes are resolved. The remaining three, which involve longer-term billing disputes with one carrier, are in formal dispute resolution.")

body(doc, "The second priority is the thirty-seven services operating month-to-month. Month-to-month status is not inherently a problem, but it is a governance gap: each of these services is renewing automatically without a governed decision about whether to renew, on what terms, or at what price. The stabilization team assigns each service to one of three dispositions: retain and reprice, retain and convert to term, or schedule for disconnection assessment. Twenty-one services are scheduled for repricing negotiation, with a sixty-day target for rate agreements. Nine are flagged for disconnection assessment, as the underlying locations or applications they serve have changed since the original service was provisioned. Seven are converted to short-term agreements pending an architectural review of the locations they serve.")

body(doc, "The third priority is the twenty-one services within ninety days of contract expiration. For these, the stabilization team works with procurement to establish governed renewal processes: market analysis completed at least forty-five days before expiration, architectural review of the service and its location, and a disposition decision by the infrastructure director at least thirty days before the renewal date. Three of the twenty-one services go through this process during the stabilization period itself. The remaining eighteen are staged across the subsequent six months, each with a scheduled review date entered into the governance calendar.")

body(doc, "The architectural stabilization work during months two through four is more bounded. The full rationalization of four MPLS architectures is a multi-year program, not a stabilization task. What stabilization addresses is the immediate: the seventeen SD-WAN locations that retain active MPLS circuits without a documented architectural rationale receive a disposition review. For nine of them, the MPLS circuit is scheduled for disconnection following a redundancy validation. For six, the MPLS circuit is retained as documented primary transport with the SD-WAN reclassified as secondary. Two locations require additional assessment before a disposition can be determined.")

body(doc, "By the end of month four, the estate is not transformed. But it is stabilized. The most acute financial exposures have been addressed or are in active resolution. The lifecycle calendar has been populated with governed renewal dates. The architectural inventory reflects actual dispositions rather than historical assumptions. The organization has moved from reactive management to a condition where the near-term decisions it faces are known, sequenced, and assigned.")

field_note(doc, "Stabilization is often the moment when leadership becomes engaged in a different way. The financial recovery from billing corrections and repricing negotiations produces numbers that are visible at the executive level \u2014 and those numbers tend to surface questions about how long the conditions persisted. The governance team\u2019s role is to redirect that energy productively: not toward accountability for the past, but toward the organizational design changes required to prevent recurrence. The financial recovery funds the governance investment. The governance investment prevents the next cycle of accumulation.")

# ── Section 4 ─────────────────────────────────────────────────────────────────

section_heading(doc, "Months Five Through Nine: Building the Control Plane")

body(doc, "Stabilization addresses the present. Building the Enterprise Control Plane addresses the future. Months five through nine are the construction phase: establishing the operating model, the data infrastructure, the governance cadence, and the executive reporting structure that will sustain governed management of the estate beyond the initiative itself.", first=True)

body(doc, "The first construction priority is the source of truth. The governed inventory produced by the assessment is a point-in-time document. For it to function as a living record of the estate, it must be connected to the systems that produce the data it reflects: the carrier billing feeds, the network operations platform, the contract management system. The integration work in months five and six establishes automated reconciliation between these sources, with exception reporting when they diverge. The reconciliation does not eliminate discrepancies \u2014 discrepancies will always occur as the estate changes. It surfaces them systematically, within a governed process, rather than allowing them to accumulate undetected.")

body(doc, "The second priority is the governance cadence. As described in Chapter 20, the cadence is the heartbeat of the Enterprise Control Plane \u2014 the structured cycle of reviews that ensures the estate is examined regularly, at the appropriate organizational level, with the appropriate signals available. The enterprise establishes a three-tier cadence during months five through seven: a monthly operational review conducted by the network operations team, a quarterly governance review conducted by the infrastructure director with procurement and finance participation, and a semi-annual executive briefing delivered to the CIO and relevant business unit leaders. Each tier has a defined agenda, a defined set of inputs, and a defined set of outputs. The cadence does not depend on the continued presence of the governance initiative team. It is owned by the organization.")

body(doc, "The third priority is the vendor relationship framework. The assessment identified six carrier relationships operating without a coherent relationship management structure. Carriers were engaged transactionally \u2014 at billing events, incident escalations, and renewal cycles \u2014 but never strategically. The enterprise\u2019s leverage in each relationship was not actively managed. Its knowledge of each carrier\u2019s roadmap, pricing posture, and competitive position was shallow. Months six through eight establish a formal relationship framework: quarterly business reviews with the three primary carriers, a defined escalation protocol distinct from operational incident management, and a carrier scorecard updated quarterly against performance, pricing, and strategic alignment criteria.")

body(doc, "The fourth priority is the architectural governance process. The four-architecture MPLS estate is not resolved in twelve months, but the process that will govern its resolution is established during this period. An architecture review board, comprising the infrastructure director, a senior network engineer, and a representative from enterprise architecture, meets monthly to review proposed changes to the circuit portfolio against documented architectural standards. New service provisioning requires review board approval. Disconnections are processed through a documented validation checklist. Exceptions are recorded with rationale and an expected resolution date. The result is not an estate that has been rationalized. It is an estate whose future changes will be governed.")

body(doc, "By the end of month nine, the Enterprise Control Plane exists as an operating model. It has a source of truth, a governance cadence, a vendor relationship framework, and an architectural governance process. It is not complete \u2014 no governance program of this scope is complete in nine months. But it is functional, and it is self-sustaining.")

# ── Section 5 ─────────────────────────────────────────────────────────────────

section_heading(doc, "The Financial Reckoning")

body(doc, "By month ten, sufficient data exists to produce a governed financial assessment of the twelve-month period. This is not the same as the financial projections produced during the assessment phase. It is an accounting of what governance actually recovered, redirected, or prevented \u2014 measured against verifiable prior-state data.", first=True)

body(doc, "The billing corrections for disconnected services, fully resolved by month ten, produce $34,700 in monthly recurring cost elimination, with retroactive recovery of $208,200 for the six-month period during which disputes were open. The repricing negotiations for month-to-month services, completed through month eight, produce an average rate reduction of 14 percent across the twenty-one services engaged, representing $61,400 in annualized cost reduction. Three contract renegotiations conducted under the new renewal process, using market analysis the prior process did not produce, yield rate adjustments averaging 18 percent below the offered renewal terms, representing $87,600 in annualized savings relative to the rates that would have been accepted without market context.")

body(doc, "The architectural disconnections \u2014 the nine SD-WAN locations where the underlying MPLS circuits are removed \u2014 produce $43,200 in annualized cost reduction, representing services for which the organization was paying without an architectural rationale.")

body(doc, "In aggregate, the governance initiative produces $430,400 in documented first-year financial impact: a combination of cost elimination, rate recovery, and cost avoidance. Against a governance initiative cost that includes assessment, integration, and program management, the return is realized within the first year. The ongoing annual value, absent one-time retroactive recoveries, is $192,200 in recurring cost reduction from the repricing and disconnection work \u2014 value that persists as long as the governance program maintains it.")

body(doc, "These figures do not include the prevented cost: the contracts that would have renewed at above-market rates without governed renewal processes, the billing drift that would have continued to accumulate, the architectural complexity that would have grown without an architecture review board. Prevented cost is real but counterfactual. The organization knows what governance costs. It can only estimate what the absence of governance would have cost further. The estimate, based on the trajectory of the prior twenty-four months, is not encouraging.")

# ── Section 6 ─────────────────────────────────────────────────────────────────

section_heading(doc, "Architecture Recovered")

body(doc, "The financial accounting is the most legible output of the twelve-month reset. It is not the most important one. The most important output is architectural: the organization now knows what it has, what it should have, and what the gap between them is.", first=True)

body(doc, "Before the initiative, the enterprise\u2019s circuit portfolio was an undifferentiated list of billing identifiers. After twelve months, it is a governed inventory in which every service has a documented location, a documented purpose, a documented architectural classification, a documented contract status, and a documented lifecycle disposition. This is not a cosmetic improvement. It is the difference between an estate that can be governed and one that cannot.")

body(doc, "The redundancy posture assessment \u2014 which revealed that the western region had documented failover for only 44 percent of locations \u2014 produces a prioritized remediation roadmap. By month twelve, eleven of the western region\u2019s highest-priority locations have been remediated through a combination of secondary circuit additions and SD-WAN configuration changes. The organization\u2019s overall documented failover coverage moves from 68 percent to 79 percent. The remaining gap is on the governance calendar, with remediation sequenced by business criticality and budget cycle.")

body(doc, "The four-architecture MPLS estate is not resolved in twelve months, as noted. But the architecture review board has, by month twelve, prevented three new deployments that would have added to the architectural complexity. Each of the three was redirected to the approved current-generation architecture. The estate did not simplify significantly in twelve months. It stopped complexifying. That is a different kind of progress \u2014 less visible, but compounding in the right direction.")

field_note(doc, "The most common misunderstanding about architectural governance is that its value is measured in rationalization: how many legacy architectures were retired, how many circuits were consolidated, how many carriers were reduced. These are valid outcomes, but they take time. The earlier and more durable value of architectural governance is in the prevention of new complexity. An architecture review board that stops three problematic deployments in its first six months has saved the organization from three more remediation projects in future years. Prevention does not appear on a savings report, but it accumulates in the estate\u2019s long-term manageability.")

# ── Section 7 ─────────────────────────────────────────────────────────────────

section_heading(doc, "Maturity at Month Twelve")

body(doc, "The Enterprise Control Plane Maturity Model, introduced in Chapter 24, provides a structured framework for assessing governance maturity across five dimensions: inventory integrity, financial discipline, lifecycle management, architectural governance, and executive accountability. Applying that framework to the organization at the start of the initiative and again at month twelve produces a clear picture of what twelve months of governance work accomplishes \u2014 and what it does not.", first=True)

body(doc, "At the start of the initiative, the organization scores at Level 1 across all five dimensions. Inventory integrity is reactive: the estate is known only in fragments, across disconnected systems, with no reconciliation process. Financial discipline is transactional: invoices are processed and contracts are renewed without market context or governed process. Lifecycle management is absent: renewal dates are tracked by procurement when they surface, not maintained as a governed calendar. Architectural governance is informal: standards exist on paper but are not enforced through any review process. Executive accountability is operational: leadership receives availability and incident reports, but no structured governance signal.")

body(doc, "At month twelve, the organization scores at Level 3 in inventory integrity, Level 3 in financial discipline, Level 2 in lifecycle management, Level 2 in architectural governance, and Level 3 in executive accountability. No dimension has reached Level 4 or Level 5. No governance program of twelve months should expect to. What the maturity scores reflect is not completion but trajectory: the organization is moving, in every dimension, in the right direction, at a pace that is consistent with the investment and organizational capacity it has brought to the program.")

body(doc, "Inventory integrity is at Level 3 because the governed inventory exists, is reconciled against billing and contracts, and is maintained through an automated exception process. It is not at Level 4 because the reconciliation still requires manual intervention for exceptions, and the inventory is not yet fully integrated with the provisioning workflow. Financial discipline is at Level 3 because market analysis is now embedded in the renewal process, pricing is reviewed against benchmarks, and cost anomalies surface through the monthly operational review. It is not at Level 4 because the financial model does not yet include total cost of ownership analysis across architectural scenarios. Architectural governance is at Level 2 because the review board exists and is functioning, but the enforcement of standards for in-flight projects is inconsistent, and the long-term rationalization roadmap is not yet funded or sequenced.")

body(doc, "These gaps are not failures. They are the honest assessment of a governance program that is one year old. The maturity model is useful precisely because it prevents the organization from declaring victory prematurely. Level 3 is a real and meaningful achievement. It is also a waypoint, not a destination.")

# ── Section 8 ─────────────────────────────────────────────────────────────────

section_heading(doc, "What Twelve Months Produces")

body(doc, "A twelve-month governance reset does not produce a perfect estate. It produces a governed one. The distinction matters. A governed estate is one in which the questions that leadership needs to ask can be answered \u2014 not perfectly, not instantaneously, but within a governed process that produces reliable signals within a reasonable timeframe. It is an estate that does not accumulate hidden cost without surfacing it. It is an estate whose decisions are made with the context that decisions require.", first=True)

body(doc, "The organization that began this account unable to answer whether it was spending appropriately on telecom can, at month twelve, answer that question with precision: here is the estate, here is the spend, here is the market comparison, here is the gap, here is the plan to close it. That is not a small thing. It is the fundamental output of governance work, and it is the thing that no amount of operational excellence produces in its absence.")

body(doc, "The financial recovery is real and material. The architectural clarity is real and operational. The governance infrastructure \u2014 the cadence, the source of truth, the vendor relationship framework, the architecture review board \u2014 is the most important output of the twelve months, because it is the thing that makes the other outputs sustainable. Without it, the financial recovery would erode as new billing drift accumulated. The architectural clarity would fade as new decisions were made without review. The lifecycle calendar would go stale as renewal dates arrived without a governed process to engage them.")

body(doc, "Governance is not a project that ends with a deliverable. It is a discipline that operates continuously. The twelve-month reset establishes the discipline. What happens in month thirteen, and month twenty-four, and year five, depends on whether the organization maintains the program it built \u2014 and whether it continues to invest in moving up the maturity curve rather than accepting the current level as sufficient.")

body(doc, "The enterprises that sustain governance programs at Level 4 and Level 5 maturity do not sustain them because the work is easy. They sustain them because the alternative \u2014 returning to an ungoverned estate \u2014 is a cost they have measured, and will not pay again.")

# ── Divider ───────────────────────────────────────────────────────────────────

divider(doc)

# ── Save ──────────────────────────────────────────────────────────────────────

doc.save("c:/projects/personal/telecom_book/Chapter_25_Case_Study_A_12-Month_Reset.docx")
print("Saved successfully.")
