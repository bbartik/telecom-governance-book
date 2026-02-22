"""
Chapter 3 generator — formatting matched exactly to Chapter 1 and 2.

Measured values (all in EMU; 1pt = 12700 EMU):
  Font: Garamond throughout

  Chapter label:     11pt bold, color #787878,    LEFT,   space_before=0, space_after=76200(6pt), indent=0
  Chapter title:     24pt bold, inherited color,  LEFT,   space_before=0, space_after=457200(36pt)
  Section heading:   13pt bold, inherited color,  LEFT,   space_before=228600(18pt), space_after=101600(8pt), indent=0
  Body (first para): 12pt,      inherited color,  JUSTIFY, space_before=0, space_after=127000(10pt), first_line_indent=0
  Body (subsequent): 12pt,      inherited color,  JUSTIFY, space_before=0, space_after=127000(10pt), first_line_indent=228600(18pt)
  Field Note:        11pt bold+italic / italic, color #505050, LEFT, left_indent=320040(25pt), space_before=177800(14pt), space_after=177800(14pt)
  Divider:           10pt, color #969696,          CENTER, space_before=101600(8pt), space_after=0

Note: No PART header block — Chapter 3 is not the first chapter of Part I.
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

para(doc, "Chapter 3",
     font_size_emu=139700, bold=True, color=(0x78, 0x78, 0x78),
     align=WD_ALIGN_PARAGRAPH.LEFT,
     space_before=0, space_after=76200, first_line_indent=0)

para(doc, "The Cost of Fragmentation",
     font_size_emu=304800, bold=True,
     align=WD_ALIGN_PARAGRAPH.LEFT,
     space_before=0, space_after=457200, first_line_indent=0)

# ── Opening ───────────────────────────────────────────────────────────────────

body(doc, "Fragmentation does not announce its costs. It accumulates them.", first=True)

body(doc, "The conditions described in the preceding chapters \u2014 distributed ownership, operational rhythms that substitute for governance, decisions made on partial signals, confidence derived from uptime rather than oversight \u2014 have a financial dimension that is rarely assembled because the discipline required to assemble it is the same discipline the enterprise lacks. Ungoverned estates do not produce the accounting of their own dysfunction. That accounting must be constructed, and the act of constructing it is itself a governance function.")

body(doc, "This chapter undertakes that construction. Not as an exercise in retrospective blame, but as a precise accounting of what fragmentation costs an enterprise over time \u2014 and therefore what governance is worth. The argument for the Enterprise Control Plane is strongest when it is made in financial terms, because the costs it addresses are financial in nature, even when their origin is architectural or operational.")

body(doc, "The cost of fragmentation falls into five categories: the accumulation of above-market contract pricing, the persistence of orphaned services past their operational life, the overhead imposed by reactive management, the financial consequence of architecture that degrades without structured oversight, and the strategic cost of carrier leverage that an ungoverned enterprise forfeits without recognizing it has done so. Each category is real. In aggregate, they define the financial condition of the ungoverned estate.")

# ── Section 1 ─────────────────────────────────────────────────────────────────

section_heading(doc, "The Arithmetic of Drift")

body(doc, "The financial erosion of an ungoverned telecom estate operates by small percentages applied to large bases over long intervals. Individually, each instance is too minor to register as a problem. Collectively, the instances compose a condition that is material in any rigorous accounting.", first=True)

body(doc, "Consider a distributed enterprise operating two hundred locations across a multi-carrier environment. Assume that thirty percent of those locations hold at least one circuit that has renewed at above-market pricing within the past three years \u2014 not because procurement failed to negotiate, but because the renewal occurred without current market benchmarks, on a compressed timeline, with no governing function responsible for maintaining the comparison. Assume that the premium over market is modest: fifteen percent on average. On a base of, say, four million dollars in annual circuit spend for those locations, the above-market component is six hundred thousand dollars per year. Over a three-year contract term, it is close to two million dollars. The individual renewals that compose this figure were each handled by a competent team doing what it could with the information it had. The aggregate was never assembled, because assembling it requires a governing function that does not exist.")

body(doc, "This arithmetic applies across every dimension of the estate. Above-market pricing is the most direct financial expression of ungoverned contracting. But the same logic applies to services that persist past their operational life, to redundancy investments that produce no actual redundancy, to technology relationships that are maintained past the point of strategic alignment. The percentage in each case is modest. The base against which it is applied is large. The interval over which it compounds is long. The total is significant.")

body(doc, "The discipline of the Enterprise Control Plane is, in part, the discipline of this arithmetic \u2014 of maintaining a view of the estate that allows these percentages to be identified and addressed rather than accumulated. The question governance answers is not whether any given circuit or contract is individually problematic. It is whether the estate, as a whole, reflects the financial discipline the enterprise believes it is applying.")

# ── Section 2 ─────────────────────────────────────────────────────────────────

section_heading(doc, "The Orphaned Circuit Problem")

body(doc, "No category of telecom financial waste is more consistent across organizations than the persistence of services past their operational necessity. The circuit that was provisioned for a location that has since consolidated. The backup connection that was retained when the primary circuit was upgraded, before anyone determined whether the backup was still needed. The legacy frame relay tail that predates the current architecture by a generation but continues to appear on the monthly invoice because no process ever produced a decommission order.", first=True)

body(doc, "The term commonly used for these services is \u201corphan\u201d \u2014 a circuit without a current operational parent. The term is accurate but incomplete. Orphaned circuits are not invisible. They appear on invoices, on network diagrams, in the carrier\u2019s records. They are not hidden. They persist because the conditions required to identify and act on them \u2014 a current service inventory, a process for validating continued need, an owner with authority to issue a disconnect \u2014 do not exist in the same function at the same time.")

body(doc, "The lifecycle of an orphaned circuit is instructive. A circuit is provisioned for a defined need. The need is met. Over time, the need changes: a location consolidates, an application migrates, a technology refresh renders the circuit redundant. The change is managed operationally \u2014 the new service is provisioned, the new location is connected, the new architecture is implemented. What is not consistently managed is the disposition of the service that preceded the change. The default, in the absence of a governing process that triggers disposition, is retention. The circuit keeps billing. The invoice keeps being paid. The service persists in the carrier\u2019s records and the enterprise\u2019s payment stream, progressively disconnected from the operational reality it was originally purchased to support.")

body(doc, "The financial exposure depends on the scale of the estate and the length of time governance has been absent. In organizations that conduct structured inventories after extended periods without one, it is not uncommon to discover that five to fifteen percent of active billed services have no clear current operational purpose. On a telecom estate of material size, that percentage represents a meaningful absolute figure. More importantly, it represents a figure that governance prevents and that operations, by itself, reliably fails to address.")

field_note(doc, "A manufacturing conglomerate undertaking a post-merger telecom consolidation engaged a third party to audit the combined network inventory against carrier billing records. The audit revealed sixty-three circuits across the merged estate that had been billed continuously for more than eighteen months with no corresponding active network device, application, or operational record. The circuits had survived two invoice cycles, a carrier relationship review, and an internal network audit \u2014 none of which had been structured to test active billing against current operational inventory. The total annual billing for these sixty-three circuits was $284,000. The circuits were disconnected over the following sixty days. What the audit also revealed was that the process required to identify and act on these orphans did not exist in either legacy organization. The merger had produced the audit. Governance would have produced it routinely.")

# ── Section 3 ─────────────────────────────────────────────────────────────────

section_heading(doc, "Contract Economics Without Oversight")

body(doc, "The financial consequences of ungoverned contracting extend beyond the moment of the renewal. They compound across the term of the contract and reappear, often amplified, at the next renewal cycle. Understanding why requires a clear view of how telecom market pricing behaves and how the absence of a governing function interacts with that behavior.", first=True)

body(doc, "Telecom market rates for enterprise services are not static. They move \u2014 in most technology categories, they move downward over time, as infrastructure investment is amortized, competition increases, and technology alternatives mature. A circuit priced at market in 2019 is, in most categories, priced above market in 2022. A contract that auto-renews in 2022 on 2019 pricing does not simply fail to capture the market movement. It locks the enterprise into the 2019 pricing basis for another term, compounding the above-market position over the renewal period and delaying the opportunity for correction.")

body(doc, "In a governed environment, this is managed through structured pre-renewal assessment: a market benchmark conducted with sufficient lead time to inform the negotiation, an architectural review that determines whether the service configuration still reflects current requirements, a carrier relationship evaluation that positions the renewal within the enterprise\u2019s broader portfolio strategy. These activities require lead time \u2014 typically six to twelve months before the renewal date for circuits of material cost or architectural significance. In an ungoverned environment, that lead time is rarely assembled because no governing function maintains the renewal calendar, monitors market rates, or holds authority over the renewal process with the preparation period it requires.")

body(doc, "The result is a renewal cycle that consistently underperforms market. Not because the procurement team is insufficiently skilled, but because the renewal arrives without the context it requires for a competitive outcome. The carrier holds the current pricing information. The enterprise does not. The carrier knows whether the market has moved. The enterprise does not. This information asymmetry is not a negotiating tactic. It is a structural condition of the ungoverned estate, and it reliably transfers value from the enterprise to its incumbent carriers at each renewal cycle.")

body(doc, "There is also the question of contract structure \u2014 not just pricing, but the terms that govern how services are delivered, measured, and enforced. Service level agreements that were reasonable when written may no longer reflect current operational requirements. Termination provisions that were acceptable under one architectural assumption become constraining under another. Auto-renewal clauses that were overlooked when the contract was signed become the default when no governing function is tracking the calendar. An ungoverned estate does not just pay above-market rates. It holds itself to contract structures that have not been examined against its current requirements \u2014 often for years at a time.")

# ── Section 4 ─────────────────────────────────────────────────────────────────

section_heading(doc, "The Operational Premium")

body(doc, "The costs of ungoverned telecom are not confined to the invoice. There is a second category of financial exposure that is less visible but no less real: the premium paid by an organization that manages its telecom estate reactively rather than through structured governance.", first=True)

body(doc, "Reactive management is expensive in ways that do not appear as telecom line items. When an enterprise lacks a structured view of its estate, incidents that should be anticipated are instead discovered. A carrier outage reveals a redundancy dependency that was not documented. A site expansion requires a circuit assessment that should have been completed six months earlier but begins three weeks before the go-live date. A contract dispute surfaces without the performance data required to resolve it, because no governing function was collecting that data against a defined standard. Each of these events consumes engineering time, management attention, and in some cases, operational continuity. Each was avoidable by a function that the enterprise chose not to maintain.")

body(doc, "Redundancy is a particularly important dimension of this operational premium. Most enterprises invest in network redundancy: diverse circuits, carrier diversity, alternative path routing. These investments are real costs. Whether they produce actual redundancy is a question that governance must answer and that operations often cannot. Circuits that are physically diverse at the data center may share a common conduit in the last mile. Carrier diversity may exist on paper while the underlying transport is provided by the same wholesale network. A failover that has never been tested may fail when it is needed \u2014 not because the design was wrong, but because the design was never validated against the actual infrastructure it was intended to govern.")

body(doc, "The cost of discovering these conditions during an actual failure is categorically different from the cost of discovering them through structured validation. An untested redundancy assumption becomes an operational incident, a remediation project, and a post-mortem. A tested one becomes a governance finding and a remediation task. The difference is not only financial. It is the difference between managing the estate and being managed by it.")

body(doc, "There is also a staffing dimension to the operational premium that organizations rarely quantify directly. A team that manages a poorly documented, ungoverned estate spends a portion of its capacity on activities that governance would have prevented or simplified: chasing circuit information that a maintained inventory would have provided, researching contract terms that a governed repository would have recorded, reconstructing service history that a lifecycle management function would have maintained. This overhead does not appear as a separate budget line. It is embedded in the operational team\u2019s capacity, and it crowds out the higher-value work that the team could otherwise be doing.")

# ── Section 5 ─────────────────────────────────────────────────────────────────

section_heading(doc, "The Strategic Cost of Carrier Leverage")

body(doc, "The most significant long-term cost of telecom fragmentation is also the least visible in the near term: the progressive erosion of the enterprise\u2019s strategic position relative to its carrier relationships. This erosion does not appear on a monthly invoice. It accumulates in the structure of the enterprise\u2019s options \u2014 or rather, in the narrowing of those options over time.", first=True)

body(doc, "An enterprise with a well-governed telecom estate maintains continuous visibility into its carrier relationships: which services are held with which carriers, at what cost relative to market, under what contractual terms, with what architectural implications. It manages its portfolio with awareness of its switching costs, its concentration exposure, and its leverage at each point in the renewal cycle. It makes carrier decisions as strategic decisions, with the information those decisions require.")

body(doc, "An ungoverned enterprise does none of this by default. Over time, its carrier relationships solidify into dependencies. Services accumulate with incumbent carriers not because those carriers are the best option at any given moment, but because they are the established relationship, the known quantity, and \u2014 increasingly \u2014 the carrier whose services are most deeply integrated into the enterprise\u2019s architecture. Migration costs grow as integration deepens. The enterprise\u2019s ability to credibly threaten to move becomes progressively weaker as the cost of actually moving becomes progressively higher. The incumbent carrier\u2019s leverage at the renewal table grows, not because it has earned it, but because the enterprise has failed to preserve the conditions that would limit it.")

body(doc, "This is not a negotiating problem. Skilled procurement teams can negotiate effectively within the constraints the estate provides. The problem is that the ungoverned estate progressively narrows those constraints \u2014 reducing the set of realistic alternatives, increasing the switching costs, and concentrating the enterprise\u2019s dependency in a way that makes competitive pressure difficult to apply. By the time the leverage imbalance becomes visible, it is typically embedded in contractual commitments and architectural complexity that take years to unwind.")

body(doc, "The Enterprise Control Plane preserves strategic optionality as a deliberate governance outcome. A governed portfolio maintains carrier diversity, manages concentration exposure, and tracks the architectural implications of vendor dependencies before those implications become constraints. This is not a defensive posture. It is a financial one \u2014 the systematic preservation of the conditions under which the enterprise can extract competitive pricing, responsive service commitments, and genuine partnership from its carrier relationships.")

field_note(doc, "A financial services firm undergoing a scheduled network refresh discovered, during the architectural assessment phase, that eighty-one percent of its wide-area circuits by spend were held with a single carrier under contracts that, taken together, contained minimum commitment clauses sufficient to effectively preclude a migration during the refresh window. The concentration had developed over eight years of renewals, each of which had been conducted independently rather than as part of a portfolio strategy. The carrier, aware of the commitment structure, offered pricing concessions during the refresh negotiation that were modest relative to market. The firm accepted them \u2014 it had few alternatives within the timeline the refresh required. The firm\u2019s network leadership estimated that a governed carrier portfolio strategy, applied from the preceding renewal cycle, would have preserved sufficient leverage to yield a materially different outcome. The difference between the negotiated outcome and a competitive outcome was estimated at approximately $900,000 over the refresh contract term.")

# ── Section 6 ─────────────────────────────────────────────────────────────────

section_heading(doc, "Assembling the Accounting")

body(doc, "These five cost categories \u2014 above-market contract pricing, orphaned services, the operational premium, architectural degradation, and forfeited carrier leverage \u2014 do not appear together in any standard financial report. They are distributed across invoice processing, operational overhead, engineering capacity, and the counterfactual of negotiations that were not conducted competitively. Assembling them requires a deliberate effort, and that effort is itself an argument for the function that would make it routine.", first=True)

body(doc, "Organizations that undertake this assembly for the first time typically do so in the context of a cost reduction initiative, a post-merger integration, or a network refresh program. The findings are consistently surprising in their aggregate \u2014 not because any individual finding is dramatic, but because the cumulative picture is materially different from what leadership believed the estate\u2019s financial posture to be. The gap between belief and reality is the confidence gap described in Chapter Two, expressed in financial terms.")

body(doc, "The purpose of presenting this accounting is not to establish a universal figure for what fragmentation costs. The figure varies by estate size, tenure without governance, carrier mix, and the specific decisions made or deferred in the absence of a governing function. The purpose is to establish the structure of the cost \u2014 to make clear that the financial exposure of the ungoverned estate is real, quantifiable, and addressable, and that the investment required to address it through a governing function is typically a fraction of the exposure it prevents.")

body(doc, "The Enterprise Control Plane is, among other things, the function that assembles and maintains this accounting on a continuous basis \u2014 not as a periodic discovery exercise, but as a standing capability of the organization. It does not wait for a refresh program to reveal the orphaned circuits. It does not discover the above-market pricing at renewal. It does not identify the carrier leverage imbalance after the commitment structure has been locked. It produces these signals as a matter of routine governance, at the intervals and with the lead time required to act on them rather than merely report them.")

body(doc, "Before defining how the Enterprise Control Plane achieves this, the preceding diagnosis must be completed. The following chapter addresses the solutions that organizations most commonly reach for when they recognize that something in their telecom management is not working: tools, Telecom Expense Management platforms, and Software-Defined Wide Area Network architectures. Each of these addresses real problems. None of them is a control plane. Understanding the distinction is essential to understanding why the Enterprise Control Plane is a category of its own.")

# ── Divider ───────────────────────────────────────────────────────────────────

divider(doc)

# ── Save ──────────────────────────────────────────────────────────────────────

doc.save("c:/projects/personal/telecom_book/Chapter_03_The_Cost_of_Fragmentation.docx")
print("Saved successfully.")
