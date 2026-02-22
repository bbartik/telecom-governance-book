"""
Chapter 24 generator — formatting matched exactly to Chapter 1/2 reference.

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

NOTE: No Part header block — Chapter 24 is the third chapter of Part V.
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

para(doc, "Chapter 24",
     font_size_emu=139700, bold=True, color=(0x78, 0x78, 0x78),
     align=WD_ALIGN_PARAGRAPH.LEFT,
     space_before=0, space_after=76200, first_line_indent=0)

para(doc, "The Enterprise Control Plane Maturity Model",
     font_size_emu=304800, bold=True,
     align=WD_ALIGN_PARAGRAPH.LEFT,
     space_before=0, space_after=457200, first_line_indent=0)

# ── Opening ───────────────────────────────────────────────────────────────────

body(doc, "The 90-Day Stabilization places the organization at the beginning of something. But \u201cthe beginning\u201d is not a precise enough description to govern from. The Enterprise Control Plane Maturity Model provides the precise description: a structured account of where a governance program is, where it is going, and what distinguishes each stage from the one before it.", first=True)

body(doc, "Maturity models are familiar instruments in enterprise governance. Capability Maturity Model Integration defined what software development maturity looks like across five progressive stages. IT Infrastructure Library provided a maturity framework for service management. These models are useful not because they are precise \u2014 organizational capability is not a quantity that can be measured to three decimal places \u2014 but because they are structured. They give governing bodies a shared language for describing where the organization is and a common reference for discussing where it needs to go.")

body(doc, "The maturity model presented in this chapter is purpose-built for telecom governance. It does not adapt a generic framework to a telecom context; it defines maturity in terms of the specific capabilities the Enterprise Control Plane requires: system-of-record discipline, renewal management, architectural governance, financial intelligence, lifecycle orchestration, vendor strategy, and executive accountability. An organization at Level 3 of this model is not simply \u201cmore mature\u201d than one at Level 2 in some abstract sense. It has specific capabilities the Level 2 organization lacks, and those capabilities produce specific outcomes the Level 2 organization cannot achieve.")

body(doc, "The model serves two purposes simultaneously. The first is diagnostic: it tells an organization where it is. The second is prescriptive: it tells the organization what it must build to advance. Both purposes are needed. Governance programs that know where they are but lack a direction atrophy into compliance exercises. Programs that know where they want to go but cannot accurately assess their current state design advancement plans for an organization that does not yet exist. The maturity model binds diagnosis and prescription together into a governing instrument that is as useful at the beginning of a governance program as it is after years of sustained operation.")

# ── Section 1 ─────────────────────────────────────────────────────────────────

section_heading(doc, "Why Maturity Must Be Measured")

body(doc, "Telecom governance cannot be managed without measurement, and measurement cannot be useful without a frame of reference. Most organizations that have attempted to assess their own governance capability have done so with imprecise instruments: a sense that things are better than they used to be, a recognition that the carrier bills arrive on time and disputes are resolved more quickly, a feeling that the executive team has more visibility into connectivity costs than it once did. These impressions are not without value, but they are insufficient for the purpose of governing a program. They cannot distinguish between a governance program that is consolidating genuine capability and one that is marking time at a comfortable but insufficient level of maturity.", first=True)

body(doc, "The discipline of maturity measurement imposes a more rigorous accounting. It requires the organization to evaluate its governance capability against a defined standard rather than against its own prior state. An organization that has never maintained a system of record cannot evaluate its record-keeping discipline by comparing itself to its former record-keeping absence. The relevant comparison is against the capabilities the maturity model defines: Is the record current? Is it complete? Is it the authoritative source against which billing, renewal, and architectural decisions are evaluated? The answers to those questions produce a maturity assessment that is both more accurate and more useful than the self-referential one.")

body(doc, "Maturity measurement also enables governance of the governance program itself. The Enterprise Control Plane is not a static architecture. It is a set of capabilities that develop over time, and organizational leadership should be as accountable for that development as for any other program under their stewardship. If the governance program is at Level 2 after eighteen months of operation, the executive sponsor has a governance question to answer: What is preventing advancement, and what intervention is required? Without a maturity model, that question has no precise referent. With it, the question can be answered with the same structured discipline that the governance program applies to the telecom estate it oversees.")

body(doc, "The model is also a communication instrument. Governance programs regularly face organizational pressure to justify their existence, particularly when their value is expressed primarily in terms of costs avoided rather than revenue generated. The maturity model provides a language for that justification that is both specific and credible: the organization has moved from Level 2 to Level 3 in the past twelve months, and Level 3 capability has produced these specific outcomes. That communication is more compelling than an assertion that governance is improving, because it describes improvement in terms that can be verified and contested \u2014 which is precisely the kind of precision that earns credibility with the executives who fund and sustain governance programs.")

# ── Section 2 ─────────────────────────────────────────────────────────────────

section_heading(doc, "The Architecture of the Model")

body(doc, "The Enterprise Control Plane Maturity Model is organized across five levels, each defined by a specific configuration of governing capabilities. The levels are sequential: Level 3 capability cannot be sustained without the foundation that Level 2 constructs, and Level 4 capability requires the operational stability that Level 3 produces. Advancement is not automatic. It requires deliberate investment in the specific capabilities each level demands. But the sequence is reliable: organizations that have genuinely achieved Level 3 maturity always show Level 2 capabilities fully developed within it. Partial capability at any level is the diagnostic indicator of an organization that is between levels rather than at one.", first=True)

body(doc, "Each level is characterized across seven governing dimensions: inventory and system-of-record discipline, financial governance, lifecycle and renewal management, architectural governance, vendor and carrier management, risk and resiliency, and executive accountability. These dimensions correspond to the Signal Layers and governing disciplines described in earlier chapters. An organization\u2019s maturity level is determined by its lowest-scoring dimension: a governance program with sophisticated financial intelligence and a demonstrably weak system of record is not at Level 3 in any functional sense, because the financial intelligence rests on an inventory foundation it does not actually have. Advancement requires the weakest dimension to advance, not the strongest to improve further.")

body(doc, "The five levels carry working names that describe the governing posture they represent. Level 1 is Reactive. Level 2 is Aware. Level 3 is Managed. Level 4 is Governed. Level 5 is Optimized. The names are not aspirational labels. They are functional descriptions of the relationship the organization has with its telecom estate at each stage. At Level 1, that relationship is characterized by response to events. At Level 5, it is characterized by anticipation and strategic leverage. The distance between those two postures represents the full scope of what the Enterprise Control Plane is designed to traverse.")

body(doc, "The model should be applied as a formal assessment, not as a casual self-evaluation. Governance capability is the subject of significant organizational optimism: most governance programs believe themselves to be a level higher than a rigorous assessment would support. Formal application of the model \u2014 gathering evidence of capability against each dimension\u2019s criteria, rather than soliciting opinions about organizational strength \u2014 produces a more accurate and more useful result. The assessment should be conducted by someone with enough organizational standing to observe the governance program honestly and enough independence to report what they observe without softening findings that are politically inconvenient.")

# ── Section 3 ─────────────────────────────────────────────────────────────────

section_heading(doc, "Level 1 \u2014 Reactive: The Uncontrolled Estate")

body(doc, "At Level 1, the telecom estate is not governed. This does not mean it is failing. It means that the mechanisms required to govern it \u2014 a maintained inventory, a structured renewal process, architectural oversight, financial discipline, defined accountabilities \u2014 do not exist in any integrated form. Connectivity functions. Services are provisioned when they are needed and terminated, if ever, when someone notices they are no longer needed. Invoices are paid. Carrier relationships are maintained. But these activities occur through functional silos, individual initiative, and accumulated habit rather than through a governing operating model.", first=True)

body(doc, "The Level 1 diagnostic across the seven governing dimensions is consistent in its pattern: each dimension shows activity without structure. Inventory exists in the form of spreadsheets, network diagrams, and practitioner knowledge distributed across engineering, procurement, and operations teams \u2014 but no single record is authoritative, no reconciliation against billing occurs on a regular basis, and no governing process depends on any of them. Financial management is accomplished through invoice payment and periodic cost-reduction initiatives; there is no systematic analysis of spend against benchmark, and billing discrepancies that do not rise to the threshold of individual attention are not captured and pursued. Renewals occur, but their governance is accidental: the contract calendar is not maintained, and renewals are addressed when carriers surface them, not when the enterprise chooses to engage them.")

body(doc, "Architectural governance at Level 1 is similarly informal. Design standards may exist in documentation, but they are not applied to provisioning decisions in any systematic way, and drift from any intended architecture has accumulated silently across multiple renewal and provisioning cycles. Vendor management reflects the carrier\u2019s priorities more than the enterprise\u2019s: the enterprise lacks the market intelligence, contract discipline, and portfolio visibility needed to negotiate from a position of structural advantage. Resiliency is validated, if at all, through incident response rather than through proactive testing. Executive accountability is expressed through awareness of major outages and cost overruns rather than through structured governance information.")

body(doc, "Most enterprises reading this book are at Level 1 or at the transition between Level 1 and Level 2. This is not an indictment. It reflects the historical reality of how enterprise telecom has been managed: as an operational function, not a governed discipline. The 30-Day Assessment described in Chapter 22 is the formal diagnostic that establishes a Level 1 program\u2019s specific profile \u2014 not as a generic characterization, but as a precise account of which capabilities are absent, which are partial, and which are present in form but not in function. That account is the foundation from which advancement begins.")

field_note(doc, "A regional healthcare network with eleven hospital campuses and over two hundred clinical locations had operated its telecom estate entirely at Level 1 for more than a decade. Its engineering team was technically sophisticated; its carrier relationships were stable; its circuits, as far as anyone knew, were functioning. The 30-Day Assessment revealed what \u201cas far as anyone knew\u201d actually meant: forty-one services billed against locations that had been consolidated into nearby campuses or converted to a different care model; a managed WAN contract that had auto-renewed twice without review at a rate thirty-one percent above the prevailing market benchmark; and no single individual or team that held authoritative knowledge of what the full estate contained or cost. The network\u2019s Level 1 maturity was not the result of negligence. It was the result of a governing posture that had never been required to develop beyond the functional \u2014 until the cost of that posture became visible in the assessment.")

# ── Section 4 ─────────────────────────────────────────────────────────────────

section_heading(doc, "Level 2 \u2014 Aware: The Recognized Gap")

body(doc, "Level 2 maturity begins with recognition. The organization has developed sufficient visibility into its telecom estate to understand that the estate is not governed \u2014 and has decided that this matters. This shift from implicit to explicit may seem unremarkable, but it represents the most consequential single development in a governance program\u2019s trajectory. An organization that does not know it lacks governance cannot build it. An organization that knows but has not decided it matters will not build it. Level 2 is where the decision is made, and the first structural responses to it appear.", first=True)

body(doc, "The Level 2 organization is characterized by emerging inventory discipline. An effort has been made to consolidate the distributed inventory sources into a working service register, though that register is likely incomplete, not yet reconciled against billing in any systematic way, and not yet the authoritative reference for organizational decisions. The renewal calendar has been constructed, though coverage is partial and the process for managing renewal events is still informal. Financial analysis has been conducted \u2014 likely through the 30-Day Assessment or a similar exercise \u2014 and the organization has a reasonable understanding of where its highest-cost and highest-risk exposures sit, even if the mechanisms for managing them are not yet in place.")

body(doc, "Organizational accountability at Level 2 is emerging rather than established. Someone \u2014 or some team \u2014 has been identified as responsible for the governance program, but the accountabilities of adjacent functions relative to governance have not been formally documented. The governance champion, who may be the same person who conducted the assessment, is advocating for the program\u2019s advancement with variable support from the functions whose engagement is required. Executive sponsorship exists \u2014 the decision to pursue governance was made at an executive level \u2014 but it is expressed primarily through authorization of the assessment and stabilization work rather than through active participation in governing decisions.")

body(doc, "The Level 2 organization is in the 90-Day Stabilization phase described in Chapter 23, or is completing it. The stabilization is the primary mechanism by which Level 2 transitions to Level 3: it converts the recognition of a governance gap into a governing infrastructure. An organization that conducts an assessment, recognizes its Level 1 condition, and then fails to execute a stabilization typically returns to Level 1 within six to twelve months, as the heightened organizational awareness that the assessment produced fades and the habitual patterns of operational telecom management resume. The stabilization is not optional for Level 2 advancement. It is the threshold.")

# ── Section 5 ─────────────────────────────────────────────────────────────────

section_heading(doc, "Level 3 \u2014 Managed: The Operating Control Plane")

body(doc, "At Level 3, the Enterprise Control Plane is operational. The seven governing dimensions are not fully mature, but they are structurally present: the system of record exists and is the authoritative reference for governing decisions; the renewal management process is running and has successfully governed at least one renewal cycle end-to-end; the architectural standard exists and is being applied; the financial governance function produces regular reports that are reviewed by leadership; the governance cadence is established and meeting on schedule; accountability is assigned and exercised. The organization is managing its telecom estate rather than merely operating it.", first=True)

body(doc, "The defining characteristic of Level 3 is process reliability. The governing processes built during the stabilization have survived the period immediately following the stabilization\u2019s conclusion \u2014 the period that organizational atrophy most reliably attacks \u2014 and are operating as designed. This is not a trivial achievement. The transition from stabilization intensity to sustained operation is where the majority of governance programs that reach Level 2 fail to advance. Level 3 maturity is evidence that the governance program has been institutionalized to a degree that does not require the founding team\u2019s presence to sustain.")

body(doc, "Financial governance at Level 3 has moved beyond the acute remediation phase. Billing disputes identified in the assessment have been resolved, above-market contracts have been renegotiated or are under structured renewal review, and the ongoing financial monitoring function is producing regular analysis rather than episodic findings. The organization\u2019s annual telecom budget is informed by the governing financial intelligence rather than by the prior year\u2019s actuals plus a margin for inflation \u2014 which is the Level 1 budgeting methodology, regardless of what it is called.")

body(doc, "Architectural governance at Level 3 is present but still developing. The architectural standard exists and is consulted, but its application to provisioning and renewal decisions is not yet fully consistent. Some decisions are made outside the standard\u2019s review process, usually because the urgency of the operational request or the organizational standing of the requester exceeds the governance program\u2019s authority to enforce the review. These exceptions are normal at Level 3, but they should be documented rather than ignored: the exceptions that go untracked become the drift that Level 4 is designed to prevent.")

body(doc, "The Level 3 organization\u2019s most important next task is not to fix what is broken but to solidify what is working. Governance programs that advance beyond Level 3 do so by making their Level 3 capabilities reliable, not by building Level 4 capabilities on a foundation that is still fragile. The maturity model\u2019s sequencing enforces this discipline: the assessment criteria for Level 4 advancement require Level 3 capabilities to be demonstrably stable across at least two full governance cadence cycles before the Level 4 assessment is applied. Advancement too quickly produces organizations with impressive governance documentation and unreliable governance operations \u2014 a pattern that is unfortunately common and structurally predictable.")

field_note(doc, "A financial services firm at Level 3 maturity conducted its quarterly architectural alignment review and identified seven provisioning decisions made in the preceding quarter that had not passed through the architectural review process. Six of the seven were made by a regional IT team that was not aware the process applied to regional provisioning decisions; the seventh was a legitimate emergency that had been handled correctly but not documented. The governance program\u2019s response illustrated Level 3 discipline: the regional team was briefed on the process scope, the emergency exception was formalized as a documented variance, and the review criteria were updated to include explicit guidance on regional provisioning. No unreviewed decisions were identified in the following quarter. The discipline was not to punish the exception but to close the gap that produced it \u2014 which is how a Level 3 organization treats the variance between its intended governance processes and its actual governance practice.")

# ── Section 6 ─────────────────────────────────────────────────────────────────

section_heading(doc, "Level 4 \u2014 Governed: The Strategic Discipline")

body(doc, "Level 4 maturity is where telecom governance transitions from an operational discipline to a strategic one. The governing infrastructure established at Level 3 has been operating with sufficient reliability that the governance program\u2019s attention can shift from sustaining the infrastructure to applying it toward outcomes that transcend cost management and contract compliance. At Level 4, the Enterprise Control Plane is not merely running correctly. It is producing strategic value.", first=True)

body(doc, "The signal of Level 4 advancement is most visible in the vendor management dimension. The Level 3 organization manages its carrier relationships with discipline \u2014 it negotiates renewals with market intelligence, maintains portfolio visibility, and applies architectural standards to provisioning decisions. The Level 4 organization manages its carrier relationships with strategy: it uses portfolio leverage actively and deliberately, evaluates carrier relationships against long-term architectural roadmaps rather than current-year cost minimization, and has developed the organizational capability to execute real technology transitions \u2014 migrating services between carriers, deprecating legacy technologies, introducing new service architectures \u2014 on governance-driven timelines rather than carrier-driven ones. This is a profound operational difference. The Level 3 organization is a disciplined buyer. The Level 4 organization is a strategic customer.")

body(doc, "Architectural governance at Level 4 has moved from standard-setting to active architectural management. The Level 3 architectural standard defines the target; the Level 4 governance program is executing the multi-year roadmap that moves the estate toward it. Non-conforming services identified and classified in the stabilization period are being remediated on a structured schedule. Legacy technology concentrations are being reduced at the pace the contract lifecycle permits. The architectural roadmap is a living governance document, updated at each semi-annual architectural alignment review, that gives the organization a three-to-five-year view of the estate\u2019s trajectory.")

body(doc, "Risk and resiliency governance is fully developed at Level 4. The resiliency validation framework described in Chapter 18 is operational: circuit paths are tested against their documented design; single points of failure are catalogued, prioritized, and assigned remediation timelines; failover configurations are validated under simulated failure conditions; and the results of validation exercises are reported to executive leadership in the governance briefing cycle. The Level 4 organization does not learn about resiliency failures when they become operational failures. It maintains a continuous, governance-driven view of resiliency exposure and manages it proactively.")

body(doc, "Executive accountability at Level 4 has reached its intended form. The executive dashboard described in Chapter 21 is operating as designed, producing a regular structured communication that gives organizational leadership an accurate, governed view of the telecom estate\u2019s condition. The executive sponsor is engaged not just in authorizing governance activities but in making governance-informed decisions: reviewing architectural investment recommendations, approving carrier strategy changes, and holding the governance program\u2019s leadership accountable for the advancement of the maturity model. Telecom governance at Level 4 has become a reportable organizational discipline \u2014 one that can be presented to senior leadership with the same rigor applied to financial governance and operational risk management.")

# ── Section 7 ─────────────────────────────────────────────────────────────────

section_heading(doc, "Level 5 \u2014 Optimized: The Compounding Advantage")

body(doc, "Level 5 maturity is not a destination most enterprises reach, and it is not necessary for most to pursue. It is the state of a governance program that has been operating with Level 4 discipline long enough that the compounding returns of that discipline have produced a structural advantage: an enterprise that governs its telecom estate so effectively that the governance program itself has become a source of organizational capability difficult for competitors without equivalent programs to replicate. A Level 5 governance program produces outcomes \u2014 carrier leverage, architectural agility, financial predictability, resiliency confidence \u2014 that directly enable the business outcomes the enterprise is organized to deliver.", first=True)

body(doc, "The Level 5 organization\u2019s system of record is not merely current and complete. It is integrated into the enterprise\u2019s broader operational systems in a way that produces automated governance signals: alerts when a circuit approaches its renewal trigger date, flags when utilization patterns suggest architectural misalignment, reports when billing deviates from contractual terms by a threshold percentage. The system of record at Level 5 is not a database that humans consult. It is a governed data asset that generates information the governance program acts on \u2014 and the boundary between the system of record and the governance cadence has become sufficiently integrated that the cadence\u2019s preparation time has been dramatically reduced relative to Level 3.")

body(doc, "Financial governance at Level 5 is predictive rather than descriptive. The Level 3 organization reports what the estate costs. The Level 4 organization manages what it costs. The Level 5 organization models what it will cost under different architectural and vendor scenarios, and uses those models to inform investment and strategic decisions before they are made rather than after the fact. This predictive financial discipline is possible only when the governance program has accumulated sufficient historical data, architectural visibility, and market intelligence to construct models with credible precision \u2014 conditions that Level 3 and Level 4 operation are building toward but have not yet fully developed.")

body(doc, "The Level 5 designation should be applied with genuine precision, not organizational pride. The criteria for Level 5 maturity are demanding, and most governance programs that believe themselves to be at Level 5 are at late Level 4 \u2014 which is an excellent place to be. The value of the designation is not in achieving it but in maintaining the organizational aspiration it represents: a governance program that is continuously improving, continuously compounding its governing intelligence, and continuously producing outcomes that justify the investment in governance as a permanent organizational discipline. Whether a specific program has crossed the threshold between late Level 4 and Level 5 is less important than whether it is moving in the right direction with the discipline that makes the distinction eventually meaningful.")

# ── Section 8 ─────────────────────────────────────────────────────────────────

section_heading(doc, "Applying the Model as a Planning Instrument")

body(doc, "The maturity model\u2019s diagnostic function is valuable; its planning function is essential. An organization that uses the model only to know where it is, without using it to plan where it is going, has employed a map without choosing a route. The planning application of the model is straightforward in principle and demanding in practice: it requires the governance program to state explicitly, at each annual assessment, what the program will have achieved by the next assessment, and to hold itself accountable for those commitments.", first=True)

body(doc, "Advancement planning begins with gap analysis. For each of the seven governing dimensions, the assessment identifies the current capability level and the specific capability gaps that separate it from the next level. The gap analysis is not a list of things the organization would like to improve. It is a list of the specific capabilities that the maturity model\u2019s advancement criteria require \u2014 and for each gap, a concrete description of what organizational action would close it: what process needs to be built, what accountability needs to be assigned, what investment needs to be made, what integration needs to be completed. This specificity is what makes the planning instrument useful. Vague advancement goals produce vague progress.")

body(doc, "Advancement timelines should be realistic rather than aspirational. Moving from Level 1 to Level 2 can be accomplished through a disciplined 30-Day Assessment. Moving from Level 2 to Level 3 is the work of the 90-Day Stabilization, though the stabilization\u2019s completion marks the beginning of Level 3, not its full achievement \u2014 the process reliability that defines solid Level 3 maturity typically requires an additional six to twelve months of sustained operation after the stabilization concludes. Moving from Level 3 to Level 4 is typically an eighteen-to-thirty-six month undertaking, because it requires the governing infrastructure to mature through multiple full cadence cycles before the strategic capabilities that define Level 4 can be built reliably upon it. Moving from Level 4 to Level 5 has no typical timeline; it depends on the compounding of Level 4 discipline across a period that varies significantly by organizational context and governance investment.")

body(doc, "The maturity model assessment should be conducted on a defined cadence \u2014 annually, in most governance programs \u2014 and its results should be reported in the executive governance briefing. The assessment is not a self-congratulatory exercise. It is a governing accountability: the governance program\u2019s leadership committing to a maturity level, being held accountable for it, and reporting progress toward the next level with the same precision that the governance program applies to the financial and architectural dimensions of the telecom estate. A governance program that cannot assess its own maturity with honesty is a governance program that lacks the self-awareness its credibility requires.")

body(doc, "The final use of the maturity model as a planning instrument is resourcing. Governance programs that fail to advance from one level to the next often do so not because of organizational resistance or process design failures but because they are resourced for their current level rather than for their advancement. Moving from Level 3 to Level 4 requires investment in capabilities the Level 3 organization does not yet have \u2014 architectural roadmap management, predictive financial modeling, proactive resiliency validation \u2014 and that investment is not free. The maturity model\u2019s advancement criteria make this investment legible: each capability gap carries a resourcing implication, and the executive sponsor who reviews the gap analysis is reviewing not just a governance roadmap but an investment case. That case is more compelling when it is specific, and the maturity model makes it specific.")

body(doc, "The model does not prescribe a pace. It prescribes a sequence, and it makes visible the organizational work each step in that sequence requires. How quickly an organization moves through it depends on the quality of the sponsorship behind the governance program, the resources applied to it, and the organizational discipline with which it is operated. Chapter 25 traces a single organization\u2019s twelve-month journey from the completion of its 30-Day Assessment through stabilization and into its first sustained year of governed operation \u2014 a case study that illustrates both the compounding value of advancement and the predictable challenges that arise when the organizational commitment it requires is tested.")

# ── Divider ───────────────────────────────────────────────────────────────────

divider(doc)

# ── Save ──────────────────────────────────────────────────────────────────────

doc.save("c:/projects/personal/telecom_book/Chapter_24_The_Enterprise_Control_Plane_Maturity_Model.docx")
print("Saved successfully.")
