"""
Chapter 13 generator — formatting matched exactly to Chapter 1.
Chapter 13 is the THIRD chapter of Part III — NO Part header block.

Measured values (all in EMU; 1pt = 12700 EMU):
  Font: Garamond throughout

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

# ── Chapter label + title ─────────────────────────────────────────────────────

para(doc, "Chapter 13",
     font_size_emu=139700, bold=True, color=(0x78, 0x78, 0x78),
     align=WD_ALIGN_PARAGRAPH.LEFT,
     space_before=0, space_after=76200, first_line_indent=0)

para(doc, "Lifecycle & Renewal Signals",
     font_size_emu=304800, bold=True,
     align=WD_ALIGN_PARAGRAPH.LEFT,
     space_before=0, space_after=457200, first_line_indent=0)

# ── Opening ───────────────────────────────────────────────────────────────────

body(doc, "Every telecom service has a lifecycle. Most enterprises manage only the beginning of it.", first=True)

body(doc, "The provisioning of a circuit is an event with defined ownership, a tracked process, and a clear completion point. The engineering team designs it. Procurement orders it. Operations validates it. Finance begins paying for it. From that moment forward, the service enters a period that most organizations manage only incidentally \u2014 through the operational events it generates when something goes wrong, through the billing cycle it feeds each month, and through the renewal notices that arrive when the contract term approaches its end. What organizations do not typically manage is the lifecycle itself: the structured, governed awareness of where each service stands in its useful life, what signals that standing produces, and what decisions those signals should inform.")

body(doc, "Lifecycle and renewal signals are the third signal layer of the Enterprise Control Plane. Where operational intelligence describes the current state of the estate \u2014 what is deployed, how it is performing, what the inventory reflects \u2014 and financial governance describes the cost posture of the estate, lifecycle signals describe its trajectory. They answer the questions that neither operational monitoring nor billing analysis is positioned to ask: When does this contract expire, and what options does the organization hold at that moment? Is this service approaching the end of its useful life? Is this technology on a sunset path that will force action regardless of whether the organization initiates it? What is the renewal calendar for the estate, and what preparation does it require?")

body(doc, "These are not questions that surface through normal operational activity. No alert fires when a contract is eighteen months from auto-renewal. No billing discrepancy appears when a service continues in a configuration that predates the location\u2019s current requirements by three years. No incident is generated when a technology carrier has announced end-of-support for a platform the enterprise depends on. Lifecycle signals must be maintained deliberately, through a governed function whose responsibility is to track the estate through time \u2014 not just to monitor it in the moment.")

body(doc, "This chapter develops what lifecycle governance means in enterprise telecom, where the renewal signal fails in practice, what disciplines are required to produce and act on lifecycle intelligence, and how the lifecycle signal layer connects to the operational and financial intelligence established in the prior two chapters. Together, the three signal layers provide the Enterprise Control Plane with the complete information architecture required to govern an estate that is always in motion.")

# ── Section 1 ─────────────────────────────────────────────────────────────────

section_heading(doc, "What Lifecycle Signals Are")

body(doc, "A lifecycle signal is any structured indicator that describes where a telecom service, contract, or technology stands in its useful life and what decisions that position implies. Lifecycle signals are not performance data \u2014 they do not measure whether a circuit is functioning. They are not billing data \u2014 they do not measure what the organization is paying. They are temporal and contextual: they place the service in time, relative to its contract term, its technology generation, its operational purpose, and the enterprise\u2019s evolving requirements.", first=True)

body(doc, "The most familiar lifecycle signal is the contract renewal notice. Most organizations receive these from their carriers at some point before the contract term expires \u2014 though the lead time, format, and information content of those notices vary enormously across carriers and contract structures. What the carrier\u2019s notice provides is a trigger, not a lifecycle signal. A trigger tells the organization that action is required. A lifecycle signal tells the organization what action is appropriate, what options are available, what the market context is, and what the operational and architectural record of the service supports as the right course of action. The trigger is a notification. The lifecycle signal is the governed context that transforms that notification into an informed decision.")

body(doc, "Lifecycle signals extend well beyond contract renewals. A circuit that has been operating for seven years on a technology that the carrying carrier will sunset in eighteen months produces a lifecycle signal: the organization must act before it is forced to act, and the options available to it depend on whether it is acting with eighteen months of lead time or four. A service that was provisioned to support an application workload that has since migrated to the cloud produces a lifecycle signal: the service may no longer serve its original purpose, and the lifecycle governance function should flag it for operational review before the next renewal cycle perpetuates it. A carrier relationship that has shifted from a preferred strategic vendor to a secondary incumbent produces a lifecycle signal: the next renewal decision is an opportunity to rebalance the portfolio, but only if the organization recognizes the strategic context in time to prepare for it.")

body(doc, "Lifecycle signals require a governed inventory to exist. An organization that does not maintain a current, validated record of what it has \u2014 what circuits are active, under what contracts, with what terms, at what technology generation, serving what operational purposes \u2014 cannot produce lifecycle signals. It can receive renewal notices. It cannot govern its renewal decisions. The distinction between receiving a trigger and producing a signal is the distinction between a reactive organization and a governed one.")

# ── Section 2 ─────────────────────────────────────────────────────────────────

section_heading(doc, "The Renewal Timeline Problem")

body(doc, "The most consistent and costly failure in enterprise telecom lifecycle management is the renewal that happens on the carrier\u2019s timeline rather than the enterprise\u2019s. Every carrier contract contains an auto-renewal provision \u2014 a clause that extends the contract on substantially similar terms if the enterprise does not take explicit action before a defined notice deadline. The structure of this provision is not accidental. It is a deliberate design that advantages the incumbent carrier by ensuring that organizational inattention results in contract extension rather than contract expiration.", first=True)

body(doc, "The notice deadline is the governing constraint. Most enterprise telecom contracts require the customer to provide written notice of intent not to renew within a window that ranges from thirty to ninety days before the contract\u2019s expiration date. Some require notice as far as one hundred twenty days in advance. The practical implication is that the window within which the enterprise can influence the outcome of a renewal \u2014 renegotiate terms, solicit competitive alternatives, evaluate architectural options, or elect to disconnect \u2014 is far shorter than the contract term itself. A three-year contract with a ninety-day notice requirement gives the enterprise approximately thirty-three months of unencumbered management time and three months in which its options either exist or they do not.")

body(doc, "The renewal timeline problem compounds when enterprises manage their contract calendar reactively. Organizations that track renewal dates in a TEM platform or a shared spreadsheet often find that the notice deadline has passed before the renewal was surfaced for governance review. The contract auto-renewed. The pricing carried forward. The opportunity to assess the architecture, benchmark the rate, evaluate alternatives, or exercise leverage in the relationship passed without being recognized. This is not a failure of the people involved. It is a failure of the governance structure \u2014 specifically, the absence of a lifecycle signal function that produces renewal alerts on a timeline that permits deliberate action rather than reactive response.")

body(doc, "The governed response to the renewal timeline problem is a lifecycle calendar: a maintained, governed view of every material contract\u2019s renewal date, notice deadline, and the preparation timeline required to make the renewal a genuine decision point rather than a default. The lifecycle calendar is not a spreadsheet of expiration dates. It is a governance instrument that assigns ownership, defines preparation workflows, establishes the lead time required for each renewal class, and produces escalation signals when that lead time is at risk. Its function is to ensure that the enterprise arrives at every material renewal with a governed position \u2014 not a reactive one.")

field_note(doc, "A logistics company with a national MPLS and dedicated internet estate managed its renewal calendar through a combination of carrier notices and TEM platform alerts. Over a twenty-four-month period, the governance function conducted a retrospective audit of renewal outcomes. Of thirty-one material renewals during that period, nineteen had auto-renewed without a documented competitive assessment. Of those nineteen, twelve had auto-renewed because the ninety-day notice deadline had passed before the renewal was formally escalated for review. The average above-market exposure identified across those twelve renewals, based on a benchmark conducted after the fact, was $43,000 per contract-year. The aggregate financial exposure across the twelve contracts over their renewed terms exceeded $1.9 million \u2014 not from fraud, not from billing error, but from the absence of a lifecycle signal function that would have initiated the review process four months earlier than the carrier\u2019s notice arrived.")

# ── Section 3 ─────────────────────────────────────────────────────────────────

section_heading(doc, "Circuit Lifecycle Management")

body(doc, "A circuit\u2019s lifecycle is longer than its contract term. It begins when the service is ordered, passes through provisioning and acceptance, enters a period of active operation, and eventually reaches a point at which it should be assessed for modification, migration, or decommission. Most organizations govern the provisioning phase with reasonable discipline. Few govern the decommission phase with any rigor at all.", first=True)

body(doc, "The failure to govern decommission is one of the most consistent sources of financial exposure in enterprise telecom estates. When an organization closes a location, a circuit serving that location should follow a governed decommission path: disconnection notice to the carrier, formal removal from the active inventory, billing verification to confirm that charges cease, and documentation of the decommission event. In practice, each of these steps requires a handoff between functions \u2014 operations, real estate or facilities, procurement, finance \u2014 and those handoffs fail with regularity. Circuits continue to be billed because the disconnection notice was never submitted. Services remain on the active inventory because no one had formal ownership of the decommission workflow. Finance continues paying because the invoice matches the prior period and no discrepancy flag was triggered. The circuit is not managed. It is abandoned.")

body(doc, "Beyond decommission, circuit lifecycle management requires a governed view of service age and continued operational relevance. A circuit provisioned eight years ago to support a point-of-sale system at a retail location should not simply persist on the inventory indefinitely because it has not generated a trouble ticket. It should be periodically reassessed: Is the application it supports still present? Is the bandwidth it delivers still appropriate for the current workload? Is the technology it employs still consistent with the enterprise\u2019s architectural direction? Has the location\u2019s operational profile changed in ways that affect the service requirement? These assessments do not happen automatically. They require a lifecycle governance function that applies them systematically \u2014 at defined intervals, on a governed schedule, with documented outcomes.")

body(doc, "The lifecycle governance function must also manage the relationship between circuit lifecycle and contract lifecycle. A circuit that is approaching the end of its operational usefulness should not auto-renew \u2014 but it will, unless the lifecycle signal reaches the renewal decision in time to prevent it. A circuit that has been operating in a suboptimal configuration for two years should be corrected at its next renewal, not perpetuated \u2014 but this requires that the operational history and the renewal calendar be connected in a governed process that treats the renewal as an assessment event, not merely a paperwork event. The integration of circuit lifecycle and contract lifecycle is the core function of lifecycle governance, and it is rarely managed with the discipline that financial exposure warrants.")

# ── Section 4 ─────────────────────────────────────────────────────────────────

section_heading(doc, "Technology End-of-Life as a Governance Signal")

body(doc, "Telecom technologies do not remain available indefinitely. Carriers retire products, sunset platforms, and discontinue service types on timelines that are driven by their own infrastructure economics, not by the preferences of their enterprise customers. When a carrier announces that it will discontinue a service \u2014 a legacy frame relay offering, a first-generation MPLS product, a specific access technology in a given geography \u2014 every enterprise that depends on that service is issued a deadline. The governed question is whether the enterprise recognizes that deadline as a governance signal or encounters it as a surprise.", first=True)

body(doc, "Technology end-of-life events produce compressive pressure on enterprise timelines that is unlike any other renewal scenario. In a standard renewal, the enterprise holds options: renew on current terms, renegotiate, migrate to an alternative carrier, or disconnect. In a technology sunset, the option set is constrained by the carrier\u2019s timeline and, in some cases, by the availability of alternatives in affected geographies. An enterprise that begins its technology transition planning at the carrier\u2019s formal notification date operates under significant pressure. An enterprise that has tracked the technology\u2019s trajectory \u2014 through carrier communications, industry signals, and its own architectural roadmap \u2014 begins transition planning months or years earlier, when the option space is wider and the cost of transition is lower.")

body(doc, "Carrier product roadmaps are not always communicated proactively or clearly. Carriers have commercial incentives to delay announcing technology retirements that might cause customers to migrate, and when announcements do arrive, they are often accompanied by extended timelines that create a false sense of urgency distance. An organization that reads a technology sunset announcement with a thirty-month transition timeline as a problem for next year\u2019s planning cycle will find, when it reaches the active planning phase, that eighteen months of that window have been consumed by internal prioritization processes, budget cycles, and the operational complexity of managing a transition across a distributed estate.")

body(doc, "The lifecycle governance function\u2019s responsibility is to maintain awareness of the technology lifecycle for every product type in the estate \u2014 not just the products the carriers have announced for retirement, but the products that carry the characteristics of services approaching the end of their commercial viability. This requires a combination of inventory discipline \u2014 knowing what technology generations the estate depends on \u2014 and external intelligence: monitoring carrier communications, industry publications, and regulatory filings that signal where the market is moving before it arrives. This is intelligence work, not just calendar management, and it is a function that the Enterprise Control Plane must sustain continuously rather than activate reactively.")

field_note(doc, "A university system operating a multi-state network learned through a routine carrier communication that the ATM-based transport services supporting two of its research campuses would be discontinued in twenty-two months. The services had been in continuous operation for eleven years. The university\u2019s network team was aware of the notice but did not formally escalate it to a governance process until the carrier issued a second communication fourteen months later marking the sunset as firm. At that point, eight months remained on the transition timeline. The complexity of migrating research-grade connectivity at two campuses \u2014 each with unique bandwidth profiles, redundancy requirements, and carrier availability constraints \u2014 in eight months while maintaining service continuity required significant resources and expedited carrier coordination that would not have been necessary with eighteen months of lead time. The total transition cost exceeded the estimate developed during an early-phase planning exercise by sixty-three percent. The excess was attributed directly to the compressed timeline.")

# ── Section 5 ─────────────────────────────────────────────────────────────────

section_heading(doc, "The Lifecycle Calendar as a Governance Instrument")

body(doc, "The lifecycle calendar is the primary operational instrument of the lifecycle governance function. It is not a list of contract expiration dates. It is a governed, maintained record of every material lifecycle event across the estate \u2014 contract renewals, notice deadlines, technology sunset dates, circuit age milestones, carrier relationship review points, and architectural assessment triggers \u2014 organized by the lead time required to manage each event with adequate preparation.", first=True)

body(doc, "The calendar\u2019s governance value lies in its forward projection. At any point in time, the lifecycle governance function should be able to answer: What renewal events will require active management in the next six months? In the next twelve? Which of those renewals involve services that the operational intelligence layer has flagged for performance issues? Which involve contracts that the financial governance function has identified as above-market? Which involve technologies that are approaching sunset? Which involve locations whose architectural assessment is overdue? The intersection of these signals \u2014 renewal timing, operational performance, financial posture, technology trajectory, and architectural alignment \u2014 is what transforms a calendar entry into a governed decision point.")

body(doc, "Maintaining the lifecycle calendar requires integration with both the operational intelligence layer and the financial governance layer. Renewal dates without performance history are incomplete. Renewal dates without market benchmark data are unusable for negotiation. Renewal dates without an architectural assessment of the service being renewed produce decisions that optimize the contract in isolation rather than in the context of what the enterprise is building. The lifecycle calendar is the scheduling instrument that creates the occasion for these integrations \u2014 that ensures the renewal does not arrive as an administrative event but as a governed assessment with the appropriate inputs assembled in advance.")

body(doc, "The lifecycle calendar also serves as an escalation mechanism. When a material renewal is approaching its action window without an assigned owner, without a completed operational review, or without a benchmark assessment, the calendar should generate an escalation signal \u2014 not a carrier notification, but an internal governance alert that the organization is at risk of defaulting into an auto-renewal. This escalation function requires that the calendar be actively maintained and actively monitored, not filed and forgotten. It requires that the governance function hold the calendar with the same discipline it applies to operational monitoring \u2014 as a live instrument, not a historical record.")

# ── Section 6 ─────────────────────────────────────────────────────────────────

section_heading(doc, "Lifecycle Signals and the Control Plane")

body(doc, "Lifecycle governance completes the signal architecture that the Enterprise Control Plane requires to function. Operational intelligence provides the estate\u2019s current state: what is deployed, how it is performing, what the inventory reflects. Financial governance provides the estate\u2019s cost posture: what the organization is paying, whether that is appropriate, and what financial decisions are pending. Lifecycle governance provides the estate\u2019s temporal context: what is changing, when it must change, and what preparation those changes require. Together, these three signal layers give the control plane the information architecture it needs to govern decisions rather than merely react to events.", first=True)

body(doc, "The lifecycle signal layer connects most directly to the renewal and architectural governance functions of the control plane. Every material renewal is a lifecycle event, and the governance quality of that renewal depends on whether the lifecycle function has prepared the ground \u2014 assembled the operational record, engaged the financial intelligence layer for a benchmark, assessed the architectural implications, and established the enterprise\u2019s negotiating position before the carrier\u2019s timeline begins to compress the option space. Renewal governance without lifecycle governance is reaction management. It handles renewals as they arrive rather than governing them as they approach.")

body(doc, "Technology lifecycle signals connect to the architectural governance function described in Part IV. When the lifecycle function identifies a technology on a sunset path, that signal must reach the architectural governance layer in time to influence the enterprise\u2019s roadmap. The architectural response to a technology sunset is not just a migration plan \u2014 it is an opportunity to assess whether the replacement technology is consistent with the enterprise\u2019s current direction, whether the transition should be treated as a like-for-like replacement or as an architectural reset, and whether the affected circuits represent an opportunity to rationalize capacity, restructure carrier relationships, or eliminate legacy complexity that has accumulated around the sunset technology. These assessments require the architectural governance function\u2019s involvement, and they require the lifecycle function to produce the signal early enough for that involvement to be deliberate rather than compressed.")

body(doc, "The lifecycle signal layer also connects to the executive accountability function of the control plane. An executive who asks how the enterprise\u2019s telecom portfolio is positioned for the next eighteen months deserves a governed answer \u2014 one that accounts for the renewal events on the horizon, the technology transitions underway, the circuits approaching the end of their operational justification, and the carrier relationships due for strategic reassessment. The lifecycle governance function is what makes that answer possible. Without it, the executive receives an operational status report \u2014 what is working and what is not \u2014 rather than a governed posture assessment that reflects the estate\u2019s trajectory as well as its current condition.")

body(doc, "The three signal layers of Part III \u2014 operational intelligence, financial governance, and lifecycle signals \u2014 are not independent disciplines. They are interlocking functions that together constitute the information architecture of the Enterprise Control Plane. None of them is sufficient without the others. Operational intelligence without financial governance produces a technically sound but financially ungoverned estate. Financial governance without lifecycle signals produces cost discipline that is perpetually surprised by events that governance should have anticipated. Lifecycle governance without operational and financial intelligence produces a renewal calendar without the context required to govern what it schedules. The integration of these three layers \u2014 into a unified, governed signal architecture \u2014 is the subject of the following chapter.")

# ── Divider ───────────────────────────────────────────────────────────────────

divider(doc)

# ── Save ──────────────────────────────────────────────────────────────────────

doc.save("c:/projects/personal/telecom_book/Chapter_13_Lifecycle_and_Renewal_Signals.docx")
print("Saved successfully.")
