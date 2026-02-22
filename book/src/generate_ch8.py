"""
Chapter 8 generator — formatting matched exactly to Chapter 1/2 spec.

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

Note: Chapter 8 is NOT the first chapter of Part II — no PART header block.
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

para(doc, "Chapter 8",
     font_size_emu=139700, bold=True, color=(0x78, 0x78, 0x78),
     align=WD_ALIGN_PARAGRAPH.LEFT,
     space_before=0, space_after=76200, first_line_indent=0)

para(doc, "The Lifecycle of a Circuit",
     font_size_emu=304800, bold=True,
     align=WD_ALIGN_PARAGRAPH.LEFT,
     space_before=0, space_after=457200, first_line_indent=0)

# ── Opening ───────────────────────────────────────────────────────────────────

body(doc, "A circuit has a beginning. It has an ending. Between those two points lies a middle period that can stretch for years \u2014 sometimes decades \u2014 during which the circuit continues to do what it was provisioned to do: carry traffic. During that same period, the organization\u2019s requirements, the available technology, and the market conditions around it continue to change. The beginning is usually documented. The ending is often not. The middle is rarely managed with the deliberateness it requires.", first=True)

body(doc, "This framing \u2014 a circuit as something with a lifecycle, not just a status \u2014 is the foundation for one of the most consequential governance disciplines in telecom management: lifecycle orchestration. It is not a monitoring function. It is not a renewal function. It is the governing discipline responsible for ensuring that at every stage of a circuit\u2019s life, the enterprise has the structured knowledge to make the right decisions about it: whether to provision it, how to configure it, whether to renew it on current terms, whether to modify it, and when to decommission it.")

body(doc, "Most enterprise telecom estates govern the beginning of the circuit lifecycle reasonably well. The procurement event creates a record, triggers a provisioning workflow, and produces a contract and an invoice. What most estates do not govern is the rest of the lifecycle \u2014 the years of in-service operation during which requirements shift, technology evolves, and the rationale for the circuit slowly diverges from the reality of what it serves.")

body(doc, "This chapter maps the lifecycle of a circuit from origination through decommission. It does not describe the operational mechanics of provisioning and incident management, which exist in every enterprise. It describes the governance gaps that accumulate between those mechanics \u2014 the unasked questions, the unvalidated assumptions, and the unmade decisions that define what the lifecycle of a circuit actually looks like in an ungoverned estate.")

# ── Section 1 ─────────────────────────────────────────────────────────────────

section_heading(doc, "Origination and the Requirements Record")

body(doc, "The lifecycle of a circuit begins before it is ordered. It begins with the identification of a connectivity requirement: a new location opening, an application requiring dedicated bandwidth, a redundancy design calling for a second path, a technology migration introducing a new service type. That requirement is documented in some form \u2014 a project request, a network design document, a change ticket, a vendor proposal \u2014 and it drives the procurement event.", first=True)

body(doc, "What the documentation captures varies significantly. A well-governed origination process records not just what is being ordered but why: the application or workload the circuit is intended to serve, the performance requirements that drove the specification, the architectural decision that determined the service type, and the business function the location represents. This record is not primarily useful at origination. It becomes useful years later, when the renewal event arrives and the enterprise needs to answer a question that no one thought to anticipate at the time of ordering: is this circuit still the right answer?")

body(doc, "In most enterprises, the origination record is project documentation that was closed when the circuit went live. The project delivered its scope \u2014 the circuit was provisioned, the location came online \u2014 and the documentation was archived alongside the other project artifacts. No process transferred the origination record into the circuit\u2019s ongoing governance record. The circuit\u2019s entry in the inventory shows what it is: a carrier, a bandwidth specification, a location, a monthly recurring charge. It does not show what it was for, what application requires it, or what assumptions were made about its continuing relevance when its term was agreed.")

body(doc, "This absence is the first governance gap in the circuit lifecycle. The enterprise knows what it has. It does not systematically know why it has it. And without knowing why, it cannot evaluate whether the reason still applies. The intent that drove the original procurement decision is the governing context for every subsequent decision the circuit presents \u2014 and in most enterprises, that context is lost before the ink on the first contract is fully dry.")

# ── Section 2 ─────────────────────────────────────────────────────────────────

section_heading(doc, "The Provisioning Window")

body(doc, "Between order placement and service activation lies the provisioning window \u2014 the period in which the carrier builds, tests, and delivers the circuit to the enterprise location. This window is operationally managed: project teams track milestones, network engineers coordinate acceptance testing, and operations teams prepare for service turn-up. It is one of the more formally structured moments in the circuit lifecycle.", first=True)

body(doc, "It is also a period that generates information the enterprise rarely captures in a durable form. During provisioning, details emerge about the circuit\u2019s delivery architecture that will matter throughout its life: the specific technology deployed to serve the location, the carrier\u2019s point of demarcation and the access technology used from that point forward, the physical route the circuit follows, and the performance the circuit demonstrated when it was new. These facts are known to the team at the time of turn-up. They are rarely recorded in a way that makes them available to a governance review conducted two or three years later.")

body(doc, "The provisioning window is also when the circuit\u2019s future failure modes are most clearly visible. A circuit delivered over a shared access network in a building with known infrastructure limitations carries a risk profile that the network team understands at turn-up. That risk profile should inform how the circuit is managed, what redundancy is placed alongside it, and what renewal decisions are made about it when the time comes. When that context is not captured, it is lost \u2014 and the governance decisions that should have been informed by it are made without it, typically by people who were not present for the original provisioning.")

body(doc, "A governed provisioning process produces a circuit record that extends beyond the administrative details of the order: what technology was deployed, how the circuit performed at baseline, what access infrastructure is involved, and what the provisioning process revealed about the circuit\u2019s delivery characteristics. This is not documentation for its own sake. It is the foundation of the knowledge layer the Enterprise Control Plane requires to govern the circuit throughout its lifecycle. The cost of capturing it at turn-up is low. The cost of reconstructing it years later, when a renewal or lifecycle review requires it, is high \u2014 and the reconstruction is often incomplete.")

# ── Section 3 ─────────────────────────────────────────────────────────────────

section_heading(doc, "The In-Service Years")

body(doc, "The longest phase of a circuit\u2019s lifecycle is the period of in-service operation. For a circuit on a three-year initial term with successive renewals, this period may extend to five, eight, or ten years \u2014 sometimes more. During this period, the circuit does what circuits do: it carries traffic, it encounters incidents, it generates invoices, and it becomes part of the operational normal. It also drifts.", first=True)

body(doc, "Applications migrate to cloud delivery, reducing the relevance of a private network architecture optimized for on-premises workloads. A location changes its operational purpose, reducing its bandwidth requirements below the level the circuit was specified to serve. Technology alternatives emerge that would deliver comparable or superior performance at lower cost. The enterprise\u2019s carrier strategy evolves, and the circuit\u2019s carrier becomes less aligned with the portfolio the enterprise wants to maintain. None of these changes triggers an operational alert. The circuit continues to function. It simply continues to function in service of a purpose that is no longer fully current.")

body(doc, "The governance challenge of the in-service years is that no standing process detects this drift. Operational monitoring detects performance failures. Billing review detects invoice discrepancies. Renewal events prompt financial negotiation. None of these processes asks whether the circuit is still the right answer for what the location currently needs. That question requires someone to hold the history of what the circuit was provisioned for, to track how the location\u2019s requirements have evolved, and to periodically compare the two. In an ungoverned estate, no one holds that responsibility.")

body(doc, "The in-service years also generate the performance history that is the most valuable raw material for renewal decisions. A circuit that has been in service for three years has produced three years of latency data, loss rates, incident records, and utilization trends. This history tells the enterprise how the carrier has performed relative to its specification, where performance has been consistent and where it has been variable, and whether the circuit\u2019s capacity has been well-matched to actual usage. A renewal decision made with this history is qualitatively different from one made without it. In most enterprises, assembling that history at renewal time is harder than it should be because it was never maintained as a governed record.")

field_note(doc, "A professional services firm with offices in fourteen markets had operated an MPLS-based wide-area network for eight years under a managed services arrangement with a single carrier. Over that period, the firm had migrated its core business applications to cloud-delivered platforms, shifting the majority of its traffic from private east-west flows between offices to north-south flows destined for internet-facing delivery points. The managed MPLS architecture had not been reassessed in light of this migration. A governance review found that eleven of the fourteen locations were carrying less than twenty percent of the private network traffic the circuit designs assumed, with the remainder traveling to the internet via carrier-provided breakout points that introduced unnecessary latency. The annual spend on private MPLS circuits serving those eleven locations exceeded $640,000. None of this had been visible in operational reporting, because the circuits were functioning correctly for the workload they were built to carry \u2014 it was simply no longer the workload the firm needed them to carry.")

# ── Section 4 ─────────────────────────────────────────────────────────────────

section_heading(doc, "The Renewal Event")

body(doc, "A circuit renewal is not a lifecycle review. It is easy to confuse the two, because the renewal event creates a natural occasion to reconsider the circuit \u2014 but the mechanics of renewal are oriented toward a different question. The renewal process asks: on what financial terms should this contract continue? A lifecycle review asks: should this contract continue at all, and in this form? These are different questions, and answering the second requires information and analytical posture that the first does not typically produce.", first=True)

body(doc, "The renewal event arrives on a calendar: the contract term is expiring, and the enterprise must either renew, renegotiate, or exit. In most enterprises, the lead time for this event is compressed by the time it registers as a priority. Carrier notification windows, provisioning lead times for alternatives, and internal approval cycles mean that a renewal decision not initiated well in advance of the expiration date becomes a renewal by default. The enterprise renews because it is not positioned to do otherwise. The leverage it might have brought to bear with adequate lead time is unavailable at sixty days before expiration, and the operational risk of disrupting a functioning service makes exit or significant restructuring difficult to justify on a compressed timeline.")

body(doc, "The financial negotiation that does occur at renewal is often productive within its scope. Pricing is adjusted, term restructuring may be considered, and the renewed contract reflects whatever market leverage the enterprise could bring to bear at that moment. What is not typically examined is whether the architecture the contract supports is still the right architecture for the location \u2014 or whether a different carrier, technology type, or service design would better serve the enterprise\u2019s current requirements. Those questions require the circuit\u2019s full history and a candid assessment of whether the requirement driving the original design still describes the location\u2019s current needs.")

body(doc, "A governed renewal process treats the renewal event as a lifecycle checkpoint, not a contract administration event. It surfaces circuits twelve to eighteen months before expiration rather than sixty days before. It asks three questions before opening any financial negotiation: Is this circuit still required? Is this service design still appropriate? Is this carrier still the right carrier for this location in this role? These questions require the accumulated knowledge of the in-service years, and acting on their answers requires lead time the renewal calendar must deliberately provide. A renewal function that asks only what price to pay for the next term is not governance. It is procurement \u2014 useful, but insufficient for a governed estate.")

# ── Section 5 ─────────────────────────────────────────────────────────────────

section_heading(doc, "Decommission: The Lifecycle Ending That Doesn\u2019t Happen")

body(doc, "The final phase of the circuit lifecycle \u2014 decommission \u2014 is the phase most likely to be deferred indefinitely. In an ungoverned estate, circuits are rarely retired on a structured schedule. They are retired when a location closes, when a carrier relationship ends, or when a failure event forces a reconfiguration. They are not retired when their original purpose is superseded, when their technology becomes unfit for the workload they serve, or when their continued cost cannot be justified against a documented requirement. Those conditions require governance to detect and act on, and in its absence they do not trigger action.", first=True)

body(doc, "The result is a category of circuit that practitioners sometimes call a zombie circuit: a service that continues to appear on invoices and occupy carrier contracts while serving no current operational purpose \u2014 or serving a purpose so marginal that a governance review would clearly recommend decommission. Zombie circuits are not unusual. In enterprises with large, long-established circuit portfolios, they are common. They represent a combination of organizational inertia \u2014 someone once needed this circuit, and no one has formally confirmed it can be removed \u2014 operational caution \u2014 if it is on the network, it might be serving something \u2014 and administrative friction \u2014 the decommissioning process requires coordination across multiple teams and is no one\u2019s specific priority.")

body(doc, "The financial exposure from deferred decommission is real and persistent. A circuit carrying $800 per month that should have been retired two years ago represents $19,200 in unnecessary expenditure. That figure is invisible in any individual invoice review. Across an estate of any scale, it accumulates to a material sum. An enterprise with fifty such circuits carries nearly a million dollars in annual spend that a governed decommissioning program would have eliminated. The circuits remain not because anyone decided to keep them, but because no function in the organization holds the responsibility for asking, on a structured schedule, which circuits are no longer needed.")

body(doc, "Decommission governance requires two capabilities distinct from operational management. The first is a retirement trigger: a structured process that flags circuits for review based on changes in the location\u2019s operational requirements, application migrations, organizational restructuring, or lifecycle age relative to the original design rationale. The second is a decommission authority: a governing function with the mandate to act on the review\u2019s conclusion even when operational teams would prefer to retain the circuit as insurance. Both capabilities require organizational commitment. Neither arises from operational monitoring alone. An operations team will not decommission a circuit it did not decide to retire. A governing function chartered with lifecycle authority will.")

# ── Section 6 ─────────────────────────────────────────────────────────────────

section_heading(doc, "Lifecycle Orchestration as a Governing Discipline")

body(doc, "The governance implication of mapping the full circuit lifecycle is that it requires a different organizational function than operations provides. Operations manages the circuit within a phase: provision this service, monitor this performance, resolve this incident, renew this contract. Lifecycle orchestration manages the circuit across phases \u2014 ensuring that the knowledge produced at origination informs the renewal event, that the performance history accumulated during the in-service years is available at the lifecycle review, and that the decommission trigger fires at the appropriate moment rather than being indefinitely deferred.", first=True)

body(doc, "Lifecycle orchestration is one of the core disciplines of the Enterprise Control Plane. It is not a technology function. The tools that implement it \u2014 inventory systems, renewal calendars, performance databases, financial benchmarking frameworks \u2014 are instruments of governance, not substitutes for it. The governing discipline is the organizational commitment to use those instruments on a structured schedule, to act on what they reveal, and to maintain the circuit knowledge base as a living record rather than an aging artifact that approximates the estate as it once was.")

body(doc, "The practical requirement for lifecycle orchestration is a circuit record that travels with the circuit through its lifecycle. This record begins at origination, with the documentation of the requirement and the design rationale. It is built during provisioning, with the capture of delivery architecture and baseline performance. It accumulates through the in-service years, with the addition of performance trends, incident history, application requirement changes, and financial posture relative to market. It is applied at renewal, when the accumulated record informs both the lifecycle assessment and the financial negotiation. And it is acted on at decommission, when the record\u2019s evidence of obsolescence provides the governing basis for the circuit\u2019s retirement.")

body(doc, "An enterprise that maintains this record for every circuit in its estate has built the foundation of a governed telecom program. An enterprise that does not \u2014 that knows what its circuits are but not why they exist, not how they have performed, not how their cost compares to the current market, and not whether they are still the right answer for what they serve \u2014 is managing an estate it does not fully understand. The lifecycle is happening either way. The only question is whether the enterprise is positioned to govern it or merely to experience it.")

body(doc, "The chapters that follow build on this foundation. Aggregators, TEM vendors, and managed service arrangements interact with the circuit lifecycle in ways that either support or undermine governed management \u2014 and understanding that interaction requires understanding the lifecycle they are meant to serve. Where architecture drifts is also, in large part, a lifecycle story: the drift accumulates in the space between the original design intent and the ungoverned years of in-service operation that follow. Both of those chapters draw directly on the lifecycle model established here.")

# ── Divider ───────────────────────────────────────────────────────────────────

divider(doc)

# ── Save ──────────────────────────────────────────────────────────────────────

doc.save("c:/projects/personal/telecom_book/Chapter_08_The_Lifecycle_of_a_Circuit.docx")
print("Saved successfully.")
