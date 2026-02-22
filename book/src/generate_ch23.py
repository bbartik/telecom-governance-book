"""
Chapter 23 generator — formatting matched exactly to Chapter 1/2 reference.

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

NOTE: No Part header block — Chapter 23 is the second chapter of Part V.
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

para(doc, "Chapter 23",
     font_size_emu=139700, bold=True, color=(0x78, 0x78, 0x78),
     align=WD_ALIGN_PARAGRAPH.LEFT,
     space_before=0, space_after=76200, first_line_indent=0)

para(doc, "The 90-Day Stabilization",
     font_size_emu=304800, bold=True,
     align=WD_ALIGN_PARAGRAPH.LEFT,
     space_before=0, space_after=457200, first_line_indent=0)

# ── Opening ───────────────────────────────────────────────────────────────────

body(doc, "The assessment tells you what the estate is. The stabilization changes it.", first=True)

body(doc, "In the thirty days preceding this work, the enterprise produced something it likely has not had before: a structured, prioritized account of its telecom estate \u2014 its financial exposures, its architectural drift, its contract vulnerabilities, its organizational gaps. That account is valuable. But it is not yet governance. It is the precondition for governance. The 90-Day Stabilization is where the precondition becomes a functioning operating model.")

body(doc, "Ninety days is not long enough to remediate every finding the assessment surfaced. It is long enough to address the highest-priority exposures, build the organizational infrastructure that governance requires, establish the processes that will sustain it, and produce the first complete cycle of governed decision-making. An enterprise that completes a disciplined 90-Day Stabilization has not finished building its Enterprise Control Plane. It has finished starting. The difference matters. Starting is the hardest part, and most organizations never do it with the clarity this chapter describes.")

body(doc, "This chapter describes what the 90-Day Stabilization contains, how it is structured, what it produces, and what it requires from the organization to succeed. It is organized around the reality that governance implementation is not a technical project. It is an organizational change with technical components. Understanding that distinction determines how the work is led, how it is sequenced, and how the organization sustains it when the 90 days are complete.")

# ── Section 1 ─────────────────────────────────────────────────────────────────

section_heading(doc, "What Stabilization Is Designed to Accomplish")

body(doc, "The 90-Day Stabilization has a specific and bounded purpose. It is not a transformation program. It does not attempt to resolve every governance gap the assessment identified, restructure every carrier relationship that warrants review, or build every capability the Enterprise Control Plane will eventually require. Attempting too much in ninety days produces partial results across many fronts and durable progress on none of them.", first=True)

body(doc, "Stabilization is designed to accomplish three things. The first is to close the most urgent financial exposures identified in the assessment: contracts approaching auto-renewal without review, billing discrepancies of material size, and above-market rates on services with short-term contractual flexibility. These are the findings that have a time dimension \u2014 findings where delay produces cost that governance cannot later recover. The stabilization\u2019s financial workstream addresses these on the timelines the contract calendar defines, not on the timelines that are organizationally convenient.")

body(doc, "The second is to build the governing infrastructure: the system of record that will serve as the authoritative source of truth for the estate; the renewal management process that will ensure no contract advances to its trigger date without structured review; the architectural standard that will define what the estate should look like and provide the basis for evaluating what it actually does; and the governance cadence \u2014 the recurring review cycle \u2014 that will sustain each of these functions after the stabilization period ends. Infrastructure built in ninety days is infrastructure the organization will be operating a year later. It must be built correctly.")

body(doc, "The third is to produce the first governance report: a structured communication to executive leadership that describes the estate\u2019s condition at the close of the stabilization period, the actions taken and their financial impact, the governing processes now in place, and the roadmap for the governance program\u2019s continued development. The first governance report is not a project closeout document. It is the inaugural communication of a governing function that will produce this report on a regular cadence going forward. Its existence signals that governance has moved from an initiative to an operating discipline.")

body(doc, "These three purposes \u2014 financial remediation, infrastructure construction, and inaugural reporting \u2014 define the scope of the 90-Day Stabilization and protect it from the expansion that organizational momentum naturally produces. As the stabilization work proceeds, the team will encounter additional findings, adjacent opportunities, and stakeholder requests to extend the scope. The discipline of holding to these three purposes is itself a governance discipline. Scope integrity in the stabilization period is predictive of scope integrity in the governance program that follows.")

# ── Section 2 ─────────────────────────────────────────────────────────────────

section_heading(doc, "The Stabilization Charter")

body(doc, "No stabilization program succeeds without authority. The 30-Day Assessment concluded with an executive briefing that made a specific request: organizational sponsorship, clear accountability, and the authority to take actions that cross functional boundaries. The stabilization charter is the formal response to that request, and it must be established before the 90 days begin.", first=True)

body(doc, "The charter defines four things. First, it names the executive sponsor: the organizational leader who holds ultimate accountability for the stabilization program\u2019s outcomes and who can resolve disputes about scope, priority, and functional authority when they arise. The sponsor does not need to be involved in the work\u2019s daily operations. The sponsor does need to be available for the decisions that the team cannot make on its own, and there will be several. Organizations that name a sponsor in title but not in practice \u2014 where the named executive is too removed from the work to exercise genuine authority \u2014 typically find that the stabilization stalls at precisely the moments when authority is most needed.")

body(doc, "Second, the charter defines the stabilization team: who is on it, what functions they represent, what authority they hold within their function, and what time commitment the program requires. The team should include representation from network engineering, IT operations, procurement, finance or TEM, and any regional or business-unit functions identified as critical in the organizational inventory. Each member should have enough standing within their function to make commitments on its behalf, not merely to relay information from it. A stabilization team composed entirely of individual contributors without functional authority is a research team, not a governing one.")

body(doc, "Third, the charter establishes the decision protocol: how the team makes decisions within its authority, which decisions require escalation to the sponsor, and how interdepartmental conflicts \u2014 which will arise over contract authority, architectural standards, and system-of-record ownership \u2014 are resolved. The decision protocol does not need to be elaborate. It needs to be explicit. Ambiguity about authority is among the most reliable predictors of governance failure, and it is addressed most cheaply in the charter, before the work begins.")

body(doc, "Fourth, the charter defines success. What will the enterprise have at the close of ninety days that it does not have today? What financial outcomes are expected? What processes will be in place? What decisions will have been made? Success criteria stated in advance create accountability. They also create clarity about what the 90-day program is \u2014 and what it is not \u2014 that protects the team from the scope expansion that characterizes programs without defined endpoints.")

# ── Section 3 ─────────────────────────────────────────────────────────────────

section_heading(doc, "The First Thirty Days: Addressing Urgent Findings")

body(doc, "The first thirty days of the stabilization are organized around urgency. The 30-Day Assessment produced a prioritized finding set with a time dimension embedded in it: some findings require action within the next thirty days because the contract calendar, the billing cycle, or the lifecycle exposure does not allow delay. Those findings anchor the first month\u2019s work.", first=True)

body(doc, "Financial remediation typically leads the first thirty days. Billing discrepancies identified in the assessment are submitted to carriers as formal disputes. The credit recovery process is initiated and tracked. For contracts with renewal triggers within the coming sixty to ninety days, the renewal review process \u2014 even if still being formalized \u2014 is applied immediately. Rate comparison against market benchmarks is completed. The enterprise\u2019s negotiating position is established before the auto-renewal window closes. This work is not new to the organization; procurement and network teams have conducted contract renewals before. What is new is the governing layer applied to it: structured market analysis, explicit architectural input, and executive visibility before the signature, not after.")

body(doc, "Inventory reconciliation continues in parallel. The gap between the inventory assembled in the assessment and the carrier-billed universe of services is closed as quickly as the carrier portal access, billing data, and network team availability allow. Services that appear in billing but not in the working service register are characterized: are they legitimate services that were simply unregistered, services that are duplicative or redundant, or services for locations or functions that no longer exist? Each category requires a different response, and the response cannot begin until the characterization is complete. The first thirty days should aim to close at least seventy percent of the inventory gap identified in the assessment.")

body(doc, "The first thirty days also produce the initial system-of-record decisions. The assessment identified the organization\u2019s existing inventory sources and evaluated their currency, completeness, and reliability. The stabilization team now decides which source will serve as the authoritative foundation for the enterprise\u2019s governing service register, what data model it will use, and who will hold ownership of its ongoing maintenance. This decision is consequential and should not be deferred: every process the stabilization builds will depend on the system of record\u2019s existence and reliability. A team that spends the first thirty days deliberating about tools rather than building the record is a team that arrives at day ninety without a foundation.")

field_note(doc, "A logistics company entering its stabilization period had three discovery-phase findings that required action within thirty days: a managed WAN contract with an auto-renewal trigger on day nineteen, a billing dispute representing approximately $87,000 in charges the carrier had applied in error over the preceding six months, and fourteen circuits at a recently closed distribution facility that continued to accrue monthly charges with no active service termination request on file. The stabilization team\u2019s first week was consumed entirely by these three items \u2014 negotiating a sixty-day renewal extension while a market assessment was conducted, submitting the billing dispute with supporting documentation, and initiating the circuit termination process with the carrier. None of this was transformational work. All of it was financially material. The extension alone gave the team the time to conduct a proper RFP that ultimately reduced the renewed contract\u2019s annualized cost by twenty-two percent. The discipline to address these items first \u2014 before the more interesting infrastructure work began \u2014 was what the first thirty days required.")

# ── Section 4 ─────────────────────────────────────────────────────────────────

section_heading(doc, "The Middle Thirty Days: Building the Governing Infrastructure")

body(doc, "By the time the stabilization\u2019s second month begins, the most urgent financial findings should have been addressed or placed under active management. The team\u2019s attention shifts from urgency to infrastructure. The middle thirty days are the most intellectually intensive period of the stabilization \u2014 the period in which the governing processes that the Enterprise Control Plane requires are designed, documented, and put into initial operation.", first=True)

body(doc, "The renewal management process is the first infrastructure priority. Every contract in the estate has a renewal date. Most contracts have an auto-renewal provision. The renewal management process defines, for each contract, when governance review must begin, what the review entails, who participates in it, what authority is required to approve a renewal, and what documentation the review produces. The process should be designed to initiate review no later than one hundred twenty days before the earliest contractual action point \u2014 the date by which written notice of intent to negotiate, restructure, or terminate must be delivered to preserve the enterprise\u2019s options. This timeline is not generous. It accounts for the actual cycle time required to conduct market analysis, develop an architectural recommendation, secure organizational alignment, and prepare a negotiating position with enough lead time to execute it. A process that begins review sixty days before renewal is a process that confirms the status quo in most cases, not a process that governs it.")

body(doc, "The architectural standard is the second infrastructure priority. The assessment\u2019s architectural review documented the estate\u2019s current design patterns, inconsistencies, and drift concentrations. The stabilization\u2019s architecture workstream uses that documentation as a baseline to produce a written architectural standard: the design patterns the enterprise intends to apply across its estate by location type, criticality level, and service category. The standard does not need to describe the estate as it is. It describes the estate as it should be, with acknowledgment of where and how the current estate will be brought into alignment over the governance roadmap\u2019s timeframe. The architectural standard is the governing reference against which every future provisioning decision, renewal decision, and migration decision is evaluated.")

body(doc, "The governance cadence is the third infrastructure priority. The stabilization team designs and schedules the recurring review cycle that will sustain governance after the ninety days are complete. At minimum, the cadence includes a monthly operational review of the service register and lifecycle exposure calendar, a quarterly financial review of spend against budget and benchmark, a semi-annual architectural alignment review, and an annual executive governance briefing. The cadence is not a meeting schedule. It is a commitment to the structured, recurring production of the governed signals that the Enterprise Control Plane requires. Designing it during the stabilization, rather than after, ensures that it begins immediately at the stabilization\u2019s close rather than being deferred while the organization recovers from the program\u2019s intensity.")

body(doc, "Organizational formalization occurs in parallel with the process work. The stabilization team\u2019s functional accountability map, produced in the assessment, identified where governing accountabilities currently live and where they are absent. The middle thirty days are when those gaps are closed by design rather than left to default. Responsibility assignments are documented: who owns the system of record, who manages the renewal calendar, who holds architectural authority, who produces the financial governance report, who chairs the governance review cadence. These assignments do not require organizational restructuring in most cases. They require explicit designation of accountabilities that currently exist implicitly or not at all.")

# ── Section 5 ─────────────────────────────────────────────────────────────────

section_heading(doc, "The Final Thirty Days: Extending and Reporting")

body(doc, "The stabilization\u2019s third month has two primary objectives: extending the governing infrastructure beyond the highest-priority findings and producing the first governance report. Neither is routine. Both require the team to demonstrate that what was built in the preceding sixty days is durable enough to be used, not just described.", first=True)

body(doc, "Extending the infrastructure means applying the processes designed in month two to the full scope of the estate, not just the priority tier. The renewal management process, which was first applied to contracts with imminent renewal events, is now applied to the entire renewal calendar. Every contract in the estate is assigned a review initiation date. The calendar is loaded into the system of record. Responsibility for each renewal event is assigned to a named owner. For the first time, the enterprise has a complete, governed view of its contractual future \u2014 not just the contracts that happened to surface within the assessment\u2019s window.")

body(doc, "The architectural standard, drafted in month two, is reviewed against the full inventory and applied to characterize each service or location cluster as conforming, partially conforming, or non-conforming. Non-conforming conditions are classified by remediation complexity and priority: those that can be addressed in the next governance cycle, those that require contract-cycle planning, and those that represent acceptable exceptions with documented rationale. This classification is the beginning of the architectural governance roadmap \u2014 a multi-year view of how the estate will be brought into alignment with the standard over successive renewal events.")

body(doc, "Lifecycle exposure is assessed estate-wide. Services identified as running on end-of-life technology, operating past their documented design life, or lacking a validated replacement path are added to the lifecycle exposure register and assigned owners. For the highest-risk items, remediation plans are initiated and placed under the governance cadence\u2019s quarterly review. The lifecycle register is not a static document. It is a living governance artifact that ages with the estate and is updated at each monthly review.")

body(doc, "The first governance report is prepared during the final two weeks of the stabilization and delivered to executive leadership at the ninety-day mark. It is a substantive document \u2014 not a project status report, but the first product of the governing function that the stabilization established. It describes the estate\u2019s current condition with the precision the governing infrastructure now supports. It reports the financial impact of the stabilization\u2019s remediation work: credits recovered, renewal savings achieved, circuits terminated. It describes the governing processes now in place and the cadence by which they will operate going forward. And it presents the governance roadmap: the prioritized program of architectural alignment, carrier relationship management, and organizational development that the Enterprise Control Plane will execute over the coming twelve to twenty-four months.")

# ── Section 6 ─────────────────────────────────────────────────────────────────

section_heading(doc, "The Human Dimension of Governance Implementation")

body(doc, "Governance implementation is organizational change. That observation is not a softening of the language or an acknowledgment that governance is somehow less rigorous than technical work. It is a statement of operational reality: the processes being built during the stabilization will require people to work differently, and some of them will resist doing so. Managing that resistance is not peripheral to the stabilization\u2019s success. It is central to it.", first=True)

body(doc, "The forms of resistance the stabilization team typically encounters are predictable. Procurement teams that have managed carrier relationships independently for years may experience the renewal management process as an encroachment on their authority. Network engineering teams that have applied their own architectural judgment without formal review may experience the architectural standard as a constraint on professional discretion. Finance teams that process invoices without governing analysis may resist the additional cycle time that billing governance requires. Regional or business-unit teams that have developed their own carrier relationships may object to portfolio consolidation that reduces their local flexibility. None of these objections is frivolous. Each reflects a genuine interest that the governance design should take seriously.")

body(doc, "The effective response to functional resistance is not to override it but to engage it. Each function that resists some element of the governing infrastructure has something the governance program needs: expertise, organizational relationships, and operational knowledge that no central team possesses. The stabilization\u2019s organizational formalization work should be designed to channel that expertise into the governance program, not to exclude it. A renewal management process designed with procurement\u2019s active participation will be more effective than one designed around procurement and presented to it. An architectural standard developed with engineering input will be better technically and better received organizationally than one produced by a governing team without domain expertise.")

body(doc, "The executive sponsor\u2019s role is most visible in the moments of genuine organizational conflict \u2014 when a function objects not to the governance program\u2019s design but to its existence, when a business-unit leader refuses to make local services available for portfolio review, or when a carrier relationship held outside the program\u2019s scope is identified as financially material. These are not process design questions. They are governance authority questions, and they require a sponsor who can and will exercise the organizational standing the charter assigned to them. A stabilization program whose sponsor never needs to act is a stabilization program that avoided the difficult governance questions rather than answering them.")

body(doc, "The most durable human element of governance implementation is not the resolution of resistance but the cultivation of governance champions: individuals within each functional area who understand what the Enterprise Control Plane is trying to accomplish and who advocate for it within their function. These individuals are not converts who have abandoned their functional perspective. They are practitioners who understand how governance makes their function\u2019s work more effective \u2014 how a well-maintained service register makes the network team\u2019s provisioning work faster, how a structured renewal calendar makes procurement\u2019s negotiating position stronger, how financial governance intelligence makes finance\u2019s budget conversations more precise. Champions who hold that understanding and communicate it within their functions are more valuable to the governance program\u2019s long-term success than any process document the stabilization team produces.")

# ── Section 7 ─────────────────────────────────────────────────────────────────

section_heading(doc, "From Stabilization to Sustained Governance")

body(doc, "At ninety days, the stabilization ends. The Enterprise Control Plane does not.", first=True)

body(doc, "The distinction is important because organizations routinely treat the end of a program as a moment of completion rather than a moment of transition. The team that conducted the stabilization disperses or redirects. The executive attention that sponsored it moves to the next priority. The processes built during the ninety days are handed off to the functions that will operate them \u2014 and those functions, lacking the urgency and the organizational focus that the stabilization sustained, allow them to atrophy. This pattern is familiar in organizational change programs of every kind, and the telecom governance program is not immune to it.")

body(doc, "The stabilization team\u2019s final obligation is to prevent this pattern. Concretely, this means three things. First, every process built during the stabilization must have a named owner who is accountable for its operation after the team concludes \u2014 not a committee, not \u201cthe governance program,\u201d but a specific individual whose performance is evaluated in part by the process\u2019s continued operation. Second, the governance cadence must begin operating before the stabilization concludes, not after. If the monthly operational review is scheduled to begin in month four, it should have conducted its first session in month three, while the stabilization team is still present to support it. Third, the first governance report\u2019s executive briefing should include an explicit request: the continued organizational commitment that sustained governance requires, stated as a specific ask, not as a general aspiration.")

body(doc, "What sustained governance requires is not a large additional investment. The governing infrastructure built during the stabilization \u2014 the system of record, the renewal management process, the architectural standard, the governance cadence \u2014 is designed to operate with modest ongoing resourcing. What it requires is consistent operation: the monthly reviews that actually occur, the renewal calendar that is actually maintained, the architectural standard that is actually applied to provisioning decisions, the executive governance briefing that is actually delivered on schedule. Governance that is consistently operated at a modest level of intensity produces compounding returns. Governance that is episodically resourced and then neglected produces the accumulation problem described in the book\u2019s earliest chapters, on a shorter cycle.")

body(doc, "The maturity model developed in the following chapter provides a structured framework for assessing how the governance program\u2019s capabilities develop over time \u2014 from the baseline established in the stabilization through the progressive sophistication that a multi-year governance program accumulates. The 90-Day Stabilization places the enterprise at the beginning of that maturity curve. What determines where it ends up is not the quality of the assessment, the discipline of the stabilization, or the sophistication of the tools deployed. It is the organizational commitment to operating the Enterprise Control Plane as a permanent governing function \u2014 not as a project that was completed, but as a discipline that the enterprise has decided to practice.")

body(doc, "The case study in Chapter 25 traces a specific organization\u2019s twelve-month journey from assessment through stabilization and into the first full year of sustained governance. It illustrates both the compounding value of that commitment and the predictable challenges that arise when it is tested. Before that illustration, Chapter 24 provides the maturity model that gives the governance program a language for describing where it is and a structure for planning where it is going.")

# ── Divider ───────────────────────────────────────────────────────────────────

divider(doc)

# ── Save ──────────────────────────────────────────────────────────────────────

doc.save("c:/projects/personal/telecom_book/Chapter_23_The_90-Day_Stabilization.docx")
print("Saved successfully.")
