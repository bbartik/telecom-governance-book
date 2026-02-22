"""
Chapter 6 generator — formatting matched exactly to Chapter 1/2 spec.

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

# ── PART II header block ───────────────────────────────────────────────────────
# (included only on the first chapter of each Part)

para(doc, "PART II",
     font_size_emu=139700, bold=True, color=(0x78, 0x78, 0x78),
     align=WD_ALIGN_PARAGRAPH.CENTER,
     space_before=609600, space_after=50800, first_line_indent=0)

para(doc, "The Telecom Estate",
     font_size_emu=203200, bold=True,
     align=WD_ALIGN_PARAGRAPH.CENTER,
     space_before=0, space_after=50800, first_line_indent=0)

para(doc, "Understanding What Is Being Governed",
     font_size_emu=139700, italic=True, color=(0x64, 0x64, 0x64),
     align=WD_ALIGN_PARAGRAPH.CENTER,
     space_before=0, space_after=812800, first_line_indent=0)

# ── Chapter label + title ─────────────────────────────────────────────────────

para(doc, "Chapter 6",
     font_size_emu=139700, bold=True, color=(0x78, 0x78, 0x78),
     align=WD_ALIGN_PARAGRAPH.LEFT,
     space_before=0, space_after=76200, first_line_indent=0)

para(doc, "The Multi-Carrier Enterprise Reality",
     font_size_emu=304800, bold=True,
     align=WD_ALIGN_PARAGRAPH.LEFT,
     space_before=0, space_after=457200, first_line_indent=0)

# ── Opening ───────────────────────────────────────────────────────────────────

body(doc, "No enterprise of meaningful scale operates a single-carrier network. The observation is so consistent across industries, geographies, and organizational models that it has long since ceased to be noteworthy. And yet the implications of that reality \u2014 for governance, for financial discipline, for architectural coherence \u2014 are rarely examined with the rigor the condition demands.", first=True)

body(doc, "Multi-carrier is not a strategy most enterprises chose deliberately. It is a condition most enterprises arrived at incrementally \u2014 through acquisitions that brought inherited carrier relationships, through competitive procurement that awarded different carriers in different regions, through redundancy requirements that mandated diverse physical paths, through the gradual accumulation of legacy services that no decommission process retired. The enterprise woke up, at some point, with five carriers, or nine, or fourteen \u2014 and the question of how to govern that portfolio had never been formally asked.")

body(doc, "Part II of this book addresses the estate itself \u2014 not the governance layer that sits above it, but the raw material that governance must work with: the carriers, the circuits, the contracts, the lifecycle, the vendor relationships, and the architectural drift that accumulates when all of these elements interact without a governing function to hold them together. Understanding what is being governed is a prerequisite to governing it well. That understanding begins here, with a clear-eyed account of what the multi-carrier enterprise actually looks like from the inside.")

# ── Section 1 ─────────────────────────────────────────────────────────────────

section_heading(doc, "How Multi-Carrier Happens")

body(doc, "The multi-carrier enterprise is almost always the product of time rather than design. In a small number of cases \u2014 large enterprises with mature sourcing functions and deliberate portfolio strategies \u2014 the carrier mix reflects considered decisions about redundancy architecture, regional strength, and competitive leverage. In most cases, it reflects something more organic: a sequence of rational local decisions, each of which made sense in isolation, that produced a complex and often inconsistent whole.", first=True)

body(doc, "Acquisition is among the most common contributors. When an enterprise absorbs another company, it inherits that company\u2019s telecom infrastructure \u2014 its circuits, its contracts, its carriers, and its architectural assumptions. The acquired estate may reflect a completely different design philosophy, a different set of carrier relationships, and a different vintage of technology. Integration timelines are driven by business urgency, not network rationalization, and the telecom estate is rarely prioritized in the early phases of integration. The result is a combined enterprise that operates two distinct networks in parallel \u2014 sometimes for years \u2014 before any deliberate rationalization occurs. By the time rationalization is attempted, the original rationale for the acquired enterprise\u2019s choices has been forgotten, the contracts have renewed, and the complexity has deepened.")

body(doc, "Geographic expansion produces similar results. Enterprises that grow into new regions \u2014 domestically or internationally \u2014 typically engage carriers that have strength in those regions. A national carrier may lack the last-mile presence required for certain markets. An international carrier may not serve certain domestic markets at competitive rates. The pragmatic response is to source from the carrier best positioned for each context. Applied consistently over time, this produces a carrier portfolio in which different carriers hold different portions of the network \u2014 each relationship justified at the time of origination, few of them reviewed as a collective portfolio.")

body(doc, "Redundancy requirements add another layer. Enterprises that take network resilience seriously require diverse physical paths to critical locations \u2014 which typically means diverse carriers, since two circuits from the same provider frequently share physical infrastructure despite appearing as separate services on paper. The redundancy imperative is sound. Its execution, however, creates carrier relationships that are architecturally motivated but often financially unmanaged \u2014 the redundant circuit receives less governance attention than the primary because it is not, in normal operations, carrying production traffic.")

body(doc, "The result of these converging forces is an estate that spans multiple carriers across multiple service categories, geographies, and technology generations. This is not a failure of planning. It is the natural outcome of an enterprise operating at scale over time. What makes it a governance problem is not the complexity itself, but the absence of a governing function that holds that complexity in view.")

# ── Section 2 ─────────────────────────────────────────────────────────────────

section_heading(doc, "The Shape of a Carrier Portfolio")

body(doc, "When enterprises conduct their first structured inventory of the carrier relationships they hold, the results are frequently surprising. Not because the carriers are unknown \u2014 someone in the organization has a relationship with each of them \u2014 but because the scope, depth, and financial weight of those relationships, viewed in aggregate, is larger and more complex than any single function had visibility into.", first=True)

body(doc, "A mid-market enterprise operating across thirty locations might find, upon a structured inventory, that it holds active services with six or seven carriers: a legacy primary carrier that has served the backbone since the enterprise\u2019s early network buildout; a regional carrier introduced for last-mile coverage in markets the primary does not serve well; an international carrier added when the enterprise expanded overseas; a second domestic carrier brought in as a redundancy provider following a major outage; a cable or broadband provider managing smaller offices and retail locations on business internet services; and one or two carriers inherited through acquisitions that have not yet been rationalized. Each carrier holds a set of contracts. Each contract contains multiple service orders. The aggregate financial exposure across all of these relationships is rarely visible in a single view.")

body(doc, "The carrier portfolio, in this sense, is less a managed construct than a historical record \u2014 a layer-by-layer accumulation of sourcing decisions made across years, organizational changes, and strategic pivots. It reflects the enterprise\u2019s past more accurately than its present requirements. Circuits that serve locations that have since closed. Contracts that were competitive at signing and have not been reviewed since. Service categories that were cutting-edge when they were deployed and are now approaching end-of-life. The portfolio as a whole is not wrong \u2014 it is simply unexamined.")

body(doc, "Part of what makes the carrier portfolio difficult to govern is that its complexity is distributed. No single team holds the complete picture. The network engineering team knows which circuits are in service. The finance or TEM team has the billing records. Procurement holds the master service agreements. Operations has the incident history. Vendor management may have notes from carrier relationship meetings. The complete portrait requires all of these inputs assembled and reconciled \u2014 a task that operational functions are not chartered to perform on a standing basis and that governance functions, where they exist, may lack the carrier-specific context to execute effectively.")

field_note(doc, "A manufacturer operating across four countries engaged an external advisory to support a network consolidation initiative. The initial scope was defined around twenty-two known carrier relationships. The structured inventory that preceded consolidation planning identified thirty-one active relationships \u2014 nine more than the internal team had accounted for. Several of the unrecognized relationships were holdovers from acquired entities that had been absorbed years earlier. Others represented shadow procurement: service orders placed by regional IT teams under local approval authority that had not been centrally registered. The financial exposure associated with the unrecognized relationships exceeded four million dollars annually. None of it had been subject to the enterprise\u2019s standard vendor management process.")

# ── Section 3 ─────────────────────────────────────────────────────────────────

section_heading(doc, "Span Without Uniformity")

body(doc, "The multi-carrier enterprise does not merely have complexity. It has inconsistency \u2014 and the two are meaningfully different governance problems.", first=True)

body(doc, "Complexity, in a network context, is a function of size. A large portfolio of carrier relationships, service categories, and contract terms is complex in the sense that it requires significant effort to understand and manage. Inconsistency is a function of governance absence. It is the condition in which the same class of service is provisioned differently at different locations, negotiated on different terms by different teams, monitored through different tools, and renewed on different timelines \u2014 not because those differences are intentional, but because no governing function has established and enforced a standard.")

body(doc, "Inconsistency in the multi-carrier enterprise appears in several forms. Architectural inconsistency is the most technically visible: locations that should reflect a common design standard instead reflect the design preferences of the engineer who provisioned them, the constraints of the carrier available at the time, or the requirements documented years ago for a business context that no longer applies. Service category inconsistency is financially significant: an enterprise may run dedicated internet access at some locations and business broadband at others serving equivalent functions, at substantially different price points and service levels. Contractual inconsistency creates strategic exposure: similar services negotiated independently by different procurement teams or different regional functions may carry very different terms \u2014 different auto-renewal provisions, different early termination liabilities, different service level structures.")

body(doc, "Each of these inconsistencies has a governance cost. Architectural inconsistency makes the estate harder to operate, document, and validate. Service inconsistency makes the estate harder to cost, benchmark, and rationalize. Contractual inconsistency makes the estate harder to manage as a portfolio \u2014 it forces governance functions to treat each relationship as a bespoke construct rather than an instance of a managed category. The inconsistency does not arise from poor intentions. It arises from the absence of a governing function whose role includes enforcing standards across the full span of the estate.")

# ── Section 4 ─────────────────────────────────────────────────────────────────

section_heading(doc, "Carrier Capability and Its Limits")

body(doc, "A persistent assumption in enterprise telecom is that carrier relationships, once established, are largely self-managing \u2014 that the carrier\u2019s interest in customer retention will ensure that service quality is maintained, that rates remain competitive, and that the relationship evolves in line with the enterprise\u2019s needs. This assumption is understandable. It is also, in practice, frequently incorrect.", first=True)

body(doc, "Carriers are large organizations with complex operational and commercial structures. Their account management resources are finite and deployed in proportion to perceived account value and competitive risk. An enterprise that does not actively manage its carrier relationships \u2014 that does not conduct regular performance reviews, benchmark rates against market, or signal a credible willingness to change providers \u2014 will typically receive a level of carrier attention commensurate with its passivity. It will not be offered proactive rate adjustments. It will not receive early visibility into product deprecations or technology migrations. It will not be positioned as a priority account when provisioning queues are long or escalation resources are constrained.")

body(doc, "Carrier account teams are also structurally misaligned with the enterprise\u2019s governance interests in a specific and important way: the account team\u2019s incentive is to grow and retain revenue within the account, not to optimize the enterprise\u2019s total telecom spend. A carrier representative who identifies an opportunity to sell additional services is doing exactly what their role demands. A carrier representative who proactively informs the enterprise that its existing services could be rationalized for cost reduction is acting against their commercial interest. The enterprise cannot rely on the carrier relationship to produce governance signals. Those signals must come from the enterprise\u2019s own governing function.")

body(doc, "This is not a criticism of carriers or of the professionals who work within them. It is a structural observation about the nature of a commercial relationship in which the parties have different interests. The carrier is not chartered to govern the enterprise\u2019s telecom estate. The enterprise must govern it itself. The multi-carrier environment makes this both more important and more difficult: more important because the complexity creates more opportunity for financial and operational drift; more difficult because no single carrier has visibility into the full estate, and the enterprise must hold that view itself.")

# ── Section 5 ─────────────────────────────────────────────────────────────────

section_heading(doc, "The Strategic Multi-Carrier Enterprise")

body(doc, "Not all multi-carrier complexity is accidental. The mature enterprise telecom governance function does not aim to reduce the carrier portfolio to a single provider. Single-carrier dependence creates concentration risk, eliminates negotiating leverage, and constrains the enterprise\u2019s ability to access best-in-class capabilities for different service categories and geographies. The goal is not simplicity for its own sake. The goal is intentional complexity \u2014 a carrier portfolio that reflects deliberate decisions, maintained through a governing function that holds the portfolio in view.", first=True)

body(doc, "The strategic multi-carrier enterprise uses its carrier relationships as a portfolio: different providers for different purposes, selected on defined criteria, managed with consistent rigor, and reviewed on a cadence that keeps the portfolio aligned with the enterprise\u2019s current and future requirements. Primary carriers are selected for backbone services where national coverage, service level consistency, and relationship depth are paramount. Regional and specialty carriers are engaged where they hold meaningful capability advantages. Redundancy providers are selected on the basis of genuine physical diversity, not just commercial separation. International carriers are evaluated against their specific in-country capabilities, not just their global brand presence.")

body(doc, "Managing a carrier portfolio strategically requires capabilities that most enterprise telecom functions have not historically developed. It requires market intelligence that allows the enterprise to benchmark incumbent rates against current alternatives. It requires contractual discipline that structures relationships to preserve optionality rather than accrete lock-in. It requires architectural governance that ensures carrier selection decisions are made within a defined framework rather than independently by each region or function. And it requires the organizational continuity to maintain these capabilities across personnel changes, organizational restructuring, and the inevitable pressure of operational urgency.")

body(doc, "The Enterprise Control Plane is what enables the strategic multi-carrier posture. Without it, the portfolio is managed reactively \u2014 each carrier relationship addressed when it presents a problem or reaches a renewal cycle. With it, the portfolio is managed proactively \u2014 continuously benchmarked, architecturally validated, financially disciplined, and aligned with the enterprise\u2019s evolving requirements. The difference between these two postures is not primarily a function of how many carriers the enterprise uses. It is a function of whether the enterprise holds a governing view of the portfolio as a whole.")

# ── Section 6 ─────────────────────────────────────────────────────────────────

section_heading(doc, "Complexity as a Governance Object")

body(doc, "The multi-carrier enterprise is not a problem to be solved. It is a condition to be governed. The distinction matters because solving implies a terminal state \u2014 a point at which the complexity has been resolved and the enterprise can return to steady state. Governing implies an ongoing discipline \u2014 a permanent operating function that manages the estate as it evolves, not a project that eliminates the estate\u2019s complexity and concludes.", first=True)

body(doc, "This reframing has practical implications for how enterprises invest in telecom governance. Projects \u2014 consolidation initiatives, network refresh programs, carrier renegotiation campaigns \u2014 address specific, bounded dimensions of the estate\u2019s condition. They produce genuine value. They do not, however, substitute for the governing function that would have prevented the conditions they are correcting from accumulating in the first place, and that must exist after the project concludes to prevent them from accumulating again.")

body(doc, "The chapters that follow in this part of the book develop the specific elements of the telecom estate that governance must address: the nature of circuits and why they are not commodities, the full lifecycle of a circuit from order to disconnect, the vendor relationships that intermediate the enterprise\u2019s access to its own infrastructure, and the architectural drift that accumulates when governance is absent. Each of these topics describes a dimension of the raw material the Enterprise Control Plane must work with.")

body(doc, "Understanding the estate with precision is not a preliminary to governance. It is governance \u2014 or rather, it is the foundational layer of governance on which everything else depends. An enterprise that does not know what it has, where it is, what it costs, and what purpose it serves cannot govern it. The first function of the Enterprise Control Plane is to establish and maintain that knowledge as a standing operational discipline. The remaining functions \u2014 financial discipline, lifecycle orchestration, architectural governance, vendor management, executive oversight \u2014 all depend on it.")

field_note(doc, "A financial services firm undertaking a mandatory technology refresh across its branch network commissioned an inventory prior to finalizing the refresh scope. The expectation was that the inventory would confirm approximately 340 active circuits across 85 locations \u2014 the number reflected in the network team\u2019s documentation. The structured inventory, reconciled against carrier billing records, identified 412 active billable circuits. The 72-circuit discrepancy included services at locations that had been closed or consolidated, circuits that had been replaced by newer services without the originals being disconnected, and a small number of services whose purpose could not be definitively established without carrier assistance. The inventory exercise, which required six weeks and external resource support, was the most consequential input to the refresh program \u2014 not because it changed the technology decisions, but because it established the actual scope of what was being governed.")

# ── Section 7 ─────────────────────────────────────────────────────────────────

section_heading(doc, "What the Control Plane Must See")

body(doc, "To govern a multi-carrier environment, the Enterprise Control Plane must maintain a view of the estate that no individual function currently holds \u2014 and that no carrier, tool, or vendor relationship will produce on the enterprise\u2019s behalf. That view has several required dimensions.", first=True)

body(doc, "First, it must see the estate as it actually exists, not as it was last documented. This requires an inventory discipline that reconciles carrier billing records, network management system data, and operational knowledge on a continuous or at minimum periodic basis. The inventory is the foundation. Without it, every governance activity downstream operates on uncertain data.")

body(doc, "Second, it must see the financial posture of the estate relative to market. This requires not just billing accuracy \u2014 which TEM functions typically provide \u2014 but market intelligence: knowledge of what comparable services cost from alternative providers in the current period, applied to the specific service categories and geographies the enterprise uses. The delta between what the enterprise is paying and what it should be paying is not visible from billing data alone. It requires market context.")

body(doc, "Third, it must see the lifecycle posture of the estate \u2014 the distribution of contract terms, renewal dates, end-of-life risks, and technology migration timelines across all active services. This view is what allows the governing function to produce renewal signals with sufficient lead time for genuine assessment, rather than discovering renewal windows after the contractual notice period has passed.")

body(doc, "Fourth, it must see the architectural posture of the estate \u2014 the degree to which active services reflect current architectural standards, and the distribution of drift that has accumulated where they do not. This view is what enables architectural governance to be applied prospectively, at the point when new services are being designed, rather than remedially, after inconsistencies have compounded.")

body(doc, "These four views \u2014 inventory, financial posture, lifecycle posture, architectural posture \u2014 are what the Enterprise Control Plane must maintain to govern the multi-carrier estate. They are developed in detail across the chapters that follow. The remaining chapters of Part II establish what the estate contains. Part III describes the signals that feed the governing view. Part IV describes how the Control Plane exercises authority over the estate once that view is established.")

body(doc, "The multi-carrier enterprise reality is not a problem of carriers. It is a problem of governance. The carriers are doing what carriers do. The estate is doing what ungoverned complexity does. The question is not whether the enterprise will have multiple carriers \u2014 it will. The question is whether it will govern them.")

# ── Divider ───────────────────────────────────────────────────────────────────

divider(doc)

# ── Save ──────────────────────────────────────────────────────────────────────

doc.save("c:/projects/personal/telecom_book/Chapter_06_The_Multi-Carrier_Enterprise_Reality.docx")
print("Saved successfully.")
