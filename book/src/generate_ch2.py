"""
Chapter 2 generator — formatting matched exactly to Chapter 1.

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

# ── PART header block ─────────────────────────────────────────────────────────

para(doc, "PART I",
     font_size_emu=139700, bold=True, color=(0x78, 0x78, 0x78),
     align=WD_ALIGN_PARAGRAPH.CENTER,
     space_before=609600, space_after=50800, first_line_indent=0)

para(doc, "The Uncontrolled Estate",
     font_size_emu=203200, bold=True,
     align=WD_ALIGN_PARAGRAPH.CENTER,
     space_before=0, space_after=50800, first_line_indent=0)

para(doc, "Why Telecom \u201cWorks\u201d But Isn\u2019t Governed",
     font_size_emu=139700, italic=True, color=(0x64, 0x64, 0x64),
     align=WD_ALIGN_PARAGRAPH.CENTER,
     space_before=0, space_after=812800, first_line_indent=0)

# ── Chapter label + title ─────────────────────────────────────────────────────

para(doc, "Chapter 2",
     font_size_emu=139700, bold=True, color=(0x78, 0x78, 0x78),
     align=WD_ALIGN_PARAGRAPH.LEFT,
     space_before=0, space_after=76200, first_line_indent=0)

para(doc, "When Connectivity Operates Without Governance",
     font_size_emu=304800, bold=True,
     align=WD_ALIGN_PARAGRAPH.LEFT,
     space_before=0, space_after=457200, first_line_indent=0)

# ── Opening ───────────────────────────────────────────────────────────────────

body(doc, "The most dangerous condition in enterprise telecom is not failure. It is the sustained appearance of success.", first=True)

body(doc, "When circuits carry traffic, when locations stay connected, when the network survives the incidents it encounters \u2014 the organization receives a continuous signal that everything is in order. Leaders receive no reports of systemic problems because the systems, in any operational sense, are not failing. Engineers close tickets and manage queues. Finance processes invoices. Procurement handles renewals as they surface. Each function performs its work. The organization moves forward.")

body(doc, "What the organization does not receive is any signal about the condition of the estate as a governed whole. It receives no report on the gap between what it is paying and what it should be paying. It receives no warning when a contract auto-renews at an above-market rate. It receives no visibility into the architectural drift accumulating across its carrier relationships. It receives no structured view of which services are approaching end-of-life, which redundancies are real, or which locations hold services that predate any current operational requirement.")

body(doc, "These are not the signals produced by operational monitoring. They are the signals produced by governance. And in an enterprise without a governing function over its telecom estate, they are simply not produced at all.")

body(doc, "This chapter is about what that absence looks like from the inside \u2014 not as a crisis, but as a condition. Connectivity that operates without governance does not feel broken. It feels normal. That is precisely what makes it so difficult to address.")

# ── Section 1 ─────────────────────────────────────────────────────────────────

section_heading(doc, "The Operational Normal")

body(doc, "Organizations develop operational rhythms over time. In telecom, those rhythms typically center on a small number of recurring activities: circuit provisioning when new locations open, billing review when invoices arrive, incident response when something breaks, and contract renewal when a vendor relationship comes to a scheduled review. These activities are real work. They consume genuine effort and produce genuine value. They are also insufficient for governance.", first=True)

body(doc, "The difference between operational management and governance is not one of effort or competence. It is one of scope. Operational management addresses defined events within a known process: provision this circuit, resolve this incident, renew this contract. Governance addresses the estate as a whole: Is this circuit still needed? Is this contract at market? Is this architecture consistent with the standard? Is the estate moving in the direction the enterprise intends?")

body(doc, "Most telecom organizations manage their defined events well. They are staffed for the work they know is coming. They have processes that handle the work they have historically encountered. What they do not have is a function responsible for asking the questions that no defined event triggers \u2014 the standing questions about the estate\u2019s condition, its financial posture, its architectural integrity, and its alignment with the enterprise\u2019s current and future needs.")

body(doc, "In the absence of that function, the operational normal becomes self-reinforcing. Circuits that work are not examined. Contracts that renew are not interrogated. Architectures that function are not validated. The estate\u2019s condition is inferred from the absence of problems rather than assessed through structured governance. The absence of problems is real \u2014 but it is not the same as the presence of good governance, and the difference accumulates in ways that become visible only when the bill comes due.")

# ── Section 2 ─────────────────────────────────────────────────────────────────

section_heading(doc, "Fragmentation Without Failure")

body(doc, "Enterprise telecom responsibility is almost always distributed across multiple functions. A network engineering team designs and provisions circuits. An IT operations team monitors performance and manages incidents. A procurement or vendor management function handles carrier relationships and contract negotiations. A finance or TEM function processes invoices and tracks spending. In larger organizations, some of these functions are further subdivided by region, business unit, or technology domain.", first=True)

body(doc, "Each of these functions is typically competent at what it does. The network engineers understand the infrastructure. The operations team knows how to manage incidents. The procurement team negotiates contracts. The finance function ensures that invoices are paid accurately. The dysfunction, when it exists, does not live within any of these functions. It lives in the space between them.")

body(doc, "That space is where the governance questions live. Who is responsible for knowing whether a given circuit still serves its original purpose? The network team provisioned it; they are not chartered to evaluate whether the application it supports still requires it. Who is responsible for knowing whether a contract is at market? Procurement negotiated it; they are not typically positioned to re-examine it outside of a renewal cycle. Who is responsible for knowing whether the architectural standards applied when the circuit was designed still reflect the enterprise\u2019s current direction? Engineering has a standard; they are not typically involved in the financial governance of the contracts that implement it.")

body(doc, "The result is a set of functions that each perform their work correctly and completely \u2014 within their own scope \u2014 while the questions that require the whole to be viewed as a whole go unasked. This is not fragmentation in the sense of disorder. It is fragmentation in the sense of a governing perspective that no one holds. The functions connect at defined interfaces. They do not connect at the level of the estate.")

# ── Section 3 ─────────────────────────────────────────────────────────────────

section_heading(doc, "Decisions Made Without Signals")

body(doc, "Governance is, at its core, a decision-making structure. It produces the signals that inform decisions and maintains the authority to act on them. In the absence of governance, decisions do not stop being made. They are made differently \u2014 on incomplete signals, within compressed timelines, by functions whose authority and visibility are bounded by their operational role.", first=True)

body(doc, "A contract renewal is a decision point. The enterprise can renew on current terms, negotiate a rate adjustment, restructure the service, migrate to a different carrier, or elect to disconnect. Each of these options has financial, operational, and architectural implications. Making an informed choice requires visibility into the current rate relative to market, the performance history of the service, the architectural roadmap for the location, and the enterprise\u2019s carrier relationship strategy.")

body(doc, "In practice, most renewal decisions are made with a fraction of this information, on timelines that do not permit its assembly, by teams that do not hold all of it. The procurement team knows the contract terms. The network team knows the performance record. The engineering team has a view of the roadmap. Finance has the spending history. None of these teams has the whole picture, and the renewal cycle rarely allows enough lead time to assemble it. The result is a decision made on partial signal \u2014 not negligently, but structurally. The organization does not have a governing function whose role is to maintain the full picture and apply it at each decision point.")

body(doc, "This pattern repeats across every consequential telecom decision: carrier selection for a new site, consolidation assessments, technology migration planning, redundancy validation, spend-versus-performance reviews. Each decision requires a governed view of the estate. Each, in the absence of that view, is made on the best available signal within the available time \u2014 which is not the same thing.")

field_note(doc, "A regional healthcare system had operated a managed MPLS network for nine years through a single carrier under successive three-year contracts. Over that period, the underlying technology had evolved significantly, SD-WAN had matured as a viable alternative, and market rates for comparable bandwidth had declined substantially. None of this had been formally assessed between renewal cycles. When the fourth renewal arrived, the network team recognized that the architecture warranted reconsideration but lacked both the market analysis to quantify the alternative and the organizational mandate to pause a renewal that operations depended on. The contract was renewed on substantially similar terms. A structured assessment conducted eighteen months later placed the cost of that decision at over $1.2 million in above-market spend over the renewal term \u2014 a cost that a governed renewal process would have surfaced before the signature, not after.")

# ── Section 4 ─────────────────────────────────────────────────────────────────

section_heading(doc, "The Confidence Gap")

body(doc, "One of the most consistent features of an ungoverned telecom estate is the gap between what leadership believes is true and what the estate actually reflects. This gap is not the result of deliberate misrepresentation. It is the product of an organization that surfaces operational status but does not produce governance signals.", first=True)

body(doc, "Operational status answers a specific and narrow question: is the infrastructure functioning? It does not answer the questions governance requires: Is the infrastructure appropriately sized? Is it financially disciplined? Is it architecturally sound? Is it aligned with the enterprise\u2019s current and future requirements? These questions require different data, different analysis, and a different function to produce and maintain them.")

body(doc, "When leadership is asked about telecom, the answers it receives are typically operational in character. Network availability is high. Incident volumes are manageable. The carrier relationships are stable. These answers are accurate. They are also insufficient for governance purposes, and they create a confidence that is not fully warranted by the underlying condition of the estate.")

body(doc, "The confidence gap matters because it shapes what decisions get made. An executive who believes the telecom estate is well-managed \u2014 because the operations team is competent and the network is functioning \u2014 will not charter a governance initiative. There is no felt pressure to do so. The problem is not visible from where leadership stands, and the signals that would make it visible are not being produced. The gap between operational performance and governed posture remains closed, not because the posture is sound, but because no one is measuring it.")

# ── Section 5 ─────────────────────────────────────────────────────────────────

section_heading(doc, "The Accumulation Problem")

body(doc, "Ungoverned estates do not degrade suddenly. They accumulate. Each year without governance adds a layer: contracts that auto-renewed without market review, circuits that were retained because no decommission process was triggered, architectural standards that were applied inconsistently because no governing function enforced them, carrier relationships that drifted from strategic alignment because no governing function held the strategy.", first=True)

body(doc, "This accumulation is largely invisible in real time. A single auto-renewed contract is a line item. Twelve auto-renewed contracts across a distributed estate represent a governance failure. A single retained circuit that predates its location\u2019s current operational requirements is a minor inefficiency. Forty retained circuits constitute a structural financial exposure. The individual instances are too small to surface through normal operational reporting. The aggregate is too large to dismiss once it is assembled \u2014 but assembling it requires the kind of deliberate inventory and analysis that governance produces and that operations, by itself, does not.")

body(doc, "The accumulation problem compounds with time. An estate that has operated without governance for three years carries more embedded drift than one that has operated without governance for one. The longer the condition persists, the more work is required to reverse it, and the more disruptive that reversal becomes to operational continuity. Organizations that defer governance investment on the grounds that the network is working are not avoiding cost. They are deferring it at interest.")

body(doc, "There is also a strategic accumulation that is harder to quantify. Over time, an ungoverned enterprise becomes progressively more dependent on its incumbent carriers \u2014 not by design, but by default. Without a governing function that actively manages the portfolio, the enterprise\u2019s options narrow. Incumbent carriers accumulate leverage. Architectural complexity grows, making migration more costly. The enterprise\u2019s ability to respond to market changes, technology shifts, or strategic pivots is constrained by the undocumented complexity of an estate it does not fully understand.")

# ── Section 6 ─────────────────────────────────────────────────────────────────

section_heading(doc, "What Governance Would Have Changed")

body(doc, "It is worth being precise about what governance changes in this picture \u2014 because the answer is not that it prevents all of the conditions described above. An enterprise with a governing control plane over its telecom estate will still face market complexity, carrier limitations, and the operational demands of a distributed network. It will still make decisions under uncertainty. It will still encounter surprises.", first=True)

body(doc, "What governance changes is the structure within which those challenges are managed. A governed estate produces standing inventory that reflects the actual estate rather than a historical approximation of it. It produces renewal signals with sufficient lead time for genuine assessment. It enforces architectural standards that slow drift rather than allowing it to compound undetected. It creates financial discipline that surfaces the cost of retained services and above-market contracts as a matter of routine rather than occasional discovery. It provides leadership with a structured signal about the estate\u2019s condition \u2014 not just its operational status.")

body(doc, "The difference between the healthcare system that renewed its MPLS contract without market analysis and one that did not is not a difference in the competence of the people involved. It is a difference in whether a governing function existed to maintain the market context, produce the analysis, and apply it to the decision on the timeline the decision required. The function either exists or it does not. In its absence, the decision is made on whatever signal is available. In its presence, the decision is made on a governed basis.")

body(doc, "The Enterprise Control Plane is the term this book uses for that governing function. It is not a tool, a platform, or a vendor relationship. It is an operating model: the layer of the organization that holds authority over the telecom estate as a whole, maintains the signals required for governed decision-making, and ensures that the estate reflects the enterprise\u2019s architectural, financial, and strategic intent. The chapters that follow develop what that operating model contains, what it requires to function, and what it costs an enterprise to operate without it.")

body(doc, "Before that development, it is worth completing the diagnosis. The following chapter addresses the financial dimension of the ungoverned estate in detail \u2014 not to assign blame for what was not managed, but to establish a precise accounting of what governance is worth. The cost of fragmentation is the clearest argument for its resolution.")

# ── Divider ───────────────────────────────────────────────────────────────────

divider(doc)

# ── Save ──────────────────────────────────────────────────────────────────────

doc.save("c:/projects/personal/telecom_book/Chapter_02_When_Connectivity_Operates_Without_Governance.docx")
print("Saved successfully.")
