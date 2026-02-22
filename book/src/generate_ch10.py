"""
Chapter 10 generator — formatting matched exactly to Chapter 1.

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

para(doc, "Chapter 10",
     font_size_emu=139700, bold=True, color=(0x78, 0x78, 0x78),
     align=WD_ALIGN_PARAGRAPH.LEFT,
     space_before=0, space_after=76200, first_line_indent=0)

para(doc, "Where Architecture Quietly Drifts",
     font_size_emu=304800, bold=True,
     align=WD_ALIGN_PARAGRAPH.LEFT,
     space_before=0, space_after=457200, first_line_indent=0)

# ── Opening ───────────────────────────────────────────────────────────────────

body(doc, "Architecture does not collapse in enterprise telecom. It drifts.", first=True)

body(doc, "The collapse narrative is familiar \u2014 a major outage, a failed migration, a contract dispute that leaves a critical site unreachable. These events generate reports, post-mortems, and remediation plans. They are visible. They are recoverable. They are, in a structural sense, the least dangerous category of architectural failure an enterprise can experience, because they demand a response.")

body(doc, "Drift generates no response. It accumulates in the intervals between incidents, between renewal cycles, between organizational transitions. It does not trigger an alert or open a ticket. It does not appear on an executive dashboard. It is the distance, measured in years and compounded decisions, between what the enterprise intended its telecom architecture to be and what it actually is.")

body(doc, "That distance is rarely visible from inside the organization. The network functions. Traffic flows. Incidents are resolved. Leadership receives a continuous operational signal that the estate is sound. What leadership does not receive is a signal about the estate\u2019s architectural condition \u2014 whether its design reflects the current standard, whether its redundancy is real, whether the technology layers that were added over successive years have been rationalized or merely accumulated.")

body(doc, "This chapter is about that distance \u2014 how it opens, how it grows, and why the conventional instruments of telecom management do not detect it until the gap has become expensive to close. Architectural drift is not a technical problem. It is a governance problem. And it is the predictable outcome of an estate that operates without an architectural authority.")

# ── Section 1 ─────────────────────────────────────────────────────────────────

section_heading(doc, "The Anatomy of Drift")

body(doc, "Architectural drift in enterprise telecom takes several concrete forms, each individually manageable, collectively representative of an estate that has grown away from its intended design.", first=True)

body(doc, "The most common form is inconsistency across similar sites. An enterprise that standardized on a particular access technology five years ago will typically find, upon close examination, that its implementation is not uniform. Some sites were built to the standard as written. Others were provisioned during periods when the preferred carrier could not meet the timeline, resulting in an alternate carrier and a different technology configuration. Still others were expanded or modified after the original provisioning, with changes applied locally rather than reconciled against the enterprise standard. The result is a distributed estate in which the documented standard describes the intended architecture and the actual deployed inventory reflects something more varied.")

body(doc, "A second form is phantom redundancy \u2014 diversity that exists in the network diagram but has eroded in the underlying infrastructure. Physically diverse paths become logically convergent when both carriers share the same conduit, the same building entry point, or the same upstream provider. Failover configurations that were tested at implementation have not been validated since. Backup circuits that were provisioned alongside primary services have been silently repurposed, rate-limited, or allowed to degrade without triggering a formal review. The redundancy that leadership believes exists is real in contract terms; its operational reality is something less.")

body(doc, "A third form is technology stratification \u2014 successive generations of connectivity technology that were intended to replace their predecessors but instead layered on top of them. The enterprise that moved from frame relay to MPLS a decade ago and has since overlaid SD-WAN on portions of its estate is managing three distinct technology generations simultaneously, each with its own operational characteristics, carrier relationships, and contract structure. The rationalization that was supposed to follow each transition was deferred, deprioritized, or simply never completed. The estate carries the weight of decisions that were made and then not followed through.")

# ── Section 2 ─────────────────────────────────────────────────────────────────

section_heading(doc, "The Exception That Became the Standard")

body(doc, "Drift rarely begins with a bad decision. It begins with a locally rational one.", first=True)

body(doc, "A location needs connectivity by a date that the preferred carrier cannot meet. An exception is granted: a secondary carrier is engaged, the site goes live on a non-standard configuration, and the plan to migrate it to the standard is documented and deferred. The location operates. The plan to migrate sits in a backlog. Three years later, the location is still on the secondary carrier, the migration has been repeatedly deprioritized in favor of work with more immediate operational urgency, and the non-standard configuration has become, in practice, the permanent configuration. No decision was made to make it permanent. The decision to address it was simply never reached.")

body(doc, "This pattern \u2014 the deferral that becomes permanent \u2014 is the primary mechanism of architectural drift in distributed enterprises. The underlying cause is not negligence but the rational allocation of limited operational attention. The migration of a functioning site from a secondary carrier to the standard architecture is real work. It requires coordination, change management, a maintenance window, and carrier involvement. When it competes for attention against active incidents, imminent renewals, and new-site provisioning, it consistently loses. Not because it is unimportant, but because it is not urgent. And in an organization without a governing function that tracks and enforces architectural alignment, \u201cnot urgent\u201d becomes \u201cnever.\u201d")

body(doc, "The exception-to-standard problem compounds when exceptions are not formally tracked. In many enterprises, the network engineering team has an intuitive awareness of which sites are on non-standard configurations, but that awareness is not maintained in a structured inventory or surfaced in governance reporting. When key personnel turn over, the institutional knowledge of where exceptions exist and why they were granted leaves with them. The new team inherits an estate they cannot fully characterize, and the exceptions that were originally justified by specific circumstances have become simply the way certain sites are configured. The organizational memory of the original intent has faded.")

body(doc, "Exceptions have a second-order effect that is harder to quantify. Each non-standard configuration creates a dependency that constrains future decisions. A site on a non-standard carrier cannot be easily migrated when the enterprise renegotiates its primary carrier relationships. A location with a non-standard access technology cannot be straightforwardly included in a technology refresh that assumes the standard. The exceptions that accumulated over years become embedded constraints that increase the cost and complexity of every subsequent architectural initiative.")

# ── Section 3 ─────────────────────────────────────────────────────────────────

section_heading(doc, "Standards Without Stewardship")

body(doc, "Most enterprises of meaningful scale have architectural standards for their telecom estate. These standards are real documents, produced by real engineering effort, reflecting genuine thinking about how the network should be designed. They specify preferred carriers, access technology types, redundancy requirements, performance thresholds, and sometimes the financial parameters that define acceptable cost per site. They are, in isolation, the right output of an architecture function.", first=True)

body(doc, "What they are not, in the absence of a governing function, is enforced. An architectural standard that exists as documentation but is not applied at every provisioning decision, validated against the deployed inventory on a regular cadence, and maintained as a living reflection of current intent is not a governing instrument. It is a record of what the enterprise intended at the time it was written.")

body(doc, "The gap between the documented standard and the deployed reality is one of the most consistent findings in enterprise telecom assessments. Organizations that believe their architecture is uniform discover, upon inventory, that a meaningful percentage of their sites are running configurations that diverge from the standard \u2014 different access technologies, non-preferred carriers, redundancy structures that do not match the documented requirement, bandwidth allocations that predate current application loads. None of these deviations were intentional at the governance level. Each was rational at the provisioning level. The aggregate represents years of decisions made without a governing function that connected provisioning choices to architectural standards and maintained accountability for the difference.")

body(doc, "Stewardship, in the architectural sense, is not the same as documentation. It is the ongoing function of comparing the actual estate against the intended standard, tracking deviations, determining which are justified exceptions and which represent unintended drift, and maintaining the organizational authority to address the difference. Without that function, the standard is static and the estate is dynamic, and the distance between them grows with every provisioning cycle that proceeds without architectural review.")

# ── Section 4 ─────────────────────────────────────────────────────────────────

section_heading(doc, "The Layering Problem")

body(doc, "Enterprise telecom has a particular relationship with technology succession that distinguishes it from other infrastructure domains. In most technology contexts, new generations replace old ones within a manageable timeframe: servers are refreshed on a cycle, operating systems are upgraded through defined processes, applications are migrated. The replaced technology is retired. The estate converges toward the current standard.", first=True)

body(doc, "In telecom, replacement rarely happens cleanly. New technology layers are added to address specific problems or opportunities while the underlying layers persist, because the cost and operational risk of decommissioning the prior generation is deferred in favor of addressing more immediate priorities. The result, over successive technology cycles, is an estate that carries every generation it has ever adopted.")

body(doc, "This layering effect is visible in the histories of most large enterprise telecom environments. Frame relay was the enterprise WAN standard for a generation. When MPLS emerged as a more flexible and capable alternative, enterprises migrated \u2014 but the migration was rarely complete. Legacy frame relay circuits remained at sites where the carrier offered a price advantage, where operational continuity required a phased approach, or where the migration simply was not prioritized in the engineering queue. For years, many enterprises operated MPLS and frame relay in parallel, managing two technology generations with different operational characteristics, different carrier relationships, and different cost structures.")

body(doc, "SD-WAN introduced the same dynamic at a different layer. Enterprises that adopted SD-WAN as a strategic direction layered it over their existing MPLS infrastructure rather than replacing it. In many cases, this was technically appropriate in the near term. The rationalization of the underlying MPLS estate \u2014 reducing bandwidth commitments, renegotiating contracts, decommissioning circuits that SD-WAN had rendered redundant \u2014 was supposed to follow. In practice, that rationalization lagged by years. MPLS contracts renewed on schedules that preceded the SD-WAN investment. Bandwidth commitments remained sized for pre-SD-WAN traffic patterns. The financial benefit of the SD-WAN deployment was substantially offset by the continued cost of an MPLS estate that had not been restructured to reflect the new architecture.")

body(doc, "The layering problem is compounded by the introduction of direct cloud connectivity. Enterprises that added dedicated cloud access circuits to support cloud migration initiatives did so, in many cases, on top of an MPLS estate that had not been rationalized and alongside an SD-WAN overlay that had not been fully optimized. The result was an estate with three or more distinct connectivity layers, each carrying its own cost structure, its own carrier relationships, and its own operational management requirements. The enterprise was not managing a telecom architecture. It was managing an accumulation of architectures, each logically coherent in isolation and collectively incoherent as a governed whole.")

field_note(doc, "A financial services firm undertook a carrier consolidation initiative with the objective of reducing its carrier count from eleven to four. The initiative began with a network inventory exercise. When the inventory was completed, the team discovered that the firm\u2019s actual estate differed from its documented estate in ways that were not marginal. Forty-three circuits in the active billing inventory had no corresponding entry in the network management system \u2014 services that were being paid for but that no operational team had documented responsibility for. Sixty-one sites were running access technology configurations that did not match the current architectural standard, including seventeen that were still on a legacy technology the firm had formally migrated away from three years prior. The consolidation initiative, originally scoped as a carrier relationship exercise, became a two-year architectural remediation effort. The discovery process alone \u2014 reconciling the billed estate against the documented estate against the operationally managed estate \u2014 required six months and surfaced over $800,000 in annual spend on services with no current operational justification.")

# ── Section 5 ─────────────────────────────────────────────────────────────────

section_heading(doc, "Drift Becomes Debt")

body(doc, "Architectural drift is not a static condition. It generates ongoing costs that compound over time, and it creates structural constraints that make future architectural decisions more expensive to execute.", first=True)

body(doc, "The most direct cost is financial. Circuits that persist beyond their operational purpose continue to generate monthly recurring charges. Legacy technology circuits typically carry higher per-unit costs than current alternatives, because carriers price them to cover the economics of a shrinking installed base and because the enterprise\u2019s negotiating leverage diminishes as its dependency on a retained technology increases. An enterprise that has not rationalized its MPLS estate in the years since it deployed SD-WAN is paying MPLS prices for bandwidth that it no longer needs at the volume it contracted, on contracts that have renewed without the restructuring that the architectural change would have justified.")

body(doc, "The operational cost is less visible but equally real. A more complex estate is a harder estate to manage. Troubleshooting across multiple technology layers, maintaining operational expertise in technologies that are no longer strategic, managing carrier relationships across a larger vendor set, and supporting the documentation overhead of an estate that does not conform to a single standard all consume engineering and management capacity that could otherwise be directed toward strategic work. The complexity tax on an organization that has allowed its architecture to stratify over multiple technology generations is substantial and largely invisible because it is paid as overhead rather than as a line item.")

body(doc, "The strategic cost is the most consequential. An enterprise with a heavily layered, non-standardized telecom estate has diminished ability to respond to architectural opportunities. A carrier consolidation that would yield meaningful financial benefit requires first resolving the non-standard configurations that make consolidation technically complex. A technology refresh that would improve performance and reduce cost requires first decommissioning the legacy layer that the refresh is supposed to replace. A negotiation strategy that depends on credible competition between carriers requires first establishing the architectural flexibility to move traffic between them. Drift, in other words, erodes optionality. The enterprise that has allowed its architecture to accumulate without governance has not avoided the cost of governance. It has prepaid a larger cost in reduced leverage, constrained options, and deferred strategic flexibility.")

body(doc, "There is also a risk dimension to architectural drift that does not appear in financial analysis. Redundancy that has eroded without detection creates exposure that the enterprise believes it has covered. Technology layers that have not been maintained at current patch and configuration levels represent security and reliability risk that operational monitoring may not surface. The enterprise\u2019s understanding of its own resilience is based on an architecture it believes it has, not the one it actually operates. When that gap is exposed \u2014 typically by an incident that the documented redundancy should have absorbed \u2014 the cost is operational, financial, and reputational simultaneously.")

# ── Section 6 ─────────────────────────────────────────────────────────────────

section_heading(doc, "Architecture as a Governance Discipline")

body(doc, "The conditions described in this chapter are not the product of technical incompetence. In virtually every enterprise where architectural drift has accumulated, the engineering teams responsible for the network are skilled, experienced, and operationally effective. They manage a complex estate with limited resources and competing demands. They provision circuits correctly, resolve incidents efficiently, and maintain carrier relationships competently. The drift in the architecture is not the result of their failures.", first=True)

body(doc, "It is the result of the absence of a governing function. Architecture governance is not the same as network engineering. Engineering provides the technical capability to build and operate the network. Governance provides the authority and accountability structure to ensure that what is built and operated reflects a coherent, maintained architectural intent. These are complementary functions. In enterprises where both exist, the estate converges toward its intended design. In enterprises where governance is absent, the estate drifts \u2014 not because anyone intended it to, but because the gravitational pull of operational urgency, carrier convenience, and deferred cleanup is stronger than any undirected intent.")

body(doc, "An architectural governance function does several specific things that operational management does not. It maintains a current inventory of the deployed estate, reconciled against billing and operational records, that reflects what actually exists rather than what was last documented. It compares the deployed inventory against the architectural standard at regular intervals and tracks deviations with enough specificity to distinguish justified exceptions from unmanaged drift. It assigns ownership to remediation, with timelines that reflect the strategic priority of closing the gaps. It reviews provisioning decisions before they are executed to ensure that new circuits, contracts, and carrier selections conform to the standard or explicitly justify the exception. And it produces a regular report to leadership that characterizes the architectural condition of the estate \u2014 not just its operational status.")

body(doc, "None of these functions requires a large team or a sophisticated toolset. What they require is a clear mandate: that the enterprise holds someone responsible for the architectural integrity of the telecom estate, not just its operational performance. That mandate, when it does not exist, is the gap through which drift enters.")

body(doc, "The Enterprise Control Plane, as this book develops it, includes architectural governance as one of its core disciplines. The control plane is not a monitoring system. It is not a procurement function. It is the governing layer that holds authority over the estate as a whole \u2014 including the authority to enforce architectural standards, track deviations, and require resolution on a governed timeline. Architecture, in this model, is not a design activity that precedes operations. It is an ongoing governance discipline that is as continuous as the estate it governs.")

body(doc, "Part II has established what is being governed: the multi-carrier enterprise reality, the full economic and operational weight of circuits, the lifecycle through which each circuit must be managed, the illusions that aggregators and TEM providers create, and the drift that accumulates in the absence of architectural oversight. Part III turns to the signals that a governing control plane requires to function \u2014 the operational, financial, and lifecycle data that feeds upward into governed decision-making. Before decisions can be governed, the signals that inform them must be reliable, current, and structured for the purpose they serve.")

# ── Divider ───────────────────────────────────────────────────────────────────

divider(doc)

# ── Save ──────────────────────────────────────────────────────────────────────

doc.save("c:/projects/personal/telecom_book/Chapter_10_Where_Architecture_Quietly_Drifts.docx")
print("Saved successfully.")
