from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import copy

doc = Document()

# ── Page margins ──────────────────────────────────────────────────────────────
section = doc.sections[0]
section.page_width  = Inches(6.0)
section.page_height = Inches(9.0)
section.left_margin   = Inches(1.0)
section.right_margin  = Inches(1.0)
section.top_margin    = Inches(1.0)
section.bottom_margin = Inches(1.0)

# ── Helpers ───────────────────────────────────────────────────────────────────
def set_font(run, name="Garamond", size=12, bold=False, italic=False, color=None):
    run.font.name  = name
    run.font.size  = Pt(size)
    run.font.bold  = bold
    run.font.italic = italic
    if color:
        run.font.color.rgb = RGBColor(*color)

def body(text, space_before=0, space_after=10, first_indent=True):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    fmt = p.paragraph_format
    fmt.space_before = Pt(space_before)
    fmt.space_after  = Pt(space_after)
    if first_indent:
        fmt.first_line_indent = Pt(18)
    else:
        fmt.first_line_indent = Pt(0)
    run = p.add_run(text)
    set_font(run)
    return p

def section_head(text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    fmt = p.paragraph_format
    fmt.space_before = Pt(18)
    fmt.space_after  = Pt(8)
    fmt.first_line_indent = Pt(0)
    run = p.add_run(text)
    set_font(run, size=13, bold=True)
    return p

def field_note(text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    fmt = p.paragraph_format
    fmt.space_before = Pt(14)
    fmt.space_after  = Pt(14)
    fmt.left_indent  = Inches(0.35)
    fmt.right_indent = Inches(0.35)
    fmt.first_line_indent = Pt(0)
    label = p.add_run("Field Note:  ")
    set_font(label, size=11, bold=True, italic=True, color=(80, 80, 80))
    note = p.add_run(text)
    set_font(note, size=11, italic=True, color=(80, 80, 80))
    return p

def horizontal_rule():
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after  = Pt(6)
    pPr = p._p.get_or_add_pPr()
    pBdr = OxmlElement('w:pBdr')
    bottom = OxmlElement('w:bottom')
    bottom.set(qn('w:val'), 'single')
    bottom.set(qn('w:sz'), '6')
    bottom.set(qn('w:space'), '1')
    bottom.set(qn('w:color'), 'AAAAAA')
    pBdr.append(bottom)
    pPr.append(pBdr)
    return p

# ═════════════════════════════════════════════════════════════════════════════
#  PART HEADER  (omit for chapters 2–5; only used on the first chapter of a Part)
# ═════════════════════════════════════════════════════════════════════════════
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
fmt = p.paragraph_format
fmt.space_before = Pt(48)
fmt.space_after  = Pt(4)
fmt.first_line_indent = Pt(0)
run = p.add_run("PART I")
set_font(run, size=11, bold=True, color=(120, 120, 120))

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
fmt = p.paragraph_format
fmt.space_before = Pt(0)
fmt.space_after  = Pt(4)
fmt.first_line_indent = Pt(0)
run = p.add_run("The Uncontrolled Estate")
set_font(run, size=16, bold=True)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
fmt = p.paragraph_format
fmt.space_before = Pt(0)
fmt.space_after  = Pt(64)
fmt.first_line_indent = Pt(0)
run = p.add_run("Why Telecom \u201cWorks\u201d But Isn\u2019t Governed")
set_font(run, size=11, italic=True, color=(100, 100, 100))

# ═════════════════════════════════════════════════════════════════════════════
#  CHAPTER TITLE BLOCK
# ═════════════════════════════════════════════════════════════════════════════
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.LEFT
fmt = p.paragraph_format
fmt.space_before = Pt(0)
fmt.space_after  = Pt(6)
fmt.first_line_indent = Pt(0)
run = p.add_run("Chapter 1")
set_font(run, size=11, bold=True, color=(120, 120, 120))

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.LEFT
fmt = p.paragraph_format
fmt.space_before = Pt(0)
fmt.space_after  = Pt(36)
fmt.first_line_indent = Pt(0)
run = p.add_run("The Infrastructure No One Owns")
set_font(run, size=24, bold=True)

# ═════════════════════════════════════════════════════════════════════════════
#  CHAPTER BODY  — replace everything below this line for each new chapter
# ═════════════════════════════════════════════════════════════════════════════

body(
    "Ask the CIO of a mid-sized enterprise who owns the company\u2019s telecom infrastructure. "
    "The answer will come quickly and with confidence. Someone will be named \u2014 a director of "
    "networking, perhaps, or an IT operations manager. There will be a reference to a vendor "
    "relationship, a contract renewal cycle, or the name of the team that handles the billing. "
    "The answer will feel complete.",
    first_indent=False
)

body(
    "Ask that same CIO to produce a current inventory of all active circuits, their contract "
    "expiration dates, their monthly cost by location, the carriers providing redundant paths, "
    "and the last time each was validated against the architectural standard it was procured to meet. "
    "The confidence will recede. The answer, if one comes at all, will take days to assemble \u2014 "
    "drawn from spreadsheets, carrier portals, accounts payable reports, and the institutional "
    "memory of whoever has been in the role the longest."
)

body(
    "This is not a failure of intelligence or effort. It is a structural condition. Telecom "
    "infrastructure, in most enterprises, is not owned in any meaningful operational sense. "
    "It is administered. Invoices are paid. Circuits are provisioned when locations open. "
    "Tickets are submitted when something breaks. Contracts are renewed, often automatically, "
    "when someone remembers to look. The infrastructure functions. But no one governs it."
)

body(
    "That distinction \u2014 between infrastructure that functions and infrastructure that is governed "
    "\u2014 is the premise of this book."
)

section_head("The Paradox of Working Infrastructure")

body(
    "Modern enterprise networks are genuinely impressive. They connect hundreds or thousands of "
    "locations across carriers, technologies, and geographies. They survive failures, absorb "
    "traffic growth, and support applications that the enterprise depends on for its daily "
    "operations. By any surface measure, the infrastructure works.",
    first_indent=False
)

body(
    "The paradox is that working infrastructure produces its own justification. When connectivity "
    "is present, the pressure to examine it closely diminishes. Leaders move on to problems that "
    "demand attention \u2014 security incidents, application performance, cloud migration, digital "
    "transformation. Telecom recedes into the background. It becomes, in the language of IT "
    "operations, a known quantity."
)

body(
    "But working is not the same as governed. A circuit can carry traffic reliably for years while "
    "sitting on an expired contract at a rate three times what a renewal would cost. A redundant "
    "path can appear on a diagram while routing, in practice, over the same physical segment as the "
    "primary. A location can hold four active services from three carriers when only two are needed "
    "and only one was intentional. The infrastructure works. The estate, as a governed whole, does not."
)

body(
    "This is the hidden condition that most enterprises carry without realizing it. Connectivity "
    "is present. Governance is absent. And because the two are rarely examined together, the gap "
    "between them grows silently for years."
)

section_head("How an Estate Forms Without a Plan")

body(
    "No enterprise sets out to build an ungoverned telecom estate. The condition forms gradually, "
    "through decisions that were each individually reasonable at the time they were made.",
    first_indent=False
)

body(
    "A new office opens and a carrier is selected based on availability in that market. An "
    "acquisition brings with it a different carrier and a different billing structure. A legacy "
    "MPLS circuit is left in place because migration carries risk and the application it supports "
    "is not yet ready to move. A broadband connection is added as a backup, then becomes the "
    "primary when the MPLS renewal comes in higher than expected. A second broadband provider is "
    "added for redundancy, managed by a regional IT team that had budget authority and carrier "
    "relationships the central team did not."
)

body(
    "Each of these decisions made sense within its own context. Taken together, they produce an "
    "estate that no single team designed, no single system fully represents, and no single person "
    "can accurately describe from memory. The estate is not chaotic. It is organic. And organic "
    "systems, in the absence of governance, drift."
)

body(
    "Drift is the operative concept. Architecture drifts from its stated standards. Financial "
    "commitments drift from current needs. Lifecycle positions drift from what contracts and "
    "service records actually reflect. The estate continues to function while drifting, which "
    "is precisely what makes the drift so difficult to detect and so costly to reverse."
)

field_note(
    "A multinational retailer undergoing a network modernization program discovered, during the "
    "assessment phase, that it was paying for 34 circuits at locations that had been closed over "
    "the preceding three years. The circuits had never been disconnected because no formal "
    "process existed to trigger a disconnect order when a location was decommissioned. The "
    "discovery was not made by a telecom team. It was made by a real estate reconciliation "
    "exercise that surfaced a mismatch between active billing addresses and the current property "
    "portfolio. The annual cost of those 34 circuits exceeded $600,000."
)

section_head("What \u201cNo One Owns\u201d Actually Means")

body(
    "Ownership, in an operational context, means something specific. It means that a defined "
    "function has authority over a domain, accountability for its condition, and the visibility "
    "required to exercise both. Ownership is not the same as stewardship, which implies care "
    "without authority. It is not the same as management, which implies execution without "
    "strategic accountability. Ownership means that someone is responsible for the estate "
    "being in the condition it should be in \u2014 and has the standing to act when it is not.",
    first_indent=False
)

body(
    "By this definition, most enterprise telecom estates are unowned. There are typically people "
    "who manage carrier relationships. There are teams that handle billing exceptions and dispute "
    "resolution. There are network engineers who provision circuits and monitor performance. "
    "There may be a TEM platform that aggregates invoices and tracks spending. There may be an "
    "SD-WAN deployment that has introduced a layer of abstraction over the underlying carriers. "
    "All of these functions exist. None of them constitutes ownership in the operational sense."
)

body(
    "The carrier relationship manager does not own the architecture. The billing team does not "
    "own the lifecycle. The network engineer does not own the financial posture of the estate. "
    "The TEM platform surfaces data but does not make decisions. The SD-WAN overlay manages "
    "traffic but does not govern the contracts beneath it. Each function operates within its "
    "defined scope. No function holds the whole."
)

body(
    "This fragmentation is not the result of negligence. It is the natural outcome of how "
    "telecom responsibilities have historically been distributed across IT organizations. "
    "Procurement lives in one place. Operations lives in another. Finance manages the invoices. "
    "Engineering manages the infrastructure. The result is a set of functions that each perform "
    "competently within their boundaries while the space between those boundaries \u2014 the "
    "strategic whole \u2014 remains ungoverned."
)

section_head("The Hidden Inventory Problem")

body(
    "One of the most consistent symptoms of an ungoverned estate is the inventory gap: the "
    "difference between what the enterprise believes it has and what it actually has. This gap "
    "is almost universally larger than leadership expects.",
    first_indent=False
)

body(
    "Carrier records are authoritative for billing but are not organized for enterprise governance. "
    "They represent the carrier\u2019s view of the relationship \u2014 account numbers, service "
    "identifiers, billing addresses \u2014 rather than the enterprise\u2019s architectural view "
    "of its own estate. Translating between the two requires manual reconciliation that most "
    "organizations perform infrequently, if at all."
)

body(
    "Internal records, where they exist, are typically maintained by teams that update them "
    "reactively. A circuit is added when it is provisioned. It is rarely removed when it is "
    "decommissioned, if a decommission process exists at all. Technologies evolve faster than "
    "documentation. Mergers and acquisitions introduce assets that are never formally inventoried. "
    "The result is a record of the estate that is partially accurate, unevenly maintained, and "
    "insufficiently detailed for governance purposes."
)

body(
    "This is not a database problem. It is a governance problem. The inventory gap exists "
    "not because enterprises lack the tools to maintain accurate records, but because no "
    "governing function has claimed responsibility for the accuracy of those records as an "
    "operational requirement. When ownership is absent, accuracy becomes optional."
)

section_head("The Cost of the Condition")

body(
    "The financial cost of an ungoverned telecom estate is substantial and largely invisible. "
    "Enterprises routinely discover, during structured assessments, that between fifteen and "
    "thirty percent of their telecom spending falls into categories that would not survive "
    "scrutiny under a governed model: services billed for locations that no longer operate, "
    "circuits on auto-renewed contracts at rates significantly above market, redundant services "
    "that were never intentional, and capabilities retained long after the applications they "
    "supported were retired.",
    first_indent=False
)

body(
    "The operational cost is less visible but equally significant. Without a governed lifecycle "
    "process, renewal events arrive without preparation. Engineering teams manage contracts "
    "reactively, negotiating from weak positions with compressed timelines. Strategic decisions "
    "\u2014 about carrier consolidation, technology migration, architectural standardization "
    "\u2014 are deferred because the estate is not well enough understood to act on with confidence."
)

body(
    "The strategic cost is the hardest to quantify and the most consequential. An ungoverned "
    "telecom estate creates dependencies that are not visible until they become failures. It "
    "produces architectural drift that complicates every subsequent initiative. It leaves the "
    "enterprise in a reactive posture relative to its carriers, dependent on vendor incentives "
    "rather than internal strategy to drive decisions. The enterprise that does not govern its "
    "telecom estate does not simply pay more than it should. It loses the capacity to make "
    "clear-eyed decisions about its own infrastructure."
)

section_head("Ownership as Accountability, Not Administration")

body(
    "The solution is not more administration. Most enterprises that struggle with telecom "
    "governance do not lack administrators. They lack a governing function \u2014 a defined "
    "layer of the organization that holds authority over the estate as a whole and is accountable "
    "for its condition.",
    first_indent=False
)

body(
    "This distinction matters because the reflex response to ungoverned infrastructure is "
    "typically to add tools, processes, or headcount within existing functional silos. "
    "A better TEM platform is deployed. An ITSM workflow is built around circuit provisioning. "
    "A network operations center is stood up to manage performance monitoring. Each of these "
    "additions improves a specific function without changing the structural condition. The "
    "estate remains ungoverned because no function has been chartered to govern it."
)

body(
    "Governance, in the sense this book develops, is a deliberate operating model. It is the "
    "layer of the organization \u2014 the Enterprise Control Plane \u2014 that enforces "
    "architectural standards, maintains financial discipline, orchestrates the lifecycle of "
    "every service in the estate, and provides leadership with the structured signals required "
    "to make decisions. It is not a tool. It is not a vendor relationship. It is not a "
    "department name on an org chart. It is a function that either exists or does not \u2014 "
    "and whose absence is felt in the ways described throughout this chapter."
)

body(
    "Building that function is the work this book describes. But before an organization can "
    "build what it needs, it must understand precisely what it is missing. The chapters that "
    "follow develop that understanding in detail: what happens when connectivity operates "
    "without governance, what fragmentation costs in real terms, why the tools most commonly "
    "deployed to manage telecom do not constitute governance, and what the Enterprise Control "
    "Plane is designed to provide."
)

body(
    "The starting point is a clear-eyed recognition of the present condition. The infrastructure "
    "works. That is not the same as saying it is governed. For most enterprises, it is not."
)

# ─── Chapter-end rule ─────────────────────────────────────────────────────────
doc.add_paragraph()
horizontal_rule()
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
fmt = p.paragraph_format
fmt.space_before = Pt(8)
fmt.space_after  = Pt(0)
fmt.first_line_indent = Pt(0)
run = p.add_run("\u2022  \u2022  \u2022")
set_font(run, size=10, color=(150, 150, 150))

# ═════════════════════════════════════════════════════════════════════════════
#  SAVE — update filename for each chapter
# ═════════════════════════════════════════════════════════════════════════════
output_path = r"c:\projects\personal\telecom_book\Chapter_01_The_Infrastructure_No_One_Owns.docx"
doc.save(output_path)
print(f"Saved: {output_path}")
