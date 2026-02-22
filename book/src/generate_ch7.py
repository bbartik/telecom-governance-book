"""
Chapter 7 generator — formatting matched exactly to Chapter 1/2 spec.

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

Note: Chapter 7 is NOT the first chapter of Part II — no PART header block.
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
    """12pt justified body paragraph. first=True \u2192 no first-line indent."""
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
    # "Field Note:  " \u2014 bold italic
    r1 = p.add_run("Field Note:  ")
    r1.font.name   = "Garamond"
    r1.font.size   = Emu(139700)
    r1.font.bold   = True
    r1.font.italic = True
    r1.font.color.rgb = RGBColor(0x50, 0x50, 0x50)
    # body text \u2014 italic only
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

para(doc, "Chapter 7",
     font_size_emu=139700, bold=True, color=(0x78, 0x78, 0x78),
     align=WD_ALIGN_PARAGRAPH.LEFT,
     space_before=0, space_after=76200, first_line_indent=0)

para(doc, "Why Circuits Are Not Commodities",
     font_size_emu=304800, bold=True,
     align=WD_ALIGN_PARAGRAPH.LEFT,
     space_before=0, space_after=457200, first_line_indent=0)

# ── Opening ───────────────────────────────────────────────────────────────────

body(doc, "Every circuit on the enterprise network was purchased for a reason. That reason was recorded somewhere \u2014 a project request, a work order, a vendor proposal \u2014 and then, in most cases, filed away. The circuit was provisioned, the location went live, and the network team moved on to the next request. The circuit became part of the estate. It was monitored, billed, and renewed. What it was not, in most enterprises, was governed.", first=True)

body(doc, "The purchasing transaction that produced the circuit reinforces a particular mental model: the enterprise had a bandwidth requirement, the market offered carriers willing to fulfill it, and the team selected among them on price and lead time. This resembles a commodity purchase. It produces a commodity expectation \u2014 that circuits are units of capacity, interchangeable within a specification, managed most effectively by minimizing cost and maximizing uptime.")

body(doc, "That expectation is wrong, and its wrongness compounds over time. A circuit is not a unit of bandwidth. It is a service with a specific technology type, a carrier-specific delivery model, a physical path with distinct failure characteristics, a contractual structure that defines the financial relationship for its full term, and a lifecycle that will evolve in ways the original purchase decision does not anticipate. Managing circuits as commodities treats all of these dimensions as irrelevant once the circuit is provisioned. Managing them as governed assets means maintaining structured knowledge of all of them, and applying that knowledge at every decision point the circuit presents.")

body(doc, "This chapter establishes why circuits are not commodities and what the governance implications of that distinction are. It is a foundation chapter. The argument here underpins the signal layers and governance disciplines developed in the chapters that follow \u2014 because none of those layers can function correctly if the underlying estate is understood as undifferentiated infrastructure rather than a portfolio of distinct, managed assets.")

# ── Section 1 ─────────────────────────────────────────────────────────────────

section_heading(doc, "The Specification Is Not the Service")

body(doc, "A bandwidth specification describes a capacity figure. It does not describe the service that delivers it. Two circuits provisioned to the same location with identical bandwidth specifications \u2014 ordered from different carriers, delivered over different technology types \u2014 can differ in latency profile, resilience characteristics, contention behavior under load, and performance for specific traffic types. The specification says nothing about any of these dimensions. The service embodies all of them.", first=True)

body(doc, "This distinction matters because enterprises routinely make sourcing decisions on specification and price without accounting for the service differences that follow. A circuit delivered over a hybrid fiber-coaxial access network and a circuit delivered over dedicated fiber to the building share a bandwidth figure on their respective order forms. They do not share the same last-mile contention characteristics, the same latency floor, or the same resilience profile when the access plant experiences degradation. For a location running latency-tolerant file transfer traffic, the difference may be invisible. For a location running real-time collaboration, unified communications, or cloud-connected manufacturing systems, the difference is material.")

body(doc, "The service-level agreement attached to a circuit is also not the service. The SLA defines a carrier\u2019s commercial obligations when performance falls below a threshold: how quickly they must respond, what credits accrue, and what remediation processes apply. It does not define the carrier\u2019s network architecture, their infrastructure investment in a given market, their peering relationships, or their operational capacity to deliver consistent performance under variable load conditions. An enterprise that evaluates circuits on SLA terms without understanding the network they describe is evaluating the warranty, not the product.")

body(doc, "Carrier network architecture is the dimension that most consistently separates the specification from the service. A carrier\u2019s backbone design, the density of their regional infrastructure, and the quality of their peering arrangements with other networks determine how traffic performs across their platform \u2014 not just whether it reaches its destination, but how reliably and with what latency profile it does so for the specific workloads the enterprise runs. These characteristics vary materially among carriers serving the same markets, and they are not visible in the bandwidth specification or the SLA document.")

# ── Section 2 ─────────────────────────────────────────────────────────────────

section_heading(doc, "Access Technology and Its Implications")

body(doc, "The technology that delivers a circuit to a location is one of its most consequential attributes \u2014 and one of the least consistently tracked in enterprise circuit inventories. Dedicated fiber, hybrid access networks, fixed wireless, and private MPLS overlay services are not interchangeable delivery mechanisms. Each has a distinct resilience profile, a different set of failure modes, and a different relationship between the enterprise and the entity that actually controls the last mile.", first=True)

body(doc, "Dedicated fiber delivery places the access infrastructure in the carrier\u2019s own network from the point of demarcation to the carrier\u2019s facility. When that infrastructure fails, the enterprise\u2019s contractual relationship with the carrier gives it a direct path for escalation and remediation. Hybrid access networks introduce additional infrastructure layers that the carrier does not own. The circuit is billed through the carrier, but the last-mile delivery traverses shared plant that may be operated by a separate entity under a wholesale agreement. When that plant degrades \u2014 as shared infrastructure under variable load conditions does \u2014 the carrier\u2019s ability to remedy the degradation is constrained by its relationship with the entity that operates it.")

body(doc, "This last-mile dependency is among the most underappreciated sources of circuit risk in enterprise estates. An enterprise that tracks circuits by carrier name and bandwidth specification does not know how many of its circuits depend on last-mile infrastructure the carrier does not control. It does not know whether circuits at the same location are delivered over the same physical path, which would mean that a single infrastructure failure could disable what the inventory records as two separate circuits. It does not know which locations are served by shared access infrastructure with meaningfully different resilience characteristics than the carrier\u2019s branded SLA implies.")

body(doc, "The governance requirement this creates is straightforward but uncommonly met: knowing not just which carrier a circuit is billed through, but what technology delivers it, who controls the last mile, and what physical path it follows from the enterprise location to the carrier\u2019s network. This is the kind of structured circuit knowledge that a commodity management model does not maintain and that an enterprise control plane must.")

# ── Section 3 ─────────────────────────────────────────────────────────────────

section_heading(doc, "The Performance Variable")

body(doc, "Operational performance diverges from contractual specification in patterns that are not random. Carrier network architecture, regional infrastructure investment, congestion management practices, and routing decisions create performance profiles that vary in predictable ways \u2014 by carrier, by region, by traffic type, and by time of day. An enterprise that understands these patterns can govern its carrier portfolio with a level of precision that an enterprise relying on aggregate uptime figures cannot.", first=True)

body(doc, "The challenge is attribution. When users at a location report degraded application performance, the operational response is typically to investigate the circuit serving that location: check utilization, review interface errors, confirm the carrier SLA status. If the circuit is within specification, the investigation often stalls. The performance problem is real, but the measurement framework is not fine-grained enough to identify its source. The circuit is passing traffic. It is doing so in a way that degrades the application experience. The gap between those two facts is where carrier-specific performance patterns live, and it requires structured performance data at a granularity that most operational monitoring does not maintain.")

body(doc, "A well-governed estate maintains performance baselines by circuit, carrier, and location type \u2014 not just aggregate uptime but latency distributions, jitter profiles, and loss rates under normal and high-load conditions. These baselines make carrier-specific performance patterns visible over time. They allow the enterprise to identify when performance degradation at a given location is consistent with a carrier\u2019s broader pattern in a region rather than an isolated incident. They provide the structured signal that informs carrier selection decisions for future locations and carrier consolidation decisions within the existing portfolio.")

field_note(doc, "A multi-site distribution company had operated a dual-carrier wide-area network for several years. Latency-sensitive order management applications periodically experienced degradation at a cluster of locations served by one of the two carriers. The network operations team investigated each incident as an isolated event, confirmed the circuit was within SLA parameters, and closed the ticket. No pattern was identified because the team\u2019s monitoring framework aggregated performance data at the location level rather than the carrier level. A governance review eighteen months later assembled carrier-attributed performance data across the full circuit inventory and identified a consistent latency pattern at locations served by that carrier in a specific region \u2014 a pattern that correlated with routing changes the carrier had made to its regional backbone. The pattern had been present in the data throughout; it had not been visible because no one was looking at the estate as a carrier-attributed whole.")

# ── Section 4 ─────────────────────────────────────────────────────────────────

section_heading(doc, "The Financial Structure of a Circuit")

body(doc, "Circuit pricing is not a spot market. It is a negotiated structure that reflects a specific moment in time: the carrier\u2019s then-current pricing model, the enterprise\u2019s then-current volume relationship with that carrier, the term commitment the enterprise accepted, and the competitive context in which the negotiation took place. The monthly recurring charge on a circuit invoice does not tell the enterprise whether that pricing reflects current market conditions. It tells the enterprise what was agreed to at a point in the past.", first=True)

body(doc, "Market rates for telecommunications services in established markets tend to decline over time as infrastructure matures, competition evolves, and technology alternatives emerge. An enterprise on a multi-year contract does not automatically benefit from that decline. It benefits from the pricing it negotiated at signature. The gap between what the enterprise is paying and what the market would currently offer for comparable service \u2014 the above-market spread \u2014 accumulates silently until a renewal event creates the occasion to close it. In an estate without a governing function maintaining market context, that occasion may arrive too late to be useful.")

body(doc, "The commodity framing encourages a focus on initial pricing as the primary lever of financial discipline. Negotiate aggressively at procurement; monitor invoices for billing errors thereafter. This is not wrong, but it is incomplete. The financial structure of a circuit extends well beyond its initial monthly recurring charge. The term commitment defines how long the enterprise is obligated to pay at that rate regardless of what the market does. The change provisions define what it costs to modify the circuit mid-term \u2014 to upgrade bandwidth, change service type, or alter delivery terms. The early termination provisions define the financial exposure if the enterprise needs to exit the circuit before the term expires. These are financial obligations that the enterprise carries from signature to expiration, and they are not visible in a line-item invoice review.")

body(doc, "A governed approach to circuit financial management maintains awareness of the full financial structure for each circuit in the estate: its current rate relative to market benchmarks, its term position and remaining obligation, its renewal date with sufficient lead time for genuine assessment, and its exit cost if decommission becomes strategically warranted. This is not an analytical exercise performed once at procurement. It is a standing knowledge base maintained across the circuit\u2019s lifecycle and applied at every financial decision point.")

# ── Section 5 ─────────────────────────────────────────────────────────────────

section_heading(doc, "The Lifecycle Dimension")

body(doc, "A circuit provisioned to serve a specific application at a specific location carries embedded assumptions: that the application will continue at that location, that the bandwidth requirement will remain approximately stable, and that the technology delivering it will remain appropriate for its purpose. These assumptions erode over time, and in an ungoverned estate, their erosion goes undetected.", first=True)

body(doc, "Application requirements change. A location that served as a regional processing hub may be consolidated into a smaller operation; the high-bandwidth private circuit provisioned for the original workload now over-serves a significantly reduced requirement. A workforce that ran on-premises enterprise applications migrates to cloud-delivered software; the private network architecture designed to carry east-west traffic between locations now primarily carries north-south traffic destined for internet delivery points, and the architecture is no longer well-matched to the workload it serves. A location that once housed a data center is converted to office use; the redundant circuits provisioned for data center resilience now provide more protection than the location\u2019s current criticality warrants.")

body(doc, "Technology also evolves in ways that alter the value proposition of circuits provisioned on earlier technology assumptions. A circuit delivered over legacy copper infrastructure in a market where fiber build-out has since reached the same building may be eligible for a technology upgrade that improves performance while reducing cost. A private network overlay service provisioned before software-defined wide-area networking matured as a viable architecture may now be a candidate for replacement with internet-delivered overlay connectivity that reduces the cost of the underlying access circuits while maintaining or improving application performance. These are not automatic improvements. They require structured evaluation of what the current circuit provides, what alternatives are now available, and whether the application requirements justify a transition.")

body(doc, "The lifecycle question \u2014 is this circuit still the right answer for this location? \u2014 is one that a commodity management model does not systematically ask. It is triggered by operational events (failures, performance complaints) or administrative events (contract renewals) rather than by a governed review of the circuit\u2019s continuing appropriateness. A renewal event is not the same as a lifecycle review. A renewal event is a financial negotiation within an existing service framework. A lifecycle review asks whether that framework is still the right one \u2014 a question that requires a different scope, different data, and a different function to produce.")

# ── Section 6 ─────────────────────────────────────────────────────────────────

section_heading(doc, "What Governed Circuit Management Requires")

body(doc, "The governance implication of the distinctions developed in this chapter is that circuit management requires a structured knowledge layer that commodity management does not provide. An enterprise managing its circuits as governed assets maintains, for each circuit in the estate, a set of standing facts that extend well beyond the bandwidth specification and the invoice amount: the technology type and last-mile provider, the performance baseline and current operational trend, the financial posture relative to current market benchmarks, the term position and renewal timeline, the lifecycle status relative to the application it serves, and the circuit\u2019s position within the enterprise\u2019s carrier relationship portfolio.", first=True)

body(doc, "Maintaining this knowledge layer is not a periodic project. It is a standing operating discipline. Circuit inventory decays because estates change continuously: locations open and close, applications migrate, carrier relationships evolve, technology options expand. An inventory assembled for a governance review and then set aside will be materially out of date within eighteen months. The knowledge layer must be maintained as the estate moves \u2014 updated at each provisioning event, each renewal, each carrier change, and each application migration that alters the requirements a circuit serves.")

body(doc, "The Enterprise Control Plane is the organizational structure that maintains this layer. It does not manage individual circuits operationally \u2014 that is the role of the network operations function, which monitors performance, manages incidents, and executes provisioning work orders. The control plane maintains the governed context: the standing knowledge required to make structured decisions at each point in the circuit\u2019s lifecycle. It holds the market benchmarks. It tracks the renewal pipeline. It maintains the performance baselines. It owns the lifecycle assessment cadence. It is the function that ensures the question \u201cis this circuit still the right answer?\u201d is asked on a governed schedule rather than only when a failure or a contract expiration forces the issue.")

body(doc, "The chapters that follow develop the signal layers that feed this context in detail. Operational intelligence, financial governance, and lifecycle signals are each addressed as a distinct discipline \u2014 because each requires a different data infrastructure, a different analytical capability, and a different organizational function to produce. What unifies them is the premise established here: that the circuits in an enterprise estate are not undifferentiated units of capacity, and that governing them requires understanding what makes each one distinct, what it costs, how it performs, and where it stands in its lifecycle. The Enterprise Control Plane is the layer that holds that understanding and applies it. Without it, the estate is managed. With it, the estate is governed.")

# ── Divider ───────────────────────────────────────────────────────────────────

divider(doc)

# ── Save ──────────────────────────────────────────────────────────────────────

doc.save("c:/projects/personal/telecom_book/Chapter_07_Why_Circuits_Are_Not_Commodities.docx")
print("Saved successfully.")
