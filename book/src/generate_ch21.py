"""
Chapter 21 generator — formatting matched exactly to Chapter 1.
Chapter 21 is the SIXTH chapter of Part IV — NO Part header block.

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

# ── Chapter label + title ─────────────────────────────────────────────────────

para(doc, "Chapter 21",
     font_size_emu=139700, bold=True, color=(0x78, 0x78, 0x78),
     align=WD_ALIGN_PARAGRAPH.LEFT,
     space_before=0, space_after=76200, first_line_indent=0)

para(doc, "The Executive Dashboard",
     font_size_emu=304800, bold=True,
     align=WD_ALIGN_PARAGRAPH.LEFT,
     space_before=0, space_after=457200, first_line_indent=0)

# ── Opening ───────────────────────────────────────────────────────────────────

body(doc, "The governance cadence defines when the Enterprise Control Plane\u2019s instruments are read. The executive dashboard defines what is visible when they are. It is the instrument through which the enterprise\u2019s governing leadership maintains current, structured awareness of the telecom estate\u2019s condition \u2014 not as an operational status board, not as a data repository, but as a decision surface: a curated, maintained view of the estate\u2019s governance posture that surfaces what the executive needs to know, organized around the decisions the governance program requires them to make.", first=True)

body(doc, "The distinction between a decision surface and a data surface matters more than it may initially appear. Most enterprise software produces data surfaces: dashboards that aggregate signals from operational systems and present them for interpretation. Network monitoring systems surface circuit performance data. TEM platforms surface invoice data. Carrier portals surface service data. Each of these produces information that is real, relevant, and useful within its operational context. None of them produces an executive governance dashboard, because none of them is designed around the governance decisions the executive must make. They are designed around the operational activities they support.")

body(doc, "The executive dashboard of the Enterprise Control Plane is designed around a different question: what does the executive need to see, at what interval, organized in what way, to fulfill their governance accountability? That question produces a fundamentally different instrument than the operational dashboard, even when both draw on the same underlying data. The operational dashboard asks what is happening. The executive governance dashboard asks what requires a decision, what requires awareness, and what the governance program\u2019s current posture indicates about the estate it governs.")

# ── Section 1 ─────────────────────────────────────────────────────────────────

section_heading(doc, "Why Dashboards Fail")

body(doc, "The most common reason executive dashboards fail is that they were designed to be comprehensive rather than decisive. The impulse is understandable: if the dashboard will be the executive\u2019s window into the estate\u2019s condition, it should show as much of the estate as possible. The result is typically an instrument that presents far more information than any executive can absorb in a governance session and that requires significant interpretation before any decision can be drawn from it.", first=True)

body(doc, "A dashboard designed to be comprehensive puts the work of analysis on the executive. They receive raw metrics \u2014 circuit counts, invoice totals, performance percentages \u2014 and are expected to form a governance view from them in real time. This is not the appropriate design for an instrument meant to enable governance decisions. The executive\u2019s role in a governance session is to receive analyzed findings, assess their significance, and make decisions. It is not to extract findings from raw data. That work belongs to the governance team, and the dashboard should reflect it: it should surface findings, not data.")

body(doc, "The second common failure is temporal confusion. A dashboard that presents current operational metrics alongside historical trend data alongside forward-looking exposure metrics creates an instrument that reads differently depending on which dimension the reader is interpreting. Governance signals operate at different time horizons \u2014 operational signals are current, financial signals are monthly, lifecycle signals are forward-looking, risk posture is cumulative. A dashboard that treats these signals as a single undifferentiated plane of information obscures the temporal structure that makes each signal meaningful in its governance context. The executive reviewing a combined panel cannot readily determine whether the metric they are reading reflects last week\u2019s operational reality or last quarter\u2019s financial posture, and the confusion compounds when the two readings point in different directions.")

body(doc, "The third failure is ownership ambiguity. Dashboards without a defined owner degrade. The metrics they present become stale. The findings they surface are not refreshed at the cadence the instrument requires. The executive arrives at the quarterly governance review to find that the panels present data that has not been updated since the previous session. An executive dashboard that is not actively maintained is not a governance instrument. It is a historical record displayed on a screen. The instrument requires the same governance discipline as the program it represents \u2014 defined ownership, defined update intervals, and a defined consequence when currency lapses.")

field_note(doc, "A logistics enterprise had invested substantially in a telecom governance platform that included an executive dashboard capability. The dashboard was populated at implementation with metrics from the carrier management and TEM functions and was displayed prominently at the program\u2019s inaugural governance review. Over the following six months, the dashboard\u2019s data was not updated because no one had been designated as its owner. The financial governance panel continued to display billing exception data from the initial inventory. The lifecycle panel displayed renewal windows that had since closed \u2014 some renewed, some decommissioned, none removed from the display. By the time the program\u2019s first annual review arrived, the executive\u2019s primary governance instrument contained information that was between four and nine months old. The session opened with a forty-minute reconstruction of the dashboard\u2019s current-state accuracy before any substantive governance finding could be addressed. Designating ownership and establishing a defined update cadence \u2014 tied explicitly to the operational governance team\u2019s weekly and monthly outputs \u2014 resolved the problem in the program\u2019s second year.")

# ── Section 2 ─────────────────────────────────────────────────────────────────

section_heading(doc, "The Structure of the Executive Dashboard")

body(doc, "The executive dashboard of the Enterprise Control Plane is organized around four governance domains, each corresponding to one of the signal layers the control plane maintains. These four domains \u2014 operational posture, financial governance, lifecycle exposure, and risk register \u2014 represent the complete governance view of the estate. Together, they answer the governing questions that no single operational system is designed to address: What is the estate\u2019s current operational condition? What is its financial posture? What decisions are approaching on the horizon? What risks require executive awareness or authorization?", first=True)

body(doc, "Each domain has its own temporal logic. The operational posture panel reflects the current period \u2014 the preceding week\u2019s or month\u2019s operational signals, consolidated into a governance view. The financial governance panel reflects the current month and the trailing trend \u2014 the invoice reconciliation outputs, the above-market spend posture, the cost trajectory against benchmark. The lifecycle exposure panel is forward-looking \u2014 the renewal window horizon, the decommission pipeline, the architectural commitments that will require decisions in the periods ahead. The risk register panel is cumulative \u2014 the active risk items, their trend direction, and their escalation status. Presenting these domains as distinct panels, each labeled with its reporting period, preserves the temporal structure that makes each signal interpretable in its governance context.")

body(doc, "The structure also reflects the three levels at which the governance program\u2019s audience reads the same instrument. The governance team reads it at the working level: the specific circuit that triggered a performance flag, the specific invoice exception whose resolution is pending, the specific renewal window that has entered the active phase. The operational governance lead reads it at the program level: the pattern of findings across the operational period, the financial governance posture\u2019s movement against prior periods, the lifecycle pipeline\u2019s aggregate exposure. The executive reads it at the accountability level: the findings that require their decision, the trends that require their awareness, the posture of the estate relative to its governance standards.")

body(doc, "The dashboard should serve all three readings without requiring three separate instruments. The mechanism is layering: the executive-facing view presents the consolidated governance posture for each domain, with the ability to access the underlying detail the governance team maintains. The executive does not need to review that detail routinely \u2014 but it should be present and accessible, so that when an executive-level question requires depth, it can be answered within the instrument rather than requiring a separate inquiry that postpones the governance decision it was meant to inform.")

# ── Section 3 ─────────────────────────────────────────────────────────────────

section_heading(doc, "Operational and Financial Posture")

body(doc, "The operational posture panel presents the governance view of the estate\u2019s current operational condition. It is not a replication of the network monitoring system\u2019s performance data. It is a governance interpretation of that data: the performance record, consolidated to the governance level, that surfaces the findings the executive needs to hold the carrier relationship accountable and the governance program informed. The distinction between a monitoring view and a governance view is not cosmetic. The monitoring view surfaces what happened. The governance view surfaces what it means for the governance program\u2019s accountability obligations.", first=True)

body(doc, "The executive governance view of operational posture answers three questions. First, is the estate performing within contractual standards? This is a binary governance finding \u2014 not the raw availability percentage, but its interpretation against the SLA standard and the carrier\u2019s obligation. A circuit at 99.3% availability is either above or below its contractual threshold, and the governance view surfaces the governance conclusion rather than the metric that requires the executive to draw it. Second, where are the exceptions? The operational posture panel surfaces the circuits, locations, or carrier relationships where performance has crossed a governance threshold \u2014 the service-level breach that requires a carrier notification, the performance pattern that warrants a formal review, the incident history that has entered the range requiring executive awareness. The panel does not surface every circuit\u2019s performance history. It surfaces the governance-class exceptions. Third, what is in remediation? The operational posture panel shows the status of open remediation items \u2014 the carrier escalations, the service restoration timelines, the pending SLA credits \u2014 that represent the operational governance team\u2019s active intervention in the estate\u2019s condition.")

body(doc, "The financial governance panel presents the estate\u2019s financial posture as a governance view rather than a financial report. The invoice reconciliation function produces detailed output \u2014 exception logs, credit requests, payment authorizations. The financial governance panel translates that output into the executive\u2019s governance picture: the current month\u2019s billing exception rate, the aggregate above-market spend identified in the active portfolio, the financial governance findings in active remediation, and the cost trajectory against the benchmark established by the program\u2019s market analysis.")

body(doc, "The most consequential metric on the financial governance panel is not a current-period figure. It is the cumulative above-market spend finding \u2014 the aggregate of the financial governance program\u2019s assessment of the gap between what the enterprise is paying and what the market benchmark indicates it should be paying, across the active portfolio and the relevant time horizon. This figure contextualizes the financial governance program\u2019s value and frames the stakes of the governance decisions the executive is being asked to make. In enterprises where it has been calculated and maintained with discipline, it is often the single most persuasive governance accountability data the executive has access to \u2014 not because it quantifies a loss, but because it quantifies the opportunity that disciplined financial governance exists to close.")

# ── Section 4 ─────────────────────────────────────────────────────────────────

section_heading(doc, "Lifecycle Exposure and Risk Register")

body(doc, "The lifecycle exposure panel is the most forward-looking instrument in the executive dashboard. It presents the horizon of decisions the enterprise must make about its telecom estate \u2014 not the operational decisions the governance team manages in its weekly cadence, but the decisions that require executive authorization, carrier engagement, or architectural commitment. If the financial governance panel tells the executive what the estate costs, the lifecycle exposure panel tells them what decisions are coming that will determine what it costs next.", first=True)

body(doc, "The panel is organized around the renewal window horizon: the calendar of contract expiration dates that constitute the estate\u2019s lifecycle exposure over the governance planning period. This horizon is typically presented as a twelve-to-eighteen-month forward view, divided into zones that reflect the governance program\u2019s response requirements. Renewal windows within the next ninety days are in the active governance zone \u2014 they require a current assessment and a defined strategy. Renewal windows in the ninety-to-one-hundred-eighty-day range are in the preparation zone \u2014 the market analysis, architectural review, and carrier engagement that a governed renewal requires should be underway or scheduled. Renewal windows beyond one-hundred-eighty days are in the awareness zone \u2014 they are on the executive\u2019s horizon and require no immediate action, but their presence on the dashboard ensures that neither the governance team nor the executive is surprised when they advance.")

body(doc, "Alongside the renewal horizon, the lifecycle panel surfaces the decommission pipeline: the circuits, services, or carrier relationships that the governance program has identified as candidates for decommission, the organizational owners whose confirmation is required, and the lifecycle status of the decommission process. The decommission pipeline is a financial governance instrument as much as a lifecycle one. Every circuit that enters the pipeline but does not exit through an authorized decommission continues to generate spend that the governance program has already assessed as unnecessary. The pipeline makes that continuing exposure visible to the executive, creating the accountability context that the decommission process requires to proceed at the pace the financial exposure warrants.")

body(doc, "The risk register panel presents the cumulative governance view of the estate\u2019s risk posture. The risk register is maintained by the operational governance team and reflects the full range of risk categories the control plane monitors: carrier concentration risk, architectural exposure, geographic coverage gaps, contract term risk, and service continuity vulnerabilities. The executive dashboard presents the risk register at the summary level: the number of active risk items by category, the trend direction of each category since the prior reporting period, and the items that have crossed the threshold requiring executive awareness or authorization. The risk register panel\u2019s value is not in any single item it surfaces. It is in the trend it reveals. A governance program whose risk register is declining \u2014 whose active risk items are being systematically resolved and whose new-item intake is decreasing \u2014 is operating in a different posture than one whose risk register is growing. The executive reads the risk register panel not to manage individual items but to assess the governance program\u2019s effectiveness at managing the estate\u2019s risk posture as a whole.")

field_note(doc, "A financial services firm with operations across forty-two domestic locations implemented an executive governance dashboard that included a risk register summary panel. At the program\u2019s first quarterly governance review, the panel displayed thirty-one active risk items across five categories, with concentration risk \u2014 a single carrier providing primary connectivity at twenty-six of the forty-two locations \u2014 representing the most significant category. Over the following four quarters, the governance program systematically addressed the concentration exposure through a structured carrier diversification initiative authorized at the first quarterly review. By the program\u2019s first annual governance review, the active risk register had been reduced to fourteen items, concentration risk had been resolved at eleven locations, and the risk register trend line showed declining item counts across all five categories. The executive received a governance view of the program\u2019s risk management effectiveness that no operational report had ever produced \u2014 not because the operational reports lacked the underlying data, but because no prior instrument had organized that data around the governance accountability question the executive was equipped to answer.")

# ── Section 5 ─────────────────────────────────────────────────────────────────

section_heading(doc, "Dashboard Discipline")

body(doc, "An executive governance dashboard that is not maintained is not a governance instrument. It is a historical record that happens to be displayed on a screen. The discipline of dashboard maintenance is the same discipline that defines the governance cadence: defined ownership, defined intervals, and defined outputs that are produced on schedule regardless of whether any given period surfaces a finding that warrants executive escalation.", first=True)

body(doc, "The dashboard is owned by the operational governance lead. This is not a shared responsibility or a collective output. The operational governance lead is accountable for ensuring that the dashboard reflects the governance program\u2019s current posture at every reporting interval. The mechanisms for fulfilling that accountability are the weekly and monthly outputs that the operational cadence produces: the weekly operational working review updates the operational posture panel, the monthly financial summary updates the financial governance panel, and the monthly lifecycle calendar review updates the lifecycle exposure panel. The risk register panel is updated on a defined schedule \u2014 typically monthly, with real-time updates for items that cross an escalation threshold requiring out-of-cycle executive notification. The cadence and the dashboard are not separate disciplines. They are the same discipline expressed in two forms: one as a schedule of governance activities, the other as the instrument that reflects what those activities produce.")

body(doc, "Dashboard discipline also requires currency marking: the explicit notation on each panel of the date through which its data is current. An executive reviewing the financial governance panel should see not only the findings it presents but the reporting period those findings reflect. A panel labeled with its currency date tells the executive both what the panel shows and how to interpret its relationship to the current governance session. A panel without a date tells the executive nothing about whether the findings it presents are current, historical, or somewhere in between. Currency marking is not a formality. It is the metadata that makes the instrument interpretable \u2014 and its absence is a reliable indicator that the dashboard\u2019s ownership discipline has not been established.")

body(doc, "The executive dashboard should also maintain a version history for its governance thresholds and metrics definitions. When the governance program updates a metric \u2014 revises its market benchmark, adjusts a carrier concentration threshold, changes the criteria that define an operational posture exception \u2014 the dashboard should reflect that the metric has changed, not merely that the number is different from the prior period. A risk register that shows fewer active items than the prior period is a positive governance signal if the reduction reflects genuine risk resolution, and a misleading one if it reflects a threshold adjustment that reclassified existing items. The version history makes the distinction visible and ensures that the executive can assess trend data accurately across periods in which the governance program\u2019s own standards have evolved.")

# ── Section 6 ─────────────────────────────────────────────────────────────────

section_heading(doc, "The Dashboard and the Discipline It Reflects")

body(doc, "The executive dashboard is not what makes the Enterprise Control Plane function. The control plane functions because the governance program maintains its instruments, the operational cadence produces its outputs, the executive accountability structure holds its reviews, and the governance disciplines operate continuously. The dashboard makes all of that visible. It is the surface through which the work the program performs becomes legible to the leadership that holds accountability for the estate.", first=True)

body(doc, "This distinction matters because organizations sometimes invest in dashboard design as a substitute for governance discipline rather than as an expression of it. A well-designed dashboard populated with stale data is not a governance instrument. A basic dashboard populated with current, accurate governance findings is. The discipline precedes the instrument. The instrument makes the discipline visible. An organization that attempts to establish governance credibility through dashboard sophistication before it has established the operational cadence that the dashboard requires to remain current will find that it has built a compelling display of a program that does not yet function as designed.")

body(doc, "What the dashboard does is transform the governance program\u2019s accumulated work into the structure an executive needs to govern. The weekly operational reviews, the monthly financial reconciliations, the lifecycle calendar maintenance, the risk register updates \u2014 these activities produce the governance data that the executive accountability role requires. Without a dashboard, that data lives in working documents, operational logs, and team-maintained registers that a busy executive cannot readily synthesize into a governance view. The dashboard synthesizes it. It does not generate it. The governance program generates it. The dashboard makes it accessible to the people who are accountable for acting on it.")

body(doc, "The executive who looks at a well-maintained governance dashboard sees more than operational metrics. They see evidence of a governance program operating at the level its charter requires: instruments that are current, findings that are organized, risks that are tracked, and decisions surfaced at the format and altitude the executive can act on. That evidence is itself a governance output. It communicates not only what the estate\u2019s condition is but that the governance program is functioning as designed \u2014 that the discipline the Enterprise Control Plane represents is alive in the organization rather than documented in a charter that no one has read since the program\u2019s launch.")

body(doc, "The executive dashboard is the final chapter of Part IV because it is the culminating instrument of the Enterprise Control Plane \u2014 the place where everything the control plane\u2019s disciplines produce becomes visible to the leadership that governs the estate. The governance cadence defines the rhythm. The executive accountability structure defines the authority. The signal layers define the inputs. The dashboard is where all of it converges into a single, maintained, decision-ready view of an enterprise that governs its telecom estate as a discipline rather than managing it as a reactive obligation. The chapters that follow address how organizations reach that state and what the path from an ungoverned estate to a functioning control plane looks like in practice.")

# ── Divider ───────────────────────────────────────────────────────────────────

divider(doc)

# ── Save ──────────────────────────────────────────────────────────────────────

doc.save("c:/projects/personal/telecom_book/Chapter_21_The_Executive_Dashboard.docx")
print("Saved successfully.")
