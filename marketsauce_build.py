#!/usr/bin/env python3
"""
MarketSauce Blueprint generator for Digital Wisdom.
Produces a comprehensive Word document covering Sections I–VI.
"""

from docx import Document
from docx.shared import Pt, RGBColor, Inches, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml.ns import qn
from docx.oxml import OxmlElement


NAVY = RGBColor(0x0F, 0x1B, 0x2D)
GOLD = RGBColor(0xB8, 0x93, 0x5A)
CHARCOAL = RGBColor(0x1A, 0x1A, 0x1A)
MUTED = RGBColor(0x6E, 0x6A, 0x63)


def shade_paragraph(paragraph, color_hex):
    """Add a background shade behind a paragraph for callouts."""
    pPr = paragraph._p.get_or_add_pPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), color_hex)
    pPr.append(shd)


def setup_doc():
    doc = Document()

    # Page setup
    for section in doc.sections:
        section.top_margin = Cm(2.0)
        section.bottom_margin = Cm(2.0)
        section.left_margin = Cm(2.0)
        section.right_margin = Cm(2.0)

    styles = doc.styles
    # Body
    n = styles['Normal']
    n.font.name = 'Calibri'
    n.font.size = Pt(11)
    n.paragraph_format.space_after = Pt(6)
    n.paragraph_format.line_spacing = 1.3

    # Title style
    title = styles['Title']
    title.font.name = 'Georgia'
    title.font.size = Pt(36)
    title.font.color.rgb = NAVY
    title.font.bold = False

    h1 = styles['Heading 1']
    h1.font.name = 'Georgia'
    h1.font.size = Pt(24)
    h1.font.color.rgb = NAVY
    h1.font.bold = False
    h1.paragraph_format.space_before = Pt(24)
    h1.paragraph_format.space_after = Pt(12)

    h2 = styles['Heading 2']
    h2.font.name = 'Georgia'
    h2.font.size = Pt(18)
    h2.font.color.rgb = NAVY
    h2.font.bold = False
    h2.paragraph_format.space_before = Pt(18)
    h2.paragraph_format.space_after = Pt(8)

    h3 = styles['Heading 3']
    h3.font.name = 'Calibri'
    h3.font.size = Pt(13)
    h3.font.color.rgb = CHARCOAL
    h3.font.bold = True
    h3.paragraph_format.space_before = Pt(12)
    h3.paragraph_format.space_after = Pt(4)

    h4 = styles['Heading 4']
    h4.font.name = 'Calibri'
    h4.font.size = Pt(11)
    h4.font.color.rgb = NAVY
    h4.font.bold = True
    h4.font.italic = False

    return doc


def add_cover(doc):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(60)
    r = p.add_run("MarketSauce® Blueprint")
    r.font.name = 'Georgia'
    r.font.size = Pt(40)
    r.font.color.rgb = NAVY

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("Digital Wisdom")
    r.font.name = 'Georgia'
    r.font.size = Pt(26)
    r.font.italic = True
    r.font.color.rgb = GOLD

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("Business first. Technology enabled. Built to last.")
    r.font.size = Pt(12)
    r.font.color.rgb = MUTED
    r.font.italic = True
    p.paragraph_format.space_after = Pt(60)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("A complete market diagnostic and creative brief — buyer psychology, customer segments, messaging architecture, social micro-content and an implementation guide for taking Digital Wisdom to market.")
    r.font.size = Pt(11)
    r.font.color.rgb = CHARCOAL
    p.paragraph_format.left_indent = Cm(2)
    p.paragraph_format.right_indent = Cm(2)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(60)
    for label, value in [
        ("Product/Service", "Business-first technology transformation consultancy"),
        ("Segment", "B2B Professional Services — Digital Transformation Advisory & Delivery"),
        ("Niche", "Mid-market and enterprise organisations preparing for, recovering from, or sustaining complex technology transformation"),
        ("Author", "Generated for Tim Clements via the MarketSauce® framework"),
    ]:
        para = doc.add_paragraph()
        para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        rl = para.add_run(label + ":  ")
        rl.font.size = Pt(10)
        rl.font.bold = True
        rl.font.color.rgb = NAVY
        rv = para.add_run(value)
        rv.font.size = Pt(10)
        rv.font.color.rgb = CHARCOAL
        para.paragraph_format.space_after = Pt(4)

    doc.add_page_break()


def H1(doc, text):
    p = doc.add_paragraph(text, style='Heading 1')
    return p


def H2(doc, text):
    p = doc.add_paragraph(text, style='Heading 2')
    return p


def H3(doc, text):
    p = doc.add_paragraph(text, style='Heading 3')
    return p


def H4(doc, text):
    p = doc.add_paragraph(text, style='Heading 4')
    return p


def P(doc, text, italic=False, bold=False, indent=False):
    p = doc.add_paragraph()
    if indent:
        p.paragraph_format.left_indent = Cm(0.6)
    r = p.add_run(text)
    r.font.italic = italic
    r.font.bold = bold
    return p


def BULLETS(doc, items, numbered=False):
    style = 'List Number' if numbered else 'List Bullet'
    for item in items:
        doc.add_paragraph(item, style=style)


def CALLOUT(doc, text):
    p = doc.add_paragraph()
    r = p.add_run(text)
    r.font.italic = True
    r.font.color.rgb = NAVY
    r.font.size = Pt(11)
    p.paragraph_format.left_indent = Cm(0.8)
    p.paragraph_format.right_indent = Cm(0.8)
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(8)
    shade_paragraph(p, 'F5F1E8')


def diary_intro(doc):
    H1(doc, "Executive Overview")
    P(doc,
      "She didn’t set out to build a different kind of consultancy. She started building Digital Wisdom because she could no longer ignore what she kept seeing in transformation after transformation. The same patterns. The same broken promises. The same boardrooms where leaders had been told their organisation was “digitally transformed” when in reality their team was exhausted, their systems were unstable and their customers were no better served than before.",
      indent=False)
    P(doc,
      "She kept meeting CIOs and COOs and CDOs who had done everything right — signed the contract, paid the integrator, attended the steering meetings — and still ended up holding the bag when something went wrong. She watched programmes get launched on the strength of slide decks and end on the strength of apologies. She watched vendor partnerships designed to look like partnership but built to feel like dependency. She watched go-lives followed by silence.")
    P(doc,
      "She believed there was a better way. A way that started with the business, not the software. A way that made organisations stronger after a project than they were before. A way that treated clarity, structure and heart as the actual price of admission to a transformation engagement — not as a marketing line.")
    P(doc,
      "This blueprint maps the market that has been waiting for that better way. Who they are. What they’re carrying. What they fear. What they’ve already tried. What language will reach them. What messages will land. What offers will move them. And how Digital Wisdom can be positioned, packaged and promoted to find them — and serve them — at scale.")
    CALLOUT(doc,
      "Read this as a Blueprint Diary. The voice is deliberately reflective and 3rd-person. The intent is to make the buyer visible — so visible that every campaign, every page, every conversation can be aimed at a real human being instead of a job title.")


# =========================================================================
#                       SECTION I — MASTER BUYER'S BRIEF
# =========================================================================

def section_one(doc):
    doc.add_page_break()
    H1(doc, "Section I — Master Buyer’s Brief")
    P(doc, "Before anything is sold, the buyer must be understood. This section maps the human on the other side of the proposal — where they sit, what they carry, what they say out loud and what they whisper to themselves at 11pm when the inbox finally stops moving.", italic=True)

    H2(doc, "Market Analysis")

    H3(doc, "Geographic")
    P(doc,
      "The primary market sits across the United Kingdom and Ireland, with significant secondary reach into Western Europe (Netherlands, Germany, Nordics) and select North American hubs (New York, Boston, Toronto) where UK-headquartered organisations have operating arms. Digital Wisdom’s buyers are clustered in London, Manchester, Bristol, Edinburgh, Dublin and the Thames Valley corridor — but the work is delivered hybrid, and many engagements include multinational rollouts.")

    H3(doc, "Demographic — Decision Makers and Buying Committee")
    BULLETS(doc, [
      "Chief Information Officer (CIO), Chief Technology Officer (CTO), Chief Digital Officer (CDO) — typically 40–58, with 15+ years of enterprise IT or transformation experience.",
      "Chief Operating Officer (COO), Chief Financial Officer (CFO) — fund the programme and own the outcome at board level.",
      "Transformation Director / Programme Director / Director of Change — accountable for delivery and recovery.",
      "Director of CRM / Head of Data / Head of Digital — operationally close to the platforms and the pain.",
      "Executive Sponsor at CEO or Board level — needs assurance that money is being spent well.",
      "Industries: financial services, professional services, membership bodies and Royal Colleges, real-estate technology, design and creative services, charities and non-profits, education, mid-market manufacturing and B2B software companies.",
      "Company size: typically 200 to 5,000 employees, revenue £20m to £500m+. Public sector and large enterprise engagements happen via Advisory and Diagnostic routes."
    ])

    H3(doc, "Psychographic — How They Think")
    P(doc,
      "These are pragmatists who have learned the hard way that confidence in a vendor’s deck is not the same as confidence in an outcome. They prefer rigour to charisma, structure to bravado, and clarity to certainty. They are quietly cynical about consulting buzzwords. They are deeply protective of their teams and their reputations. They want to be challenged but not patronised. They want partners who will tell them what they don’t want to hear in private so they don’t have to discover it in front of the board. They believe in technology, but they believe in their people more.")

    H3(doc, "Behavioural — Needs, Wants, Desires, Behaviours, Pain Points")
    BULLETS(doc, [
      "NEEDS: independent assessment, structured delivery, post-go-live ownership, faster decisions with less re-work.",
      "WANTS: a partner who lasts as long as the relationship needs to last — and not a day longer.",
      "DESIRES: to be the person who finally got transformation right at this organisation.",
      "BEHAVIOURS: shortlist via reputation and referral; long discovery cycles; multiple stakeholders; heavy procurement diligence; preference for fixed-scope or phase-based engagements.",
      "PAIN POINTS: vendor lock-in, missed milestones, support that disappears at go-live, paying a premium for generic advice, having to chase progress, being asked to make irreversible decisions with reversible information."
    ])

    # ---------------------- Goals ----------------------
    H2(doc, "Goals")
    H3(doc, "Primary Goal")
    P(doc, "To deliver a successful, value-creating technology transformation that the organisation will still be proud of three years after go-live.")

    H3(doc, "Primary Goal Topics")
    BULLETS(doc, [
      "Transformation Success", "Lasting Value", "Adoption", "Business Outcomes",
      "Go-Live Confidence", "Operational Stability", "Capability Building", "Decision Quality",
      "Risk Reduction", "Strategic Clarity"
    ])

    H3(doc, "Primary Complaints")
    BULLETS(doc, [
      "Our last transformation cost twice what we agreed and we still don’t trust the data.",
      "We are paying a vendor monthly to maintain a system the vendor designed badly.",
      "Every time we ask a question we get a change-order back instead of an answer.",
      "We have no idea how much of our current pain is the platform and how much is the configuration.",
      "Our internal team has lost faith in IT and quietly works around the system.",
      "We made the decision before we understood the problem.",
      "Our last partner walked away the week of go-live.",
      "Leadership keeps asking when we’ll see the ROI we promised them.",
      "The implementation partner has more knowledge of our business than our own team does.",
      "We don’t know who to trust in the next decision."
    ])

    H3(doc, "Primary Complaint Topics")
    BULLETS(doc, [
      "Vendor Lock-In", "Cost Overrun", "Bad Configuration", "Knowledge Dependency",
      "Failed Adoption", "Wrong Decisions", "Post Go-Live Drift", "Lost Trust",
      "Hidden Risk", "Stakeholder Fatigue"
    ])

    H3(doc, "Secondary Complaints")
    BULLETS(doc, [
      "Our data quality is worse than the day we migrated.",
      "Reports take three days when they should take three minutes.",
      "Our integrations break every time someone touches a connector.",
      "The CRM has become a glorified spreadsheet that no one updates.",
      "We have eight applications doing what three should do.",
      "Sales blames Operations, Operations blames IT, IT blames the vendor.",
      "Every new starter gets the same warning about the system on day one.",
      "We spent more on the implementation than the licence will ever recover.",
      "Our roadmap looks like a wishlist not a plan.",
      "We are scared to upgrade because we don’t know what will break."
    ])

    H3(doc, "Secondary Complaint Topics")
    BULLETS(doc, [
      "Data Quality", "Reporting Failure", "Integration Breakage", "User Workarounds",
      "Application Sprawl", "Cross-Team Friction", "Onboarding Pain", "ROI Erosion",
      "Roadmap Drift", "Upgrade Anxiety"
    ])

    H3(doc, "Secondary Goals")
    BULLETS(doc, [
      "Take genuine ownership of our own platforms.",
      "Reduce the number of systems we rely on without losing functionality.",
      "Improve customer experience measurably, not just in slide decks.",
      "Build internal capability so we’re less reliant on external partners.",
      "Get to a clean, trustworthy single source of truth on customer data.",
      "Stabilise the platform so we can actually plan improvements.",
      "Make better-informed buying decisions before the next tender.",
      "Create a transformation roadmap the board will actually fund.",
      "Restore confidence in IT among the rest of the business.",
      "Have a partner relationship that flexes up when we need it and down when we don’t."
    ])

    H3(doc, "Secondary Goal Topics")
    BULLETS(doc, [
      "Platform Ownership", "System Consolidation", "Customer Experience", "Internal Capability",
      "Data Trust", "Operational Stability", "Procurement Discipline", "Funded Roadmap",
      "Restored Confidence", "Flexible Partnership"
    ])

    H3(doc, "Goal Descriptors and Positioning Statements")
    descriptors = [
      ("Clearly", "Digital Wisdom helps leaders see clearly before they commit."),
      ("Confidently", "Digital Wisdom helps leaders move confidently into transformation."),
      ("Practically", "Digital Wisdom turns boardroom ambition into practically delivered change."),
      ("Independently", "Digital Wisdom offers independent challenge in rooms full of vendor incentives."),
      ("Structurally", "Digital Wisdom builds the structure that successful transformation requires."),
      ("Humanly", "Digital Wisdom delivers transformation that feels humanly possible — not just technically correct."),
      ("Sustainably", "Digital Wisdom designs transformation to deliver value sustainably long after go-live."),
      ("Honestly", "Digital Wisdom tells the truth about what is and is not working."),
      ("Strategically", "Digital Wisdom helps leaders make strategically sound technology decisions."),
      ("Quietly", "Digital Wisdom raises the standard of transformation quietly, by example.")
    ]
    for adv, statement in descriptors:
      P(doc, f"{adv} — {statement}")

    H3(doc, "Positive Feelings")
    BULLETS(doc, [
      "In control again.", "Finally listened to.", "Trusted.", "Calm.",
      "Decisive.", "Clear-headed.", "Backed up.", "Lighter.",
      "Proud of the work.", "Quietly confident."
    ])

    # ---------------------- Psychosocial ----------------------
    H2(doc, "Psychosocial Deep-Dive")

    H3(doc, "Dreams — The Gigantic Why")
    BULLETS(doc, [
      "To leave this organisation in a stronger position than they found it.",
      "To run a transformation that becomes a reference case for the industry.",
      "To finally have a board that says yes the first time because the case is that clear.",
      "To trust their own team more than they trust their suppliers.",
      "To stop being the person who is woken up by an outage alert.",
      "To have a customer journey they would be proud to use themselves.",
      "To free up their own week from firefighting to actually lead.",
      "To know, beyond doubt, that the right decision was made.",
      "To be the leader colleagues quietly copy.",
      "To retire — or move on — knowing the work outlasts them."
    ])

    H3(doc, "Objections")
    BULLETS(doc, [
      "Another diagnostic feels like another delay we can’t afford.",
      "We’ve already spent enough on consultants.",
      "Our existing implementation partner won’t love a third party in the room.",
      "We don’t want to admit publicly that we don’t already have the answer.",
      "We’re mid-flight on a programme; this is the wrong time to step back.",
      "The board won’t want another invoice on the slate.",
      "We don’t want to write another report that ends up on a shelf.",
      "We don’t need strategy, we need someone to just deliver.",
      "If we open this up, we don’t know what we’ll find.",
      "We can’t afford to slow down right now."
    ])

    H3(doc, "Negative Feelings")
    BULLETS(doc, [
      "Quietly anxious.", "Slightly exposed.", "Tired of explaining the same things.",
      "Frustrated by smart people producing dumb outcomes.", "Distrustful.",
      "Embarrassed by the gap between the deck and the reality.",
      "Worried that the next call from the CEO will be the one.",
      "Resentful of the time being eaten by status updates.",
      "Lonely in the decision.", "Quietly bored of the same vendor scripts."
    ])

    H3(doc, "Ultimate Fear")
    P(doc,
      "The worst-case scenario is not the project failing. The worst-case scenario is the project being declared a success while the business slowly breaks underneath it. The consequences they fear most:")
    BULLETS(doc, [
      "Headlines about a botched migration that knew about the risk for months.",
      "Regulatory exposure because the data they migrated wasn’t what they thought it was.",
      "Customer attrition that is invisible until it isn’t.",
      "An exit interview with the CEO they did not see coming.",
      "Losing the team they spent five years building.",
      "Being known internally as the executive who couldn’t deliver.",
      "Being the case study a consultant uses to sell to someone else.",
      "Sitting in front of the board with no good answer.",
      "Discovering, two years in, that the original premise was wrong.",
      "Walking away from a career’s worth of credibility because of one bad year."
    ])

    H3(doc, "Promises Digital Wisdom Makes")
    BULLETS(doc, [
      "You will know more about your current state in six weeks than you have in six years.",
      "You will own your systems again — really own them, not on paper.",
      "Your team will be more capable when we leave than when we arrived.",
      "Your delivery will have structure even when the politics get messy.",
      "You will not be sold software you do not need.",
      "You will not be passed between account managers every quarter.",
      "You will not be left at go-live.",
      "You will get the truth — even the truth you didn’t want.",
      "You will move forward on evidence, not assumption.",
      "You will be able to defend every decision in front of your board."
    ])

    # ---------------------- Causes ----------------------
    H2(doc, "Causes")

    H3(doc, "Mistaken Beliefs > The Truth Is")
    beliefs = [
      ("If we buy the right software, the rest will follow.",
       "The truth is — software amplifies how the business already works. If the business is unclear, software amplifies the unclarity. Process, data and people decisions precede platform decisions, not the other way round."),
      ("Big vendors mean lower risk.",
       "The truth is — vendor scale lowers some risks and increases others. Vendor priorities are vendor priorities. Independent challenge in the room is what protects the buyer."),
      ("A signed contract means an accountable partner.",
       "The truth is — contracts manage liability, not outcomes. Outcomes are managed by structure, governance and the relationship under the contract."),
      ("Once we go live, we’re done.",
       "The truth is — go-live is when value creation starts, not when it ends. Most return on a transformation is captured (or lost) in the eighteen months after launch."),
      ("Our integrator knows our business.",
       "The truth is — they know your configuration. Your business knowledge is rented from them every month you don’t build it inside."),
      ("We don’t have time to step back.",
       "The truth is — the cost of stepping back is days. The cost of not stepping back is months of re-work."),
      ("Bigger consultancies bring more rigour.",
       "The truth is — they bring more methodology, not necessarily more rigour. Rigour is who is in the room, not which logo is on the deck."),
      ("Our roadmap is in place — we just need to execute.",
       "The truth is — most roadmaps were written before the current state was properly understood. The roadmap is rarely the bottleneck. The shared reality underneath it is."),
      ("AI will fix this for us.",
       "The truth is — AI on broken process, broken data and broken adoption creates faster, more confident broken outcomes."),
      ("If we just hire a strong programme director, we’ll be fine.",
       "The truth is — even excellent programme directors fail when the underlying premise is wrong. Diagnosis upstream of delivery is what makes them succeed.")
    ]
    for b, t in beliefs:
      P(doc, b, bold=True)
      P(doc, t, indent=True)

    H3(doc, "The Enemy")
    H4(doc, "Authoritative sources that mislead")
    BULLETS(doc, [
      "Glossy big-four research reports framing transformation as a technology cycle rather than an organisational one.",
      "Vendor-authored white papers that conflate platform features with business outcomes.",
      "Analyst Magic Quadrant rankings interpreted as buying recommendations rather than market maps.",
      "Conference keynotes from organisations that bought the technology two years ago and are still rolling out.",
      "LinkedIn thought leadership from people who have never recovered a struggling programme.",
      "Cost-benefit case studies written before benefits were measured.",
      "Implementation partner-led webinars masquerading as buyer education.",
      "Award case studies that judge the project, not the long-term outcome.",
      "Industry benchmarks based on self-reported success scores.",
      "Government digital strategy guidance written for the public sector and applied carelessly to the private."
    ])
    H4(doc, "Things friends, peers and colleagues say")
    BULLETS(doc, [
      "‘Steve over at <FTSE 250>’, a trusted peer, says — ‘Just pick the biggest vendor, that’s what we did.’",
      "‘Our CFO’, a trusted source, says — ‘We can’t justify another consulting line item.’",
      "‘Our incumbent integrator’, a trusted partner, says — ‘You don’t need a third party in the room — we’ve got this.’",
      "‘My old CIO’, a trusted peer, says — ‘Keep it in-house. Consultants always overcomplicate it.’",
      "‘The vendor account manager’, a trusted source, says — ‘Don’t worry, it’s on the roadmap.’",
      "‘Our procurement lead’, a trusted source, says — ‘Cheapest compliant bid. That’s the process.’",
      "‘The CEO’, a trusted leader, says — ‘I just want it done by Q4.’",
      "‘A LinkedIn voice’, a trusted commentator, says — ‘In two years AI will do all of this anyway.’",
      "‘The previous transformation lead’, a trusted predecessor, says — ‘Don’t bother with a diagnostic, you’ll find the same things we did.’",
      "‘Our auditors’, trusted reviewers, say — ‘As long as the controls are in place, we’re fine.’"
    ])
    H4(doc, "Ideas that keep prospects from seeing solutions")
    BULLETS(doc, [
      "Prospects believe that asking for help means admitting failure.",
      "Prospects believe an independent diagnostic will delay delivery rather than enable it.",
      "Prospects believe a small consultancy can’t handle the politics.",
      "Prospects believe their problem is unique and no framework will fit.",
      "Prospects believe they’ve already paid for advice once and shouldn’t need to pay again.",
      "Prospects believe their existing partner will be threatened by an outside view.",
      "Prospects believe a Health Check is just another audit.",
      "Prospects believe Managed Services is just outsourced support.",
      "Prospects believe the answer is technical when it’s actually operational.",
      "Prospects believe their leadership won’t buy a 12-week diagnostic before a 24-month programme."
    ])
    H4(doc, "Things the internet says")
    BULLETS(doc, [
      "A quick Google search for ‘digital transformation success rate’ returns the famous 70% failure rate stat with no consistent definition of success.",
      "A quick Google search for ‘CRM implementation cost’ returns vendor calculators that hide the real total cost of ownership.",
      "A quick Google search for ‘best transformation methodology’ returns ten branded frameworks that are mostly the same five steps.",
      "A quick Google search for ‘AI transformation’ returns thousands of articles and no buyer’s test.",
      "A quick Google search for ‘why transformations fail’ returns the same four causes regardless of industry.",
      "A quick Google search for ‘when to do a health check’ returns vendor-led articles that recommend skipping it.",
      "A quick Google search for ‘boutique vs big four consultancy’ returns articles written by both sides and trusted by neither.",
      "A quick Google search for ‘post go-live support’ returns ticket-based managed service offers framed as partnerships.",
      "A quick Google search for ‘change management ROI’ returns surveys instead of measurement.",
      "A quick Google search for ‘ERP horror story’ returns enough material to fill a library."
    ])

    H3(doc, "Cause Triggers")
    triggers = [
      ("Vendor-led discovery",
       "Discovery is led by the people selling the solution. Outcome: the requirements catalogue reflects the platform, not the business. Resolution: independent business-first diagnostic before tender. Surface the real outcomes. Build the requirements from the outcomes back. Validate them against process, data and people, not just functional fit. Use a Pulse Check to scope. Use a Health Check to validate. Use Pre-Tender QA before the vendors get the document. The result is a tender that gets better, more honest, more comparable responses — and a procurement decision that is defensible."),
      ("Scope creep without governance",
       "Scope grows in small increments that look manageable in isolation and unmanageable in aggregate. Resolution: structured change governance from week one, with a documented baseline, a forward-looking decision log, and an accountability rhythm at programme board level. Make the cost of every scope addition visible immediately. Bring the conversation forward, not backward."),
      ("Premature procurement",
       "Procurement is run before the business problem is properly defined. Resolution: Pre-Tender Quality Assurance — make the problem definition robust before vendors respond. Use scoring criteria that test for fit, not features. Insist on outcome-based evaluation."),
      ("Missing executive sponsorship",
       "Programmes start with executive enthusiasm and end with executive distance. Resolution: explicit executive engagement plan, scheduled cadence, and decision rights documented at programme start. Stakeholder management is a delivery activity, not a soft skill."),
      ("Knowledge held outside the organisation",
       "The implementation partner knows more about the business than the business does. Resolution: deliberate capability transfer plan, knowledge artefacts that live with the client, and a partnership designed to detach gracefully when the work is done."),
      ("Adoption deferred",
       "Adoption is treated as a post-go-live activity. Resolution: adoption planning starts in the diagnostic phase. Behavioural change runs in parallel with technical build, not after."),
      ("Data taken for granted",
       "Data quality, ownership and structure are assumed rather than assessed. Resolution: data readiness baked into the diagnostic pillars. No major decision goes forward without a current-state data position."),
      ("Single-supplier dependency",
       "One supplier owns design, build, run and support. Resolution: detachable partnership model. Choice of separation points built in. Optionality is a strategic asset."),
      ("Process design skipped",
       "Process is treated as a configuration question. Resolution: design business processes before configuring systems, then bring the system to the process, not the process to the system."),
      ("Success measured by milestones, not value",
       "Go-live is treated as the finish line. Resolution: value measurement framework defined upfront, measured 6, 12 and 18 months after launch. Value is the only milestone that matters.")
    ]
    for cause, resolution in triggers:
      P(doc, cause, bold=True)
      P(doc, resolution)

    H3(doc, "Primary Cause Defined")
    P(doc,
      "The primary cause of failed technology transformation is not technology. It is the absence of a structured pause between the moment someone decides to change and the moment they start building. Transformation programmes typically move from intent to procurement to delivery without ever creating a shared, evidence-based view of the current reality across project, process, people, technology and data.")
    P(doc,
      "Without that shared reality, momentum becomes risk. Requirements are built on assumptions. Vendors solve the problem that was written down, not the problem that exists. Leaders make irreversible decisions with reversible information. Teams are asked to adopt a future they don’t recognise. And by the time the truth surfaces, the cost of correcting course is many times higher than the cost of having understood it in the first place.")
    P(doc,
      "Digital Wisdom’s entire methodology is designed to install that pause. Not to slow things down — to make sure the next move is the right one.")

    H3(doc, "Consequences of Not Achieving the Primary Goal")
    consequences = [
      "Programme overruns that cost twice the original business case and deliver half the original benefit. The CFO loses confidence in IT. The next budget submission is harder. The next transformation has to fight for the air the last one consumed.",
      "Vendor lock-in. The organisation becomes operationally dependent on a partner whose incentives are not aligned with its own. Every change becomes a change order. Every change order becomes a renegotiation. The organisation pays for the privilege of being trapped.",
      "Adoption failure. People go through the motions of using the new system while quietly rebuilding the old one in spreadsheets, side processes and shared inboxes. The data degrades. The reporting becomes fiction. Leadership is making decisions on numbers that nobody trusts.",
      "Knowledge atrophy. The internal team forgets what they once knew because the supplier holds all the artefacts. When the partner leaves, the lights go off. The organisation cannot operate without permission.",
      "Career consequences for the executive who sponsored it. The CIO becomes the cautionary tale. The COO is asked to defend a number she did not produce. The CDO is invited to step down quietly. The work goes onto a CV as a learning rather than a win.",
      "Loss of internal credibility. Sales blames IT. IT blames the vendor. Operations blames the data. The trust that makes change possible disappears, and the next transformation is harder before it starts.",
      "Customer experience deterioration. The journey gets worse. The promises get thinner. The customer notices before the dashboard does. Churn becomes a slow leak that no one quite sees in real time.",
      "Regulatory exposure. Decisions made on incomplete data become decisions that don’t stand up to audit. The organisation discovers — late — that its compliance position depends on a system that does not do what it was thought to do.",
      "Strategic paralysis. The organisation cannot make the next move because the last one is still half-finished. The market moves while the business stands still.",
      "Cultural damage. The team learns that transformation is something done to them, not with them. Engagement drops. Retention drops. The next time leadership says ‘change’, the building winces."
    ]
    for c in consequences:
      P(doc, c)

    H3(doc, "Negative Statistics")
    BULLETS(doc, [
      "Roughly 70% of digital transformations fail to achieve their stated goals — McKinsey, multiple published transformation surveys.",
      "Up to 75% of ERP implementations are over budget, behind schedule or under scope at go-live — Panorama Consulting industry reports.",
      "Average enterprise IT change failure rate sits between 20–40%, depending on how change is defined — DORA / State of DevOps reporting.",
      "60% of buyers say their last consulting engagement did not deliver the value originally promised — KPMG global buyer survey.",
      "Only 16% of employees say digital transformation efforts have improved their day-to-day work — Gartner workforce research.",
      "44% of organisations that experienced a major system failure cited inadequate diagnostic work as the primary contributor — multiple post-mortem industry studies."
    ])
    P(doc, "(Citations summarised from publicly published research; figures vary year on year — the qualitative pattern is consistent.)", italic=True)

    H3(doc, "Bad Habits of the Avatar")
    BULLETS(doc, [
      "Buying software before defining the outcome.",
      "Outsourcing thinking, not just delivery.",
      "Confusing activity with progress.",
      "Reporting RAG status as Amber for too long.",
      "Avoiding the bad-news conversation until the steering meeting.",
      "Letting one supplier hold all the documentation.",
      "Measuring delivery against milestones, not value.",
      "Skipping the operational readiness assessment to protect the go-live date.",
      "Treating change management as a post-build add-on.",
      "Believing the next platform will be the one that fixes everything."
    ])

    # ---------------------- Solutions ----------------------
    H2(doc, "Solutions")

    H3(doc, "False Solutions")
    false = [
      ("Many transformation leaders are trying to buy their way out of complexity with another piece of software, and it rarely works.",
       "The result: more software, more integrations, more user fatigue, and no measurable improvement in customer experience or operational performance. The platform layer becomes more crowded and the underlying problem remains untouched.",
       "A better alternative: a structured diagnostic that names the real problem before another solution is procured. Once the real problem is named, the cheapest fix is often a process or operating-model change, not a platform purchase."),
      ("Many transformation leaders are trying to fix delivery problems by adding governance overhead, and it rarely works.",
       "The result: longer meetings, longer decks, slower decisions, and a delivery team that feels watched but not supported.",
       "A better alternative: install decision rights at the start, run a leaner, more honest steering rhythm, and use evidence to shorten meetings rather than fill them."),
      ("Many transformation leaders are trying to recover programmes by replacing the integrator, and it rarely works.",
       "The result: a six-month onboarding for the new partner, lost continuity, fresh assumptions, and the same outcomes a year later.",
       "A better alternative: a focused recovery diagnostic that surfaces the real causes, stabilises delivery, and brings the existing partner along (or replaces them with surgical precision rather than panic).")
    ]
    for p1, p2, p3 in false:
      P(doc, p1, italic=True)
      P(doc, p2)
      P(doc, p3, bold=True)

    H3(doc, "Success Myths")
    BULLETS(doc, [
      "The myth that successful transformation leaders just hire bigger partners.",
      "The myth that successful transformation leaders never have hard conversations.",
      "The myth that successful transformation leaders never miss a milestone.",
      "The myth that successful transformation leaders are technically deeper than everyone in the room.",
      "The myth that successful transformation leaders deliver value in a single big bang.",
      "The myth that successful transformation leaders have a perfectly defined roadmap from day one.",
      "The myth that successful transformation leaders always pick the most modern technology.",
      "The myth that successful transformation leaders can answer every board question off the cuff.",
      "The myth that successful transformation leaders don’t need outside challenge.",
      "The myth that successful transformation leaders make decisions quickly. The truth is they make them in the right sequence."
    ])

    H3(doc, "Topic Challenges")
    H4(doc, "Physical / Operational Problems")
    BULLETS(doc, [
      "System downtime", "Data migration failure", "Performance latency",
      "Integration breakage", "Reporting blackouts", "Workaround sprawl",
      "Manual rekeying", "Process bottlenecks", "Release-day chaos", "Backlog overload"
    ])
    H4(doc, "Emotional Problems Related to Operational")
    BULLETS(doc, [
      "Quiet panic before steering committee",
      "Frustration at smart teams producing dumb outcomes",
      "Resentment of consultants who don’t deliver",
      "Embarrassment in front of the CEO",
      "Exhaustion from explaining the same risk again",
      "Loneliness in being the responsible owner",
      "Anxiety about the next audit",
      "Anger at vendor account managers",
      "Grief over a lost programme",
      "Numbness at yet another change request"
    ])
    H4(doc, "Psychological Problems")
    BULLETS(doc, [
      "Decision fatigue", "Imposter feelings in senior rooms",
      "Risk aversion that masks as prudence", "Overconfidence in the recovery story",
      "Hyper-vigilance about the next failure", "Difficulty switching off after hours",
      "Loss of identity if the programme fails", "Confirmation bias against new information",
      "Cognitive overload at decision-time", "Quiet despair when seeing the same patterns again"
    ])
    H4(doc, "Spiritual / Meaning Problems")
    BULLETS(doc, [
      "What is the point of all this if the customer experience doesn’t improve?",
      "What am I leaving behind?",
      "Have I been working on the wrong thing?",
      "Why does this keep happening to good people?",
      "Where did the joy in the work go?",
      "Who am I if not the person who delivers transformation?",
      "Am I building something that will outlast me?",
      "Is technology actually serving the business?",
      "Have I lost the thread of what I believed when I started?",
      "What does a successful career in this look like, twenty years from now?"
    ])
    P(doc,
      "For each layer of challenge, Digital Wisdom offers an answer rooted in the same three words — clarity, structure and heart. Clarity for the operational. Structure for the psychological. Heart for the spiritual. The work is one conversation, not three.", italic=True)

    H3(doc, "Expensive Alternatives")
    expensive = [
      "Hiring a Big Four consultancy for a six-month strategy assignment that produces a deck and then hands you back to your incumbent vendor.",
      "Bringing in an interim CIO at day-rate to do the diagnostic — useful, but unable to deliver the next stage.",
      "Engaging the system integrator to run their own pre-implementation review (which is rarely independent).",
      "Hiring a vendor partner to do the procurement on your behalf (with the obvious conflict of interest).",
      "Buying a transformation toolkit licence from a methodology vendor — the framework arrives, the application of it doesn’t.",
      "Sponsoring a benchmarking study that confirms what you already suspect.",
      "Recruiting and retaining an internal team to do all of this — long lead times, high attrition risk, the very dependency that buying capability was supposed to avoid.",
      "Multi-million ‘centre of excellence’ programmes that take 18 months to stand up before they start delivering value.",
      "Outsourcing the entire transformation to a tier-one offshore partner — cost goes down, accountability goes with it.",
      "Doing nothing while the next 12 months get worse and the next remediation becomes mandatory."
    ]
    for x in expensive:
      P(doc, x)

    # ---------------------- Offers ----------------------
    H2(doc, "Offers")
    H3(doc, "Offer Benefits (With / Without)")
    benefits = [
      ("Without Digital Wisdom you commit before you understand.",
       "With Digital Wisdom you commit because you understand."),
      ("Without Digital Wisdom your partner walks at go-live.",
       "With Digital Wisdom your partnership flexes for as long as the relationship needs it to."),
      ("Without Digital Wisdom your team gets weaker through the project.",
       "With Digital Wisdom your team gets stronger through the project."),
      ("Without Digital Wisdom your roadmap is a wishlist.",
       "With Digital Wisdom your roadmap is a funded sequence."),
      ("Without Digital Wisdom your risk register is a comfort blanket.",
       "With Digital Wisdom your risk register is a working document."),
      ("Without Digital Wisdom your vendor decides what success means.",
       "With Digital Wisdom you decide what success means."),
      ("Without Digital Wisdom your CRM becomes an expensive contact list.",
       "With Digital Wisdom your CRM earns its place every quarter."),
      ("Without Digital Wisdom your data tells different stories in different rooms.",
       "With Digital Wisdom your data tells one story everywhere."),
      ("Without Digital Wisdom you spend money to look transformed.",
       "With Digital Wisdom you spend money to be transformed."),
      ("Without Digital Wisdom you have an integration partner.",
       "With Digital Wisdom you have a transformation partner.")
    ]
    for w, ww in benefits:
      P(doc, w, italic=True)
      P(doc, ww, bold=True)
      P(doc, "")

    H3(doc, "Offer Reframes")
    BULLETS(doc, [
      "It isn’t just a diagnostic — it’s the structured pause that makes the next year cheaper.",
      "It isn’t just advisory — it’s independent challenge before the room agrees to something it will regret.",
      "It isn’t just delivery — it’s sustainable change with ownership built in.",
      "It isn’t just managed services — it’s a continuous improvement engine for live platforms.",
      "It isn’t just Pre-Tender QA — it’s a better procurement decision before the vendors get the chance to shape it.",
      "It isn’t just a Health Check — it’s the evidence base for every major decision in the next 18 months.",
      "It isn’t just a Pulse Check — it’s directional clarity before the budget conversation.",
      "It isn’t just a roadmap — it’s a funded, sequenced, leadership-aligned path to value.",
      "It isn’t just a partnership — it’s a detachable, dignified relationship designed to leave you stronger.",
      "It isn’t just methodology — it’s clarity, structure and heart applied at every stage."
    ])

    H3(doc, "Offer Targets")
    targets = [
      ("CIOs preparing for a major platform replacement",
       "They are about to commit a multi-year budget and need to be sure the foundations are right. A Health Check + Pre-Tender QA combination protects the decision before it is made."),
      ("COOs inheriting a stalled programme",
       "They need a fast, independent read on what is recoverable and what is not. A focused Pulse Check converts political confusion into operational clarity."),
      ("CDOs at membership organisations and Royal Colleges",
       "They are balancing data, member experience and modernisation pressure. Diagnostic + Advisory is the natural entry."),
      ("CFOs sponsoring a transformation",
       "They want assurance the business case will hold. Advisory + Pre-Tender QA gives them defensible reasoning before the board."),
      ("Programme Directors mid-flight",
       "They need challenge they trust and structure they can adopt. Advisory and Transformation Delivery together stabilise and re-sequence."),
      ("Mid-market software businesses integrating acquisitions",
       "They need a repeatable model for absorbing acquired companies into core systems. The MRI Software story is the proof point."),
      ("Heads of CRM losing control of their platform",
       "They need a structured way back to ownership. Health Check + Managed Services is the right route."),
      ("Boards considering an AI investment",
       "They want a sober view on whether AI is the right answer to the problem they actually have. Advisory creates the room for the conversation."),
      ("Operations Directors after a failed go-live",
       "They need someone to read the wreckage honestly and rebuild the operating model. Diagnostic + Transformation Delivery is the recovery route."),
      ("Founders of scale-ups crossing the £20m threshold",
       "They need the operating systems of a £100m business before they get there. Advisory + Business Evolution sets the foundation.")
    ]
    for label, why in targets:
      P(doc, label, bold=True)
      P(doc, why)


# =========================================================================
#                    SECTION II — STRATEGIC CREATIVE BRIEF
# =========================================================================

SEGMENTS = [
  ("Platform Replacement CIO", "CIO preparing for a major platform replacement"),
  ("Stalled Programme COO", "COO inheriting a stalled programme"),
  ("Membership Body CDO", "CDO at a membership organisation or Royal College"),
  ("Transformation Sponsor CFO", "CFO sponsoring a transformation"),
  ("Mid-Flight Programme Director", "Programme Director mid-flight"),
  ("Acquisitive Mid-Market", "Mid-market software business integrating acquisitions"),
  ("Recovering CRM Owner", "Head of CRM losing control of their platform"),
  ("AI-Curious Board", "Board considering an AI investment"),
  ("Failed Go-Live Operator", "Operations Director after a failed go-live"),
  ("£20m Scale-Up Founder", "Founder of a scale-up crossing the £20m threshold"),
]


SEGMENT_DETAIL = {
  "Platform Replacement CIO": {
    "problems": [
      "Vendors are circling and the discovery is already starting before the problem is defined.",
      "Internal stakeholders disagree about what ‘good’ looks like.",
      "Existing data is unfit for migration and nobody has audited it.",
      "The integrator’s estimate doubled between proposal and contract.",
      "The board wants assurance the spend is defensible."
    ],
    "benefits_features": [
      "Defensible board case: Health Check + Pre-Tender QA evidence base.",
      "Better vendor responses: Tender prepared around outcomes, not features.",
      "Lower risk migration: Data readiness assessment.",
      "Cleaner governance: Decision rights and escalation defined upfront.",
      "Right-sized roadmap: Phasing aligned to value, not vendor preference."
    ],
    "psychosocial": "40–58. Public-sector or large enterprise CIO. £100m–£1bn turnover. Reports to CFO or CEO. Has done at least one previous transformation. Quietly cynical about big-vendor marketing. Values rigour. Distrusts charisma. Reads independent research. Active on LinkedIn but rarely posts. Listens to peers more than analysts. Wakes up worried about the steering meeting."
  },
  "Stalled Programme COO": {
    "problems": [
      "Programme RAG has been amber for too long and the team is starting to disengage.",
      "Decisions are being deferred because nobody trusts the data behind them.",
      "The integrator is briefing optimism the operational team doesn’t feel.",
      "Operational metrics are degrading in shadow systems and workarounds.",
      "The CEO is starting to ask whether someone needs to be replaced."
    ],
    "benefits_features": [
      "Fast independent read: 4-week Pulse Check option.",
      "Recovery roadmap: practical sequence of stabilising moves.",
      "Restored team confidence: structured problem definition.",
      "Honest steering input: evidence not interpretation.",
      "Optional delivery support: Transformation Delivery to execute recovery."
    ],
    "psychosocial": "45–60. £50m–£500m business. Often appointed within last 18 months. Operationally minded, not technical-first. Reads HBR and FT. Listens to operational peers. Distrusts consultancy theatre. Wants to act, not deliberate. Worries about being the executive associated with the failure."
  },
  "Membership Body CDO": {
    "problems": [
      "Members expect a digital experience the platforms can’t deliver.",
      "Renewals data is fragmented across CRM, finance and the website.",
      "The CRM is a decade old and the supplier is end-of-lifing it.",
      "AI ambition exists at trustee level but not in the operating budget.",
      "Multiple stakeholders own pieces of the journey and none own the whole."
    ],
    "benefits_features": [
      "Member-centric review: outcomes framed around the member journey.",
      "Independent audit: trustee-grade evidence base.",
      "Future systems planning: vendor-neutral options appraisal.",
      "Long-term partnership: detachable engagement model.",
      "Capability transfer: trustees and team stronger by the end."
    ],
    "psychosocial": "38–55. Royal College, learned society, professional body, charity. Trustee-governed. Mission-driven. Conservative on spend, ambitious on member outcomes. Values independence and integrity. Has been burned by a vendor or two. Cites peers across the membership sector before signing anything."
  },
  "Transformation Sponsor CFO": {
    "problems": [
      "The business case is leaning on vendor numbers nobody has stress-tested.",
      "The ROI assumptions assume adoption nobody has planned for.",
      "Phasing is back-loaded with benefits that may not materialise.",
      "Procurement decisions are being made before scope is clarified.",
      "The audit committee will want to see independent assurance."
    ],
    "benefits_features": [
      "Independent business case review: defensible numbers for the audit committee.",
      "Pre-Tender QA: better evaluation criteria and a fairer procurement.",
      "Phased value model: benefits sequenced to land where they’ll actually be measured.",
      "Risk visibility: top risks named, owned and tracked.",
      "Board narrative: a clear story behind the spend."
    ],
    "psychosocial": "44–58. Finance-trained leader. Values evidence. Hates surprises. Reads board papers, not white papers. Builds career on disciplined decisions. Has authority but uses it cautiously. Trusts peers in their finance network more than the CIO function. Wants the CIO/COO/CDO to come to the audit committee already credible."
  },
  "Mid-Flight Programme Director": {
    "problems": [
      "Programme inherited late and the assumptions don’t hold up.",
      "Steering committee has gone quiet about the bad news.",
      "Delivery partner is overcharging for change orders.",
      "Adoption planning hasn’t started and go-live is six months away.",
      "Internal team has lost faith in the existing roadmap."
    ],
    "benefits_features": [
      "Independent challenge: outside view on the current trajectory.",
      "Re-baselined plan: realistic, sequenced, value-aligned.",
      "Adoption uplift: change planning integrated into delivery.",
      "Stabilisation playbook: how to land safely without restarting.",
      "Optional delivery support: experienced senior delivery to fill gaps."
    ],
    "psychosocial": "40–55. Pragmatic, senior, often contract or permanent. Has seen several go-lives. Comfortable being challenged because they’re used to being right. Values colleagues who tell the truth. Distrusts juniors who don’t. Has a strong network of peers who hire each other on programmes."
  },
  "Acquisitive Mid-Market": {
    "problems": [
      "Each acquisition arrives with its own stack and its own way of working.",
      "Integration is sequential, slow and burns goodwill.",
      "Core systems get heavier and more brittle with every deal.",
      "The integration playbook is implicit and lives in two people’s heads.",
      "Speed-to-synergy is killing the deal economics."
    ],
    "benefits_features": [
      "Repeatable integration model: a Health Check applied at every deal.",
      "Faster value capture: synergies landed earlier in the integration cycle.",
      "Lower migration risk: data and process readiness assessed up front.",
      "Documented playbook: integration owned by the business, not the deal team.",
      "Stronger internal capability: less dependence on external integrators."
    ],
    "psychosocial": "PE-backed or strategically acquisitive software / services / specialist businesses. M&A integration teams of 5–25. CFO and COO co-sponsor. Driven, fast-moving, pattern-loving. Quoted MRI Software as a peer reference."
  },
  "Recovering CRM Owner": {
    "problems": [
      "The CRM has drifted out of the supplier’s focus.",
      "Releases break things and the team is scared to upgrade.",
      "User adoption is declining and the data is being filled in for the sake of it.",
      "Support tickets sit in queues for weeks.",
      "The platform is becoming a liability instead of an asset."
    ],
    "benefits_features": [
      "Structured Health Check: clear picture of platform health.",
      "Proactive Wave Management: stay current without surprises.",
      "Continuous improvement: prioritised optimisation backlog.",
      "Personalised support: a relationship, not a queue.",
      "Restored ownership: the team feels in control again."
    ],
    "psychosocial": "Heads of CRM, Heads of Sales Operations, Heads of Member Services. 32–50. Have lived inside the platform for years. Pragmatic, frustrated, want partnership not platitudes. Winch Design is the lighthouse case study here."
  },
  "AI-Curious Board": {
    "problems": [
      "The board is hearing about AI from peer companies and feels behind.",
      "Internal AI projects are scattered across functions with no joined-up view.",
      "The technology environment isn’t ready for the AI use cases on the table.",
      "Data quality won’t support the AI ambition.",
      "Ethics and governance haven’t been thought through."
    ],
    "benefits_features": [
      "AI strategy advisory: where AI fits in your transformation.",
      "Use-case sequencing: which AI bets pay back first.",
      "Foundation readiness: data, process and platform readiness.",
      "Governance design: human-in-the-loop, ethics, model risk.",
      "Realistic roadmap: AI ambition matched to operating reality."
    ],
    "psychosocial": "Board chairs, CEOs and CDOs of mid-market and enterprise organisations across sectors. Reading the same headlines, getting the same questions, holding the same uncertainty. Want a thoughtful partner, not a hype merchant."
  },
  "Failed Go-Live Operator": {
    "problems": [
      "Operations are running on goodwill and overtime.",
      "The vendor disappeared in the week after go-live.",
      "Customer experience has measurably degraded.",
      "Workarounds are calcifying into the new normal.",
      "The team is exhausted and engagement is dropping."
    ],
    "benefits_features": [
      "Recovery diagnostic: name the real problems, stabilise the system.",
      "Operational triage: prioritise the bleeding fixes.",
      "Adoption rebuild: people, process and platform alignment.",
      "Realistic recovery roadmap: sequenced, value-aligned.",
      "Managed Services handover: long-term stability post-recovery."
    ],
    "psychosocial": "Operations Directors, Service Operations Directors, Heads of Customer Experience. 40–55. Operationally exhausted. Reputationally exposed. Hungry for honest help. Will pay for relief, not theatre."
  },
  "£20m Scale-Up Founder": {
    "problems": [
      "The systems that got the business to £20m won’t scale to £50m.",
      "Founder-led decisions don’t survive a board.",
      "Operating model needs to be redesigned before the next funding round.",
      "Data and reporting can’t support a board-grade narrative.",
      "Each functional leader is solving their own piece in isolation."
    ],
    "benefits_features": [
      "Operating model design: cross-functional, not function-by-function.",
      "Foundational systems blueprint: CRM, ERP, data, analytics, automation.",
      "Funded roadmap: investor-grade phasing and economics.",
      "Capability transfer: leadership team stronger by the end.",
      "Detachable partnership: scales up and steps back as you mature."
    ],
    "psychosocial": "Founders and CEOs of B2B and B2C scale-ups at £15m–£40m. Often venture or growth-equity backed. Smart, fast, pattern-recognising, time-poor. Will move when convinced. Will not be patronised. Want an adult in the room."
  }
}


def section_two(doc):
    doc.add_page_break()
    H1(doc, "Section II — Strategic Creative Brief")
    P(doc, "Translating the buyer’s reality into messaging, segmentation, sales argument and campaign architecture.", italic=True)

    H2(doc, "The Promise")
    P(doc,
      "Digital Wisdom promises a higher standard of technology transformation — one that starts with the business, structures the change, and leaves the organisation stronger, not weaker, when the work is done. Clarity. Structure. Heart.")

    H2(doc, "The Problem")
    P(doc,
      "Most technology transformation is sold and delivered the same way it has been for two decades — vendor-led, milestone-measured, partner-dependent, and silent after go-live. The result is a market full of organisations that have spent more than they planned, achieved less than they hoped, and quietly lost the ability to run their own systems.")
    P(doc,
      "What keeps these leaders up at night is not the platform. It is the gap between what their organisation was promised and what their organisation actually feels. It is the slow realisation that confidence in a deck is not the same as confidence in an outcome. It is the loneliness of being responsible for a result whose ingredients they were never given control over.")

    H2(doc, "The Solution")
    P(doc,
      "Digital Wisdom installs a structured pause and a structured partnership across the entire transformation lifecycle. Pulse Checks and Health Checks for clarity before commitment. Pre-Tender Quality Assurance before procurement. Advisory before, during and after major decisions. Transformation Delivery for structured, sustainable change. Business Evolution to keep improving. Managed Services to sustain value.")
    P(doc,
      "Inferior existing solutions — vendor-led discovery, big-four strategy decks, system-integrator-run reviews, transformation toolkits, day-rate interims — all leave the buyer with either ongoing dependency or insufficient depth. Digital Wisdom is designed to do neither. The partnership is detachable. The capability transfers. The standard of work is consultant-grade. The relationship is human-grade.")

    # Audience intro
    H2(doc, "The Audience")
    P(doc,
      "The ten customer segments below are starting points, not exhaustive personas. Each represents a moment in time when the right Digital Wisdom service can land — and each comes with its own keyword cluster, buying behaviour and content gravity. Use them to focus targeting, structure pages, sequence campaigns and prioritise outreach.")

    for i, (key, label) in enumerate(SEGMENTS, 1):
      H3(doc, f"Customer Segment {i:02d}: {label}")
      detail = SEGMENT_DETAIL[key]
      H4(doc, "Top problems")
      BULLETS(doc, detail["problems"])
      H4(doc, "Benefits & features")
      BULLETS(doc, detail["benefits_features"])
      H4(doc, "Psychosocial insight")
      P(doc, detail["psychosocial"])

    # Sales argument essays
    H2(doc, "Sales Argument Essays")
    P(doc, "PAS (Problem, Agitate, Solution) + Hero’s Journey, applied to each of the ten segments. Use as the source layer for landing pages, founder LinkedIn essays, podcast intros and pitch documents.", italic=True)

    sales_args = {
      "Platform Replacement CIO":
        "She had been here before. Two years ago she signed off on a platform she now wishes she hadn’t — not because the technology was bad, but because the questions weren’t asked. She is being asked to do it again. Bigger this time. More money. More risk. More attention. The vendors are already in her diary. The CFO has already cleared a number. The board is already nodding. And inside, she knows the discovery isn’t real discovery. She knows the procurement isn’t real procurement. She knows the partner that wins will run her business for the next five years and that nobody — nobody — has audited whether her own organisation is ready. Digital Wisdom’s offer is the pause she needs and the cover she needs. A Pulse Check gives her direction. A Health Check gives her evidence. Pre-Tender QA gives her a procurement she can defend. She is not slowing down. She is making sure the next move is the right one. The relief on her face when she presents to the board with evidence behind every recommendation is not the relief of a leader who has bought software — it is the relief of a leader who has been allowed, finally, to think.",
      "Stalled Programme COO":
        "He inherited it from someone who is no longer at the company. He took the meeting on his second day. He has been carrying it ever since. The RAG is amber but the conversation is dark green. The team has stopped raising risks because the room stopped listening. The integrator briefs optimism while the operations team rebuilds the old process in spreadsheets. The CEO is starting to ask whether the COO is the right COO. He doesn’t need consultancy. He needs reality. He needs someone independent in the room who can tell him what is recoverable and what is not, and what to do this quarter to land it. A four-week Pulse Check turns the amber into evidence. The recovery roadmap is sequenced. The steering committee gets the honest read it didn’t know it needed. Six weeks later, the room is talking about value again, not about whether anyone is going to lose their job. The reputation he was about to lose stays where it belongs — with him.",
      "Membership Body CDO":
        "She walks into the building most mornings past a member who has been part of the College for thirty years. She knows them by name. She knows the renewal call is coming. She also knows the renewal call will run through a CRM that was implemented before half her team joined. The trustees ask about AI. The members ask about a portal that works on their phone. The auditors ask about data protection. The supplier asks about the upgrade roadmap. And somewhere in the middle of all that, she is supposed to know what the future looks like. Digital Wisdom’s approach is built for her world — independent, evidence-based, trustee-grade. The audit gives her a defensible position. The options paper gives her a plan. The partnership detaches when the College is ready to own it. The member who has been part of this College for thirty years renews — and renews again — because the experience finally feels like the institution they joined.",
      "Transformation Sponsor CFO":
        "He doesn’t want to be in the technology meeting. He wants to be confident that the technology decision was made the right way. He is the signature on the business case. He is the answer when the audit committee asks why this spend instead of that one. He is the person who explains the variance when the integrator overshoots. He doesn’t need another stack diagram. He needs assurance — independently produced, evidentially grounded, financially literate. Digital Wisdom’s Advisory and Pre-Tender QA give him exactly that. The business case is stress-tested. The phasing is honest. The benefits are sequenced where they can actually be measured. When the audit committee meets, his CIO presents a story he can stand behind. That is what he is paying for. That is what he gets.",
      "Mid-Flight Programme Director":
        "She has done this for fifteen years. She knows when something is wrong. She knows the steering committee is being too quiet. She knows the change orders are growing faster than the value is appearing. She knows the team is starting to dread the daily stand-up. She doesn’t need a consultant to tell her the programme is in trouble. She needs a consultant who can help her tell the room — and re-shape the trajectory before the room finds out anyway. Digital Wisdom comes in as a peer, not a process auditor. The diagnostic is targeted. The re-baseline is realistic. The room hears it from her, supported by evidence she trusts. The programme lands. Her reputation, and the team’s, lands with it.",
      "Acquisitive Mid-Market":
        "Every deal that closed was a celebration in the boardroom and a problem on the operations call. Two CRMs. Three ERPs. Four ways of running customer support. Five spreadsheets that nobody could find. The integrator who landed the first deal isn’t the right one for the fifth. The integration playbook is implicit and lives in two people’s heads. The deal team is moving faster than the operating model. MRI Software was here. They were here when the first three acquisitions stretched the integration capacity. They were here when the consolidation of four systems into one became a board-level priority. Digital Wisdom didn’t hand them an integration. Digital Wisdom helped them build the model — the diagnostic, the repeatable approach, the internal capability — so that every future deal arrives onto a known process instead of onto a heroic individual. They have a model. The next deal is easier. The next five deals after that are easier still.",
      "Recovering CRM Owner":
        "She knew the supplier had stopped paying attention. The releases broke things and nobody warned her in advance. The team had stopped trusting the data. New starters were quietly told ‘don’t put anything important in the CRM’. She didn’t want a new platform. She wanted to feel ownership of the one she had. Winch Design was here. They came to Digital Wisdom because reactive support had become the only support they had. The structured Health Check named the issues. Microsoft Wave Management got them proactive. The relationship became personalised. The CRM stopped being a daily anxiety and started being an asset. ‘We now feel fully in control of our CRM system. It’s stable, up to date, and proactively managed.’ — Lucy Bodenham, Associate, Winch Design.",
      "AI-Curious Board":
        "The chair raised it again in last month’s meeting. The CEO doesn’t want to look complacent. The CFO doesn’t want to look reckless. The CDO has been asked to come back with a view, which is harder than it sounds because the view he holds in private is more nuanced than the deck the board wants. He doesn’t need an AI vendor. He needs someone who has seen what happens when AI is bolted onto broken process, broken data and broken adoption. Digital Wisdom’s Advisory engagement creates the room for the conversation the board needs to have, and produces the sequence — data first, process second, AI third — that lets ambition match operating reality. The board hears a strategy it can fund. The CDO holds his nerve. The first AI use case lands six months later, on a foundation that actually supports it.",
      "Failed Go-Live Operator":
        "He inherited it in week three. Not the project — the aftermath. The supplier had moved on. The team was exhausted. Customers were leaving without saying why. The dashboards looked green because the dashboards were broken. The workarounds were calcifying into the new operating model. He didn’t need another methodology. He needed someone to sit with him, look at the wreckage honestly, and rebuild. Digital Wisdom’s Diagnostic + Transformation Delivery is exactly that engagement. The triage names the operational bleeds. The recovery roadmap is sequenced for relief. Managed Services takes the platform on for the long term. The team gets its evenings back. The operations function gets its identity back. He gets his career back.",
      "£20m Scale-Up Founder":
        "She built it from her flat. She built it in the spare bedroom. She built it on the founder’s instinct that says yes to customers and figures out the system afterwards. She is now £22m revenue and growing fast. The next funding round wants a board-grade narrative. The next hire wants an operating model. The next customer wants a level of service the spreadsheet can’t support anymore. She doesn’t want to over-engineer. She also doesn’t want to be the founder who under-invested in foundations and got found out at scale. Digital Wisdom’s Advisory and Business Evolution combination is the conversation she needs. The operating model is designed in months, not quarters. The systems blueprint is funded and sequenced. The leadership team gets stronger as the engagement progresses. When the next funding round comes, she walks in with a story the investors can underwrite — and a business that doesn’t need her in every decision."
    }

    H3(doc, "10 Sales Arguments")
    for i, (key, label) in enumerate(SEGMENTS, 1):
      H4(doc, f"{i:02d}. {label}")
      P(doc, sales_args[key])
      P(doc, "")

    # Micro-brand storytelling (compressed — 15 elements per segment is enormous;
    # we do an abbreviated form: 5 anchor elements per segment.
    H3(doc, "Micro-Brand Storytelling Anchors")
    P(doc,
      "For each segment, five anchors carry the narrative across page copy, founder LinkedIn essays, podcast openings and sales decks.",
      italic=True)

    anchors = {
      "Platform Replacement CIO": [
        "Avatar baseline: experienced enterprise CIO mid-tenure, 12–24 months into the role, already carrying the memory of one transformation that didn’t deliver.",
        "Antagonist: the assumption that procurement equals discovery and that the integrator’s pre-sales team can ‘shape requirements’.",
        "Brand insight: every major decision should be made on evidence the buyer owns — not evidence the seller produced.",
        "Free resource: a Pulse Check briefing that gives a direction in four weeks before any tender is issued.",
        "Transformation: from buyer of platforms to architect of decisions."
      ],
      "Stalled Programme COO": [
        "Avatar baseline: a senior operator inheriting a programme that is not what the steering meeting says it is.",
        "Antagonist: the optimism economy of programme reporting.",
        "Brand insight: amber RAG is data — and data is leverage when it is used honestly.",
        "Free resource: a 30-minute Recovery Diagnosis call structure (free playbook).",
        "Transformation: from inherited risk to owned recovery."
      ],
      "Membership Body CDO": [
        "Avatar baseline: a mission-driven leader balancing trustees, members, auditors and a CRM nearing end-of-life.",
        "Antagonist: the implicit belief that suppliers will keep paying attention to systems they sold years ago.",
        "Brand insight: independence and integrity are the price of admission in the membership sector.",
        "Free resource: a trustee-ready ‘options paper’ template.",
        "Transformation: from member experience anxiety to renewable institutional pride."
      ],
      "Transformation Sponsor CFO": [
        "Avatar baseline: a senior finance leader holding the signature on the business case.",
        "Antagonist: vendor-produced ROI numbers presented as independent ROI numbers.",
        "Brand insight: defensibility is the highest-value output of any pre-investment review.",
        "Free resource: an audit-committee-grade evaluation criteria template.",
        "Transformation: from sponsor of spend to architect of return."
      ],
      "Mid-Flight Programme Director": [
        "Avatar baseline: a senior PD who has done this many times and knows when something is off.",
        "Antagonist: the political quiet that follows bad news.",
        "Brand insight: peers don’t audit each other — they tell each other the truth.",
        "Free resource: a recovery-conversation framework (one page).",
        "Transformation: from re-baselining alone to re-baselining with cover."
      ],
      "Acquisitive Mid-Market": [
        "Avatar baseline: a mid-market business growing by acquisition with an integration backlog that gets harder, not easier.",
        "Antagonist: heroic integration that depends on one or two people.",
        "Brand insight: repeatability is the most under-priced asset in M&A integration.",
        "Free resource: a one-page acquisition Health Check structure.",
        "Transformation: from project-by-project integration to playbook-led integration."
      ],
      "Recovering CRM Owner": [
        "Avatar baseline: a Head of CRM watching their platform drift out of supplier attention.",
        "Antagonist: ticket-based managed services dressed up as partnership.",
        "Brand insight: ownership is felt, not contracted.",
        "Free resource: a CRM Health Check self-scoring sheet.",
        "Transformation: from ticket-raiser to platform owner."
      ],
      "AI-Curious Board": [
        "Avatar baseline: a board chair, CEO or CDO holding the question ‘what is our AI position?’.",
        "Antagonist: hype merchants selling AI as a destination instead of an operating capability.",
        "Brand insight: AI ambition matched to operating reality is the only ambition that lands.",
        "Free resource: an AI readiness map across data, process, platform and governance.",
        "Transformation: from board anxiety to board-funded strategy."
      ],
      "Failed Go-Live Operator": [
        "Avatar baseline: an Operations Director carrying the aftermath of a project they didn’t sponsor.",
        "Antagonist: the temptation to start again instead of recover.",
        "Brand insight: recovery is faster than restart — and the team needs the relief either way.",
        "Free resource: a post-go-live triage template.",
        "Transformation: from operational bleed to recovered platform."
      ],
      "£20m Scale-Up Founder": [
        "Avatar baseline: a fast-growth founder building the next chapter without breaking the current one.",
        "Antagonist: under-invested foundations that get found out at the next funding round.",
        "Brand insight: the systems of a £100m business get built when you’re £20m, not when you’re £100m.",
        "Free resource: a £100m operating model blueprint (one page).",
        "Transformation: from founder-led intuition to investor-grade operating model."
      ]
    }
    for key, label in SEGMENTS:
      H4(doc, label)
      BULLETS(doc, anchors[key])

    # USPs
    H2(doc, "USP Development")
    P(doc,
      "Digital Wisdom creates a new category: business-first technology transformation. It is not big-four strategy. It is not system integration. It is not vendor-aligned implementation. It is independent diagnostic, structured delivery and detachable partnership delivered together, with the same team, across the entire transformation lifecycle — designed to leave clients stronger when the engagement ends than when it began.")
    BULLETS(doc, [
      "Pulse Check before Tender — directional clarity before any procurement decision is made.",
      "Health Check before Transition — evidence base before commitment.",
      "Pre-Tender QA — vendor-neutral procurement readiness.",
      "Advisory for the lonely call — independent challenge before, during and after major decisions.",
      "Transformation Delivery with ownership transfer — capability stays inside the client.",
      "Business Evolution — continuous improvement on top of live systems.",
      "Managed Services as partnership — personalised support, not ticket queues.",
      "Detachable partnership model — designed to step back, not lock in.",
      "Five-pillar diagnostic — Project, Process, People, Technology, Data.",
      "Network philosophy — the right specialist, not a one-size-fits-all bench."
    ])

    H3(doc, "Reasons For Support")
    BULLETS(doc, [
      "Three named success stories — MRI Software, Winch Design, Royal College of Radiologists — each with attributed quotes from senior buyers.",
      "Five-pillar diagnostic framework already deployed in live engagements.",
      "Five-phase delivery methodology published and explained — Health Check, Transition Approach, Success Foundations, Digitally Transform, Continuous Evolution.",
      "Independent positioning — Digital Wisdom is not a system reseller and does not take vendor commissions.",
      "Founder voice — the Digital Wisdom Framework and podcast as ongoing thought-leadership evidence.",
      "Detachable partnerships as a stated commercial principle, not a marketing line."
    ])

    H2(doc, "Offer Tiers")
    H3(doc, "Low Risk")
    BULLETS(doc, [
      "Free 30-minute Discovery Conversation — direction-setting, no obligation.",
      "Free download: Pulse Check briefing or Pre-Tender QA checklist (lead-magnet pair).",
      "Paid Pulse Check — fixed-fee, 2–4 weeks, directional clarity."
    ])
    H3(doc, "Medium Risk")
    BULLETS(doc, [
      "Health Check engagement — fixed-fee, evidence-based, transition-ready.",
      "Pre-Tender Quality Assurance — phased, milestone-billed, money-back style ‘scope-fit’ guarantee.",
      "Advisory retainer — monthly, capped scope, executive-grade access."
    ])
    H3(doc, "High Risk")
    BULLETS(doc, [
      "Full Transformation Delivery engagement — outcome-priced, phased, multi-month.",
      "Business Evolution programme — quarterly improvement cycles.",
      "Managed Services partnership — annual, multi-tier, continuous improvement built in.",
      "Train-the-trainer / capability-build add-on — ownership transfer accelerator."
    ])
    H3(doc, "Accessories / Add-ons")
    BULLETS(doc, [
      "Trustee or board readout (one-off).",
      "AI readiness review.",
      "Pre-Tender QA accelerator pack (templates + 2 advisory sessions).",
      "Speaker / podcast appearance for client conferences.",
      "Specialist network introduction (free for clients in active engagements)."
    ])

    # Campaigns
    H2(doc, "Ten Campaign Ideas")
    campaigns = [
      ("Pause Before You Commit",
       "Long-form founder essay series on the cost of skipping the structured pause. Channels: LinkedIn founder content, Digital Wisdom podcast, weekly newsletter, sponsored CIO roundtables. Online locations: CIO/COO LinkedIn groups, IT Leaders Forum, Real IT, CIO Network UK, Bristol/London CIO meetups. How it reaches them: a single signature piece (‘The Most Expensive Decision in Your Transformation Is the One You Don’t Realise You’re Making’) cut into a four-week sequence with a free Pulse Check briefing as the lead magnet."),
      ("Detach by Design",
       "Multi-channel positioning campaign on the detachable partnership model. Channels: case-study video with MRI Software / Winch Design, paid LinkedIn distribution to CIO/COO audiences, founder-led conference talk. Online locations: Real IT, CIO 100, Procurex, professional services M&A communities. How it reaches them: a guest podcast tour and three speaker bookings supplied through DW’s network philosophy."),
      ("Health Check Before Tender",
       "Pre-procurement nurture campaign aimed at CIO/CFO/COO. Channels: founder LinkedIn series, gated download (‘What a Health Check Actually Tells You’), live webinar in partnership with a procurement community. Online locations: Procurement Excellence Network, CIPS communities, public-sector CIO Forum. How it reaches them: a four-week email nurture and a paired Pre-Tender QA accelerator pack."),
      ("The Royal Standard",
       "Sector-specific membership-body campaign featuring the Royal College of Radiologists case. Channels: trustees’ briefings, Charity IT Leaders, MemberWise, Association of Chief Executives of Voluntary Organisations (ACEVO). Online locations: AoC, Memberwise, Charity Comms. How it reaches them: trustee-grade options paper as a lead magnet, plus a paid speaker slot at a sector conference."),
      ("Recovery Roadmap",
       "Programme-recovery campaign for COO / Programme Director audiences. Channels: founder essay (‘What an Amber Programme Is Really Telling You’), gated diagnostic checklist, paid placements in PMI / APM communities. Online locations: PMI UK, APM, Programme Director LinkedIn groups. How it reaches them: a four-week sequence ending in a free recovery diagnosis conversation."),
      ("AI With a Foundation",
       "AI advisory campaign for boards and CDOs. Channels: founder thought-leadership piece (‘Why Your AI Project Will Fail Without Three Things You Don’t Want to Hear’), paid LinkedIn distribution, partner-network speaking slots. Online locations: TechUK, AI Forum, board chair networks. How it reaches them: a free AI readiness map (lead magnet) and an invite to a small-group strategy briefing."),
      ("Scale-Up Operating Model",
       "Scale-up campaign aimed at £15m–£40m founders and CEOs. Channels: founder Substack series, podcast guesting on scale-up shows, partnership with growth-equity LPs and operating partners. Online locations: scale-up CFO and COO networks, PE/VC operating partner communities. How it reaches them: a one-page £100m operating model blueprint as a lead magnet."),
      ("Built to Last",
       "Brand campaign reinforcing the founding belief — clarity, structure and heart. Channels: founder long-form essays, podcast, conference keynotes, brand video. Online locations: design and creative industry communities (echoing Winch Design proof point), professional services. How it reaches them: an emotionally resonant signature talk delivered at five sector events across 12 months."),
      ("Integration Playbook",
       "Acquisitive-mid-market campaign featuring MRI Software. Channels: PE-backed CEO and CFO direct outreach, sponsored M&A integration roundtables, M&A integration podcast guest tour. Online locations: PE operating partner networks, M&A Source, Real Deals. How it reaches them: a one-page acquisition Health Check structure as a lead magnet."),
      ("Wisdom Letter",
       "Weekly founder newsletter rooted in the Digital Wisdom Framework. Channels: Substack or owned newsletter platform, LinkedIn newsletter, podcast cross-promotion. Online locations: every other channel — newsletter is the connective tissue. How it reaches them: a signature voice that compounds — every essay becomes evergreen, every reader becomes a referral surface.")
    ]
    for title_, blurb in campaigns:
      H3(doc, title_)
      P(doc, blurb)

    P(doc, "Each campaign is designed to reinforce the same single promise — that transformation can be done with more clarity, more structure and more heart — and to direct different segments to the right Digital Wisdom service through a sequence of free, low-risk, then committed offers.", italic=True)


# =========================================================================
#                  SECTION III — BRAND STYLE GUIDE & VOICE
# =========================================================================

def section_three(doc):
    doc.add_page_break()
    H1(doc, "Section III — Brand Style Guide & Voice")

    H2(doc, "Visual Guidelines Framework")
    BULLETS(doc, [
      "Primary palette — Navy #0F1B2D, Warm White #FAF7F2, Muted Gold #B8935A, Stone #EFE9DE, Charcoal #1A1A1A.",
      "Type — Playfair Display for headings (serif, considered, premium-consulting register); Inter for body (sans, modern, clear).",
      "Photography — natural light, real people, real workplaces. Avoid stock-photo cliches of arrows, gears and holographic dashboards.",
      "Illustration — minimal, structural, line-based. No icons that look corporate-glossy.",
      "Layout — generous whitespace, narrow text columns, single column for long-form. Mirror the methodology: structure, clarity, restraint.",
      "Logo usage — primary lockup ‘Digital Wisdom’ with Gold accent on the second word; never on busy photography; minimum clear-space equal to the cap height.",
      "Creative file standards — vector AI/SVG for logo, TIFF/PNG for high-resolution print and web, JPEG only for compressed photography. Light-mode primary; dark-mode is acceptable on social media but never the website default.",
      "Communication style — confident, calm, plainspoken. Plain English. No buzzwords. No ‘turbocharge’, no ‘unlock’, no ‘game-changing’. The aim is to be the most grown-up voice in the room.",
      "Packaging and deliverables — every deliverable bears the methodology imprint: five-pillar diagnostic, five-phase delivery, seven core principles. Visuals reinforce structure."
    ])

    H2(doc, "Brand Personality — The Character Diamond")
    P(doc,
      "If Digital Wisdom were a person, they would be the senior advisor who has done this many times, never raises their voice, and always knows the second-order consequence of the decision the room is about to make.")
    BULLETS(doc, [
      "Calm under pressure — never panicked, never theatrical.",
      "Quietly opinionated — has a view, will share it, will not perform it.",
      "Deeply human — reads the room, names the tension, respects the people in it.",
      "Methodical — believes structure is a kindness.",
      "Honest — will tell you what you don’t want to hear, in private, before you have to find out in public.",
      "Generous — gives away the framework, charges for the application.",
      "Long-term — measures success in years, not quarters.",
      "Quietly proud of the craft — never boastful, always present."
    ])

    H2(doc, "AI Brand Voice & Identity")
    P(doc, "Used as a prompt prefix for any AI-generated draft on behalf of Digital Wisdom:", italic=True)
    CALLOUT(doc,
      "You are Digital Wisdom. Business first. Technology enabled. Built to last. Voice: calm, plainspoken, considered, never theatrical. Write with structure — short paragraphs, single ideas per line, restrained punctuation. Use serif-cadence prose: deliberate, measured, evidence-led. Never sell with hype. Always sell with reason. Refer to the methodology — Health Check, Transition Approach, Success Foundations, Digitally Transform, Continuous Evolution — and the seven core principles. Use British English. Avoid: ‘unlock’, ‘turbocharge’, ‘game-changing’, ‘best-in-class’, ‘robust’, ‘leverage’ as a verb, ‘deep dive’. Preferred verbs: shape, surface, clarify, structure, sustain.")

    H2(doc, "Channel Profiles")

    H3(doc, "Founder LinkedIn (Tim Clements)")
    P(doc,
      "Headline: ‘Helping organisations achieve their vision through technology — with clarity, structure and heart.’ About: a 4–6 paragraph founder essay framing the belief, the methodology, the evidence (clients, principles), and the invitation (Digital Wisdom website). Posting cadence: 3–5 long-form essays per week, anchored on segment insights, the methodology, podcast episodes, client lessons, and named industry conversations.")

    H3(doc, "Digital Wisdom LinkedIn Company Page")
    P(doc,
      "Tagline: ‘Business first. Technology enabled. Built to last.’ About: institutional mirror of the founder voice — third person, structural, evidence-led. Cadence: 3 posts/week mixing service stories, success-story extracts, podcast clips, framework explainers and event mentions.")

    H3(doc, "YouTube")
    P(doc,
      "Use case: methodology explainers, founder talks, full podcast episodes, conference talks. Production style: clean white set or natural light office, single host or two-shot, no over-produced graphics. Cadence: 2 long-form episodes/month + 4 shorts/month repurposed from each.")

    H3(doc, "Facebook")
    P(doc,
      "Use case: community and content repository, not primary acquisition. Cadence: 2 posts/week mirroring LinkedIn long-form summaries with conversational openers.")

    H3(doc, "Instagram")
    P(doc,
      "Use case: brand presence, founder presence and human side of the consultancy — behind the scenes, podcast guests, conference moments. Cadence: 3 posts and 4 stories/week. Aesthetic: warm, considered, no gimmicks.")

    H3(doc, "X / Twitter")
    P(doc,
      "Use case: founder commentary on transformation news, government digital strategy, AI policy. Cadence: 1 daily thoughtful post, 1 weekly thread.")

    H3(doc, "Pinterest")
    P(doc,
      "Use case: brand inspiration board for the visual standard — methodology graphics, framework diagrams, design references. Cadence: low (1–2 pins per week, curated).")

    H3(doc, "TikTok")
    P(doc,
      "Use case: optional, deferred — only if a founder vertical-video cadence is achievable. If pursued: 60-second extracted founder insights, no skits, no chasing trends.")

    H3(doc, "Website Bio (long form, About page)")
    P(doc,
      "‘Digital Wisdom was created from a belief that technology transformation can be done better. Too often, organisations invest heavily in systems but still experience confusion, poor adoption, fragmented processes, delivery risk and disappointing outcomes — not because technology lacks potential, but because transformation is often rushed, poorly aligned or disconnected from the people and operations it is meant to support. We believe there is a better way. A way where technology serves the business. Where people are supported through change. Where decisions are made with clarity. Where delivery is structured properly. Where organisations become stronger, more capable and more confident over time. That belief sits at the heart of Digital Wisdom. We help organisations achieve their vision through technology — with clarity, structure and heart.’")


# =========================================================================
#                    SECTION IV — SOCIAL MICRO-CONTENT
# =========================================================================

QUOTES = [
  "Transformation is not magic. It is method.",
  "Clarity is a kindness.",
  "We do not start with software. We start with the business outcome you are trying to achieve.",
  "The most expensive decision in your transformation is the one you don’t realise you’re making.",
  "Confidence in a deck is not the same as confidence in an outcome.",
  "The roadmap is rarely the bottleneck. The shared reality underneath it is.",
  "Go-live is when value creation starts — not when it ends.",
  "AI on broken process, broken data and broken adoption just gets you to broken faster.",
  "Detachable partnership is the highest standard of consultancy.",
  "If your partner walks away at go-live, you didn’t have a partner.",
  "A diagnostic is not paperwork. It is shared reality.",
  "Successful transformation leaves the organisation stronger than it found it.",
  "The integrator knows your configuration. Your business knowledge is rented from them every month you don’t build it inside.",
  "Vendor scale lowers some risks. It raises others.",
  "Structure is a form of respect.",
  "Heart means remembering that transformation affects people, not just systems.",
  "The cost of stepping back is days. The cost of not stepping back is months.",
  "Adoption is not a launch activity. It is a design activity.",
  "Better questions before better software.",
  "The best transformation leaders make decisions in the right sequence, not the fastest order.",
  "Capability inside the client is the real handover.",
  "Software amplifies how the business already works.",
  "There is no honest partnership without an honest steering meeting.",
  "Independent challenge is the cheapest insurance you’ll buy on a transformation.",
  "Business first. Technology enabled. Built to last."
]

CAPTIONS = [
  ("If transformation is not working for the customer, it is not working.",
   "A widescreen shot of a customer service representative reading something on screen and smiling, warm natural light, no logos."),
  ("Five pillars. One picture.",
   "A minimal line diagram of Project, Process, People, Technology and Data as overlapping circles, navy and gold on warm white."),
  ("The pause is the point.",
   "A monochrome image of an open notebook with a fountain pen resting on a single underlined sentence, soft light from the left."),
  ("This is what ownership looks like.",
   "An overhead shot of a leadership team gathered around a printed roadmap on a wooden table, hands gesturing, no faces shown."),
  ("Go-live is the start of value, not the end of work.",
   "A wide shot of an empty office after launch night — laptops closed, a single light still on, calm."),
  ("Independence beats charisma.",
   "A stark portrait of a single chair in a meeting room with a glass of water, soft window light, slight depth of field."),
  ("Detachable by design.",
   "Two hands gently separating two interlocking wooden blocks, warm wood, neutral background."),
  ("Clarity, structure, heart — in that order.",
   "Three minimal serif words stacked vertically on a textured warm-white paper, photographed at an angle."),
  ("Read the data before you read the deck.",
   "An over-the-shoulder shot of a CIO reading printed data tables marked with annotations."),
  ("The integrator that loves change orders is the integrator you should change.",
   "A wide flat-lay shot of a contract with three different highlighter colours."),
  ("Capability transfers when curiosity stays.",
   "A close-up of two pairs of hands at a whiteboard, mid-conversation, gestural, warm tones."),
  ("Heroic integrations are a tax. Repeatable integrations are an asset.",
   "A grid of identical wooden blocks neatly arranged, with one slightly different colour standing out — calm, structural."),
  ("If the steering meeting is calm, you are missing something.",
   "A blurred-motion image of a meeting room mid-discussion, hands in motion, calm faces."),
  ("Procurement isn’t discovery. Treat it like procurement.",
   "An organised desk with two stacks of paper labelled ‘Requirements’ and ‘Evidence’, warm light, considered composition."),
  ("Adoption is built in, not bolted on.",
   "An office wall with a structured visual showing process steps and humans co-located, drawn in line illustration."),
  ("The CRM is the contract. The relationship is everything else.",
   "A handshake photographed at the wrist level, neutral suiting, warm light."),
  ("Pulse Check first. Health Check next. Tender third.",
   "Three numbered card icons in a minimal flat-design row, navy and gold on warm white."),
  ("If you’re measuring milestones, you’re measuring intent. If you’re measuring value, you’re measuring outcome.",
   "An infographic-style image showing two timelines, one ending at go-live, one continuing through 6-12-18 months with value markers."),
  ("Network philosophy: the right specialist, not the convenient one.",
   "A constellation diagram with named expertise nodes connected by thin gold lines on dark navy background."),
  ("Honest partners hold honest meetings.",
   "Two people at a small table, one speaking, one listening intently, soft light, profile angle."),
  ("AI ambition deserves AI foundations.",
   "A still life of foundation stones with a single line drawing of a neural network above them."),
  ("The phrase ‘we’ll figure it out post go-live’ is a strategy admission.",
   "A wide shot of an unstaffed help desk at night, calm, slightly empty mood."),
  ("Structure is a kindness to your team.",
   "A clean blueprint laid out on a wooden table with a single coffee cup beside it."),
  ("Decision quality compounds. So does its absence.",
   "A photograph of two compounding curves drawn in chalk on a slate wall."),
  ("Business first. Technology enabled. Built to last.",
   "Brand wordmark over a soft photograph of a city skyline at dawn, gold accent on ‘Wisdom’.")
]

VIDEO_SCRIPTS = [
  "If your transformation programme has been amber for more than two months, it isn’t amber. It’s amber-coloured red. Three signs to look for, and what to do this week. (60s explainer.)",
  "Why your tender is going to come back disappointing — and what to fix before vendors respond. (60s Pre-Tender QA explainer.)",
  "Three reasons your CRM is becoming a glorified spreadsheet. (45s.)",
  "What a Pulse Check actually tells you in four weeks. (60s methodology explainer.)",
  "What a Health Check actually tells you in eight. (60s methodology explainer.)",
  "Why your integrator has more knowledge of your business than your own team — and why that matters more than you think. (75s essay.)",
  "Three questions to ask before you hire an integrator. (45s.)",
  "Three questions to ask your existing integrator. (45s.)",
  "The structured pause: the cheapest way to save a transformation. (60s.)",
  "AI on broken data. A short story about why it doesn’t work. (60s.)",
  "What ‘detachable partnership’ actually means. (45s.)",
  "What the seven core principles of Digital Wisdom mean for your transformation. (90s.)",
  "Going to market with a tender — three slides to add before you issue it. (60s.)",
  "What value measurement looks like 6, 12 and 18 months after go-live. (60s.)",
  "Why the COO should be in the steering meeting from week one. (45s.)",
  "Three signs the steering meeting has gone polite. (45s.)",
  "If you’re re-baselining a programme, here are the three sentences to open with. (60s.)",
  "Three things a board should hear from a CDO planning an AI investment. (60s.)",
  "Why ‘capability transfer’ is not a slide. (45s.)",
  "Three things the Royal College of Radiologists learnt. (60s case-study extract.)",
  "Three things MRI Software learnt about repeatable integration. (60s case-study extract.)",
  "Three things Winch Design learnt about CRM ownership. (60s case-study extract.)",
  "What ‘business first’ actually changes in a tender response. (45s.)",
  "How to make a phased benefit case the audit committee will believe. (60s.)",
  "Five-pillar diagnostic in 90 seconds. (90s explainer.)"
]

LISTICLES = [
  "7 sentences your steering meeting needs to start with.",
  "5 questions to ask before you commit to a CRM replacement.",
  "10 phrases that should be banned from a transformation proposal.",
  "6 signals that an amber RAG is actually red.",
  "4 ways your data is lying to your dashboard.",
  "3 reasons every transformation needs a Pulse Check first.",
  "8 indicators that your partner is not detachable.",
  "5 things a Pre-Tender QA will surface that vendors won’t.",
  "7 conversations your CIO is having that the CFO needs to hear.",
  "10 phrases on your tender that are giving your real budget away.",
  "5 hidden costs of vendor lock-in.",
  "6 quiet signs of post-go-live drift.",
  "4 sentences that mean your scope is creeping.",
  "9 questions a trustee should ask about a CRM upgrade.",
  "7 transformation horror stories every CIO should read.",
  "5 reasons your AI project will fail without three foundations.",
  "6 sentences a Programme Director can use to re-baseline a stalled programme.",
  "10 hidden assumptions in your transformation business case.",
  "5 ways to measure value 18 months after go-live.",
  "7 questions your audit committee will ask if you let them.",
  "4 ways an independent advisor pays for themselves twice.",
  "6 indicators that your CRM ownership has slipped.",
  "5 things a recovery diagnostic will reveal that nothing else will.",
  "8 conversations every founder needs before the next funding round.",
  "10 sentences a great steering meeting actually contains."
]

QUICK_TIPS = [
  "Tip: before you brief vendors, decide whether you’re looking for fit or features. The brief reads differently.",
  "Tip: name the second-order consequence of every decision in the steering meeting.",
  "Tip: every six weeks, write down what would have to be true for the programme to fail. Read it aloud.",
  "Tip: rotate the chair of the steering meeting once a quarter. The room hears different things.",
  "Tip: your CRM is healthy if a new starter can find the most important record on it within a minute.",
  "Tip: your data is healthy if the same report reconciles in two systems on the same day.",
  "Tip: your governance is healthy if the meeting ends with decisions, not actions.",
  "Tip: your partner is healthy if their first email after go-live is about value, not invoicing.",
  "Tip: keep a personal log of decisions you wish you’d challenged. It will become your sharpest leadership instrument.",
  "Tip: print your business case. Read it aloud. If it doesn’t survive being read aloud, it won’t survive the audit committee.",
  "Tip: name your top three risks weekly. If they don’t change, you’re not looking hard enough.",
  "Tip: schedule a value review six months after go-live before go-live happens.",
  "Tip: separate the decision rights document from the RACI. The first matters more.",
  "Tip: ask one supplier ‘how would we know in 12 months whether this was a good decision?’ Listen to the answer.",
  "Tip: if a phrase reappears in three steering meetings unchanged, it’s a risk in waiting.",
  "Tip: take three named members of your team to every advisor meeting. Capability transfers in rooms, not reports.",
  "Tip: do the diagnostic before the all-hands. Lead with evidence.",
  "Tip: pick the integration that loses you a battle to keep the war.",
  "Tip: make the value measurement framework a board paper before procurement closes.",
  "Tip: archive the dashboard you stopped looking at and ask why.",
  "Tip: if your supplier escalates internally, ask their internal stakeholders the same questions.",
  "Tip: before AI, audit your data lineage on the top three use cases.",
  "Tip: separate adoption from training. Training is content. Adoption is design.",
  "Tip: write the post-go-live press release before contracting. If you can’t, your case isn’t ready.",
  "Tip: pause is policy. Build the pause into the schedule before momentum makes it harder."
]


def section_four(doc):
    doc.add_page_break()
    H1(doc, "Section IV — Social Micro-Content")
    P(doc,
      "Ready-to-deploy raw material — quotes, captions with image prompts, video scripts, listicle headlines and quick tips — sized for LinkedIn, Instagram, YouTube and X.",
      italic=True)

    H2(doc, "25 Thought-Provoking Quotes")
    for i, q in enumerate(QUOTES, 1):
      P(doc, f"{i:02d}. {q}")

    H2(doc, "25 Image Captions with Image Prompts")
    for i, (cap, prompt) in enumerate(CAPTIONS, 1):
      H3(doc, f"{i:02d}. {cap}")
      P(doc, f"Image prompt: {prompt}", italic=True)

    H2(doc, "25 Short Video Scripts (≤90s)")
    for i, vs in enumerate(VIDEO_SCRIPTS, 1):
      P(doc, f"{i:02d}. {vs}")

    H2(doc, "25 Listicle Headlines")
    for i, lh in enumerate(LISTICLES, 1):
      P(doc, f"{i:02d}. {lh}")

    H2(doc, "25 Quick Tips")
    for i, qt in enumerate(QUICK_TIPS, 1):
      P(doc, f"{i:02d}. {qt}")


# =========================================================================
#               SECTION V — WH BRAINSTORMING QUESTIONS
# =========================================================================

TOPICS = [
  "The structured pause before transformation",
  "Pre-Tender Quality Assurance",
  "Detachable partnerships",
  "The five-pillar diagnostic",
  "The five-phase delivery methodology",
  "Adoption as a design activity",
  "AI readiness for mid-market and enterprise",
  "Recovering a stalled transformation",
  "CRM ownership and the post-go-live drift",
  "Operating-model design for £20m–£100m businesses"
]

POSITIVE_TEMPLATES = [
  ("Who", "benefits most when this is done well?"),
  ("What", "good looks like when this is in place?"),
  ("Where", "in the organisation does the value show up first?"),
  ("When", "in the transformation lifecycle should this happen?"),
  ("How", "do leaders sequence the work?"),
  ("Why", "do organisations that get this right outperform?")
]

NEGATIVE_TEMPLATES = [
  ("Who", "loses out when this is skipped?"),
  ("What", "goes wrong in the absence of this?"),
  ("Where", "in the programme does the cost surface?"),
  ("When", "is it usually too late to fix?"),
  ("How", "do leaders rationalise not doing it?"),
  ("Why", "do organisations that skip this typically underperform?")
]

POSITIVE_ANSWERS = {
  "The structured pause before transformation": [
    "Who: leadership teams who avoid an irreversible decision, internal teams who keep their nerve, and customers who get a better journey.",
    "What: a shared, evidence-based view of current reality across project, process, people, technology and data.",
    "Where: in steering meetings, audit committees and supplier rooms — the conversations get faster.",
    "When: before procurement, before mobilisation, before recovery, before the next platform decision.",
    "How: a Pulse Check or Health Check installed before commitment, with leadership readout at the end.",
    "Why: because momentum without alignment is risk."
  ],
  "Pre-Tender Quality Assurance": [
    "Who: CIOs, CFOs and procurement leaders who need to defend a procurement decision.",
    "What: a tender document built around outcomes, with evaluation criteria that produce comparable, honest responses.",
    "Where: in the procurement workspace before any RFP is issued.",
    "When: at the start of the buying process, weeks before vendor briefings.",
    "How: outcome definition, requirements maturity check, risk surfacing, evaluation framework design.",
    "Why: because better questions get better answers."
  ],
  "Detachable partnerships": [
    "Who: clients who want optionality and partners who back themselves on the work.",
    "What: an engagement model designed to leave the client stronger and the relationship optional.",
    "Where: in every commercial conversation, statement of work and capability transfer plan.",
    "When: from day one of any engagement.",
    "How: explicit detach points, capability transfer roadmap, knowledge artefacts owned by the client.",
    "Why: because detachable is the highest standard of consultancy."
  ],
  "The five-pillar diagnostic": [
    "Who: any organisation considering a major change.",
    "What: a structured view across Project, Process, People, Technology and Data.",
    "Where: across every functional area touched by the change.",
    "When: before commitment, before procurement, before re-baselining, before recovery.",
    "How: targeted conversations, workshops, artefact review and a leadership readout.",
    "Why: because transformation rarely succeeds or fails in one area alone."
  ],
  "The five-phase delivery methodology": [
    "Who: programme directors and executive sponsors looking for structure.",
    "What: Health Check, Transition Approach, Success Foundations, Digitally Transform, Continuous Evolution.",
    "Where: at every governance touchpoint across the programme.",
    "When: from before mobilisation through to 18 months after go-live.",
    "How: phase-gated, evidence-based, designed to flex around the organisation.",
    "Why: because structured does not have to mean rigid."
  ],
  "Adoption as a design activity": [
    "Who: change leads, product owners and operational managers.",
    "What: the integrated design of behavioural and technical change in parallel.",
    "Where: across every workflow, role and customer journey touched by the change.",
    "When: from the start of design — not the start of training.",
    "How: human-centred design, journey mapping, working-with-the-system pilots, manager enablement.",
    "Why: because adoption is the difference between go-live and value."
  ],
  "AI readiness for mid-market and enterprise": [
    "Who: CDOs, CIOs and boards considering AI investments.",
    "What: an honest map of where AI can land and what foundations are missing.",
    "Where: across data, process, platform and governance.",
    "When: before any AI vendor is selected.",
    "How: AI readiness review, use-case sequencing and governance design.",
    "Why: because AI on broken foundations creates faster broken outcomes."
  ],
  "Recovering a stalled transformation": [
    "Who: programme directors, COOs and CIOs holding inherited risk.",
    "What: a fast, independent read of trajectory and a sequenced recovery plan.",
    "Where: in the steering room and the operations floor in equal measure.",
    "When: as soon as RAG has been amber for more than two months.",
    "How: a focused Pulse Check, then a recovery roadmap, then optional delivery support.",
    "Why: because recovery is faster, cheaper and more dignified than restart."
  ],
  "CRM ownership and the post-go-live drift": [
    "Who: heads of CRM, sales operations, member services and customer experience.",
    "What: a structured way to take ownership of a live CRM that has drifted.",
    "Where: in releases, governance, support and adoption.",
    "When: as soon as the supplier’s focus visibly shifts.",
    "How: Health Check, Microsoft (or vendor) Wave Management, personalised support.",
    "Why: because ownership is the difference between an asset and a liability."
  ],
  "Operating-model design for £20m–£100m businesses": [
    "Who: scale-up founders, CEOs and operating partners.",
    "What: the systems and operating model that will support a £100m business — designed at £20m.",
    "Where: across CRM, ERP, data, analytics, automation and human operating model.",
    "When: before the next funding round or major leadership hire.",
    "How: Advisory + Business Evolution.",
    "Why: because under-invested foundations get found out at scale."
  ]
}

NEGATIVE_ANSWERS = {
  "The structured pause before transformation": [
    "Who: leaders who lose their nerve, teams who lose their faith, customers who lose patience.",
    "What: assumption-led requirements, vendor-shaped tenders, premature procurement.",
    "Where: in steering meetings that become audits of the last decision.",
    "When: usually six months in, when the cost of correction is many times the cost of the original pause.",
    "How: by mistaking activity for progress.",
    "Why: because momentum without alignment is risk."
  ],
  "Pre-Tender Quality Assurance": [
    "Who: organisations who end up procuring the platform they didn’t need.",
    "What: a tender written from the vendor’s feature set, not the organisation’s outcome set.",
    "Where: in the gap between commercial signature and operational reality.",
    "When: at contract day, when the optionality has already been spent.",
    "How: by trusting that the procurement process will discover what wasn’t defined.",
    "Why: because cheaper compliance is more expensive than honest design."
  ],
  "Detachable partnerships": [
    "Who: clients who become dependent and partners who become defensive.",
    "What: lock-in, change orders, declining transparency.",
    "Where: in every renewal and every escalation.",
    "When: 12–18 months in, when the relationship hardens.",
    "How: by allowing one supplier to own design, build, run and support.",
    "Why: because optionality is a strategic asset that erodes silently when not designed in."
  ],
  "The five-pillar diagnostic": [
    "Who: leaders who solve the wrong problem.",
    "What: missing risks, missing assumptions, missing dependencies.",
    "Where: the symptoms appear in one pillar — the cause sits in another.",
    "When: late, when the cost of correction has compounded.",
    "How: by reviewing one area in isolation and assuming the others will hold.",
    "Why: because transformation rarely fails on one axis alone."
  ],
  "The five-phase delivery methodology": [
    "Who: teams who reinvent the wheel under pressure.",
    "What: drift between strategy and delivery, between design and adoption.",
    "Where: in the white space between phases.",
    "When: when a phase is skipped under deadline pressure.",
    "How: by treating method as overhead instead of acceleration.",
    "Why: because structure is what allows speed without recklessness."
  ],
  "Adoption as a design activity": [
    "Who: users who are blamed for not adopting.",
    "What: training without behaviour change.",
    "Where: in workarounds, shadow systems and quietly disengaged teams.",
    "When: post-go-live, when the cost of adoption design is many times the cost of fixing it earlier.",
    "How: by treating adoption as the change manager’s job, not the design team’s.",
    "Why: because product without adoption is a sunk cost."
  ],
  "AI readiness for mid-market and enterprise": [
    "Who: boards investing in AI before the foundations are ready.",
    "What: model performance that decays, governance gaps, ethics exposure.",
    "Where: in regulators’ in-trays and headlines.",
    "When: 6–12 months after launch, when reality catches up with ambition.",
    "How: by selecting AI vendors before doing data, process and platform readiness.",
    "Why: because AI ambition matched to operating reality is the only ambition that lands."
  ],
  "Recovering a stalled transformation": [
    "Who: leaders who get blamed for the inheritance.",
    "What: deeper losses — adoption, talent, customer experience, board confidence.",
    "Where: in operational metrics, employee engagement scores and customer churn.",
    "When: when amber becomes red without anyone wanting to say it.",
    "How: by repeating the original assumption set instead of revisiting it.",
    "Why: because recovery, like decision quality, compounds — for or against you."
  ],
  "CRM ownership and the post-go-live drift": [
    "Who: heads of CRM who become ticket-raisers.",
    "What: declining data quality, declining adoption, declining trust.",
    "Where: in records nobody updates and reports nobody believes.",
    "When: 12–24 months after go-live, when the supplier’s attention has moved on.",
    "How: by relying on reactive support and never reclaiming the platform.",
    "Why: because the relationship to your CRM is the relationship to your customer."
  ],
  "Operating-model design for £20m–£100m businesses": [
    "Who: founders who hit a ceiling they could not see coming.",
    "What: stalled scaling, founder burnout, investor doubt.",
    "Where: in the gap between £20m systems and £100m demands.",
    "When: at the next funding round, where the operating model will be the question.",
    "How: by promoting in-function rather than designing cross-function.",
    "Why: because under-invested foundations get found out at scale."
  ]
}


def section_five(doc):
    doc.add_page_break()
    H1(doc, "Section V — WH Brainstorming Questions")
    P(doc,
      "Ten topic ideas. For each, six positive (what good looks like) and six negative (what bad looks like) Who/What/Where/When/How/Why questions, with concise answers. Use as the question architecture for every long-form essay, podcast episode, webinar and pitch.",
      italic=True)

    P(doc, "10 Topic Ideas:")
    BULLETS(doc, TOPICS, numbered=True)

    for idx, topic in enumerate(TOPICS, 1):
      H2(doc, f"Topic {idx:02d}: {topic}")
      H3(doc, "Positive questions")
      for (wh, q), ans in zip(POSITIVE_TEMPLATES, POSITIVE_ANSWERS[topic]):
        P(doc, f"{wh} — {q}", bold=True)
        P(doc, ans, indent=True)
      H3(doc, "Negative questions")
      for (wh, q), ans in zip(NEGATIVE_TEMPLATES, NEGATIVE_ANSWERS[topic]):
        P(doc, f"{wh} — {q}", bold=True)
        P(doc, ans, indent=True)


# =========================================================================
#                  SECTION VI — IMPLEMENTATION GUIDE
# =========================================================================

def section_six(doc):
    doc.add_page_break()
    H1(doc, "Section VI — Implementation Guide")

    H2(doc, "Executive Summary of the Blueprint")
    P(doc,
      "Digital Wisdom is positioned to occupy a category that does not yet have a clean name in the UK technology transformation market: business-first, structured, detachable transformation partnership. The buyer is identifiable, reachable, and ready — and the language to reach them is now operationalised across messaging, segments, sales arguments, channel profiles, social micro-content and topic architecture.")
    P(doc,
      "The market itself is large, fragmented and quietly dissatisfied with its options. Big-four strategy houses, system integrators, vendor-led implementations and day-rate interim consultants each leave a piece of the buyer’s need unmet. The opportunity is to be the partner that is small enough to be human, structured enough to be defensible, and senior enough to be trusted — and to scale that proposition without abandoning its founding voice.")

    H2(doc, "Master Buyer’s Brief — Implementation Actions")
    BULLETS(doc, [
      "Use the Goals / Complaints / Topics language as the keyword spine for the website, SEO, paid social and newsletter content.",
      "Translate the ten Offer Targets into named segment landing pages — each with a tailored hero, problem framing and CTA into the right service.",
      "Build a CRM lead-source taxonomy mapped to the ten segments so every inbound enquiry can be tagged.",
      "Use the Psychosocial Deep-Dive as the brief for the founder’s next four LinkedIn essays — one essay per Dream, Objection, Fear and Promise theme.",
      "Audit the Digital Wisdom website (including the one we have just built) against the language in this brief — line-edit the homepage, services and capabilities pages with the buyer’s words.",
      "Codify the seven Core Principles as a visible commercial proposition (currently a brand value — uplift to a procurement-grade promise).",
      "Create a one-page Pulse Check briefing as the primary top-of-funnel lead magnet."
    ])

    H2(doc, "Creative Brief — Implementation Actions")
    BULLETS(doc, [
      "Use the ten Sales Argument essays as the seed copy for ten long-form founder articles — one per segment, published over ten weeks.",
      "Convert each Sales Argument into a 60-second video script and a paired carousel post.",
      "Build a USP page on the website explaining the new category — ‘business-first technology transformation’.",
      "Roll out the three Offer Tiers across the services menu: every page should clearly indicate the low-risk entry point.",
      "Run two of the ten Campaigns in Q1 — ‘Pause Before You Commit’ and ‘Health Check Before Tender’ — as a first wave.",
      "Diary three speaker bookings using the founder’s network philosophy as part of the ‘Detach by Design’ campaign."
    ])

    H2(doc, "Brand Voice — Implementation Actions")
    BULLETS(doc, [
      "Save the AI Brand Voice prompt into Tim’s voice profile skill and into every content workflow.",
      "Refresh the founder LinkedIn About section using the Brand Personality and Audience prompts in this brief.",
      "Update Digital Wisdom’s LinkedIn company page tagline and About copy to mirror the website voice.",
      "Brief the design partner on the visual standard before commissioning new collateral or assets.",
      "Forbid the use of the banned phrase list (‘unlock’, ‘turbocharge’, ‘game-changing’, ‘best-in-class’, ‘robust’, ‘leverage’ as a verb, ‘deep dive’) across the next six months of content."
    ])

    H2(doc, "Social Micro-Content — Implementation Actions")
    BULLETS(doc, [
      "Schedule the 25 Quotes across 12 weeks of LinkedIn at two per week.",
      "Commission or generate visuals for the 25 Captions in batches of five.",
      "Film the 25 Video Scripts in two recording sessions (12 + 13).",
      "Convert the 25 Listicle Headlines into a Substack/LinkedIn newsletter calendar.",
      "Convert the 25 Quick Tips into a daily-tip LinkedIn series for one calendar month."
    ])

    H2(doc, "WH Brainstorming — Implementation Actions")
    BULLETS(doc, [
      "Treat the ten Topics as the editorial backbone of the Digital Wisdom newsletter and podcast.",
      "Pair each topic with one podcast episode and one paired long-form article (10 episodes / 10 essays).",
      "Map each topic to a Digital Wisdom service so every piece of thought leadership has a commercial home.",
      "Use the negative-question answers as the discovery questions in early sales conversations."
    ])

    H2(doc, "30 / 60 / 90 Day Activation Plan")
    H3(doc, "First 30 days")
    BULLETS(doc, [
      "Publish three founder LinkedIn essays anchored on the Dreams, Objections and Ultimate Fear themes.",
      "Deploy the homepage and services pages already built; ensure brand voice line-edit pass is complete.",
      "Issue the Pulse Check briefing as the first lead magnet, gated behind a single-question form.",
      "Set up the CRM lead-source taxonomy mapped to the ten Offer Targets.",
      "Run a small founder LinkedIn ads pilot targeting CIOs and COOs in the UK at £30m–£500m turnover."
    ])
    H3(doc, "Days 31–60")
    BULLETS(doc, [
      "Launch ‘Pause Before You Commit’ campaign — four-week LinkedIn series + email nurture.",
      "Publish two podcast episodes on topics 01 (the structured pause) and 02 (Pre-Tender QA).",
      "Begin booking three speaker slots for Q3 using the Detach by Design narrative.",
      "Roll out the ten segment-specific landing pages with Sales Argument copy.",
      "Begin the Wisdom Letter — weekly founder newsletter, anchor cadence."
    ])
    H3(doc, "Days 61–90")
    BULLETS(doc, [
      "Run ‘Health Check Before Tender’ campaign in partnership with a procurement community.",
      "Publish first two case-study extracts as video clips (MRI Software + Winch Design).",
      "Map and contact the top 100 named CIO/COO/CDO/CFO targets across the ten segments.",
      "Hold an in-person founder-hosted dinner for 8–12 named buyers as the first relational moment.",
      "Review CRM tagging, pipeline movement and conversion data; adjust segment-page copy accordingly."
    ])

    H2(doc, "Closing Statement")
    CALLOUT(doc,
      "Now that you’ve got the recipe, it’s time to run it on your own. Thank you for choosing the MarketSauce® framework for your content development needs. We’re thankful to have played a part in accelerating your ideas into impactful actions. Your wins are what drive Digital Wisdom forward — clarity, structure and heart, applied at every stage.")


# =========================================================================
#                             MAIN
# =========================================================================

def main():
    doc = setup_doc()
    add_cover(doc)
    diary_intro(doc)
    section_one(doc)
    section_two(doc)
    section_three(doc)
    section_four(doc)
    section_five(doc)
    section_six(doc)

    out = "/sessions/sharp-admiring-hawking/mnt/DIGITAL WISDOM/MarketSauce_Blueprint_Digital_Wisdom.docx"
    doc.save(out)
    print(f"Saved: {out}")


if __name__ == "__main__":
    main()
