#!/usr/bin/env python3
"""
Digital Wisdom — static site generator.

Reads structured content from extracted .txt files (each .docx parsed into
[Style] lines) and emits clean HTML pages with a shared header/footer and
premium-consulting styling.

Run from the repo root:
    python3 build.py
"""

import os
import re
import html
from pathlib import Path

ROOT = Path(__file__).parent.resolve()
SRC = Path("/sessions/sharp-admiring-hawking/mnt/outputs/extracted")
ASSETS_PREFIX = ""  # relative path prefix from page to /assets


# ---------------------------------------------------------------------------
# Header / Footer / Page shell
# ---------------------------------------------------------------------------

def head(title, description, asset_prefix=""):
    return f'''<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>{html.escape(title)} — Digital Wisdom</title>
  <meta name="description" content="{html.escape(description)}">
  <link rel="preconnect" href="https://fonts.googleapis.com">
  <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
  <link href="https://fonts.googleapis.com/css2?family=Playfair+Display:ital,wght@0,400;0,500;0,600;1,400&family=Inter:wght@400;500;600;700&display=swap" rel="stylesheet">
  <link rel="stylesheet" href="{asset_prefix}assets/css/style.css">
  <link rel="icon" href="data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 100 100'%3E%3Crect width='100' height='100' fill='%230F1B2D'/%3E%3Ctext x='50' y='68' text-anchor='middle' font-family='Georgia' font-size='62' fill='%23B8935A'%3EDW%3C/text%3E%3C/svg%3E">
</head>
<body>
'''


def header(asset_prefix=""):
    p = asset_prefix
    return f'''<header class="site-header">
  <div class="nav-wrap">
    <a href="{p}index.html" class="brand">Digital <span>Wisdom</span></a>
    <button class="nav-toggle" aria-label="Toggle menu" aria-expanded="false">☰</button>
    <ul class="nav-links">
      <li><a href="{p}services/">Services</a></li>
      <li><a href="{p}capabilities/">Capabilities</a></li>
      <li><a href="{p}thought-leadership/">Thought Leadership</a></li>
      <li><a href="{p}success-stories/">Success Stories</a></li>
      <li><a href="{p}about/">About</a></li>
      <li><a href="{p}contact/" class="nav-cta">Speak to us</a></li>
    </ul>
  </div>
</header>
'''


def footer(asset_prefix=""):
    p = asset_prefix
    return f'''<footer class="site-footer">
  <div class="container">
    <div class="footer-brand">
      <div class="brand">Digital <span style="color:#B8935A">Wisdom</span></div>
      <p style="margin-top:1rem">Business-first technology transformation, built to last. We help organisations move from complexity to clarity, from uncertainty to confidence, and from technology-led change to business-led transformation.</p>
    </div>
    <div>
      <h5>Services</h5>
      <ul>
        <li><a href="{p}services/diagnostic.html">Diagnostic Services</a></li>
        <li><a href="{p}services/pre-tender-qa.html">Pre-Tender QA</a></li>
        <li><a href="{p}services/advisory.html">Advisory Services</a></li>
        <li><a href="{p}services/transformation-delivery.html">Transformation Delivery</a></li>
        <li><a href="{p}services/business-evolution.html">Business Evolution</a></li>
        <li><a href="{p}services/managed-services.html">Managed Services</a></li>
      </ul>
    </div>
    <div>
      <h5>Capabilities</h5>
      <ul>
        <li><a href="{p}capabilities/crm.html">CRM</a></li>
        <li><a href="{p}capabilities/erp.html">ERP</a></li>
        <li><a href="{p}capabilities/data-and-ai.html">Data and AI</a></li>
        <li><a href="{p}capabilities/integration.html">Integration</a></li>
        <li><a href="{p}capabilities/digital-experience.html">Digital Experience</a></li>
        <li><a href="{p}capabilities/automation.html">Automation</a></li>
      </ul>
    </div>
    <div>
      <h5>Discover</h5>
      <ul>
        <li><a href="{p}about/">About</a></li>
        <li><a href="{p}about/delivery-methodology.html">Delivery Methodology</a></li>
        <li><a href="{p}about/core-principles.html">Core Principles</a></li>
        <li><a href="{p}thought-leadership/framework.html">Digital Wisdom Framework</a></li>
        <li><a href="{p}thought-leadership/podcast.html">Podcast</a></li>
        <li><a href="{p}contact/">Contact</a></li>
        <li><a href="{p}contact/join.html">Join Digital Wisdom</a></li>
      </ul>
    </div>
  </div>
  <div class="footer-bottom">
    <span>© Digital Wisdom. Business first. Technology enabled. Built to last.</span>
    <span>Clarity. Structure. Heart.</span>
  </div>
</footer>
<script src="{p}assets/js/main.js"></script>
</body>
</html>
'''


def page(title, description, body, asset_prefix=""):
    return head(title, description, asset_prefix) + header(asset_prefix) + body + footer(asset_prefix)


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def esc(s):
    return html.escape(s)


def parse_blocks(filepath):
    """Return list of (style, text) tuples from extracted .txt."""
    blocks = []
    with open(filepath) as f:
        for line in f:
            line = line.rstrip("\n")
            m = re.match(r"\[([^\]]+)\] (.*)", line)
            if m:
                blocks.append((m.group(1), m.group(2)))
    return blocks


def split_strap(blocks):
    """First Normal = title; second Normal (short, no period) = strapline."""
    title = ""
    strap = ""
    body_start = 0
    for i, (style, txt) in enumerate(blocks):
        if style == "Normal" and not title:
            title = txt
            body_start = i + 1
            # peek next
            if i + 1 < len(blocks):
                nstyle, ntxt = blocks[i + 1]
                if nstyle == "Normal" and len(ntxt) < 110 and not ntxt.endswith(".") and "CTA:" not in ntxt:
                    strap = ntxt
                    body_start = i + 2
            break
    return title, strap, blocks[body_start:]


def render_long_form(blocks):
    """Convert remaining blocks into HTML content for content-body."""
    out = []
    i = 0
    n = len(blocks)
    while i < n:
        style, txt = blocks[i]

        # CTA line → button
        if txt.startswith("CTA:"):
            label = txt[4:].strip()
            out.append(f'<p><a href="../contact/" class="btn btn-secondary">{esc(label)}</a></p>')
            i += 1
            continue

        # Quote (lines wrapped in curly quotes)
        if txt.startswith("“") or txt.startswith('"'):
            cite = ""
            quote = txt.strip("“”\"")
            # next line is cite
            if i + 1 < n and blocks[i + 1][0] == "Normal" and "," in blocks[i + 1][1]:
                cite = blocks[i + 1][1]
                i += 2
            else:
                i += 1
            out.append(f'<div class="testimonial"><blockquote>“{esc(quote)}”</blockquote><cite>{esc(cite)}</cite></div>')
            continue

        # List paragraph: gather all consecutive list paragraphs
        if style == "List Paragraph":
            items = [txt]
            j = i + 1
            while j < n and blocks[j][0] == "List Paragraph":
                items.append(blocks[j][1])
                j += 1
            li_html = "\n".join(f"  <li>{esc(item)}</li>" for item in items)
            out.append(f'<ul class="bullet-list">\n{li_html}\n</ul>')
            i = j
            continue

        # Heading detection: short, no full-stop end, followed by more Normal text
        # OR matches a known heading pattern (single line, capitalised, <80 chars)
        if style == "Normal":
            is_heading = (
                len(txt) < 90
                and not txt.endswith(".")
                and not txt.endswith(",")
                and not txt.endswith(":")
                and not txt.startswith("CTA:")
                and i + 1 < n
                and blocks[i + 1][0] in ("Normal", "List Paragraph")
            )
            # Avoid treating long content as heading
            # Check if next line is a "subheading-like" lead-in
            if is_heading:
                # Heuristic: heading if it's a phrase (no internal full stops, no quoted)
                if "." not in txt[:-1] and len(txt.split()) <= 12:
                    # Could be H2 or sub-heading
                    out.append(f'<h3>{esc(txt)}</h3>')
                    i += 1
                    continue

            # Default paragraph
            out.append(f'<p>{esc(txt)}</p>')
            i += 1
            continue

        # Table cell content - just render as paragraph
        if style == "Table":
            out.append(f'<p>{esc(txt)}</p>')
            i += 1
            continue

        i += 1

    return "\n".join(out)


def long_form_page(title, strap, body_html, asset_prefix="../", breadcrumb=None, related_links=None):
    """Standard long-form content page with hero + body."""
    crumb_html = ""
    if breadcrumb:
        parts = []
        for i, (label, href) in enumerate(breadcrumb):
            if href:
                parts.append(f'<a href="{href}">{esc(label)}</a>')
            else:
                parts.append(esc(label))
        crumb_html = '<div class="breadcrumb">' + '<span class="sep">/</span>'.join(parts) + '</div>'

    related_html = ""
    if related_links:
        items = "\n".join(
            f'<li><a href="{h}">{esc(l)}</a></li>' for l, h in related_links
        )
        related_html = f'''
<section class="bg-stone">
  <div class="container-narrow">
    <h3 style="margin-bottom:1.25rem">Continue exploring</h3>
    <ul class="bullet-list">{items}</ul>
  </div>
</section>'''

    body = f'''
<section class="hero">
  <div class="container">
    <div class="hero-inner">
      {crumb_html}
      <h1>{esc(title)}</h1>
      {('<p class="lead">' + esc(strap) + '</p>') if strap else ''}
    </div>
  </div>
</section>
<section class="bg-paper">
  <div class="container">
    <div class="content-body">
      {body_html}
    </div>
  </div>
</section>
{related_html}
<section class="final-cta">
  <div class="container">
    <h2>Talk to Digital Wisdom</h2>
    <p>Tell us what you are trying to achieve. We help you understand the right starting point and shape a practical route forward.</p>
    <a href="{asset_prefix}contact/" class="btn btn-primary">Speak to Digital Wisdom</a>
  </div>
</section>
'''
    return page(title, strap or title, body, asset_prefix)


# ---------------------------------------------------------------------------
# HOMEPAGE — hand-crafted
# ---------------------------------------------------------------------------

def build_homepage():
    body = '''
<section class="hero">
  <div class="container">
    <div class="hero-inner">
      <div class="eyebrow">Business first. Technology enabled. Built to last.</div>
      <h1>Achieving your vision through technology.</h1>
      <p class="lead">Digital Wisdom helps organisations improve, modernise and transform through technology, data and operational change — with clarity, structure and heart.</p>
      <div class="hero-actions">
        <a href="contact/" class="btn btn-primary">Speak to Digital Wisdom</a>
        <a href="services/" class="btn btn-secondary">Explore our services</a>
      </div>
    </div>
  </div>
</section>

<section class="bg-paper">
  <div class="container">
    <div class="two-col">
      <div>
        <div class="section-tag">What we do</div>
        <h2>Technology transformation that makes your organisation work better.</h2>
      </div>
      <div>
        <p class="lead">Not just technically, but commercially, operationally and humanly.</p>
        <p>When transformation is done well, customers experience clearer journeys, teams feel supported by the systems they use, leaders gain better visibility, and the organisation becomes more efficient, adaptable and confident.</p>
        <ul class="bullet-list">
          <li>Understand what needs to change before committing to action</li>
          <li>Shape technology decisions around business outcomes</li>
          <li>Deliver transformation with structure, ownership and control</li>
          <li>Improve customer, employee and operational experiences</li>
          <li>Sustain value through ongoing support and continuous improvement</li>
        </ul>
        <p><strong>We do not start with software. We start with the business outcome you are trying to achieve.</strong></p>
      </div>
    </div>
  </div>
</section>

<section class="bg-warm">
  <div class="container">
    <div class="section-tag">Our services</div>
    <h2 style="max-width:22ch;margin-bottom:1rem">Services shaped around your transformation journey.</h2>
    <p class="lead" style="max-width:60ch;margin-bottom:3rem">Every organisation reaches moments where it needs clarity, direction, delivery support or ongoing improvement. Our services are designed around those moments.</p>
    <div class="grid grid-3">
      <div class="card">
        <h3>Diagnostic Services</h3>
        <div class="card-sub">Create clarity before you commit to change</div>
        <p>Understand your current position before making major decisions, investments or delivery commitments.</p>
        <a class="card-cta" href="services/diagnostic.html">Explore Diagnostic Services →</a>
      </div>
      <div class="card">
        <h3>Pre-Tender Quality Assurance</h3>
        <div class="card-sub">Stronger requirements, greater confidence</div>
        <p>Prepare for technology procurement before vendors respond.</p>
        <a class="card-cta" href="services/pre-tender-qa.html">Explore Pre-Tender QA →</a>
      </div>
      <div class="card">
        <h3>Advisory Services</h3>
        <div class="card-sub">Independent senior guidance</div>
        <p>Get practical direction, challenge and strategic support before, during or after transformation.</p>
        <a class="card-cta" href="services/advisory.html">Explore Advisory Services →</a>
      </div>
      <div class="card">
        <h3>Transformation Delivery</h3>
        <div class="card-sub">Structure, ownership and confidence</div>
        <p>From implementation and migration through to adoption and go-live, we turn strategy into practical outcomes.</p>
        <a class="card-cta" href="services/transformation-delivery.html">Explore Transformation Delivery →</a>
      </div>
      <div class="card">
        <h3>Business Evolution</h3>
        <div class="card-sub">Keep improving as the business changes</div>
        <p>Identify practical opportunities across processes, platforms, data and digital experience.</p>
        <a class="card-cta" href="services/business-evolution.html">Explore Business Evolution →</a>
      </div>
      <div class="card">
        <h3>Managed Services</h3>
        <div class="card-sub">Stable, supported, continuously improving</div>
        <p>Protect and improve live business systems through proactive support, continuity and ongoing advisory.</p>
        <a class="card-cta" href="services/managed-services.html">Explore Managed Services →</a>
      </div>
    </div>
  </div>
</section>

<section class="bg-paper">
  <div class="container">
    <div class="section-tag">Our capabilities</div>
    <h2 style="max-width:24ch;margin-bottom:1rem">Capabilities shaped around business need, not software categories.</h2>
    <p class="lead" style="max-width:60ch;margin-bottom:3rem">Technology decisions rarely sit in isolation. They influence process, people, customer experience, governance, reporting and operational performance.</p>
    <div class="grid grid-4">
      <a href="capabilities/crm.html" class="card"><h3>CRM</h3><p>Relationship, sales and service systems aligned to customer journeys.</p></a>
      <a href="capabilities/erp.html" class="card"><h3>ERP</h3><p>Core finance, operations and back-office platforms that drive performance.</p></a>
      <a href="capabilities/data-and-ai.html" class="card"><h3>Data and AI</h3><p>Data foundations, analytics and AI used wisely to support decisions.</p></a>
      <a href="capabilities/integration.html" class="card"><h3>Integration & Architecture</h3><p>The connective tissue that makes platforms work together.</p></a>
      <a href="capabilities/digital-experience.html" class="card"><h3>Digital Experience</h3><p>Web, portal and digital journeys customers and employees actually use.</p></a>
      <a href="capabilities/business-applications.html" class="card"><h3>Business Applications</h3><p>The platforms that run day-to-day operational performance.</p></a>
      <a href="capabilities/cloud-and-data.html" class="card"><h3>Cloud & Data Platforms</h3><p>Modern foundations to host, scale and govern enterprise systems.</p></a>
      <a href="capabilities/automation.html" class="card"><h3>Automation & Workflow</h3><p>Practical automation that improves how work actually happens.</p></a>
    </div>
    <div style="text-align:center;margin-top:3rem">
      <a href="capabilities/" class="btn btn-secondary">Explore all capabilities</a>
    </div>
  </div>
</section>

<section class="bg-navy">
  <div class="container">
    <div class="two-col">
      <div>
        <div class="section-tag">Methodology</div>
        <h2>Transformation is not magic. It is method.</h2>
      </div>
      <div>
        <p style="font-size:1.15rem">Successful transformation does not happen by accident. It happens when the right questions are asked early, the current reality is understood, the route forward is carefully shaped, and the foundations for delivery are put in place before momentum builds too quickly.</p>
      </div>
    </div>
    <div class="steps" style="margin-top:3rem">
      <div class="step" style="border-color:#B8935A">
        <div class="step-num">Phase 01</div>
        <h4 style="color:#FAF7F2">Health Check</h4>
        <p style="color:rgba(250,247,242,0.7)">Create clarity before commitment by understanding current position across project, process, people, technology and data.</p>
      </div>
      <div class="step" style="border-color:#B8935A">
        <div class="step-num">Phase 02</div>
        <h4 style="color:#FAF7F2">Transition Approach</h4>
        <p style="color:rgba(250,247,242,0.7)">Shape the right route forward — future-state direction, transition strategy, sequencing and dependencies.</p>
      </div>
      <div class="step" style="border-color:#B8935A">
        <div class="step-num">Phase 03</div>
        <h4 style="color:#FAF7F2">Success Foundations</h4>
        <p style="color:rgba(250,247,242,0.7)">Prepare the organisation, processes, governance, data and technology for successful delivery.</p>
      </div>
      <div class="step" style="border-color:#B8935A">
        <div class="step-num">Phase 04</div>
        <h4 style="color:#FAF7F2">Digitally Transform</h4>
        <p style="color:rgba(250,247,242,0.7)">Deliver business and technology change in controlled increments — through testing, adoption and go-live.</p>
      </div>
      <div class="step" style="border-color:#B8935A">
        <div class="step-num">Phase 05</div>
        <h4 style="color:#FAF7F2">Continuous Evolution</h4>
        <p style="color:rgba(250,247,242,0.7)">Sustain value beyond go-live through support, optimisation, release management and ongoing improvement.</p>
      </div>
    </div>
    <div style="text-align:center;margin-top:3rem">
      <a href="about/delivery-methodology.html" class="btn" style="background:#B8935A;color:#0F1B2D">Explore our methodology</a>
    </div>
  </div>
</section>

<section class="bg-warm">
  <div class="container">
    <div class="two-col">
      <div>
        <div class="section-tag">Why Digital Wisdom</div>
        <h2>Built from what often goes wrong in technology transformation.</h2>
      </div>
      <div>
        <p>Digital Wisdom was created from real experience of what often goes wrong:</p>
        <ul class="bullet-list">
          <li>Projects become too technology-led.</li>
          <li>Clients lose control of their own systems.</li>
          <li>Support disappears after go-live.</li>
          <li>Success is measured by delivery milestones rather than lasting value.</li>
        </ul>
        <p><strong>We believe there is a better way.</strong> Our approach is built around seven core principles that shape how we advise, deliver and support our clients.</p>
        <ol class="principles-list">
          <li>Business first</li>
          <li>Detachable partnerships</li>
          <li>Client self-sufficiency</li>
          <li>Personalised support</li>
          <li>A wider definition of success</li>
          <li>Right first time commitment</li>
          <li>Network philosophy</li>
        </ol>
        <p style="margin-top:1.5rem"><a href="about/core-principles.html" class="btn-ghost">Learn more about our core principles</a></p>
      </div>
    </div>
  </div>
</section>

<section class="bg-paper">
  <div class="container">
    <div class="section-tag">Proof in practice</div>
    <h2 style="margin-bottom:1rem">Proven through real transformation work.</h2>
    <p class="lead" style="max-width:60ch;margin-bottom:1rem">Digital Wisdom works with organisations that need technology transformation to create practical, lasting business value.</p>

    <div class="case-study">
      <div>
        <div class="client-name">MRI Software</div>
        <div class="client-headline">Building a scalable model for acquisition integration</div>
      </div>
      <div>
        <p>MRI Software partnered with Digital Wisdom to create a more consistent and repeatable way to integrate acquired businesses into its core systems. Together, MRI and Digital Wisdom consolidated systems, reduced migration effort and built stronger internal capability for future transformation.</p>
        <blockquote>“Digital Wisdom’s structured approach gave the team the clarity and confidence to manage complex system consolidations methodically.”<cite>Shahed Barrak, Senior Project Manager, MRI Software</cite></blockquote>
      </div>
    </div>

    <div class="case-study">
      <div>
        <div class="client-name">Winch Design</div>
        <div class="client-headline">CRM ownership through proactive partnership</div>
      </div>
      <div>
        <p>Winch Design wanted to regain control of its CRM after experiencing reactive support and limited continuity. Digital Wisdom supported the business through a structured Health Check, proactive Microsoft Wave Management and a partnership model focused on self-sufficiency and personalised support.</p>
        <blockquote>“We now feel fully in control of our CRM system. It’s stable, up to date, and proactively managed.”<cite>Lucy Bodenham, Associate, Winch Design</cite></blockquote>
      </div>
    </div>

    <div class="case-study">
      <div>
        <div class="client-name">The Royal College of Radiologists</div>
        <div class="client-headline">Independent audit and future systems planning</div>
      </div>
      <div>
        <p>The Royal College of Radiologists appointed Digital Wisdom to conduct an independent review of its CRM environment and support future planning. The result was a clearer understanding of the current landscape, future options and long-term direction.</p>
        <blockquote>“We wouldn’t hesitate to recommend Digital Wisdom as trusted digital transformation partners.”<cite>David Botha, Finance &amp; Resources Director, The Royal College of Radiologists</cite></blockquote>
      </div>
    </div>

    <div style="text-align:center;margin-top:3rem">
      <a href="success-stories/" class="btn btn-secondary">Read all success stories</a>
    </div>
  </div>
</section>

<section class="bg-stone">
  <div class="container">
    <div class="two-col">
      <div>
        <div class="section-tag">Thought leadership</div>
        <h2>Transformation is not just a technical challenge.</h2>
      </div>
      <div>
        <p class="lead">Through our podcast, speaking, articles and insights, we explore the ideas behind successful transformation through the Digital Wisdom Framework.</p>
        <p>Topics include leadership, governance, AI, customer experience, sustainability and human-centred technology.</p>
        <p style="margin-top:1.5rem"><a href="thought-leadership/framework.html" class="btn btn-secondary">Explore the Digital Wisdom Framework</a></p>
      </div>
    </div>
  </div>
</section>

<section class="final-cta">
  <div class="container">
    <h2>Not sure where to begin?</h2>
    <p>You do not need to know exactly which service or capability you need before speaking to us. Tell us what you are trying to achieve, what feels unclear or where change is proving difficult.</p>
    <a href="contact/" class="btn btn-primary">Speak to Digital Wisdom</a>
  </div>
</section>
'''
    return page(
        "Achieving your vision through technology",
        "Digital Wisdom — business-first technology transformation. We help organisations improve, modernise and transform through technology, data and operational change with clarity, structure and heart.",
        body,
        "",
    )


# ---------------------------------------------------------------------------
# SERVICES OVERVIEW
# ---------------------------------------------------------------------------

def build_services_overview():
    body = '''
<section class="hero">
  <div class="container">
    <div class="hero-inner">
      <div class="breadcrumb"><a href="../index.html">Home</a><span class="sep">/</span>Services</div>
      <div class="eyebrow">Services</div>
      <h1>Services shaped around your transformation journey.</h1>
      <p class="lead">Every organisation reaches moments where it needs clarity, direction, delivery support or ongoing improvement. Our services are designed around those moments — not around software products or vendor categories.</p>
    </div>
  </div>
</section>

<section class="bg-paper">
  <div class="container">
    <div class="content-body">
      <p>Digital Wisdom’s services help organisations move through technology-enabled change with greater clarity, confidence and control. We work across the full transformation journey, from early diagnosis and advisory support through to procurement readiness, delivery, business evolution and managed services.</p>
      <p>Our approach is business-first and technology-enabled. That means we start with your business need, operational reality and desired outcomes — then shape the right service, technology and delivery approach around it.</p>
    </div>
  </div>
</section>

<section class="bg-warm">
  <div class="container">
    <div class="section-tag">Six services across one transformation journey</div>
    <h2 style="margin-bottom:3rem">Support for every stage of change.</h2>
    <div class="grid grid-2">
      <div class="card">
        <div class="card-sub">Service 01 — Diagnose</div>
        <h3>Diagnostic Services</h3>
        <p>Create clarity before you commit to change. Pulse Checks for direction, Health Checks for transition readiness — across Project, Process, People, Technology and Data.</p>
        <a class="card-cta" href="diagnostic.html">Explore Diagnostic Services →</a>
      </div>
      <div class="card">
        <div class="card-sub">Service 02 — Prepare</div>
        <h3>Pre-Tender Quality Assurance</h3>
        <p>Go to market with stronger requirements and greater confidence. Make sure your tender is built around the right business problem, clear outcomes, realistic requirements and objective evaluation criteria.</p>
        <a class="card-cta" href="pre-tender-qa.html">Explore Pre-Tender QA →</a>
      </div>
      <div class="card">
        <div class="card-sub">Service 03 — Advise</div>
        <h3>Advisory Services</h3>
        <p>Make better transformation decisions with independent senior guidance. Strategy, executive decision support, technology advisory, governance and leadership alignment.</p>
        <a class="card-cta" href="advisory.html">Explore Advisory Services →</a>
      </div>
      <div class="card">
        <div class="card-sub">Service 04 — Deliver</div>
        <h3>Transformation Delivery</h3>
        <p>Deliver transformation with structure, ownership and confidence — from planning and governance through to platform configuration, data migration, integration, testing, adoption and handover.</p>
        <a class="card-cta" href="transformation-delivery.html">Explore Transformation Delivery →</a>
      </div>
      <div class="card">
        <div class="card-sub">Service 05 — Evolve</div>
        <h3>Business Evolution Services</h3>
        <p>Keep improving as your business, customers and technology change. Practical opportunities across journeys, processes, platforms, data and ways of working.</p>
        <a class="card-cta" href="business-evolution.html">Explore Business Evolution →</a>
      </div>
      <div class="card">
        <div class="card-sub">Service 06 — Sustain</div>
        <h3>Managed Services</h3>
        <p>Keep your platforms stable, supported and continuously improving. Proactive support, release and wave management, continuity and ongoing advisory.</p>
        <a class="card-cta" href="managed-services.html">Explore Managed Services →</a>
      </div>
    </div>
  </div>
</section>

<section class="bg-stone">
  <div class="container">
    <div class="content-body">
      <h2>How our services work together</h2>
      <p>Each service is designed to stand alone, but they connect naturally across the transformation journey. Many engagements begin with a Diagnostic or Advisory engagement, move into Pre-Tender QA or Transformation Delivery, then continue through Business Evolution and Managed Services as the platforms mature.</p>
      <p>Wherever you are, our role is to help you move forward in the right way.</p>
    </div>
  </div>
</section>

<section class="final-cta">
  <div class="container">
    <h2>Not sure which service fits?</h2>
    <p>You don’t need to know exactly which service you need. Tell us what you’re trying to achieve and we’ll help you understand the right starting point.</p>
    <a href="../contact/" class="btn btn-primary">Speak to Digital Wisdom</a>
  </div>
</section>
'''
    return page("Services", "Digital Wisdom services span the full transformation journey — Diagnostic, Pre-Tender QA, Advisory, Transformation Delivery, Business Evolution and Managed Services.", body, "../")


# ---------------------------------------------------------------------------
# CAPABILITIES OVERVIEW
# ---------------------------------------------------------------------------

def build_capabilities_overview():
    body = '''
<section class="hero">
  <div class="container">
    <div class="hero-inner">
      <div class="breadcrumb"><a href="../index.html">Home</a><span class="sep">/</span>Capabilities</div>
      <div class="eyebrow">Capabilities</div>
      <h1>Capabilities shaped around business need.</h1>
      <p class="lead">Technology decisions rarely sit in isolation. They influence process, people, customer experience, governance, reporting and operational performance. That is why our capabilities are organised around business need — not just software categories.</p>
    </div>
  </div>
</section>

<section class="bg-paper">
  <div class="container">
    <div class="grid grid-2">
      <a href="crm.html" class="card">
        <div class="card-sub">Capability 01</div>
        <h3>CRM</h3>
        <p>Customer Relationship Management — across sales, service, marketing and member journeys. Salesforce, Microsoft Dynamics 365, HubSpot, Zoho and others.</p>
        <span class="card-cta">Explore CRM →</span>
      </a>
      <a href="erp.html" class="card">
        <div class="card-sub">Capability 02</div>
        <h3>ERP</h3>
        <p>Enterprise Resource Planning — core finance, operations, supply chain, HR and back-office systems that run the business.</p>
        <span class="card-cta">Explore ERP →</span>
      </a>
      <a href="data-and-ai.html" class="card">
        <div class="card-sub">Capability 03</div>
        <h3>Data and AI</h3>
        <p>Data foundations, analytics, reporting and AI used wisely to support better decisions, customer experience and operational performance.</p>
        <span class="card-cta">Explore Data and AI →</span>
      </a>
      <a href="integration.html" class="card">
        <div class="card-sub">Capability 04</div>
        <h3>Integration and Architecture</h3>
        <p>The connective tissue. APIs, integration patterns, enterprise architecture and the design that makes platforms work together.</p>
        <span class="card-cta">Explore Integration →</span>
      </a>
      <a href="digital-experience.html" class="card">
        <div class="card-sub">Capability 05</div>
        <h3>Digital Experience</h3>
        <p>Websites, portals, customer journeys and digital touchpoints that customers and employees actually want to use.</p>
        <span class="card-cta">Explore Digital Experience →</span>
      </a>
      <a href="business-applications.html" class="card">
        <div class="card-sub">Capability 06</div>
        <h3>Business Applications &amp; Platforms</h3>
        <p>The platforms that run day-to-day operational performance — line-of-business systems, productivity, collaboration.</p>
        <span class="card-cta">Explore Business Applications →</span>
      </a>
      <a href="cloud-and-data.html" class="card">
        <div class="card-sub">Capability 07</div>
        <h3>Cloud and Data Platforms</h3>
        <p>Modern infrastructure foundations. Cloud strategy, data platforms, governance and security across Microsoft, AWS, Google.</p>
        <span class="card-cta">Explore Cloud and Data →</span>
      </a>
      <a href="automation.html" class="card">
        <div class="card-sub">Capability 08</div>
        <h3>Automation and Workflow</h3>
        <p>Practical automation, workflow orchestration and the rethinking of how work actually happens — beyond mere process digitisation.</p>
        <span class="card-cta">Explore Automation →</span>
      </a>
    </div>
  </div>
</section>

<section class="bg-stone">
  <div class="container">
    <div class="content-body">
      <h2>Capability across business need</h2>
      <p>Our capabilities are deliberately broad. Most transformation challenges sit across multiple platforms, data sources and operational areas. By bringing capability across CRM, ERP, Data, Integration, Digital Experience, Cloud and Automation, we can help organisations make joined-up decisions that reflect how the business actually works.</p>
      <p>This is also why we organise around <em>business need</em> rather than software product. Vendors are a means to an end. The end is better outcomes for customers, employees and the organisation.</p>
    </div>
  </div>
</section>

<section class="final-cta">
  <div class="container">
    <h2>Which capability matters most for your transformation?</h2>
    <p>Speak to us and we’ll help you understand how the right capability fits within your wider business need.</p>
    <a href="../contact/" class="btn btn-primary">Speak to Digital Wisdom</a>
  </div>
</section>
'''
    return page("Capabilities", "Digital Wisdom capabilities span CRM, ERP, Data and AI, Integration, Digital Experience, Business Applications, Cloud and Automation — organised around business need.", body, "../")


# ---------------------------------------------------------------------------
# Long-form page builder for service / capability / about / TL detail pages
# ---------------------------------------------------------------------------

def build_long_form(extracted_filename, breadcrumb, related=None, asset_prefix="../"):
    blocks = parse_blocks(SRC / extracted_filename)
    title, strap, rest = split_strap(blocks)
    body_html = render_long_form(rest)
    return long_form_page(title, strap, body_html, asset_prefix, breadcrumb, related)


# ---------------------------------------------------------------------------
# WRITE ALL PAGES
# ---------------------------------------------------------------------------

PAGES = [
    # (output_path, builder_fn)
    ("index.html", build_homepage),
    ("services/index.html", build_services_overview),
    ("capabilities/index.html", build_capabilities_overview),
]

LONG_FORM = [
    # (filename, output, breadcrumb, related)
    ("1. Our Services_2a. Diagnostic Services.txt", "services/diagnostic.html",
     [("Home", "../index.html"), ("Services", "./"), ("Diagnostic Services", None)],
     [("Pre-Tender Quality Assurance", "pre-tender-qa.html"),
      ("Advisory Services", "advisory.html"),
      ("Transformation Delivery", "transformation-delivery.html")]),

    ("1. Our Services_2b. Pre-Tender Quality Assurance.txt", "services/pre-tender-qa.html",
     [("Home", "../index.html"), ("Services", "./"), ("Pre-Tender Quality Assurance", None)],
     [("Diagnostic Services", "diagnostic.html"), ("Advisory Services", "advisory.html")]),

    ("1. Our Services_2c. Advisory Services.txt", "services/advisory.html",
     [("Home", "../index.html"), ("Services", "./"), ("Advisory Services", None)],
     [("Diagnostic Services", "diagnostic.html"), ("Transformation Delivery", "transformation-delivery.html")]),

    ("1. Our Services_2d. Transformation Delivery.txt", "services/transformation-delivery.html",
     [("Home", "../index.html"), ("Services", "./"), ("Transformation Delivery", None)],
     [("Advisory Services", "advisory.html"), ("Business Evolution", "business-evolution.html"),
      ("Managed Services", "managed-services.html")]),

    ("1. Our Services_2e. Business Evolution Services.txt", "services/business-evolution.html",
     [("Home", "../index.html"), ("Services", "./"), ("Business Evolution Services", None)],
     [("Transformation Delivery", "transformation-delivery.html"), ("Managed Services", "managed-services.html")]),

    ("1. Our Services_2f. Managed Services.txt", "services/managed-services.html",
     [("Home", "../index.html"), ("Services", "./"), ("Managed Services", None)],
     [("Business Evolution Services", "business-evolution.html"), ("Advisory Services", "advisory.html")]),

    # Capabilities
    ("2. Our Capabilities_2a. CRM.txt", "capabilities/crm.html",
     [("Home", "../index.html"), ("Capabilities", "./"), ("CRM", None)],
     [("ERP", "erp.html"), ("Integration and Architecture", "integration.html")]),

    ("2. Our Capabilities_2b. ERP.txt", "capabilities/erp.html",
     [("Home", "../index.html"), ("Capabilities", "./"), ("ERP", None)],
     [("CRM", "crm.html"), ("Data and AI", "data-and-ai.html")]),

    ("2. Our Capabilities_2c. Data and AI.txt", "capabilities/data-and-ai.html",
     [("Home", "../index.html"), ("Capabilities", "./"), ("Data and AI", None)],
     [("Cloud and Data Platforms", "cloud-and-data.html"), ("Automation and Workflow", "automation.html")]),

    ("2. Our Capabilities_2d. Integration and Architecture.txt", "capabilities/integration.html",
     [("Home", "../index.html"), ("Capabilities", "./"), ("Integration and Architecture", None)],
     [("Cloud and Data Platforms", "cloud-and-data.html"), ("CRM", "crm.html")]),

    ("2. Our Capabilities_2e. Digital Experience.txt", "capabilities/digital-experience.html",
     [("Home", "../index.html"), ("Capabilities", "./"), ("Digital Experience", None)],
     [("CRM", "crm.html"), ("Business Applications and Platforms", "business-applications.html")]),

    ("2. Our Capabilities_2f. Business Applications and Platforms.txt", "capabilities/business-applications.html",
     [("Home", "../index.html"), ("Capabilities", "./"), ("Business Applications and Platforms", None)],
     [("ERP", "erp.html"), ("Automation and Workflow", "automation.html")]),

    ("2. Our Capabilities_2g. Cloud and Data Platforms.txt", "capabilities/cloud-and-data.html",
     [("Home", "../index.html"), ("Capabilities", "./"), ("Cloud and Data Platforms", None)],
     [("Data and AI", "data-and-ai.html"), ("Integration and Architecture", "integration.html")]),

    ("2. Our Capabilities_2h. Automation and Workflow.txt", "capabilities/automation.html",
     [("Home", "../index.html"), ("Capabilities", "./"), ("Automation and Workflow", None)],
     [("Data and AI", "data-and-ai.html"), ("Business Applications and Platforms", "business-applications.html")]),

    # Thought leadership
    ("3. Thought Leadership_1. Thought Leadership Overview.txt", "thought-leadership/index.html",
     [("Home", "../index.html"), ("Thought Leadership", None)],
     [("Digital Wisdom Framework", "framework.html"), ("Podcast", "podcast.html"), ("Speaking", "speaking.html")]),

    ("3. Thought Leadership_2. Digital Wisdom Framework.txt", "thought-leadership/framework.html",
     [("Home", "../index.html"), ("Thought Leadership", "./"), ("Digital Wisdom Framework", None)],
     [("Podcast", "podcast.html"), ("Speaking", "speaking.html")]),

    ("3. Thought Leadership_3. Podcast.txt", "thought-leadership/podcast.html",
     [("Home", "../index.html"), ("Thought Leadership", "./"), ("Podcast", None)],
     [("Digital Wisdom Framework", "framework.html"), ("Speaking", "speaking.html")]),

    ("3. Thought Leadership_4. Speaking.txt", "thought-leadership/speaking.html",
     [("Home", "../index.html"), ("Thought Leadership", "./"), ("Speaking", None)],
     [("Podcast", "podcast.html"), ("Digital Wisdom Framework", "framework.html")]),

    # Success stories
    ("4. Success Stories_1. Success Stories Overview.txt", "success-stories/index.html",
     [("Home", "../index.html"), ("Success Stories", None)],
     [("Services", "../services/"), ("Capabilities", "../capabilities/")]),

    # About
    ("5. About_1. About Us Overview.txt", "about/index.html",
     [("Home", "../index.html"), ("About", None)],
     [("Purpose, Vision and Mission", "purpose-vision-mission.html"),
      ("Our Core Principles", "core-principles.html"),
      ("Our Delivery Methodology", "delivery-methodology.html"),
      ("About the Team", "team.html")]),

    ("5. About_2. Our Purpose, Vision and Mission.txt", "about/purpose-vision-mission.html",
     [("Home", "../index.html"), ("About", "./"), ("Purpose, Vision and Mission", None)],
     [("Our Core Principles", "core-principles.html"), ("Our Delivery Methodology", "delivery-methodology.html")]),

    ("5. About_3. Our Core Principles.txt", "about/core-principles.html",
     [("Home", "../index.html"), ("About", "./"), ("Core Principles", None)],
     [("Purpose, Vision and Mission", "purpose-vision-mission.html"), ("Our Delivery Methodology", "delivery-methodology.html")]),

    ("5. About_4. Our Delivery Methodology.txt", "about/delivery-methodology.html",
     [("Home", "../index.html"), ("About", "./"), ("Delivery Methodology", None)],
     [("Our Core Principles", "core-principles.html"), ("Purpose, Vision and Mission", "purpose-vision-mission.html")]),

    ("5. About_5. About the Team.txt", "about/team.html",
     [("Home", "../index.html"), ("About", "./"), ("About the Team", None)],
     [("Our Core Principles", "core-principles.html"), ("Join Digital Wisdom", "../contact/join.html")]),

    # Contact
    ("6. Contact_1. Contact Digital Wisdom.txt", "contact/index.html",
     [("Home", "../index.html"), ("Contact", None)],
     [("Join Digital Wisdom", "join.html"), ("Services", "../services/")]),

    ("6. Contact_2. Join Digital Wisdom.txt", "contact/join.html",
     [("Home", "../index.html"), ("Contact", "./"), ("Join", None)],
     [("Contact", "./"), ("About the Team", "../about/team.html")]),
]


def main():
    # Hand-crafted pages
    for path, fn in PAGES:
        outpath = ROOT / path
        outpath.parent.mkdir(parents=True, exist_ok=True)
        with open(outpath, "w") as f:
            f.write(fn())
        print(f"Wrote {path}")

    # Long-form pages
    for filename, output, breadcrumb, related in LONG_FORM:
        outpath = ROOT / output
        outpath.parent.mkdir(parents=True, exist_ok=True)
        html_out = build_long_form(filename, breadcrumb, related)
        with open(outpath, "w") as f:
            f.write(html_out)
        print(f"Wrote {output}")

    print(f"\nDone. {len(PAGES) + len(LONG_FORM)} pages written.")


if __name__ == "__main__":
    main()
