# Digital Wisdom

Static website for **Digital Wisdom** — a business-first technology transformation consultancy.

> Business first. Technology enabled. Built to last.
> Helping organisations achieve their vision through technology — with clarity, structure and heart.

## Site structure

```
/
├── index.html                          Homepage
├── services/
│   ├── index.html                      Services overview
│   ├── diagnostic.html                 Diagnostic Services
│   ├── pre-tender-qa.html              Pre-Tender Quality Assurance
│   ├── advisory.html                   Advisory Services
│   ├── transformation-delivery.html    Transformation Delivery
│   ├── business-evolution.html         Business Evolution Services
│   └── managed-services.html           Managed Services
├── capabilities/
│   ├── index.html                      Capabilities overview
│   ├── crm.html                        CRM
│   ├── erp.html                        ERP
│   ├── data-and-ai.html                Data and AI
│   ├── integration.html                Integration and Architecture
│   ├── digital-experience.html         Digital Experience
│   ├── business-applications.html      Business Applications and Platforms
│   ├── cloud-and-data.html             Cloud and Data Platforms
│   └── automation.html                 Automation and Workflow
├── thought-leadership/
│   ├── index.html                      Thought Leadership overview
│   ├── framework.html                  Digital Wisdom Framework
│   ├── podcast.html                    Podcast
│   └── speaking.html                   Speaking
├── success-stories/
│   └── index.html                      Success Stories
├── about/
│   ├── index.html                      About
│   ├── purpose-vision-mission.html     Purpose, Vision & Mission
│   ├── core-principles.html            Core Principles
│   ├── delivery-methodology.html       Delivery Methodology
│   └── team.html                       About the Team
├── contact/
│   ├── index.html                      Contact
│   └── join.html                       Join Digital Wisdom
├── assets/
│   ├── css/style.css                   Design system
│   └── js/main.js                      Site interactions
└── build.py                            Static site generator
```

## Design system

- **Type:** Playfair Display (serif headings), Inter (sans body)
- **Palette:** Deep navy `#0F1B2D`, warm cream `#FAF7F2`, muted gold `#B8935A`, stone `#EFE9DE`
- **Style:** Premium consulting — generous whitespace, restrained colour, clear hierarchy

## Run locally

The site is fully static. To preview:

```bash
python3 -m http.server 8000
# then open http://localhost:8000
```

## Regenerate from source

The long-form pages are generated from extracted `.txt` content by `build.py`. To rebuild:

```bash
python3 build.py
```

You'll need the extracted text files in the location referenced inside `build.py` (`SRC` constant).

## Deploy

The site is fully static and can be deployed to:

- **GitHub Pages** — enable in repo Settings → Pages, source `main` branch
- **Netlify** / **Vercel** — point at the repo, no build command needed (publish dir = root)
- **Cloudflare Pages** — same as above
- Any static host (S3 + CloudFront, Azure Static Web Apps, etc.)

## Content

All page copy is drawn from the Digital Wisdom content library — homepage, services, capabilities, thought leadership, success stories, about and contact.

---

© Digital Wisdom. Clarity. Structure. Heart.
