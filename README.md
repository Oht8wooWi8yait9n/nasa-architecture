# NASA Moon to Mars Architecture (`www.nasa.gov/architecture/`) Scraper & Onyx Sitemap Hub

Automated weekly harvester and GitHub Pages sitemap hub for NASA's public Exploration / Moon to Mars Architecture portal (https://www.nasa.gov/architecture/).

## Live GitHub Pages & Onyx Sitemaps

- **Interactive Searchable Catalog:** https://oht8woowi8yait9n.github.io/nasa-architecture/
- **Recommended Onyx Web Connector Sitemap (Pages + PDFs + HTML-rendered XLSX tables, NO URL rewrite required):**
  https://oht8woowi8yait9n.github.io/nasa-architecture/sitemap.xml
- **Direct NASA/NTRS/IDSS Sitemap (Pages + PDFs + raw `.xlsx`):**
  https://oht8woowi8yait9n.github.io/nasa-architecture/nasa_architecture_direct_sitemap.xml
- **Structured Catalog JSON:**
  https://oht8woowi8yait9n.github.io/nasa-architecture/nasa_architecture_catalog.json

## What Gets Harvested

- **Portal Pages:** Architecture Overview, Architecture Definition, White Papers, Standards, Workshops, Historic Studies, Multimedia, Supplemental Reading, and linked official NASA Architecture news updates (plus any newly published `/architecture-*` subpages discovered automatically).
- **Direct Live PDFs:** HSMD-400 Volumes 00–03, Architecture Definition Document (ADD) Revisions, Moon Base Architecture User's Guide, ACR22–ACR25 & 2026 White Papers (including resolved NTRS PDF downloads), M2M IDSS IDD & International Deep Space Interoperability Standards, Industry/Academia & International Partner Workshop presentations, and Historic Mars Exploration Studies (e.g., Mars DRA 5.0, 90-Day Study, Synthesis Group).
- **Spreadsheets (`.xlsx` → Semantic HTML):** Because Onyx's Web Connector natively parses HTML and PDFs rather than raw Excel binaries, every Lunar/Mars Objective Decomposition, Data Gaps, and Technology Gaps `.xlsx` workbook is converted into clean, blank-row-stripped semantic HTML tables under `spreadsheets/*.html` with canonical links back to the official NASA `.xlsx` download.

## Onyx Web Connector Configuration

- **Scrape Method:** `sitemap`
- **Base URL:** `https://oht8woowi8yait9n.github.io/nasa-architecture/sitemap.xml`
- **URL Rewrite Rules:** **None (leave empty)** — all HTML pages and PDFs point directly to their live canonical NASA / NTRS / IDSS URLs, while rendered spreadsheets are served as HTML from GitHub Pages.

## Automation & Zero-Churn Design

- Runs weekly via GitHub Actions (`.github/workflows/update-sitemap.yml`) on **Sunday at `00:00 UTC`** (`cron: '0 0 * * 0'`).
- Strips WordPress's rolling `?emrc=<hex>` cache-buster query string from all NASA media URLs so unchanged documents never churn Git or Onyx.
- Suppresses no-op commits when nothing changed (with a 45-day keepalive commit to prevent GitHub Actions 60-day schedule auto-disable) and preserves committed files during transient upstream outages.
