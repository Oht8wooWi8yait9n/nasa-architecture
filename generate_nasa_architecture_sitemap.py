#!/usr/bin/env python3
"""
NASA Moon to Mars Architecture (www.nasa.gov/architecture/) Harvester & Onyx Sitemap Builder
============================================================================================

Dynamically harvests NASA's public Exploration / Moon to Mars Architecture portal
(https://www.nasa.gov/architecture/) and all associated subpages:
  - Architecture Home (/architecture/)
  - Architecture Definition (/architecture-definition/) — HSMD-400 Volumes, ADD Rev A–C,
    Moon Base Architecture User's Guide, Objective Decompositions, Data & Technology Gaps
  - Architecture White Papers (/architecture-white-papers/) — ACR22–ACR25 & 2026 White Papers
  - Architecture Standards (/architecture-standards/) — M2M IDSS IDD & Deep Space Standards
  - Architecture Workshops (/architecture-workshops/) — Industry/Academia & International Partners
  - Architecture Historic Studies (/architecture-historic-studies/) — Mars DRA 5.0, 90-Day Study, etc.
  - Architecture Multimedia (/architecture-multimedia/)
  - Supplemental Reading (/moontomarsarchitecture-supplementalreading/)
  - Any newly published /architecture-* subpages discovered dynamically via links or
    www.nasa.gov's WordPress topic/page sitemaps

Key Engineering Features:
  1. Zero-churn URL canonicalization: strips WordPress's rolling `?emrc=<hex>` cache-buster
     query string from all PDF/XLSX URLs so unchanged documents never churn Git or Onyx.
  2. NTRS citation resolution: resolves linked `ntrs.nasa.gov/citations/<id>` pages to their
     direct PDF download URLs via the public NTRS REST API.
  3. Pure-stdlib XLSX -> Semantic HTML rendering: Onyx's Web Connector natively ingests HTML
     and PDFs, not raw `.xlsx` workbooks. Every discovered `.xlsx` workbook (Lunar/Mars
     Objective Decompositions, Data Gaps, Technology Gaps) is converted via stdlib `zipfile` +
     XML into clean, sparse-aware, blank-row-stripped semantic HTML tables served at
     `spreadsheets/<slug>.html` (with canonical links back to the official NASA `.xlsx`).
  4. Direct live citations with NO Onyx URL rewrite rules required: HTML pages and PDFs use
     their direct canonical `www.nasa.gov` / `ntrs.nasa.gov` / `internationaldeepspacestandards.com`
     URLs, while rendered spreadsheets are served directly as HTML on GitHub Pages.
  5. Hardened networking: IPv4 forcing (`AF_INET`), thread-local `requests.Session()` keep-alive,
     5-attempt exponential backoff, and graceful outage preservation unless `--strict` is passed.
"""

from __future__ import annotations

import argparse
import concurrent.futures
import email.utils
import html
import io
import json
import os
import re
import socket
import sys
import threading
import time
import urllib3
import xml.etree.ElementTree as ET
import zipfile
from collections import Counter
from datetime import datetime, timezone
from html.parser import HTMLParser
from pathlib import Path
from typing import Any
from urllib.parse import unquote, urljoin, urlparse, urlunparse

import requests

# Force IPv4 to avoid sporadic IPv6 stalls/resets on GitHub Actions runners
urllib3.util.connection.allowed_gai_family = lambda: socket.AF_INET  # type: ignore[attr-defined]

SCRIPT_DIR = Path(__file__).resolve().parent
SPREADSHEETS_DIR = SCRIPT_DIR / "spreadsheets"

GH_PAGES_BASE = "https://oht8woowi8yait9n.github.io/nasa-architecture"
RAW_GH_BASE = "https://raw.githubusercontent.com/Oht8wooWi8yait9n/nasa-architecture/main"

SEED_PAGES: list[str] = [
    "https://www.nasa.gov/architecture/",
    "https://www.nasa.gov/architecture-definition/",
    "https://www.nasa.gov/architecture-white-papers/",
    "https://www.nasa.gov/architecture-standards/",
    "https://www.nasa.gov/architecture-workshops/",
    "https://www.nasa.gov/architecture-historic-studies/",
    "https://www.nasa.gov/architecture-multimedia/",
    "https://www.nasa.gov/moontomarsarchitecture-supplementalreading/",
]

WP_DISCOVERY_SITEMAPS: list[str] = [
    "https://www.nasa.gov/wp-sitemap-posts-page-1.xml",
    "https://www.nasa.gov/wp-sitemap-posts-topic-1.xml",
    "https://www.nasa.gov/wp-sitemap-posts-topic-2.xml",
    "https://www.nasa.gov/wp-sitemap-posts-topic-3.xml",
]

EXCLUDED_PAGE_PATTERNS: tuple[str, ...] = (
    "/forms/",
    "workshop-registration",
    "/gallery/",
    "/images/",
    "/es/",
)

DOC_EXTENSIONS = (".pdf", ".xlsx", ".xls", ".pptx", ".docx", ".csv")
XML_NS = "{http://www.sitemaps.org/schemas/sitemap/0.9}"

MAX_WORKERS = 4
REQUEST_TIMEOUT = 25
MAX_RETRIES = 5
MIN_EXPECTED_DOCS = 80

SECTION_LABELS: dict[str, str] = {
    "architecture": "Architecture Overview",
    "architecture-definition": "Architecture Definition",
    "architecture-white-papers": "White Papers",
    "architecture-standards": "Standards",
    "architecture-workshops": "Workshops",
    "architecture-historic-studies": "Historic Studies",
    "architecture-multimedia": "Multimedia",
    "moontomarsarchitecture-supplementalreading": "Supplemental Reading",
}

SECTION_PRIORITY: list[str] = [
    "Architecture Definition",
    "White Papers",
    "Standards",
    "Workshops",
    "Historic Studies",
    "Supplemental Reading",
    "Architecture Overview",
    "Multimedia",
    "Architecture News & Updates",
]

_thread_local = threading.local()


def get_session() -> requests.Session:
    sess = getattr(_thread_local, "session", None)
    if sess is None:
        sess = requests.Session()
        sess.headers.update(
            {
                "User-Agent": "Mozilla/5.0 (compatible; NASA-Onyx-Architecture-Harvester/1.0)",
                "Accept": "*/*",
            }
        )
        _thread_local.session = sess
    return sess


def fetch_with_retry(
    url: str,
    *,
    stream: bool = False,
    timeout: int = REQUEST_TIMEOUT,
) -> requests.Response:
    last_err: Exception | None = None
    for attempt in range(1, MAX_RETRIES + 1):
        try:
            sess = get_session()
            r = sess.get(url, stream=stream, timeout=timeout, allow_redirects=True)
            if r.status_code == 200:
                return r
            if r.status_code in (404, 410):
                r.close()
                raise FileNotFoundError(f"HTTP {r.status_code} for {url}")
            status = r.status_code
            r.close()
            raise RuntimeError(f"HTTP {status} for {url}")
        except FileNotFoundError:
            raise
        except Exception as exc:
            last_err = exc
            # Reset thread-local session on connection errors
            _thread_local.session = None
            if attempt < MAX_RETRIES:
                time.sleep(min(2.0 ** (attempt - 1), 12.0))
    raise RuntimeError(f"Failed fetching {url} after {MAX_RETRIES} attempts: {last_err}")


def canonicalize_url(raw_url: str) -> str:
    """Strip fragments and WordPress rolling `?emrc=<hex>` cache-buster tokens."""
    p = urlparse(raw_url.strip())
    query_parts = [
        part
        for part in p.query.split("&")
        if part and not part.lower().startswith("emrc=")
    ]
    clean_query = "&".join(query_parts)
    # Normalize http -> https for nasa.gov domains
    scheme = p.scheme.lower()
    netloc = p.netloc.lower()
    if scheme == "http" and (netloc.endswith(".nasa.gov") or netloc == "nasa.gov"):
        scheme = "https"
    return urlunparse((scheme, netloc, p.path, p.params, clean_query, ""))


def normalize_page_url(url: str) -> str:
    c = canonicalize_url(url)
    p = urlparse(c)
    path = p.path if p.path.endswith("/") else p.path + "/"
    return urlunparse((p.scheme, p.netloc, path, "", "", ""))


def parse_http_date_iso(val: str | None) -> str:
    if not val:
        return ""
    val = val.strip()
    m = re.match(r"^(\d{4}-\d{2}-\d{2})", val)
    if m:
        return m.group(1)
    try:
        dt = email.utils.parsedate_to_datetime(val)
        if dt is not None:
            return dt.astimezone(timezone.utc).strftime("%Y-%m-%d")
    except Exception:
        pass
    return ""


def humanize_filename(url: str) -> str:
    fname = unquote(urlparse(url).path.rsplit("/", 1)[-1])
    stem = re.sub(r"\.[a-z0-9]{2,5}$", "", fname, flags=re.IGNORECASE)
    stem = re.sub(r"[_-]+", " ", stem).strip()
    return stem or fname


def clean_title(aria: str, title_attr: str, text: str, url: str) -> str:
    for candidate in (aria, title_attr, text):
        c = re.sub(r"\s+", " ", (candidate or "").replace("\xa0", " ")).strip()
        c = re.sub(r"^Download\s+", "", c, flags=re.IGNORECASE).strip()
        # Ignore generic CTA-only labels
        if c and c.lower() not in (
            "download",
            "pdf",
            "xlsx",
            "read more",
            "learn more",
            "view",
            "read the story",
        ):
            return c
    return humanize_filename(url)


def section_from_page_url(page_url: str) -> str:
    slug = urlparse(page_url).path.strip("/").rsplit("/", 1)[-1].lower()
    if slug in SECTION_LABELS:
        return SECTION_LABELS[slug]
    if slug.startswith("architecture-"):
        return slug.replace("architecture-", "").replace("-", " ").title()
    return "Architecture Overview"


def best_section(sections: set[str]) -> str:
    for pref in SECTION_PRIORITY:
        if pref in sections:
            return pref
    return sorted(sections)[0] if sections else "Architecture Overview"


def infer_year(url: str, title: str, lastmod: str) -> str:
    for text in (urlparse(url).path, title):
        m = re.search(r"(?:^|[^\d])(19[89]\d|20[0-3]\d)(?:[^\d]|$)", text)
        if m:
            return m.group(1)
    if lastmod and len(lastmod) >= 4:
        return lastmod[:4]
    return ""


def make_slug(url: str) -> str:
    fname = unquote(urlparse(url).path.rsplit("/", 1)[-1])
    stem = re.sub(r"\.[a-z0-9]{2,5}$", "", fname, flags=re.IGNORECASE)
    slug = re.sub(r"[^a-zA-Z0-9]+", "-", stem).strip("-").lower()
    return slug or "spreadsheet"


class AnchorParser(HTMLParser):
    def __init__(self) -> None:
        super().__init__()
        self.title = ""
        self._in_title = False
        self.anchors: list[tuple[str, str, str, str]] = []
        self._cur: tuple[str, str, str] | None = None
        self._buf: list[str] = []

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        d = {k.lower(): (v or "") for k, v in attrs}
        t = tag.lower()
        if t == "a" and d.get("href"):
            self._cur = (d["href"].strip(), d.get("aria-label", "").strip(), d.get("title", "").strip())
            self._buf = []
        elif t == "title":
            self._in_title = True

    def handle_endtag(self, tag: str) -> None:
        t = tag.lower()
        if t == "a" and self._cur is not None:
            txt = " ".join("".join(self._buf).split())
            self.anchors.append((self._cur[0], self._cur[1], self._cur[2], txt))
            self._cur = None
            self._buf = []
        elif t == "title":
            self._in_title = False

    def handle_data(self, data: str) -> None:
        if self._cur is not None:
            self._buf.append(data)
        if self._in_title:
            self.title += data


# ---------------------------------------------------------------------------
# Pure-stdlib XLSX -> Semantic HTML converter (zero external deps!)
# ---------------------------------------------------------------------------

XLSX_MAIN_NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
XLSX_REL_NS = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
PKG_REL_NS = "{http://schemas.openxmlformats.org/package/2006/relationships}"


def col_letters_to_index(ref: str) -> int:
    m = re.match(r"^([A-Za-z]+)", ref or "")
    if not m:
        return -1
    idx = 0
    for ch in m.group(1).upper():
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return idx - 1


def parse_xlsx_sheets(raw_bytes: bytes) -> list[tuple[str, list[list[str]]]]:
    """Parse an .xlsx workbook using Python stdlib into [(sheet_name, rows), ...].

    Automatically strips completely blank rows and trailing blank columns so Excel's
    formatted-blank-row bloat (e.g. 16,384 empty styled rows) produces zero noise.
    """
    zf = zipfile.ZipFile(io.BytesIO(raw_bytes))

    # 1. Load shared strings table (if present)
    shared_strings: list[str] = []
    if "xl/sharedStrings.xml" in zf.namelist():
        sst_root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
        for si in sst_root.findall(f"{XLSX_MAIN_NS}si"):
            texts = [el.text or "" for el in si.iter(f"{XLSX_MAIN_NS}t")]
            shared_strings.append("".join(texts))

    # 2. Resolve workbook sheet names -> target XML paths
    rels_map: dict[str, str] = {}
    if "xl/_rels/workbook.xml.rels" in zf.namelist():
        rels_root = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
        for rel in rels_root.findall(f"{PKG_REL_NS}Relationship"):
            rid = rel.attrib.get("Id", "")
            tgt = rel.attrib.get("Target", "").lstrip("/")
            if tgt and not tgt.startswith("xl/"):
                tgt = "xl/" + tgt
            rels_map[rid] = tgt

    wb_root = ET.fromstring(zf.read("xl/workbook.xml"))
    sheet_specs: list[tuple[str, str]] = []
    for idx, sh in enumerate(wb_root.findall(f".//{XLSX_MAIN_NS}sheet"), start=1):
        name = (sh.attrib.get("name") or f"Sheet {idx}").strip()
        rid = sh.attrib.get(f"{XLSX_REL_NS}id", "")
        target = rels_map.get(rid) or f"xl/worksheets/sheet{idx}.xml"
        if target in zf.namelist():
            sheet_specs.append((name, target))

    # 3. Parse each worksheet sparsely, stripping empty rows & trailing empty columns
    parsed_sheets: list[tuple[str, list[list[str]]]] = []
    for sheet_name, target in sheet_specs:
        ws_root = ET.fromstring(zf.read(target))
        raw_rows: list[dict[int, str]] = []
        max_col = -1

        for row_el in ws_root.findall(f".//{XLSX_MAIN_NS}sheetData/{XLSX_MAIN_NS}row"):
            row_cells: dict[int, str] = {}
            seq_col = 0
            for c_el in row_el.findall(f"{XLSX_MAIN_NS}c"):
                col_idx = col_letters_to_index(c_el.attrib.get("r", ""))
                if col_idx < 0:
                    col_idx = seq_col
                seq_col = col_idx + 1

                ctype = c_el.attrib.get("t", "")
                val = ""
                if ctype == "s":
                    v_el = c_el.find(f"{XLSX_MAIN_NS}v")
                    if v_el is not None and v_el.text and v_el.text.strip().isdigit():
                        si_idx = int(v_el.text.strip())
                        if 0 <= si_idx < len(shared_strings):
                            val = shared_strings[si_idx]
                elif ctype == "inlineStr":
                    val = "".join(el.text or "" for el in c_el.iter(f"{XLSX_MAIN_NS}t"))
                elif ctype == "b":
                    v_el = c_el.find(f"{XLSX_MAIN_NS}v")
                    val = "TRUE" if (v_el is not None and v_el.text == "1") else "FALSE"
                else:
                    v_el = c_el.find(f"{XLSX_MAIN_NS}v")
                    if v_el is not None and v_el.text is not None:
                        val = v_el.text

                val = re.sub(r"[ \t]+", " ", val.replace("\r\n", "\n").replace("\r", "\n")).strip()
                if val:
                    row_cells[col_idx] = val
                    if col_idx > max_col:
                        max_col = col_idx

            if row_cells:
                raw_rows.append(row_cells)

        if not raw_rows or max_col < 0:
            continue

        # Trim leading completely empty columns if any
        min_col = min(min(rc.keys()) for rc in raw_rows)
        width = max_col - min_col + 1
        dense_rows: list[list[str]] = []
        for rc in raw_rows:
            dense_rows.append([rc.get(c, "") for c in range(min_col, min_col + width)])
        parsed_sheets.append((sheet_name, dense_rows))

    return parsed_sheets


def render_spreadsheet_html(
    *,
    title: str,
    source_url: str,
    section: str,
    lastmod: str,
    source_page: str,
    file_size: int,
    sheets: list[tuple[str, list[list[str]]]],
) -> str:
    total_rows = sum(len(rows) for _, rows in sheets)
    toc_links = []
    sheet_blocks = []

    for idx, (sname, rows) in enumerate(sheets, start=1):
        sid = f"sheet-{idx}"
        toc_links.append(
            f'<li><a href="#{sid}">{html.escape(sname)}</a> '
            f'<span class="muted">({len(rows):,} rows &times; {len(rows[0]) if rows else 0} cols)</span></li>'
        )
        # Heuristic: first row with >= 2 populated cells is header (fallback to row 0)
        hdr_idx = 0
        for r_i, rw in enumerate(rows[:5]):
            if sum(1 for cell in rw if cell) >= 2:
                hdr_idx = r_i
                break

        pre_notes = []
        for pre_r in rows[:hdr_idx]:
            note_txt = " — ".join(c for c in pre_r if c)
            if note_txt:
                pre_notes.append(f"<p class='note'>{html.escape(note_txt)}</p>")

        hdr_cells = "".join(f"<th>{html.escape(c)}</th>" for c in rows[hdr_idx])
        body_trs = []
        for rw in rows[hdr_idx + 1 :]:
            tds = "".join(
                f"<td>{html.escape(c).replace(chr(10), '<br>')}</td>" for c in rw
            )
            body_trs.append(f"<tr>{tds}</tr>")

        sheet_blocks.append(
            f'<section id="{sid}" class="sheet">'
            f'<h2>{html.escape(sname)} <span class="badge">{len(rows):,} rows</span></h2>'
            f'{"".join(pre_notes)}'
            f'<div class="table-wrap"><table><thead><tr>{hdr_cells}</tr></thead>'
            f'<tbody>{"".join(body_trs)}</tbody></table></div>'
            f"</section>"
        )

    size_kb = f"{file_size / 1024:.1f} KB" if file_size else "—"
    return f"""<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>{html.escape(title)} | NASA Moon to Mars Architecture Spreadsheet</title>
  <link rel="canonical" href="{html.escape(source_url)}">
  <style>
    :root {{ --bg:#0b1120; --card:#1e293b; --alt:#0f172a; --border:#334155; --text:#f8fafc; --muted:#94a3b8; --accent:#38bdf8; }}
    * {{ box-sizing:border-box; }}
    body {{ margin:0; font-family:-apple-system,BlinkMacSystemFont,"Segoe UI",Roboto,sans-serif; background:var(--bg); color:var(--text); line-height:1.5; }}
    .container {{ max-width:1360px; margin:0 auto; padding:24px 20px 60px; }}
    a {{ color:var(--accent); text-decoration:none; }} a:hover {{ text-decoration:underline; }}
    h1 {{ margin:0 0 8px; font-size:1.65rem; }}
    h2 {{ margin:0 0 12px; font-size:1.2rem; display:flex; align-items:center; gap:10px; }}
    .meta {{ background:var(--card); border:1px solid var(--border); border-radius:10px; padding:16px 20px; margin-bottom:20px; font-size:0.92rem; }}
    .meta p {{ margin:4px 0; }}
    .muted {{ color:var(--muted); }}
    .badge {{ background:var(--alt); border:1px solid var(--border); border-radius:999px; padding:2px 10px; font-size:0.78rem; color:var(--muted); font-weight:500; }}
    .toc {{ background:var(--card); border:1px solid var(--border); border-radius:10px; padding:14px 20px; margin-bottom:22px; }}
    .toc ul {{ margin:8px 0 0; padding-left:20px; columns:2; }}
    .sheet {{ background:var(--card); border:1px solid var(--border); border-radius:10px; padding:18px 20px; margin-bottom:22px; }}
    .note {{ color:#cbd5e1; font-size:0.9rem; margin:0 0 10px; }}
    .table-wrap {{ overflow-x:auto; }}
    table {{ width:100%; border-collapse:collapse; font-size:0.84rem; }}
    th, td {{ text-align:left; padding:7px 9px; border:1px solid var(--border); vertical-align:top; }}
    th {{ background:var(--alt); color:#e2e8f0; position:sticky; top:0; }}
    tr:nth-child(even) td {{ background:rgba(15,23,42,0.45); }}
  </style>
</head>
<body>
  <div class="container">
    <p><a href="../index.html">&larr; Back to NASA Architecture Document Catalog</a></p>
    <h1>{html.escape(title)}</h1>
    <div class="meta">
      <p><strong>Official NASA Workbook (.xlsx):</strong> <a href="{html.escape(source_url)}">{html.escape(source_url)}</a></p>
      <p><strong>Portal Section:</strong> {html.escape(section)} &bull; <strong>Source Page:</strong> <a href="{html.escape(source_page)}">{html.escape(source_page)}</a></p>
      <p><strong>Last Modified:</strong> {html.escape(lastmod or '—')} &bull; <strong>Workbook Size:</strong> {size_kb} &bull; <strong>Worksheets:</strong> {len(sheets)} ({total_rows:,} populated rows)</p>
      <p class="muted">Rendered directly from NASA&rsquo;s official Excel workbook into semantic HTML tables for search &amp; Onyx RAG indexing.</p>
    </div>
    <div class="toc">
      <strong>Worksheets ({len(sheets)})</strong>
      <ul>{"".join(toc_links)}</ul>
    </div>
    {"".join(sheet_blocks)}
  </div>
</body>
</html>
"""


# ---------------------------------------------------------------------------
# File writers & XML builders (zero-churn)
# ---------------------------------------------------------------------------


def write_if_changed(path: Path, content: str) -> bool:
    if path.is_file():
        try:
            if path.read_text(encoding="utf-8") == content:
                return False
        except Exception:
            pass
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(content, encoding="utf-8")
    return True


def build_sitemap_xml(entries: list[tuple[str, str]]) -> str:
    lines = [
        '<?xml version="1.0" encoding="UTF-8"?>',
        '<urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9">',
    ]
    for loc, lm in entries:
        if lm:
            lines.append(f"  <url><loc>{html.escape(loc)}</loc><lastmod>{html.escape(lm)}</lastmod></url>")
        else:
            lines.append(f"  <url><loc>{html.escape(loc)}</loc></url>")
    lines.append("</urlset>\n")
    xml_text = "\n".join(lines)
    ET.fromstring(xml_text.encode("utf-8"))
    return xml_text


def render_index_html(
    pages: list[dict[str, Any]],
    docs: list[dict[str, Any]],
    total_onyx_urls: int,
) -> str:
    pdf_count = sum(1 for d in docs if d["ext"] == "pdf")
    xlsx_count = sum(1 for d in docs if d["ext"] == "xlsx")
    sections = sorted({d["section"] for d in docs} | {p["section"] for p in pages})

    rows_html = []
    # Portal pages first
    for pg in pages:
        sec = pg["section"]
        yr = pg.get("lastmod", "")[:4]
        rows_html.append(
            f'<tr data-type="page" data-section="{html.escape(sec)}" data-year="{html.escape(yr)}">'
            f'<td><span class="pill pill-page">PAGE</span></td>'
            f'<td><a href="{html.escape(pg["url"])}" target="_blank"><strong>{html.escape(pg["title"])}</strong></a>'
            f'<div class="small">{html.escape(pg["url"])}</div></td>'
            f'<td>{html.escape(sec)}</td>'
            f'<td>{html.escape(pg.get("lastmod") or "—")}</td>'
            f'<td><a href="{html.escape(pg["url"])}" target="_blank">Open Page</a></td>'
            f"</tr>"
        )
    # Documents (PDFs & rendered XLSX)
    for d in docs:
        ext = d["ext"]
        sec = d["section"]
        yr = d.get("year") or ""
        pill_cls = "pill-xlsx" if ext == "xlsx" else "pill-pdf"
        pill_lbl = "XLSX &rarr; HTML" if ext == "xlsx" else ext.upper()
        actions = [f'<a href="{html.escape(d["url"])}" target="_blank">Official {ext.upper()}</a>']
        if d.get("html_rel_path"):
            actions.insert(0, f'<a href="{html.escape(d["html_rel_path"])}"><strong>HTML Table</strong></a>')
        rows_html.append(
            f'<tr data-type="{html.escape(ext)}" data-section="{html.escape(sec)}" data-year="{html.escape(yr)}">'
            f'<td><span class="pill {pill_cls}">{pill_lbl}</span></td>'
            f'<td><strong>{html.escape(d["title"])}</strong>'
            f'<div class="small">{html.escape(d["url"])}</div></td>'
            f'<td>{html.escape(sec)}</td>'
            f'<td>{html.escape(d.get("lastmod") or yr or "—")}</td>'
            f'<td>{" &bull; ".join(actions)}</td>'
            f"</tr>"
        )

    sec_options = "".join(f'<option value="{html.escape(s)}">{html.escape(s)}</option>' for s in sections)

    return f"""<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>NASA Moon to Mars Architecture — Document &amp; Onyx Sitemap Hub</title>
  <style>
    :root {{ --bg:#0b1120; --card:#1e293b; --alt:#0f172a; --border:#334155; --text:#f8fafc; --muted:#94a3b8; --accent:#38bdf8; }}
    * {{ box-sizing:border-box; }}
    body {{ margin:0; font-family:-apple-system,BlinkMacSystemFont,"Segoe UI",Roboto,sans-serif; background:var(--bg); color:var(--text); line-height:1.55; }}
    .container {{ max-width:1240px; margin:0 auto; padding:28px 20px 60px; }}
    a {{ color:var(--accent); text-decoration:none; }} a:hover {{ text-decoration:underline; }}
    h1 {{ margin:0 0 8px; font-size:1.85rem; color:#fff; }}
    .meta {{ color:var(--muted); margin-bottom:18px; }}
    .stats {{ display:grid; grid-template-columns:repeat(auto-fit,minmax(175px,1fr)); gap:12px; margin:16px 0 22px; }}
    .stat {{ background:var(--card); border:1px solid var(--border); border-radius:9px; padding:14px 16px; }}
    .stat .n {{ font-size:1.55rem; font-weight:700; color:#fff; }} .stat .l {{ font-size:0.84rem; color:var(--muted); }}
    .card {{ background:var(--card); border:1px solid var(--border); border-radius:10px; padding:18px 20px; margin-bottom:18px; }}
    .controls {{ display:flex; flex-wrap:wrap; gap:10px; margin-bottom:14px; }}
    input, select {{ background:var(--alt); color:var(--text); border:1px solid var(--border); border-radius:6px; padding:8px 11px; font-size:0.9rem; }}
    input {{ flex:1 1 280px; }}
    table {{ width:100%; border-collapse:collapse; font-size:0.88rem; }}
    th, td {{ text-align:left; padding:9px 10px; border-bottom:1px solid var(--border); vertical-align:top; }}
    th {{ color:var(--muted); font-weight:600; }}
    code {{ background:var(--alt); padding:2px 6px; border-radius:4px; font-size:0.83rem; color:#7dd3fc; }}
    .small {{ font-size:0.78rem; color:var(--muted); word-break:break-all; margin-top:2px; }}
    .pill {{ display:inline-block; padding:2px 8px; border-radius:999px; font-size:0.74rem; font-weight:600; white-space:nowrap; }}
    .pill-pdf {{ background:#1d4ed8; color:#eff6ff; }}
    .pill-xlsx {{ background:#047857; color:#ecfdf5; }}
    .pill-page {{ background:#475569; color:#f8fafc; }}
  </style>
</head>
<body>
  <div class="container">
    <h1>NASA Moon to Mars Architecture — Document &amp; Onyx Sitemap Hub</h1>
    <div class="meta">
      Automated catalog &amp; XML sitemaps for <a href="https://www.nasa.gov/architecture/" target="_blank">www.nasa.gov/architecture/</a>
      — covering HSMD-400 Architecture Definition Volumes, ADD Revisions, White Papers, International Deep Space Interoperability Standards,
      Workshops, Historic Mars Studies, and HTML-rendered Objective Decomposition / Data &amp; Technology Gap spreadsheets.
    </div>

    <div class="stats">
      <div class="stat"><div class="n">{total_onyx_urls:,}</div><div class="l">Onyx Sitemap URLs</div></div>
      <div class="stat"><div class="n">{pdf_count:,}</div><div class="l">Live PDF Documents</div></div>
      <div class="stat"><div class="n">{xlsx_count:,}</div><div class="l">XLSX &rarr; HTML Workbooks</div></div>
      <div class="stat"><div class="n">{len(pages):,}</div><div class="l">NASA Architecture Pages</div></div>
    </div>

    <div class="card">
      <strong>Onyx Web Connector Feeds (No URL Rewrite Required):</strong>
      <div style="margin-top:8px;">
        <a href="sitemap.xml"><code>sitemap.xml</code></a> (Recommended: Pages + PDFs + HTML-rendered XLSX tables) &bull;
        <a href="nasa_architecture_direct_sitemap.xml"><code>nasa_architecture_direct_sitemap.xml</code></a> (Direct NASA/NTRS/IDSS URLs) &bull;
        <a href="nasa_architecture_catalog.json"><code>nasa_architecture_catalog.json</code></a> &bull;
        <a href="nasa_architecture_urls.txt"><code>nasa_architecture_urls.txt</code></a>
      </div>
    </div>

    <div class="card">
      <div class="controls">
        <input id="q" type="search" placeholder="Search titles, HSMD-400, ADD, ACR25, Mars, Lunar, Power, ECLSS, gaps...">
        <select id="typeFilter">
          <option value="">All Types</option>
          <option value="pdf">PDF Documents</option>
          <option value="xlsx">Spreadsheets (XLSX &rarr; HTML)</option>
          <option value="page">Portal Pages</option>
        </select>
        <select id="secFilter">
          <option value="">All Sections</option>
          {sec_options}
        </select>
      </div>
      <div id="count" class="small" style="margin-bottom:8px;"></div>
      <table>
        <thead>
          <tr>
            <th style="width:105px;">Type</th>
            <th>Document / Page</th>
            <th style="width:185px;">Section</th>
            <th style="width:105px;">Modified</th>
            <th style="width:190px;">Links</th>
          </tr>
        </thead>
        <tbody id="tbody">
          {"".join(rows_html)}
        </tbody>
      </table>
    </div>
  </div>
  <script>
    const q = document.getElementById('q'), tf = document.getElementById('typeFilter'), sf = document.getElementById('secFilter');
    const rows = Array.from(document.querySelectorAll('#tbody tr'));
    const cnt = document.getElementById('count');
    function filter() {{
      const term = q.value.trim().toLowerCase(), t = tf.value, s = sf.value;
      let shown = 0;
      for (const r of rows) {{
        const ok = (!t || r.dataset.type === t) && (!s || r.dataset.section === s) && (!term || r.textContent.toLowerCase().includes(term));
        r.style.display = ok ? '' : 'none';
        if (ok) shown++;
      }}
      cnt.textContent = `Showing ${{shown}} of ${{rows.length}} items`;
    }}
    q.addEventListener('input', filter); tf.addEventListener('change', filter); sf.addEventListener('change', filter);
    filter();
  </script>
</body>
</html>
"""


# ---------------------------------------------------------------------------
# Discovery & Harvest Pipeline
# ---------------------------------------------------------------------------


def discover_sitemap_architecture_pages() -> dict[str, str]:
    """Check www.nasa.gov topic/page sitemaps for any /architecture* URLs and their lastmod."""
    lastmod_map: dict[str, str] = {}
    for smu in WP_DISCOVERY_SITEMAPS:
        try:
            r = fetch_with_retry(smu)
            rt = ET.fromstring(r.content)
            for ue in rt.findall(f"{XML_NS}url"):
                loc = (ue.findtext(f"{XML_NS}loc") or "").strip()
                lm = parse_http_date_iso(ue.findtext(f"{XML_NS}lastmod"))
                if not loc:
                    continue
                low = urlparse(loc).path.lower()
                if any(pat in low for pat in EXCLUDED_PAGE_PATTERNS):
                    continue
                if (
                    low == "/architecture/"
                    or low.startswith("/architecture-")
                    or low.startswith("/architecture/")
                    or "moontomarsarchitecture" in low
                ):
                    lastmod_map[normalize_page_url(loc)] = lm
        except Exception as exc:
            print(f"[!] Warning: Could not inspect discovery sitemap {smu}: {exc}")
    return lastmod_map


def resolve_ntrs_citation_pdf(citation_url: str) -> list[tuple[str, str]]:
    """Resolve an `ntrs.nasa.gov/citations/<id>` page to direct PDF download URL(s)."""
    m = re.search(r"/citations/(\d+)", citation_url)
    if not m:
        return []
    cid = m.group(1)
    api_url = f"https://ntrs.nasa.gov/api/citations/{cid}"
    try:
        r = fetch_with_retry(api_url)
        data = r.json()
        title = str(data.get("title") or f"NTRS {cid}").strip()
        results: list[tuple[str, str]] = []
        for dl in data.get("downloads") or []:
            links = dl.get("links") or {}
            rel = links.get("pdf") or links.get("original") or ""
            if rel and rel.lower().endswith(".pdf"):
                full = urljoin("https://ntrs.nasa.gov", rel)
                results.append((canonicalize_url(full), title))
        return results
    except Exception as exc:
        print(f"[!] Warning: Failed resolving NTRS citation {cid}: {exc}")
        return []


def harvest_portal() -> tuple[list[dict[str, Any]], dict[str, dict[str, Any]]]:
    """Crawl all NASA Architecture pages and extract linked documents and news articles."""
    sitemap_lastmods = discover_sitemap_architecture_pages()

    queue: list[str] = []
    seen_queued: set[str] = set()
    for u in SEED_PAGES + sorted(sitemap_lastmods.keys()):
        nu = normalize_page_url(u)
        if nu not in seen_queued:
            seen_queued.add(nu)
            queue.append(nu)

    visited_final: set[str] = set()
    crawled_pages: dict[str, dict[str, Any]] = {}
    docs_raw: dict[str, dict[str, Any]] = {}
    ntrs_citations_seen: set[tuple[str, str]] = set()
    news_candidates: dict[str, tuple[str, str]] = {}

    while queue:
        pg = queue.pop(0)
        if pg in visited_final:
            continue
        try:
            r = fetch_with_retry(pg)
        except FileNotFoundError:
            continue
        except Exception as exc:
            print(f"[!] Warning: Failed fetching page {pg}: {exc}")
            continue

        final_url = normalize_page_url(r.url)
        if final_url in visited_final:
            continue
        visited_final.add(pg)
        visited_final.add(final_url)

        ap = AnchorParser()
        ap.feed(r.text)
        page_title = re.sub(r"\s+", " ", ap.title).strip() or section_from_page_url(final_url)
        section = section_from_page_url(final_url)
        page_lm = sitemap_lastmods.get(final_url) or parse_http_date_iso(r.headers.get("Last-Modified"))

        crawled_pages[final_url] = {
            "url": final_url,
            "title": page_title,
            "section": section,
            "lastmod": page_lm,
        }

        for raw_href, aria, title_attr, txt in ap.anchors:
            full = canonicalize_url(urljoin(r.url, raw_href))
            parsed = urlparse(full)
            if parsed.scheme not in ("http", "https"):
                continue
            low_path = parsed.path.lower()

            # 1. Direct downloadable document
            if any(low_path.endswith(ext) for ext in DOC_EXTENSIONS):
                ext = low_path.rsplit(".", 1)[-1]
                doc_title = clean_title(aria, title_attr, txt, full)
                rec = docs_raw.get(full)
                if rec is None:
                    docs_raw[full] = {
                        "url": full,
                        "ext": ext,
                        "title": doc_title,
                        "sections": {section},
                        "source_pages": {final_url},
                    }
                else:
                    rec["sections"].add(section)
                    rec["source_pages"].add(final_url)
                    # Prefer longer/richer title over filename fallback
                    if len(doc_title) > len(rec["title"]) and rec["title"].lower() == humanize_filename(full).lower():
                        rec["title"] = doc_title
                continue

            # 2. Linked NTRS citation landing page -> resolve PDF
            if parsed.netloc == "ntrs.nasa.gov" and re.match(r"^/citations/\d+/?$", low_path):
                ntrs_citations_seen.add((full, final_url))
                continue

            # 3. Additional /architecture-* hub pages on www.nasa.gov
            if parsed.netloc == "www.nasa.gov":
                if any(pat in low_path for pat in EXCLUDED_PAGE_PATTERNS):
                    continue
                if low_path == "/architecture/" or low_path.startswith("/architecture-"):
                    nxt = normalize_page_url(full)
                    if nxt not in seen_queued:
                        seen_queued.add(nxt)
                        queue.append(nxt)
                elif (
                    re.match(r"^/(general|news-release|humans-in-space|directorates)/", low_path)
                    and any(k in low_path for k in ("architecture", "moon-to-mars", "moontomars"))
                    and "art-challenge" not in low_path
                ):
                    nu = normalize_page_url(full)
                    if nu not in news_candidates:
                        news_candidates[nu] = (clean_title(aria, title_attr, txt, nu), final_url)

    # Resolve any NTRS citation landing pages into direct PDF downloads
    for cit_url, src_pg in sorted(ntrs_citations_seen):
        src_sec = section_from_page_url(src_pg)
        for pdf_url, pdf_title in resolve_ntrs_citation_pdf(cit_url):
            rec = docs_raw.get(pdf_url)
            if rec is None:
                docs_raw[pdf_url] = {
                    "url": pdf_url,
                    "ext": "pdf",
                    "title": pdf_title,
                    "sections": {src_sec},
                    "source_pages": {src_pg},
                }
            else:
                rec["sections"].add(src_sec)
                rec["source_pages"].add(src_pg)

    # Verify & include linked official NASA Architecture news/policy update articles
    for nu, (hint_title, _) in sorted(news_candidates.items()):
        if nu in crawled_pages:
            continue
        try:
            r = fetch_with_retry(nu)
            ap = AnchorParser()
            ap.feed(r.text)
            final_nu = normalize_page_url(r.url)
            crawled_pages[final_nu] = {
                "url": final_nu,
                "title": re.sub(r"\s+", " ", ap.title).strip() or hint_title,
                "section": "Architecture News & Updates",
                "lastmod": parse_http_date_iso(r.headers.get("Last-Modified")),
            }
        except Exception:
            pass

    pages_list = sorted(crawled_pages.values(), key=lambda x: x["url"])
    return pages_list, docs_raw


def verify_and_process_documents(
    docs_raw: dict[str, dict[str, Any]],
) -> tuple[list[dict[str, Any]], list[tuple[str, str]], int]:
    """Verify every document URL (GET stream) and convert .xlsx workbooks to HTML."""
    SPREADSHEETS_DIR.mkdir(parents=True, exist_ok=True)
    changed_html = 0
    html_lock = threading.Lock()
    expected_html_files: set[str] = set()
    used_slugs: dict[str, str] = {}

    # Pre-assign deterministic unique slugs for every .xlsx
    for u in sorted(docs_raw.keys()):
        if docs_raw[u]["ext"] == "xlsx":
            base_slug = make_slug(u)
            slug = base_slug
            n = 2
            while slug in used_slugs and used_slugs[slug] != u:
                slug = f"{base_slug}-{n}"
                n += 1
            used_slugs[slug] = u
            docs_raw[u]["slug"] = slug

    def _worker(rec: dict[str, Any]) -> tuple[dict[str, Any] | None, tuple[str, str] | None]:
        nonlocal changed_html
        u = rec["url"]
        ext = rec["ext"]
        section = best_section(rec["sections"])
        src_page = sorted(rec["source_pages"])[0]
        try:
            if ext == "xlsx":
                r = fetch_with_retry(u, stream=False)
                raw_bytes = r.content
                lastmod = parse_http_date_iso(r.headers.get("Last-Modified"))
                file_size = len(raw_bytes)
                sheets = parse_xlsx_sheets(raw_bytes)
                slug = rec["slug"]
                fname = f"{slug}.html"
                html_rel = f"spreadsheets/{fname}"
                html_text = render_spreadsheet_html(
                    title=rec["title"],
                    source_url=u,
                    section=section,
                    lastmod=lastmod,
                    source_page=src_page,
                    file_size=file_size,
                    sheets=sheets,
                )
                with html_lock:
                    expected_html_files.add(fname)
                    if write_if_changed(SPREADSHEETS_DIR / fname, html_text):
                        changed_html += 1
                return (
                    {
                        "url": u,
                        "ext": ext,
                        "title": rec["title"],
                        "section": section,
                        "source_pages": sorted(rec["source_pages"]),
                        "lastmod": lastmod,
                        "year": infer_year(u, rec["title"], lastmod),
                        "size_bytes": file_size,
                        "sheets": len(sheets),
                        "rows": sum(len(rows) for _, rows in sheets),
                        "html_rel_path": html_rel,
                        "html_url": f"{GH_PAGES_BASE}/{html_rel}",
                    },
                    None,
                )
            else:
                r = fetch_with_retry(u, stream=True)
                magic = next(r.iter_content(16), b"")
                lastmod = parse_http_date_iso(r.headers.get("Last-Modified"))
                cl = r.headers.get("Content-Length", "")
                file_size = int(cl) if cl.isdigit() else 0
                r.close()
                if ext == "pdf" and not magic.startswith(b"%PDF"):
                    return None, (u, f"non-PDF payload magic={magic[:8]!r}")
                return (
                    {
                        "url": u,
                        "ext": ext,
                        "title": rec["title"],
                        "section": section,
                        "source_pages": sorted(rec["source_pages"]),
                        "lastmod": lastmod,
                        "year": infer_year(u, rec["title"], lastmod),
                        "size_bytes": file_size,
                    },
                    None,
                )
        except Exception as exc:
            return None, (u, str(exc))

    verified: list[dict[str, Any]] = []
    failed: list[tuple[str, str]] = []
    ordered_recs = [docs_raw[u] for u in sorted(docs_raw.keys())]

    with concurrent.futures.ThreadPoolExecutor(max_workers=MAX_WORKERS) as ex:
        for ok_rec, err_rec in ex.map(_worker, ordered_recs):
            if ok_rec is not None:
                verified.append(ok_rec)
            elif err_rec is not None:
                failed.append(err_rec)

    # Remove stale spreadsheet HTML files no longer referenced by NASA
    for old_f in SPREADSHEETS_DIR.glob("*.html"):
        if old_f.name not in expected_html_files:
            old_f.unlink()
            changed_html += 1

    verified.sort(key=lambda d: (d["section"], d["url"]))
    return verified, failed, changed_html


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Harvest NASA Moon to Mars Architecture portal & build Onyx sitemaps."
    )
    parser.add_argument(
        "--strict",
        action="store_true",
        help="Fail non-zero if upstream NASA pages are transiently unreachable instead of preserving existing files.",
    )
    args = parser.parse_args()

    t0 = time.time()
    catalog_path = SCRIPT_DIR / "nasa_architecture_catalog.json"
    sitemap_path = SCRIPT_DIR / "sitemap.xml"
    existing_ready = catalog_path.is_file() and sitemap_path.is_file()

    prev_catalog: dict[str, Any] = {}
    if catalog_path.is_file():
        try:
            prev_catalog = json.loads(catalog_path.read_text(encoding="utf-8"))
        except Exception:
            prev_catalog = {}

    print("[*] Crawling https://www.nasa.gov/architecture/ and subpages...")
    try:
        pages, docs_raw = harvest_portal()
    except Exception as exc:
        if existing_ready and not args.strict:
            print(
                f"[!] WARNING: NASA Architecture crawl failed ({exc}). "
                "Preserving existing committed files unchanged (pass --strict to fail on outage)."
            )
            return 0
        print(f"[!] FATAL: Crawl failed: {exc}", file=sys.stderr)
        return 1

    print(
        f"[*] Discovered {len(pages)} Architecture pages and {len(docs_raw)} unique document links; "
        f"verifying & rendering XLSX workbooks across {MAX_WORKERS} workers..."
    )
    docs, failed, changed_files = verify_and_process_documents(docs_raw)

    if failed:
        print(f"[!] Skipped {len(failed)} unreachable/invalid document URL(s):")
        for fu, reason in failed:
            print(f"    - {fu} ({reason})")

    if len(docs) < MIN_EXPECTED_DOCS:
        if existing_ready and not args.strict:
            print(
                f"[!] WARNING: Only verified {len(docs)} documents (minimum {MIN_EXPECTED_DOCS}). "
                "Preserving existing committed files unchanged."
            )
            return 0
        print(
            f"[!] FATAL: Only verified {len(docs)} documents (minimum {MIN_EXPECTED_DOCS}).",
            file=sys.stderr,
        )
        return 1

    # Build Onyx-ready sitemap (Pages + Verified PDFs + HTML-rendered XLSX tables)
    onyx_entries_map: dict[str, str] = {}
    direct_entries_map: dict[str, str] = {}

    for pg in pages:
        onyx_entries_map[pg["url"]] = pg.get("lastmod", "")
        direct_entries_map[pg["url"]] = pg.get("lastmod", "")

    for d in docs:
        direct_entries_map[d["url"]] = d.get("lastmod", "")
        if d["ext"] == "xlsx" and d.get("html_url"):
            onyx_entries_map[d["html_url"]] = d.get("lastmod", "")
        else:
            onyx_entries_map[d["url"]] = d.get("lastmod", "")

    onyx_entries = sorted(onyx_entries_map.items(), key=lambda x: x[0])
    direct_entries = sorted(direct_entries_map.items(), key=lambda x: x[0])

    onyx_xml = build_sitemap_xml(onyx_entries)
    direct_xml = build_sitemap_xml(direct_entries)

    if write_if_changed(SCRIPT_DIR / "sitemap.xml", onyx_xml):
        changed_files += 1
    if write_if_changed(SCRIPT_DIR / "nasa_architecture_sitemap.xml", onyx_xml):
        changed_files += 1
    if write_if_changed(SCRIPT_DIR / "nasa_architecture_direct_sitemap.xml", direct_xml):
        changed_files += 1
    if write_if_changed(
        SCRIPT_DIR / "nasa_architecture_urls.txt",
        "\n".join(u for u, _ in onyx_entries) + "\n",
    ):
        changed_files += 1
    if write_if_changed(
        SCRIPT_DIR / "nasa_architecture_direct_urls.txt",
        "\n".join(u for u, _ in direct_entries) + "\n",
    ):
        changed_files += 1
    if write_if_changed(
        SCRIPT_DIR / "index.html",
        render_index_html(pages, docs, len(onyx_entries)),
    ):
        changed_files += 1

    ext_counts = dict(sorted(Counter(d["ext"] for d in docs).items()))
    section_counts = dict(sorted(Counter(d["section"] for d in docs).items()))
    catalog_body = {
        "source_portal": "https://www.nasa.gov/architecture/",
        "total_onyx_sitemap_urls": len(onyx_entries),
        "total_direct_sitemap_urls": len(direct_entries),
        "total_pages": len(pages),
        "total_documents": len(docs),
        "documents_by_type": ext_counts,
        "documents_by_section": section_counts,
        "pages": pages,
        "documents": docs,
    }
    prev_body = {k: v for k, v in prev_catalog.items() if k != "generated_at"}
    if changed_files == 0 and prev_body == catalog_body and prev_catalog.get("generated_at"):
        generated_at = prev_catalog["generated_at"]
    else:
        generated_at = datetime.now(timezone.utc).isoformat()

    if write_if_changed(
        catalog_path,
        json.dumps({"generated_at": generated_at, **catalog_body}, indent=2) + "\n",
    ):
        changed_files += 1

    elapsed = time.time() - t0
    print(
        f"[+] Completed in {elapsed:.1f}s | {len(onyx_entries)} Onyx URLs "
        f"({len(pages)} pages, {ext_counts.get('pdf', 0)} PDFs, {ext_counts.get('xlsx', 0)} XLSX->HTML) "
        f"| files updated={changed_files}."
    )
    return 0


if __name__ == "__main__":
    sys.exit(main())
