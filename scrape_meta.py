#!/usr/bin/env python3
import csv
import gzip
import io
import os
import sys
import time
import html
import re
import unicodedata
from dataclasses import dataclass
from typing import List, Set, Tuple
from urllib.parse import urlparse, urlsplit

import requests
from bs4 import BeautifulSoup
from xml.etree import ElementTree as ET

# Configuration
BASE_HOST = "www.joinheard.com"
SITEMAP_URLS = [
    "https://www.joinheard.com/sitemap.xml",
    "https://joinheard.com/sitemap.xml",
]
HTTP_TIMEOUT_SECONDS = 30
REQUEST_DELAY_SECONDS = 0.15
USER_AGENT = (
    "Mozilla/5.0 (compatible; HeardMetaBot/1.0; +https://www.joinheard.com)"
)

# SEO guidance (commonly used)
TITLE_LIMIT = 60
DESCRIPTION_LIMIT = 160

OUTPUT_DIR = os.path.join(os.path.dirname(__file__), "output")
CSV_PATH = os.path.join(OUTPUT_DIR, "heard_meta_tags.csv")
XLSX_PATH = os.path.join(OUTPUT_DIR, "heard_meta_tags.xlsx")


@dataclass
class PageMeta:
    slug: str
    url: str
    title: str
    title_length: int
    title_within_limit: bool
    description: str
    description_length: int
    description_within_limit: bool


def ensure_output_dir() -> None:
    os.makedirs(OUTPUT_DIR, exist_ok=True)


def normalize_path(url: str) -> str:
    split = urlsplit(url)
    path = split.path or "/"
    # normalize // and trailing slash (except root)
    if not path.startswith("/"):
        path = "/" + path
    if path != "/" and path.endswith("/"):
        path = path[:-1]
    return path


def is_joinheard_domain(url: str) -> bool:
    try:
        netloc = urlparse(url).netloc.lower()
        return netloc.endswith("joinheard.com")
    except Exception:
        return False


def should_skip_path(path: str) -> bool:
    # Allowed special-case: /events root is allowed; subpaths are not
    if path in ("/events", "/events/"):
        return False

    # Skip explicit prefixes
    prefix_skips = [
        "/articles/",
        "/video-testimonial/",
        "/resources/downloads/",
        "/podcast/",
        "/events/",
    ]
    for prefix in prefix_skips:
        if path.startswith(prefix):
            return True

    # Skip these directories and anything under them
    dir_skips = [
        "/dev",
        "/consult-ctas",
        "/tax-deadlines",
        "/banner",
        "/advisors",
        "/partners",
        "/team-members",
        "/customers",
        "/category",
        "/review-category",
        "/tp-reviews",
        "/articles",  # also skip index page for articles
    ]
    for d in dir_skips:
        if path == d or path.startswith(d + "/"):
            return True

    return False


def http_get(url: str) -> requests.Response:
    headers = {"User-Agent": USER_AGENT}
    resp = requests.get(url, headers=headers, timeout=HTTP_TIMEOUT_SECONDS)
    resp.raise_for_status()
    return resp


def read_sitemap_content(url: str) -> bytes:
    resp = http_get(url)
    content_type = resp.headers.get("Content-Type", "").lower()
    if url.lower().endswith(".gz") or "gzip" in content_type:
        # Attempt to gunzip
        with gzip.GzipFile(fileobj=io.BytesIO(resp.content)) as gz:
            return gz.read()
    return resp.content


def extract_urls_from_sitemap(sitemap_url: str, visited: Set[str]) -> List[str]:
    # Avoid cycles
    if sitemap_url in visited:
        return []
    visited.add(sitemap_url)

    try:
        raw = read_sitemap_content(sitemap_url)
    except Exception as e:
        print(f"Failed to read sitemap {sitemap_url}: {e}", file=sys.stderr)
        return []

    try:
        root = ET.fromstring(raw)
    except ET.ParseError as e:
        print(f"Failed to parse sitemap XML {sitemap_url}: {e}", file=sys.stderr)
        return []

    # Namespace-agnostic helpers
    def findall(node, name):
        return node.findall(f".//{{*}}{name}")

    urls: List[str] = []

    # If sitemap index
    if root.tag.endswith("sitemapindex"):
        for sm in findall(root, "sitemap"):
            loc = sm.find("{*}loc")
            if loc is not None and loc.text:
                child = loc.text.strip()
                if is_joinheard_domain(child):
                    urls.extend(extract_urls_from_sitemap(child, visited))
        return urls

    # Regular urlset
    if root.tag.endswith("urlset"):
        for u in findall(root, "url"):
            loc = u.find("{*}loc")
            if loc is not None and loc.text:
                link = loc.text.strip()
                if is_joinheard_domain(link):
                    urls.append(link)

    return urls


def collect_all_sitemap_urls() -> List[str]:
    visited: Set[str] = set()
    all_urls: List[str] = []
    for sm_url in SITEMAP_URLS:
        try:
            urls = extract_urls_from_sitemap(sm_url, visited)
            all_urls.extend(urls)
        except Exception as e:
            print(f"Error extracting from {sm_url}: {e}", file=sys.stderr)
        time.sleep(REQUEST_DELAY_SECONDS)

    # De-duplicate while preserving order
    seen: Set[str] = set()
    deduped: List[str] = []
    for u in all_urls:
        if u not in seen:
            seen.add(u)
            deduped.append(u)
    return deduped


def clean_text(text: str) -> str:
    if not text:
        return ""
    # Decode HTML entities
    cleaned = html.unescape(text)
    # Normalize unicode
    cleaned = unicodedata.normalize("NFKC", cleaned)
    # Replace non-breaking and narrow spaces with regular space
    cleaned = cleaned.replace("\u00A0", " ")  # NBSP
    cleaned = cleaned.replace("\u202F", " ")  # narrow no-break space
    cleaned = cleaned.replace("\u2009", " ")  # thin space
    cleaned = cleaned.replace("\u200A", " ")  # hair space
    # Remove zero-width chars
    cleaned = re.sub(r"[\u200B-\u200D\uFEFF]", "", cleaned)
    # Convert smart punctuation to ASCII-friendly forms
    replacements = {
        "\u2018": "'",  # left single quote
        "\u2019": "'",  # right single quote
        "\u201C": '"',   # left double quote
        "\u201D": '"',   # right double quote
        "\u2013": "-",  # en dash
        "\u2014": "-",  # em dash
        "\u2026": "...",  # ellipsis
    }
    for src, dst in replacements.items():
        cleaned = cleaned.replace(src, dst)
    # Collapse whitespace
    cleaned = re.sub(r"\s+", " ", cleaned).strip()
    return cleaned


def extract_title_and_description(url: str) -> Tuple[str, str]:
    try:
        resp = http_get(url)
        html_text = resp.text
    except Exception as e:
        print(f"Failed to fetch {url}: {e}", file=sys.stderr)
        return "", ""

    soup = BeautifulSoup(html_text, "lxml")

    # Title
    title_text = ""
    title_tag = soup.find("title")
    if title_tag and title_tag.text:
        title_text = clean_text(title_tag.text)

    # Meta description: try standard then fallbacks
    description_text = ""
    # name=description
    tag = soup.find("meta", attrs={"name": lambda v: v and v.lower() == "description"})
    if tag and tag.get("content"):
        description_text = clean_text(tag["content"])  # type: ignore[index]
    if not description_text:
        # property=og:description
        tag = soup.find("meta", attrs={"property": "og:description"})
        if tag and tag.get("content"):
            description_text = clean_text(tag["content"])  # type: ignore[index]
    if not description_text:
        # twitter:description
        tag = soup.find("meta", attrs={"name": "twitter:description"})
        if tag and tag.get("content"):
            description_text = clean_text(tag["content"])  # type: ignore[index]

    return title_text, description_text


def build_page_meta(url: str) -> PageMeta:
    path = normalize_path(url)

    title, description = extract_title_and_description(url)

    title_length = len(title or "")
    description_length = len(description or "")

    title_within = 1 <= title_length <= TITLE_LIMIT
    description_within = 1 <= description_length <= DESCRIPTION_LIMIT

    slug = path if path else "/"

    return PageMeta(
        slug=slug,
        url=url,
        title=title,
        title_length=title_length,
        title_within_limit=title_within,
        description=description,
        description_length=description_length,
        description_within_limit=description_within,
    )


def filter_urls(urls: List[str]) -> List[str]:
    filtered: List[str] = []
    for u in urls:
        if not is_joinheard_domain(u):
            continue
        path = normalize_path(u)
        if should_skip_path(path):
            continue
        filtered.append(u)
    return filtered


def write_csv(rows: List[PageMeta]) -> None:
    ensure_output_dir()
    headers = [
        "Slug",
        "URL",
        "Title",
        "Title Length",
        "Title Limit",
        "Title Within Limit",
        "Description",
        "Description Length",
        "Description Limit",
        "Description Within Limit",
        "Status",  # manual toggle column
    ]

    # Use UTF-8 with BOM to help Excel auto-detect encoding
    with open(CSV_PATH, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.writer(f)
        writer.writerow(headers)
        for r in rows:
            writer.writerow([
                r.slug,
                r.url,
                r.title,
                r.title_length,
                TITLE_LIMIT,
                r.title_within_limit,
                r.description,
                r.description_length,
                DESCRIPTION_LIMIT,
                r.description_within_limit,
                "",  # manual toggle (Changed / Not Changed)
            ])


def write_xlsx(rows: List[PageMeta]) -> None:
    from openpyxl import Workbook
    from openpyxl.styles import PatternFill
    from openpyxl.formatting.rule import CellIsRule
    from openpyxl.worksheet.datavalidation import DataValidation

    ensure_output_dir()

    wb = Workbook()
    ws = wb.active
    ws.title = "Meta Tags"

    headers = [
        "Slug",
        "URL",
        "Title",
        "Title Length",
        "Title Limit",
        "Title Within Limit",
        "Description",
        "Description Length",
        "Description Limit",
        "Description Within Limit",
        "Status",  # manual toggle
    ]
    ws.append(headers)

    for r in rows:
        ws.append([
            r.slug,
            r.url,
            r.title,
            r.title_length,
            TITLE_LIMIT,
            r.title_within_limit,
            r.description,
            r.description_length,
            DESCRIPTION_LIMIT,
            r.description_within_limit,
            "",  # manual toggle
        ])

    # Basic formatting
    ws.freeze_panes = "A2"

    # Column widths
    widths = {
        "A": 40,  # Slug
        "B": 50,  # URL
        "C": 80,  # Title
        "D": 14,  # Title Length
        "E": 12,  # Title Limit
        "F": 18,  # Title Within Limit
        "G": 90,  # Description
        "H": 20,  # Description Length
        "I": 18,  # Description Limit
        "J": 24,  # Description Within Limit
        "K": 14,  # Status
    }
    for col, width in widths.items():
        ws.column_dimensions[col].width = width

    # Conditional formatting for Within Limit columns (green TRUE, red FALSE)
    green_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
    red_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")

    last_row = ws.max_row

    # Title Within Limit (column F)
    ws.conditional_formatting.add(
        f"F2:F{last_row}",
        CellIsRule(operator="equal", formula=["TRUE"], stopIfTrue=False, fill=green_fill),
    )
    ws.conditional_formatting.add(
        f"F2:F{last_row}",
        CellIsRule(operator="equal", formula=["FALSE"], stopIfTrue=False, fill=red_fill),
    )

    # Description Within Limit (column J)
    ws.conditional_formatting.add(
        f"J2:J{last_row}",
        CellIsRule(operator="equal", formula=["TRUE"], stopIfTrue=False, fill=green_fill),
    )
    ws.conditional_formatting.add(
        f"J2:J{last_row}",
        CellIsRule(operator="equal", formula=["FALSE"], stopIfTrue=False, fill=red_fill),
    )

    # Data validation for Status manual toggle (Changed / Not Changed)
    dv = DataValidation(type="list", formula1='"Changed,Not Changed"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add(f"K2:K{last_row}")

    wb.save(XLSX_PATH)


def main() -> None:
    print("Collecting URLs from sitemaps...")
    urls = collect_all_sitemap_urls()
    print(f"Found {len(urls)} URLs in sitemaps")

    print("Filtering URLs per rules...")
    urls = filter_urls(urls)
    print(f"Remaining after filters: {len(urls)}")

    rows: List[PageMeta] = []
    for i, u in enumerate(urls, 1):
        print(f"[{i}/{len(urls)}] Fetching {u}")
        meta = build_page_meta(u)
        rows.append(meta)
        time.sleep(REQUEST_DELAY_SECONDS)

    print(f"Writing CSV to {CSV_PATH}")
    write_csv(rows)
    print(f"Writing XLSX to {XLSX_PATH}")
    write_xlsx(rows)
    print("Done.")


if __name__ == "__main__":
    main()
