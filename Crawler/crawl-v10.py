from datetime import datetime
import argparse
import json
import sqlite3
import tempfile
import threading
import math
import os
from pathlib import Path, PureWindowsPath
import random
import re
import signal
import sys
import time
from collections import Counter, deque
from contextlib import nullcontext
from urllib.parse import urljoin, urlparse, urlunparse

from openpyxl import load_workbook

import pandas as pd
import requests
from bs4 import BeautifulSoup
from playwright.sync_api import Error as PlaywrightError
from playwright.sync_api import TimeoutError as PlaywrightTimeoutError
from playwright.sync_api import sync_playwright
from tqdm import tqdm


OUTPUT_DIRECTORY = Path(__file__).resolve().parent / "outputs"

# Main crawl data (same information as the original script)
data = []

# Internal-link data for the separate Excel sheet
internal_links = []
internal_link_keys = set()

# Successfully parsed HTML pages. This is used to identify repeated sitewide
# links that escaped the DOM filters, such as unsemantic mobile menus.
parsed_page_urls = set()

# Stores the first HTTP response status for every crawled URL.
# Example: if /old-page returns 301 and then redirects to a 200 page,
# this dictionary stores 301 for /old-page.
page_status_codes = {}

# These variables are set when crawling starts and are also used by Ctrl+C save.
active_output_path = None
active_context = None  # Playwright browser context (shares cookies with the page)
active_browser = None
active_session = None  # requests.Session used in normal (non-browser) mode

# Plain-HTTP settings (v7): used for the cookie-challenge check and for the
# normal crawl mode when the site has no cookie challenge.
REQUEST_TIMEOUT_SECONDS = 30
DETECTION_TIMEOUT_SECONDS = 20
REQUEST_HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
        "(KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
    ),
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Accept-Language": "en-US,en;q=0.9",
}

# Text fragments that suggest a JavaScript / cookie challenge page.
CHALLENGE_BODY_MARKERS = (
    "document.cookie",
    "just a moment",
    "checking your browser",
    "enable javascript and cookies",
    "please enable cookies",
    "cf-browser-verification",
    "__cf_chl",
    "_cf_chl_opt",
    "challenge-platform",
    "sgcaptcha",
    "sucuri_cloudproxy",
    "ddos protection",
)

# v7: the separate "internal links" sheet is OFF by default to make the crawl
# faster (no link extraction per page, no extra status checks at the end).
# URL discovery is not affected. Enable interactively or with --internal-links.
COLLECT_INTERNAL_LINKS = False

# Browser settings
HEADLESS = False  # False = a real browser window opens on your computer
PAGE_TIMEOUT_MS = 30000
NETWORK_IDLE_TIMEOUT_MS = 5000

# Polite-crawling settings (v6)
# Random delay (seconds) between two page requests.
MIN_DELAY_SECONDS = 2.0
MAX_DELAY_SECONDS = 6.0

# Every N pages (random between the two values) a longer pause is added,
# like a person who stops reading and comes back later.
LONG_PAUSE_EVERY_MIN = 8
LONG_PAUSE_EVERY_MAX = 15
LONG_PAUSE_MIN_SECONDS = 10.0
LONG_PAUSE_MAX_SECONDS = 25.0

# When the server answers 429 / 503, wait (exponential backoff) and retry.
RETRY_STATUS_CODES = {429, 503}

# Statuses that count toward the "stop early" safety limit below.
BLOCK_STATUS_CODES = {429, 503, 403}
MAX_RETRIES_PER_URL = 3
BACKOFF_BASE_SECONDS = 30
BACKOFF_MAX_SECONDS = 300

# If this many pages in a row are blocked, stop and save instead of hammering
# the site (an IP block usually gets worse the longer you keep sending requests).
MAX_CONSECUTIVE_BLOCKS = 5

# Internal counters for the long-pause logic.
pages_since_long_pause = 0
next_long_pause_after = random.randint(LONG_PAUSE_EVERY_MIN, LONG_PAUSE_EVERY_MAX)


UNWANTED_EXTENSIONS = [
    ".css", ".js", ".jpg", ".jpeg", ".png", ".gif", ".bmp", ".svg", ".webp",
    ".pdf", ".doc", ".docx", ".xls", ".xlsx", ".ppt", ".pptx",
    ".mp3", ".mp4", ".avi", ".wav", ".zip", ".rar", ".tar", ".gz",
    ".ttf", ".otf", ".woff", ".woff2", ".eot", ".ico", ".txt", ".xml", ".json",
]

# Semantic and common naming signals for non-content areas.
EXCLUDED_CONTAINER_TOKENS = {
    "header",
    "footer",
    "masthead",
    "navbar",
    "nav-bar",
    "navigation",
    "navigator",
    "menu",
    "menubar",
    "drawer",
    "sidebar",
    "offcanvas",
    "off-canvas",
    "breadcrumb",
    "breadcrumbs",
    "toolbar",
    "tabbar",
    "tab-bar",
    "mobile-nav",
    "desktop-nav",
    "mobile-menu",
    "desktop-menu",
    "top-nav",
    "bottom-nav",
    "site-nav",
    "primary-nav",
    "secondary-nav",
    "main-nav",
    "site-header",
    "site-footer",
    "main-header",
    "main-footer",
    "top-header",
    "bottom-footer",
}

# Content roots are checked by priority. The first group with matches is used.
# This changes report extraction from a blacklist-only approach to a whitelist
# approach: links are normally collected only from the actual page content.
CONTENT_ROOT_GROUPS = (
    ("main", '[role="main"]'),
    (
        ".entry-content",
        ".post-content",
        ".article-content",
        ".single-post-content",
        ".single-content",
        ".page-content",
        ".main-content",
        ".content-area",
        "#main-content",
        "#content",
    ),
    ("article",),
)

# Final safety net for navigation/footer links that use only generic utility
# classes and therefore have no semantic tag, role, id, or class name.
SITEWIDE_LINK_RATIO = 0.60
MIN_SITEWIDE_LINK_SOURCES = 3

HTTP_SCHEMES = {"http", "https"}
SKIPPED_HREF_PREFIXES = ("mailto:", "tel:", "javascript:", "data:")


def build_output_path(name="site_crawl"):
    """Create a unique timestamped Excel path in the outputs folder beside this script."""
    # Remove characters that are not allowed in Windows file names (e.g. ":" in ports).
    safe_name = re.sub(r'[<>:"/\\|?*]', "_", name)

    timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
    candidate = OUTPUT_DIRECTORY / f"{safe_name}_{timestamp}.xlsx"

    # Normally the timestamp is enough. The counter also prevents overwriting
    # when the function is called more than once during the same second.
    counter = 2
    while candidate.exists() or Path(str(candidate) + ".checkpoint.sqlite3").exists():
        candidate = OUTPUT_DIRECTORY / f"{safe_name}_{timestamp}_{counter}.xlsx"
        counter += 1

    return candidate


def polite_delay():
    """Sleep a random amount between requests, with an occasional longer pause."""
    global pages_since_long_pause, next_long_pause_after

    delay = random.uniform(MIN_DELAY_SECONDS, MAX_DELAY_SECONDS)
    pages_since_long_pause += 1

    if pages_since_long_pause >= next_long_pause_after:
        delay += random.uniform(LONG_PAUSE_MIN_SECONDS, LONG_PAUSE_MAX_SECONDS)
        pages_since_long_pause = 0
        next_long_pause_after = random.randint(LONG_PAUSE_EVERY_MIN, LONG_PAUSE_EVERY_MAX)

    stop_requested.wait(delay)


def backoff_delay(attempt, retry_after=None):
    """Wait before retrying a blocked/throttled URL (honors Retry-After when numeric)."""
    wait = BACKOFF_BASE_SECONDS * (2 ** (attempt - 1))

    if retry_after:
        try:
            wait = max(wait, float(retry_after))
        except ValueError:
            pass

    wait = min(wait, BACKOFF_MAX_SECONDS) + random.uniform(0, 5)
    print(f"\nServer is throttling requests. Waiting {wait:.0f}s before retrying...")
    stop_requested.wait(wait)


def normalize_url(url):
    """Return a consistent HTTP(S) URL without a fragment."""
    parsed = urlparse(url.strip())

    if parsed.scheme.lower() not in HTTP_SCHEMES:
        return ""

    scheme = parsed.scheme.lower()
    netloc = parsed.netloc.lower()
    path = parsed.path or "/"

    return urlunparse((scheme, netloc, path, parsed.params, parsed.query, ""))


def fetch_page(page, url):
    """
    Open a URL in the real browser and return the rendered page.

    The browser handles the cookie challenge natively (307 + Set-Cookie +
    redirect back), so the page that comes back is the real page.

    Returns a dict with:
      - first_status: status of the first response in the redirect chain
      - final_status: status of the final response
      - content_type: final response content type
      - html: rendered HTML (after JavaScript ran)
    """
    response = page.goto(url, wait_until="domcontentloaded", timeout=PAGE_TIMEOUT_MS)
    if response is None:
        raise RuntimeError("No response received from the browser.")

    # Give JavaScript-based challenges/redirects time to finish.
    try:
        page.wait_for_load_state("networkidle", timeout=NETWORK_IDLE_TIMEOUT_MS)
    except PlaywrightTimeoutError:
        pass

    # Walk back to the first request of the redirect chain to get its status.
    first_request = response.request
    while first_request.redirected_from:
        first_request = first_request.redirected_from
    first_response = first_request.response()
    first_status = first_response.status if first_response else response.status

    return {
        "first_status": first_status,
        "final_status": response.status,
        "content_type": response.headers.get("content-type", ""),
        "retry_after": response.headers.get("retry-after", ""),
        "html": page.content(),
    }


def fetch_page_requests(session, url):
    """
    Normal (non-browser) fetch with requests. Returns the same dict shape as
    fetch_page(), so the crawl loop does not care which mode is active.
    """
    response = session.get(
        url,
        headers=REQUEST_HEADERS,
        timeout=REQUEST_TIMEOUT_SECONDS,
        allow_redirects=True,
    )

    # The first response of the redirect chain (e.g. 301) is the status we report.
    first_status = response.history[0].status_code if response.history else response.status_code

    return {
        "first_status": first_status,
        "final_status": response.status_code,
        "content_type": response.headers.get("content-type", ""),
        "retry_after": response.headers.get("retry-after", ""),
        "html": response.text,
    }


def detect_cookie_challenge(start_url):
    """
    Probe the start URL with one plain HTTP request (no browser, no redirects)
    and decide whether the site needs a real browser.

    Returns (needs_browser, reason). Signs of a cookie challenge:
      1. HTTP 307 answer (the typical "set cookie, then retry" redirect).
      2. A redirect that sets a cookie and sends us back to the same URL.
      3. A 403/503 challenge page, or a tiny 200 page, that contains
         JavaScript/cookie-challenge markers.
    If the probe itself fails (timeout, SSL error...), the browser is used,
    because a plain client may be the thing the site is rejecting.
    """
    probe = requests.Session()

    try:
        response = probe.get(
            start_url,
            headers=REQUEST_HEADERS,
            timeout=DETECTION_TIMEOUT_SECONDS,
            allow_redirects=False,
        )
    except requests.RequestException as error:
        return True, f"probe request failed ({error.__class__.__name__}), using browser to be safe"
    finally:
        probe.close()

    status = response.status_code
    has_set_cookie = "set-cookie" in response.headers
    location = response.headers.get("location", "")

    if status == 307:
        return True, "server answered 307 (cookie challenge)"

    if status in (301, 302, 303, 308) and has_set_cookie and location:
        target = normalize_url(urljoin(start_url, location))
        if target and target == normalize_url(start_url):
            return True, f"server answered {status} with Set-Cookie back to the same URL (cookie challenge)"

    body = (response.text or "").lower()
    has_marker = any(marker in body for marker in CHALLENGE_BODY_MARKERS)

    if status in (403, 503) and has_marker:
        return True, f"server answered {status} with a JavaScript/cookie challenge page"

    if status == 200 and has_marker and len(body) < 15000:
        return True, "short page with JavaScript/cookie challenge markers"

    return False, f"no cookie challenge detected (status {status})"


def parse_rules(value):
    """Plain substrings by default. Prefix a pattern with re: for regex."""
    rules = []
    for item in re.split(r"[,،;؛\n]", value or ""):
        item = item.strip()
        if not item:
            continue
        if item.startswith("re:"):
            if not item[3:]:
                raise ValueError("Missing pattern after re:")
            rules.append(re.compile(item[3:]))
        else:
            rules.append(re.compile(re.escape(item)))
    return rules


class URLRules:
    def __init__(self, include, exclude, legacy):
        self.include = parse_rules(include)
        self.exclude = parse_rules(exclude)
        self.legacy = legacy

    def rejects(self, url):
        return (any(rule.search(url) for rule in self.exclude)
                or matches_skip_pattern(url, self.legacy)
                or (bool(self.include) and not any(rule.search(url) for rule in self.include)))


def matches_skip_pattern(url, skip_patterns):
    """Return True when the URL matches one of the user-provided regex patterns."""
    if isinstance(skip_patterns, URLRules):
        return skip_patterns.rejects(url)
    if not skip_patterns:
        return False

    for pattern in skip_patterns:
        try:
            if re.search(pattern, url):
                return True
        except re.error:
            # Invalid regex such as "?", "*" or "+": treat it as plain text.
            if pattern in url:
                return True

    return False


def has_unwanted_extension(url):
    """Return True for static/document/media URLs that should not be crawled or reported."""
    path = urlparse(url).path.lower()
    return any(path.endswith(extension) for extension in UNWANTED_EXTENSIONS)


def is_internal_url(url, domain):
    """Check whether a URL belongs to the starting website domain."""
    return urlparse(url).netloc.lower() == domain.lower()


def split_identifier_tokens(value):
    """Normalize a class/id/attribute value into searchable lowercase tokens."""
    normalized = str(value).strip().lower().replace("_", "-")
    return set(filter(None, re.split(r"[^a-z0-9-]+", normalized)))


def has_excluded_identifier(parent):
    """Detect menu/navigation signals in ids, classes, labels, and data attributes."""
    values = []

    for attribute_name in (
        "id",
        "class",
        "aria-label",
        "data-testid",
        "data-component",
        "data-section",
        "name",
    ):
        attribute_value = parent.get(attribute_name)
        if not attribute_value:
            continue

        if isinstance(attribute_value, (list, tuple)):
            values.extend(str(item) for item in attribute_value)
        else:
            values.append(str(attribute_value))

    for value in values:
        normalized = value.strip().lower().replace("_", "-")
        tokens = split_identifier_tokens(value)

        if normalized in EXCLUDED_CONTAINER_TOKENS:
            return True

        if tokens.intersection(EXCLUDED_CONTAINER_TOKENS):
            return True

        # Handles compound identifiers such as site-header-inner,
        # mobileMenuWrapper, and primary-navigation-container.
        if re.search(
            r"(^|[-_])(header|footer|nav|navbar|navigation|menu|menubar|drawer|"
            r"sidebar|offcanvas|breadcrumb|toolbar|tabbar)([-_]|$)",
            normalized,
        ):
            return True

    return False


def is_probable_fixed_navigation(parent):
    """Detect utility-class navigation overlays with no semantic name."""
    classes = parent.get("class", []) if hasattr(parent, "get") else []
    if isinstance(classes, str):
        classes = classes.split()

    utility_tokens = {
        str(item).lower().split(":")[-1]
        for item in classes
        if str(item).strip()
    }

    positioned_like_overlay = bool(
        utility_tokens.intersection({"fixed", "sticky"})
        or (
            "absolute" in utility_tokens
            and utility_tokens.intersection({"inset-0", "top-0", "bottom-0"})
        )
    )

    if not positioned_like_overlay:
        return False

    # A fixed/sticky container with several links is very likely a menu,
    # toolbar, or persistent site navigation rather than editorial content.
    return len(parent.find_all("a", href=True, limit=4)) >= 4


def is_link_inside_excluded_area(link):
    """
    Detect links inside header, footer, navigation, menu, sidebar, or overlays.

    This filter is used only for the 'internal links' report. These links remain
    available to the main crawler for URL discovery.
    """
    excluded_tags = {"header", "footer", "nav", "aside", "dialog"}
    excluded_roles = {
        "banner",
        "contentinfo",
        "navigation",
        "menu",
        "menubar",
        "complementary",
        "dialog",
    }

    for parent in link.parents:
        parent_name = getattr(parent, "name", None)
        if parent_name in excluded_tags:
            return True

        if not hasattr(parent, "attrs"):
            continue

        role = str(parent.get("role", "")).strip().lower()
        if role in excluded_roles:
            return True

        if str(parent.get("aria-modal", "")).strip().lower() == "true":
            return True

        if has_excluded_identifier(parent):
            return True

        if is_probable_fixed_navigation(parent):
            return True

    return False


def extract_anchor_text(link):
    """Extract visible anchor text, falling back to an image alt attribute."""
    anchor_text = " ".join(link.get_text(" ", strip=True).split())
    if anchor_text:
        return anchor_text

    image = link.find("img", alt=True)
    if image:
        return " ".join(image.get("alt", "").split())

    return ""


def unique_top_level_elements(elements):
    """Deduplicate matching content roots and remove roots nested in another root."""
    unique_elements = []
    seen_ids = set()

    for element in elements:
        element_id = id(element)
        if element_id in seen_ids:
            continue
        seen_ids.add(element_id)
        unique_elements.append(element)

    top_level_elements = []
    element_ids = {id(element) for element in unique_elements}

    for element in unique_elements:
        if any(id(parent) in element_ids for parent in element.parents):
            continue
        top_level_elements.append(element)

    return top_level_elements


def find_content_roots(soup):
    """
    Find the real page-content containers.

    Returns (roots, fallback_mode). In fallback mode, the page has no semantic
    content root and extraction starts at the first H1 to avoid top-of-page
    desktop/mobile navigation built with generic divs.
    """
    for selector_group in CONTENT_ROOT_GROUPS:
        matches = []
        for selector in selector_group:
            matches.extend(soup.select(selector))

        roots = unique_top_level_elements(matches)
        if roots:
            return roots, False

    return [soup.body or soup], True


def links_from_content_root(root, fallback_mode=False):
    """Return candidate anchors from a content root."""
    if fallback_mode:
        first_h1 = root.find("h1")
        if first_h1:
            # Hidden mobile menus and desktop navigation are usually rendered
            # before the page's H1. Starting here avoids them when the site has
            # no usable main/article/content wrapper.
            return first_h1.find_all_next("a", href=True)

    return root.find_all("a", href=True)


def collect_internal_content_links(soup, source_url, domain, skip_patterns):
    """Collect internal links from page content, excluding global UI/navigation."""
    content_roots, fallback_mode = find_content_roots(soup)
    seen_link_nodes = set()

    for root in content_roots:
        for link in links_from_content_root(root, fallback_mode=fallback_mode):
            link_node_id = id(link)
            if link_node_id in seen_link_nodes:
                continue
            seen_link_nodes.add(link_node_id)

            if is_link_inside_excluded_area(link):
                continue

            href = link.get("href", "").strip()
            if not href or href == "#" or href.lower().startswith(SKIPPED_HREF_PREFIXES):
                continue

            destination = normalize_url(urljoin(source_url, href))
            if not destination:
                continue

            if not is_internal_url(destination, domain):
                continue

            if has_unwanted_extension(destination):
                continue

            if matches_skip_pattern(destination, skip_patterns):
                continue

            anchor_text = extract_anchor_text(link)
            row_key = (source_url, destination, anchor_text)

            # Identical occurrences on the same page do not add useful information
            # because the output has no DOM-position column.
            if row_key in internal_link_keys:
                continue

            internal_link_keys.add(row_key)
            internal_links.append(
                {
                    "source": source_url,
                    "destination": destination,
                    "anchor text": anchor_text,
                }
            )


def discover_urls_for_crawl(soup, current_url, domain, visited, queued, queue, skip_patterns):
    """
    Preserve URL discovery by scanning the full document, including menus.

    Only the Excel internal-link report is content-restricted; the crawler can
    still discover pages through header, footer, and mobile navigation links.
    """
    for link in soup.find_all("a", href=True):
        href = link.get("href", "").strip()
        if not href or href == "#" or href.lower().startswith(SKIPPED_HREF_PREFIXES):
            continue

        full_url = normalize_url(urljoin(current_url, href))
        if not full_url:
            continue

        if has_unwanted_extension(full_url):
            continue

        if matches_skip_pattern(full_url, skip_patterns):
            continue

        if is_internal_url(full_url, domain) and full_url not in visited and full_url not in queued:
            queue.append(full_url)
            queued.add(full_url)


def filter_sitewide_boilerplate_links(rows):
    """
    Remove repeated sitewide links that escaped DOM-based filters.

    Some JavaScript/Tailwind sites render a second mobile menu as ordinary divs
    with only utility classes. Such links can be impossible to identify reliably
    from a single page's markup. A destination+anchor repeated on at least 60%
    of successfully parsed pages is treated as template/navigation boilerplate.
    """
    total_pages = len(parsed_page_urls)
    if total_pages < MIN_SITEWIDE_LINK_SOURCES:
        return list(rows)

    sources_by_link = {}
    for row in rows:
        key = (row["destination"], row["anchor text"])
        sources_by_link.setdefault(key, set()).add(row["source"])

    minimum_sources = max(
        MIN_SITEWIDE_LINK_SOURCES,
        math.ceil(total_pages * SITEWIDE_LINK_RATIO),
    )

    boilerplate_keys = {
        key
        for key, sources in sources_by_link.items()
        if len(sources) >= minimum_sources
    }

    filtered_rows = [
        row
        for row in rows
        if (row["destination"], row["anchor text"]) not in boilerplate_keys
    ]

    removed_count = len(rows) - len(filtered_rows)
    if removed_count:
        print(
            f"Removed {removed_count} repeated sitewide navigation/template links "
            f"from the internal-links report."
        )

    return filtered_rows


def resolve_missing_status_codes(context, link_rows, timeout=10, session=None):
    """
    Resolve statuses for report destinations not reached by the main crawl.

    Browser mode: uses the browser context's request API, so the cookies
    obtained by the browser (cookie challenge) are sent with these requests too.
    Normal mode: uses the requests session.
    Redirects are not followed, so the first status (e.g. 301) is returned.
    """
    destinations = {row["destination"] for row in link_rows}
    missing_destinations = [url for url in destinations if url not in page_status_codes]

    if not missing_destinations or (context is None and session is None):
        return

    print(f"Checking status codes for {len(missing_destinations)} unresolved internal URLs...")

    for destination in tqdm(
        missing_destinations,
        desc="Checking link statuses",
        unit="URL",
        dynamic_ncols=True,
    ):
        if stop_requested.is_set():
            break
        try:
            if context is not None:
                response = context.request.get(
                    destination,
                    timeout=timeout * 1000,
                    max_redirects=0,
                    fail_on_status_code=False,
                )
                page_status_codes[destination] = response.status
                response.dispose()
            else:
                response = session.get(
                    destination,
                    headers=REQUEST_HEADERS,
                    timeout=timeout,
                    allow_redirects=False,
                )
                page_status_codes[destination] = response.status_code
        except (PlaywrightError, requests.RequestException) as error:
            page_status_codes[destination] = f"Error: {error}"


def save_results(output_path, resolve_missing=True):
    """Save crawl data and filtered internal-link data into two Excel sheets."""
    if not data and not internal_links:
        print("No data collected, so no file was saved.")
        return

    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    report_links = []
    if COLLECT_INTERNAL_LINKS:
        report_links = filter_sitewide_boilerplate_links(internal_links)

        if resolve_missing:
            resolve_missing_status_codes(
                active_context,
                report_links,
                session=active_session,
            )

    crawl_columns = [
        "URL",
        "Title",
        "Description",
        "Canonical",
        "Meta Robots",
        "H1",
        "Status Code",
    ]
    link_columns = ["source", "destination", "anchor text", "status code"]

    crawl_df = pd.DataFrame(data, columns=crawl_columns)

    link_rows = []
    for row in report_links:
        link_rows.append(
            {
                "source": row["source"],
                "destination": row["destination"],
                "anchor text": row["anchor text"],
                "status code": page_status_codes.get(row["destination"], "Not checked"),
            }
        )

    internal_links_df = pd.DataFrame(link_rows, columns=link_columns)

    # Never overwrite a good workbook until its replacement has been verified.
    fd, temporary = tempfile.mkstemp(prefix=".crawl-", suffix=".xlsx", dir=output_path.parent)
    os.close(fd)
    try:
        with pd.ExcelWriter(temporary, engine="openpyxl") as writer:
            crawl_df.to_excel(writer, sheet_name="crawl data", index=False)
            if COLLECT_INTERNAL_LINKS:
                internal_links_df.to_excel(writer, sheet_name="internal links", index=False)
        with open(temporary, "r+b") as handle:
            os.fsync(handle.fileno())
        workbook = load_workbook(temporary, read_only=True)
        try:
            expected = {"crawl data": len(crawl_df)}
            if COLLECT_INTERNAL_LINKS:
                expected["internal links"] = len(internal_links_df)
            for sheet, count in expected.items():
                actual = sum(1 for _ in workbook[sheet].iter_rows(min_row=2, values_only=True))
                if actual != count:
                    raise RuntimeError(f"Workbook verification failed: {sheet}: {actual} != {count}")
        finally:
            workbook.close()
        os.replace(temporary, output_path)
    finally:
        if os.path.exists(temporary):
            os.unlink(temporary)
    print(f"Output saved to {output_path.resolve()} ({len(crawl_df)} crawl rows, "
          f"{len(internal_links_df)} internal-link rows)", flush=True)


# Signals only set a flag. Exporting from a signal handler can interrupt an
# in-progress Excel write or reenter Playwright. Repeated signals stay harmless.
stop_requested = threading.Event()
checkpoint_connection = None
checkpoint_path = None
checkpoint_data_count = 0
checkpoint_link_count = 0


def request_stop(signum, frame):
    stop_requested.set()


def initialize_checkpoint(output_path):
    global checkpoint_connection, checkpoint_path, checkpoint_data_count, checkpoint_link_count
    checkpoint_path = Path(str(output_path) + ".checkpoint.sqlite3")
    checkpoint_path.parent.mkdir(parents=True, exist_ok=True)
    # Exclusive creation prevents accidentally mixing two runs or overwriting
    # a previous run's recovery data when --output is reused.
    fd = os.open(checkpoint_path, os.O_CREAT | os.O_EXCL | os.O_WRONLY, 0o600)
    os.close(fd)
    checkpoint_connection = sqlite3.connect(checkpoint_path)
    checkpoint_connection.execute("PRAGMA synchronous=FULL")
    checkpoint_connection.executescript('''
        CREATE TABLE crawl_rows (id INTEGER PRIMARY KEY, payload TEXT NOT NULL);
        CREATE TABLE link_rows (id INTEGER PRIMARY KEY, payload TEXT NOT NULL);
        CREATE TABLE statuses (url TEXT PRIMARY KEY, payload TEXT NOT NULL);
        CREATE TABLE parsed_pages (url TEXT PRIMARY KEY);
        CREATE TABLE metadata (key TEXT PRIMARY KEY, payload TEXT NOT NULL);
    ''')
    checkpoint_data_count = checkpoint_link_count = 0
    with checkpoint_connection:
        checkpoint_connection.executemany("INSERT INTO metadata VALUES (?, ?)", [
            ("output", json.dumps(str(output_path))),
            ("collect_internal_links", json.dumps(COLLECT_INTERNAL_LINKS)),
        ])
    print(f"PID: {os.getpid()} | Output: {output_path} | Checkpoint: {checkpoint_path}", flush=True)


def checkpoint_results():
    global checkpoint_data_count, checkpoint_link_count
    if checkpoint_connection is None:
        return
    # All parts of one completed page are committed in the same transaction.
    # The original extraction lists remain unchanged for report compatibility.
    with checkpoint_connection:
        checkpoint_connection.executemany("INSERT INTO crawl_rows VALUES (?, ?)", [
            (i, json.dumps(data[i], ensure_ascii=False)) for i in range(checkpoint_data_count, len(data))
        ])
        checkpoint_connection.executemany("INSERT INTO link_rows VALUES (?, ?)", [
            (i, json.dumps(internal_links[i], ensure_ascii=False))
            for i in range(checkpoint_link_count, len(internal_links))
        ])
        checkpoint_connection.executemany("INSERT OR REPLACE INTO statuses VALUES (?, ?)", [
            (url, json.dumps(status)) for url, status in page_status_codes.items()
        ])
        checkpoint_connection.executemany("INSERT OR IGNORE INTO parsed_pages VALUES (?)", [
            (url,) for url in parsed_page_urls
        ])
    checkpoint_data_count, checkpoint_link_count = len(data), len(internal_links)


def recover_checkpoint(source, output_path=None):
    global COLLECT_INTERNAL_LINKS
    source = Path(source).resolve()
    connection = sqlite3.connect(source.as_uri() + "?mode=ro", uri=True)
    try:
        metadata = {k: json.loads(v) for k, v in connection.execute("SELECT key,payload FROM metadata")}
        data[:] = [json.loads(row[0]) for row in connection.execute("SELECT payload FROM crawl_rows ORDER BY id")]
        internal_links[:] = [json.loads(row[0]) for row in connection.execute("SELECT payload FROM link_rows ORDER BY id")]
        page_status_codes.clear()
        page_status_codes.update((u, json.loads(v)) for u, v in connection.execute("SELECT url,payload FROM statuses"))
        parsed_page_urls.clear()
        parsed_page_urls.update(row[0] for row in connection.execute("SELECT url FROM parsed_pages"))
        COLLECT_INTERNAL_LINKS = metadata["collect_internal_links"]
    finally:
        connection.close()
    if output_path is not None:
        target = Path(output_path)
    else:
        # Checkpoints can move between Windows and POSIX machines.
        filename = PureWindowsPath(metadata["output"]).name
        target = OUTPUT_DIRECTORY / filename
    save_results(target, resolve_missing=False)


def crawl_website(start_url, skip_patterns=None, output_path=None):
    global checkpoint_connection, active_output_path, active_browser, active_context, active_session
    stop_requested.clear()
    active_output_path = None
    old_handlers = {}
    # Imported use remains possible; only install process handlers on main thread.
    if threading.current_thread() is threading.main_thread():
        for sig in (signal.SIGINT, signal.SIGTERM):
            old_handlers[sig] = signal.signal(sig, request_stop)
    failure = None
    try:
        try:
            _crawl_website(start_url, skip_patterns, output_path)
        except BaseException as error:
            failure = error
        if checkpoint_connection is not None:
            try:
                checkpoint_results()
                save_results(active_output_path, resolve_missing=False)
            except BaseException:
                print(f"Export failed. Recovery checkpoint: {checkpoint_path}", file=sys.stderr, flush=True)
                raise
        if failure is not None:
            raise failure
        if not data and not internal_links:
            print("No collected rows; no Excel file was produced.", flush=True)
        elif stop_requested.is_set():
            print("Crawling stopped by request; collected results saved.", flush=True)
        else:
            print("Crawling completed successfully.", flush=True)
    finally:
        try:
            if checkpoint_connection is not None:
                checkpoint_connection.close()
                checkpoint_connection = None
            if active_browser is not None:
                active_browser.close()
            if active_session is not None:
                active_session.close()
        finally:
            active_browser = active_context = active_session = None
            for sig, handler in old_handlers.items():
                signal.signal(sig, handler)


def _crawl_website(start_url, skip_patterns=None, output_path=None):
    global active_output_path, active_context, active_browser, active_session

    if skip_patterns is None:
        skip_patterns = []

    start_url = normalize_url(start_url)
    if not start_url:
        raise ValueError("Please enter a valid URL beginning with http:// or https://")

    if isinstance(skip_patterns, URLRules) and skip_patterns.rejects(start_url):
        raise ValueError("Start URL must match Include and pass Exclude. For /mag/ use https://example.com/mag/ (trailing slash).")

    # Reset global collections in case the function is called more than once.
    data.clear()
    internal_links.clear()
    internal_link_keys.clear()
    parsed_page_urls.clear()
    page_status_codes.clear()

    if output_path is None:
        output_path = build_output_path(urlparse(start_url).netloc)
    else:
        output_path = Path(output_path)

    active_output_path = output_path.resolve()
    initialize_checkpoint(active_output_path)

    visited = set()
    queued = {start_url}
    queue = deque([start_url])
    domain = urlparse(start_url).netloc.lower()

    # Step 1 (v7): decide the crawl mode with one plain HTTP probe.
    print("Checking whether the site uses a cookie challenge (307 / JS cookie)...")
    use_browser, reason = detect_cookie_challenge(start_url)
    if use_browser:
        print(f"Mode: PLAYWRIGHT browser crawl - {reason}")
    else:
        print(f"Mode: NORMAL requests crawl - {reason}")

    if stop_requested.is_set():
        return

    # The Playwright driver is started only in browser mode.
    playwright_manager = sync_playwright() if use_browser else nullcontext()

    with playwright_manager as playwright:
        browser = None
        context = None
        page = None
        http_session = None

        if use_browser:
            # A real (visible) Chromium window opens on this computer.
            # To use your installed Google Chrome instead, use:
            #   playwright.chromium.launch(channel="chrome", headless=HEADLESS)
            browser = playwright.chromium.launch(headless=HEADLESS, handle_sigint=False, handle_sigterm=False)
            context = browser.new_context()
            page = context.new_page()

            active_browser = browser
            active_context = context
        else:
            http_session = requests.Session()
            active_session = http_session

        pbar = tqdm(desc="Crawling pages", unit="page", dynamic_ncols=True)

        retry_counts = {}
        consecutive_blocks = 0
        is_first_request = True

        try:
            while queue and not stop_requested.is_set():
                current_url = queue.popleft()
                queued.discard(current_url)

                if current_url in visited:
                    continue

                visited.add(current_url)

                # Random pause between requests (applies to every page,
                # including error pages). The first request goes out immediately.
                if not is_first_request:
                    polite_delay()
                is_first_request = False
                if stop_requested.is_set():
                    break

                try:
                    if use_browser:
                        result = fetch_page(page, current_url)
                    else:
                        result = fetch_page_requests(http_session, current_url)
                    status_code = result["final_status"]
                    page_status_codes[current_url] = result["first_status"]

                    # Throttling / block handling: back off, retry, and stop
                    # early if the site keeps refusing us.
                    if status_code in BLOCK_STATUS_CODES:
                        consecutive_blocks += 1
                    else:
                        consecutive_blocks = 0

                    if consecutive_blocks >= MAX_CONSECUTIVE_BLOCKS:
                        print(
                            f"\n{consecutive_blocks} blocked responses in a row "
                            f"(last status {status_code}). Stopping to avoid an IP block. "
                            "Saving what was collected so far."
                        )
                        data.append(
                            {
                                "URL": current_url,
                                "Title": "",
                                "Description": "",
                                "Canonical": "",
                                "Meta Robots": "",
                                "H1": "",
                                "Status Code": page_status_codes[current_url],
                            }
                        )
                        pbar.update(1)
                        break

                    if status_code in RETRY_STATUS_CODES:
                        attempts = retry_counts.get(current_url, 0) + 1
                        if attempts <= MAX_RETRIES_PER_URL:
                            retry_counts[current_url] = attempts
                            backoff_delay(attempts, result["retry_after"])
                            visited.discard(current_url)
                            queue.appendleft(current_url)
                            queued.add(current_url)
                            continue

                    is_html = "html" in result["content_type"].lower()

                    if status_code != 200 or not is_html:
                        data.append(
                            {
                                "URL": current_url,
                                "Title": "",
                                "Description": "",
                                "Canonical": "",
                                "Meta Robots": "",
                                "H1": "",
                                "Status Code": page_status_codes[current_url],
                            }
                        )
                        pbar.update(1)
                        continue

                    # lxml produces a more browser-like tree for malformed/complex HTML.
                    # The script still works without it by falling back automatically.
                    try:
                        soup = BeautifulSoup(result["html"], "lxml")
                    except Exception:
                        soup = BeautifulSoup(result["html"], "html.parser")

                    parsed_page_urls.add(current_url)

                    title = ""
                    if soup.title:
                        title = " ".join(soup.title.get_text(" ", strip=True).split())

                    description = ""
                    meta_robots = ""
                    canonical = ""
                    h1 = ""

                    desc_tag = soup.find("meta", attrs={"name": re.compile(r"^description$", re.I)})
                    if desc_tag:
                        description = desc_tag.get("content", "").strip()

                    robots_tag = soup.find("meta", attrs={"name": re.compile(r"^robots$", re.I)})
                    if robots_tag:
                        meta_robots = robots_tag.get("content", "").strip()

                    canonical_tag = soup.find(
                        "link",
                        attrs={"rel": lambda value: value and "canonical" in value},
                    )
                    if canonical_tag:
                        canonical = canonical_tag.get("href", "").strip()

                    h1_tag = soup.find("h1")
                    if h1_tag:
                        h1 = " ".join(h1_tag.get_text(" ", strip=True).split())

                    data.append(
                        {
                            "URL": current_url,
                            "Title": title,
                            "Description": description,
                            "Canonical": canonical,
                            "Meta Robots": meta_robots,
                            "H1": h1,
                            "Status Code": page_status_codes[current_url],
                        }
                    )

                    # Collect internal links only from actual page-content roots
                    # (skipped entirely when COLLECT_INTERNAL_LINKS is False).
                    if COLLECT_INTERNAL_LINKS:
                        collect_internal_content_links(
                            soup=soup,
                            source_url=current_url,
                            domain=domain,
                            skip_patterns=skip_patterns,
                        )

                    # Discover crawl URLs from the full document, including menus.
                    discover_urls_for_crawl(
                        soup=soup,
                        current_url=current_url,
                        domain=domain,
                        visited=visited,
                        queued=queued,
                        queue=queue,
                        skip_patterns=skip_patterns,
                    )

                    pbar.update(1)

                except (PlaywrightError, PlaywrightTimeoutError, requests.RequestException) as error:
                    page_status_codes[current_url] = f"Error: {error}"
                    data.append(
                        {
                            "URL": current_url,
                            "Title": "",
                            "Description": "",
                            "Canonical": "",
                            "Meta Robots": "",
                            "H1": "",
                            "Status Code": f"Error: {error}",
                        }
                    )
                    pbar.update(1)

                except Exception as error:
                    page_status_codes[current_url] = f"Error: {error}"
                    data.append(
                        {
                            "URL": current_url,
                            "Title": "",
                            "Description": "",
                            "Canonical": "",
                            "Meta Robots": "",
                            "H1": "",
                            "Status Code": f"Error: {error}",
                        }
                    )
                    pbar.update(1)

                finally:
                    checkpoint_results()

        finally:
            pbar.close()

        # Resolve optional link statuses only while the browser/session is open.
        try:
            if COLLECT_INTERNAL_LINKS and not stop_requested.is_set():
                resolve_missing_status_codes(
                    active_context, filter_sitewide_boilerplate_links(internal_links),
                    session=active_session,
                )
        finally:
            active_context = None
            active_browser = None
            active_session = None
            if browser is not None:
                browser.close()
            if http_session is not None:
                http_session.close()


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="v10 crawler with graceful stop and durable checkpoints")
    parser.add_argument("--url", help="Starting URL; omitted keeps the interactive prompt")
    parser.add_argument("--include", action="append", help="Any substring, e.g. /mag/,/blog/ (repeatable)")
    parser.add_argument("--exclude", action="append", help="Exclude any substring, e.g. ?sort=,utm_ (repeatable)")
    parser.add_argument("--skip", default=None, help="Comma-separated skip patterns")
    parser.add_argument(
        "--internal-links", action=argparse.BooleanOptionalAction, default=None,
        help="Add the internal links sheet (default with --url: off)",
    )
    parser.add_argument("--output", type=Path, help="Excel output path")
    parser.add_argument("--recover", type=Path, help="Export an existing checkpoint to Excel without crawling")
    args = parser.parse_args()
    try:
        if args.recover:
            recover_checkpoint(args.recover, args.output)
        else:
            url = args.url or input("Please enter the website URL (e.g., https://example.com): ").strip()
            include = ",".join(args.include or [])
            exclude = ",".join(args.exclude or [])
            if not args.url:
                print("Separate values with , or ، or ;  |  Enter = no filter")
                print("Case-sensitive URL text. Prefix regex with re:  |  Exclude wins.")
                print("Start URL must match too. For /mag/ start at https://example.com/mag/")
                if args.include is None:
                    include = input("Include ANY (e.g. /mag/, /blog/): ")
                if args.exclude is None and args.skip is None:
                    exclude = input("Exclude ANY (e.g. /tag/, ?sort=, utm_): ")
                if args.internal_links is None:
                    while True:
                        choice = input(
                            "Collect internal content links in a second Excel sheet? (y/n) [n]: "
                        ).strip().lower()
                        if choice in ("", "n", "no", "y", "yes"):
                            args.internal_links = choice in ("y", "yes")
                            break
                        print("Please enter y or n, or press Enter for no.")
            COLLECT_INTERNAL_LINKS = bool(args.internal_links)
            legacy = [p.strip() for p in (args.skip or "").split(",") if p.strip()]
            crawl_website(url, URLRules(include, exclude, legacy), args.output)
    except KeyboardInterrupt:
        print("Cancelled.", file=sys.stderr)
        sys.exit(130)
    except Exception as error:
        print(f"Crawl/export failed: {error}", file=sys.stderr, flush=True)
        sys.exit(1)
