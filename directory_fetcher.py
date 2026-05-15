"""
directory_fetcher.py
--------------------
Playwright-backed listing scrapers for India education-sector directories.

Targets:
  * Justdial   (justdial.com city/category listing pages)
  * Sulekha    (sulekha.com category/city listing pages)
  * IndiaMART  (dir.indiamart.com supplier directory)

Why Playwright?
  All three sites detect plain `requests` traffic and serve a stripped /
  challenge page. A headless Chromium with a real user agent + a hidden
  webdriver flag bypasses most of that.

Extraction strategy:
  Site-specific CSS selectors rot constantly. Instead we use a generic
  walker that finds any DOM element containing BOTH a heading-like
  descendant AND at least one Indian phone number in its text — that
  reliably picks out listing cards across all three sites and survives
  layout changes.

Each fetcher is a generator yielding dicts:
    name, website, phone, location, state, source, notes, category

Call `close_browser()` after you're done with all fetchers to clean up
the Playwright process.
"""

from __future__ import annotations

import re
import time
import random
import logging
from typing import Iterator, Callable
from urllib.parse import quote_plus

from bs4 import BeautifulSoup

log = logging.getLogger("directory_fetcher")

# ---------------------------------------------------------------------------
# Config
# ---------------------------------------------------------------------------

USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) "
    "Chrome/124.0.0.0 Safari/537.36"
)

PW_HEADLESS = True
PW_NAV_TIMEOUT_MS = 30000
PW_NETWORK_IDLE_MS = 6000
PW_SCROLL_PAUSE_MS = 1200
SLEEP_RANGE = (1.2, 2.5)

PHONE_RE = re.compile(
    r"(?:\+?91[\s\-]?)?[6-9]\d{4}[\s\-]?\d{5}"
    r"|\d{2,4}[\s\-]\d{6,8}"
)

# Words that disqualify a "name" — boilerplate / navigation text
BAD_NAME_SUBSTR = (
    "login", "sign up", "sign in", "menu", "search", "home page",
    "subscribe", "newsletter", "javascript", "404", "page not found",
    "cookies", "privacy policy", "terms", "advertise",
    "verified by sulekha", "verified by justdial", "based on", "reviews",
    "click to", "view phone", "send enquiry", "get quote", "get best",
)

CARD_CLASS_RE = re.compile(
    r"(sk-card|jcn|cntanr|resultbox|card|listing|result|tile|"
    r"biz-card|lst1|prd-cnt|cmpny|business)",
    re.I,
)
NAME_CLASS_RE = re.compile(
    r"(name|title|biz-name|business-name|cmpny|heading|companyname|lcname)",
    re.I,
)


# ---------------------------------------------------------------------------
# Playwright singleton
# ---------------------------------------------------------------------------

_pw_state: dict = {"pw": None, "browser": None, "context": None}


def _ensure_browser():
    if _pw_state["context"] is not None:
        return _pw_state["context"]
    from playwright.sync_api import sync_playwright
    pw = sync_playwright().start()
    browser = pw.chromium.launch(
        headless=PW_HEADLESS,
        args=[
            "--disable-blink-features=AutomationControlled",
            "--disable-dev-shm-usage",
            "--no-sandbox",
        ],
    )
    context = browser.new_context(
        user_agent=USER_AGENT,
        viewport={"width": 1366, "height": 768},
        locale="en-IN",
        extra_http_headers={"Accept-Language": "en-IN,en;q=0.9"},
    )
    # Hide the navigator.webdriver tell
    context.add_init_script(
        "Object.defineProperty(navigator,'webdriver',{get:()=>undefined});"
        "window.chrome = {runtime:{}};"
    )
    _pw_state.update({"pw": pw, "browser": browser, "context": context})
    log.info("Playwright Chromium launched (headless=%s)", PW_HEADLESS)
    return context


def close_browser() -> None:
    """Clean up the Playwright process. Safe to call multiple times."""
    try:
        if _pw_state["browser"]:
            _pw_state["browser"].close()
    except Exception:
        pass
    try:
        if _pw_state["pw"]:
            _pw_state["pw"].stop()
    except Exception:
        pass
    _pw_state.update({"pw": None, "browser": None, "context": None})


def _fetch(url: str) -> str | None:
    """Navigate to URL, scroll once to trigger lazy-load, return HTML."""
    ctx = _ensure_browser()
    page = ctx.new_page()
    try:
        page.goto(url, timeout=PW_NAV_TIMEOUT_MS, wait_until="domcontentloaded")
        try:
            page.wait_for_load_state("networkidle",
                                     timeout=PW_NETWORK_IDLE_MS)
        except Exception:
            pass
        # Trigger lazy-loaded cards
        try:
            page.evaluate("window.scrollTo(0, document.body.scrollHeight)")
            page.wait_for_timeout(PW_SCROLL_PAUSE_MS)
            page.evaluate("window.scrollTo(0, 0)")
            page.wait_for_timeout(500)
        except Exception:
            pass
        html = page.content()
        return html if html and len(html) > 1000 else None
    except Exception as exc:
        log.debug("Playwright fetch error %s: %s", url, exc)
        return None
    finally:
        try:
            page.close()
        except Exception:
            pass


def _sleep() -> None:
    time.sleep(random.uniform(*SLEEP_RANGE))


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def _clean_phone(raw: str) -> str | None:
    digits = re.sub(r"\D", "", raw)
    if digits.startswith("91") and len(digits) == 12:
        digits = digits[2:]
    if digits.startswith("0") and len(digits) == 11:
        digits = digits[1:]
    if len(digits) == 10 and digits[0] in "6789":
        return "+91-" + digits
    return None


def _looks_like_name(name: str) -> bool:
    if not name or not (3 <= len(name) <= 150):
        return False
    low = name.lower()
    if any(b in low for b in BAD_NAME_SUBSTR):
        return False
    # Reject if it's pure digits / pure punctuation
    if not re.search(r"[A-Za-z]{2,}", name):
        return False
    # Reject lines that are just a phone number with some text glue
    if re.fullmatch(r"[\d\s\-\+\(\)]+", name):
        return False
    return True


def _strip_leading_initial(s: str) -> str:
    """Sulekha shows '<Initial> Business Name' — drop the lone leading letter."""
    return re.sub(r"^[A-Z]\s+(?=[A-Z])", "", s).strip()


def _extract_name_from_card(el) -> str:
    # 1) Headings
    for tag in el.find_all(["h1", "h2", "h3", "h4", "h5"], limit=4):
        t = tag.get_text(" ", strip=True)
        t = _strip_leading_initial(t)
        if _looks_like_name(t):
            return t
    # 2) Elements with a name-ish class
    for sub in el.find_all(attrs={"class": NAME_CLASS_RE}, limit=6):
        t = sub.get_text(" ", strip=True)
        t = _strip_leading_initial(t)
        if _looks_like_name(t):
            return t
    # 3) Links — first link inside the card is often the business
    for a in el.find_all("a", limit=8):
        t = a.get_text(" ", strip=True)
        t = _strip_leading_initial(t)
        if _looks_like_name(t):
            return t
    # 4) Fallback: first non-trivial text chunk in the card
    text = el.get_text("|", strip=True)
    for chunk in [c.strip() for c in text.split("|") if c.strip()][:6]:
        chunk = _strip_leading_initial(chunk)
        if _looks_like_name(chunk):
            return chunk
    return ""


def _extract_cards(html: str, source: str, city: str,
                   state: str) -> list[dict]:
    """Find listing cards: prefer class-tagged cards, fall back to generic."""
    soup = BeautifulSoup(html, "html.parser")
    for tag in soup(["script", "style", "noscript"]):
        tag.decompose()

    # Primary: elements with card-ish class names
    cards = soup.find_all(
        ["div", "li", "article"],
        attrs={"class": CARD_CLASS_RE},
    )
    if not cards:
        # Fallback: every block element (slow but exhaustive)
        cards = soup.find_all(["li", "div", "article", "section"])

    rows: list[dict] = []
    seen_phones: set[str] = set()
    seen_names: set[str] = set()

    for el in cards:
        text = el.get_text(" ", strip=True)
        if not text or not (40 <= len(text) <= 5000):
            continue

        phones = set()
        for m in PHONE_RE.findall(text):
            p = _clean_phone(m)
            if p:
                phones.add(p)
        if not phones:
            continue

        first_phone = sorted(phones)[0]
        if first_phone in seen_phones:
            continue

        name = _extract_name_from_card(el)
        if not name:
            continue
        if name.lower() in seen_names:
            continue

        seen_phones.add(first_phone)
        seen_names.add(name.lower())
        rows.append({
            "name": name[:120],
            "website": "",
            "phone": ", ".join(sorted(phones)),
            "location": city,
            "state": state,
            "source": source,
            "notes": "",
        })

    return rows


# ---------------------------------------------------------------------------
# Site fetchers (URL templates + generic extractor)
# ---------------------------------------------------------------------------

def _paged_scrape(url_template: Callable[[int], str], source: str,
                  city: str, state: str, max_pages: int) -> Iterator[dict]:
    empty_streak = 0
    seen_phones: set[str] = set()
    for page in range(1, max_pages + 1):
        url = url_template(page)
        html = _fetch(url)
        _sleep()
        if not html:
            empty_streak += 1
            if empty_streak >= 2:
                break
            continue
        rows = _extract_cards(html, source, city, state)
        emitted = 0
        for r in rows:
            first_phone = r["phone"].split(",")[0].strip()
            if first_phone in seen_phones:
                continue
            seen_phones.add(first_phone)
            r["notes"] = f"page {page}"
            yield r
            emitted += 1
        if emitted == 0:
            empty_streak += 1
            if empty_streak >= 2:
                break
        else:
            empty_streak = 0


def fetch_justdial(city: str, category_slug: str, max_pages: int = 6,
                   state: str = "") -> Iterator[dict]:
    """Justdial — hard-blocked on desktop www. Try m.justdial.com instead.
    May still fail; failures are silent."""
    base_city = city.replace(" ", "-")
    return _paged_scrape(
        lambda p: f"https://m.justdial.com/{base_city}/{category_slug}/page-{p}",
        "Justdial", city, state, max_pages,
    )


def fetch_sulekha(city: str, category_slug: str, max_pages: int = 6,
                  state: str = "") -> Iterator[dict]:
    city_slug = city.lower().replace(" ", "-")
    def tpl(p):
        return (f"https://www.sulekha.com/{category_slug}/{city_slug}"
                + ("" if p == 1 else f"?page={p}"))
    return _paged_scrape(tpl, "Sulekha", city, state, max_pages)


# Cache discovered city lists per slug so we don't re-scrape the index page
_sulekha_city_cache: dict[str, list[str]] = {}

# City slugs that don't represent real listing pages
_SULEKHA_CITY_BLOCKLIST = {"all-cities", "all", "other-cities", "more"}


def discover_sulekha_cities(slug: str) -> list[str]:
    """Scrape Sulekha's national page for a slug and return the city
    slugs it actually serves. Returns [] if discovery fails."""
    if slug in _sulekha_city_cache:
        return _sulekha_city_cache[slug]
    html = _fetch(f"https://www.sulekha.com/{slug}")
    if not html:
        _sulekha_city_cache[slug] = []
        return []
    soup = BeautifulSoup(html, "html.parser")
    pat_rel = re.compile(rf"^/{re.escape(slug)}/([a-z0-9\-]+)/?$")
    pat_abs = re.compile(
        rf"^https?://www\.sulekha\.com/{re.escape(slug)}/([a-z0-9\-]+)/?$"
    )
    cities: set[str] = set()
    for a in soup.find_all("a", href=True):
        href = a["href"]
        m = pat_rel.match(href) or pat_abs.match(href)
        if m:
            c = m.group(1)
            if c not in _SULEKHA_CITY_BLOCKLIST:
                cities.add(c)
    discovered = sorted(cities)
    log.info("Sulekha %s -> discovered %d cities", slug, len(discovered))
    _sulekha_city_cache[slug] = discovered
    return discovered


def discover_all_sulekha_cities() -> list[str]:
    """Union of city slugs across every active Sulekha slug we use."""
    seen: set[str] = set()
    for slugs in SULEKHA_SLUGS.values():
        for s in slugs:
            for c in discover_sulekha_cities(s):
                seen.add(c)
    return sorted(seen)


def fetch_indiamart(query: str, max_pages: int = 5) -> Iterator[dict]:
    return _paged_scrape(
        lambda p: (f"https://dir.indiamart.com/search.mp?"
                   f"ss={quote_plus(query)}&prc-pg={p}"),
        "IndiaMART", "", "", max_pages,
    )


# ---------------------------------------------------------------------------
# Slug catalogues
# ---------------------------------------------------------------------------

# Justdial hard-blocks Playwright at the HTTP/2 layer on both
# www.justdial.com and m.justdial.com. Disabled until/unless you route
# through a paid proxy or scraping API.
JD_SLUGS: dict[str, list[str]] = {
    "Coaching Centers": [],
    "EdTech Companies": [],
    "Startups": [],
}

# Sulekha slugs verified to return listing pages with phone numbers.
# (`neet-coaching`, `tuitions`, `home-tutors`, etc. 404 with a stub page.)
SULEKHA_SLUGS: dict[str, list[str]] = {
    "Coaching Centers": [
        "iit-jee-coaching", "upsc-coaching", "bank-exam-coaching",
        "ssc-coaching", "competitive-exam-coaching",
        "gate-coaching", "cat-coaching",
    ],
    "EdTech Companies": [],
    "Startups": [],
}

# IndiaMART hides phone numbers behind a click on listing pages → no
# usable contact info. Disabled by leaving the slug list empty. Re-enable
# only if you add a click-to-reveal flow.
INDIAMART_QUERIES: dict[str, list[str]] = {
    "Coaching Centers": [],
    "EdTech Companies": [],
    "Startups": [],
}


# ---------------------------------------------------------------------------
# High-level driver
# ---------------------------------------------------------------------------

def run_all_directories(
    state_lookup: dict[str, str] | None = None,
    max_pages_per_listing: int = 6,
    target_rows: int | None = None,
    on_row: Callable[[dict], None] | None = None,
    starting_count: int = 0,
) -> Iterator[dict]:
    """Iterate every (slug × discovered-city × source) combo, yield rows.

    Cities are discovered dynamically from each directory's own coverage
    index — no hardcoded city list. `state_lookup` maps city slug → state
    name (best-effort; missing entries leave state blank).
    """
    state_lookup = state_lookup or {}
    count = starting_count

    def _stop() -> bool:
        return target_rows is not None and count >= target_rows

    def _state_for(city_slug: str) -> str:
        # Try a few variants — Sulekha uses 'bangalore' / 'greaternoida' etc.
        for key in (city_slug,
                    city_slug.replace("-", " "),
                    city_slug.replace("-", "")):
            if key in state_lookup:
                return state_lookup[key]
        return ""

    try:
        # Justdial — currently disabled (empty slug list)
        for category, slugs in JD_SLUGS.items():
            for slug in slugs:
                if _stop():
                    return
                for city in _SULEKHA_CITY_FALLBACK:  # reuse list shape
                    log.info("Justdial -> %s / %s / %s",
                             city, category, slug)
                    try:
                        for row in fetch_justdial(city, slug,
                                                  max_pages_per_listing,
                                                  _state_for(city)):
                            row["category"] = category
                            yield row
                            count += 1
                            if on_row:
                                on_row(row)
                            if _stop():
                                return
                    except Exception as exc:
                        log.warning("Justdial fail (%s/%s): %s",
                                    city, slug, exc)

        # Sulekha — discover cities per slug, then iterate
        for category, slugs in SULEKHA_SLUGS.items():
            for slug in slugs:
                if _stop():
                    return
                cities = discover_sulekha_cities(slug)
                if not cities:
                    log.info("Sulekha %s: no cities discovered, skipping",
                             slug)
                    continue
                for city in cities:
                    if _stop():
                        return
                    state = _state_for(city)
                    log.info("Sulekha -> %s / %s / %s", city, category, slug)
                    try:
                        for row in fetch_sulekha(city, slug,
                                                 max_pages_per_listing,
                                                 state):
                            row["category"] = category
                            yield row
                            count += 1
                            if on_row:
                                on_row(row)
                            if _stop():
                                return
                    except Exception as exc:
                        log.warning("Sulekha fail (%s/%s): %s",
                                    city, slug, exc)

        # IndiaMART — currently disabled (empty query list)
        for category, queries in INDIAMART_QUERIES.items():
            for q in queries:
                if _stop():
                    return
                log.info("IndiaMART -> %s / %s", category, q)
                try:
                    for row in fetch_indiamart(q, max_pages_per_listing):
                        row["category"] = category
                        yield row
                        count += 1
                        if on_row:
                            on_row(row)
                        if _stop():
                            return
                except Exception as exc:
                    log.warning("IndiaMART fail (%s): %s", q, exc)
    finally:
        close_browser()


# Fallback city list if Justdial ever gets re-enabled; left tiny on purpose.
_SULEKHA_CITY_FALLBACK = ["mumbai", "delhi", "bengaluru", "chennai", "kolkata"]
