"""
India Education-Sector Company Scraper
--------------------------------------
Scrapes publicly available web data for:
  1. Small-scale EdTech companies
  2. EdTech / Education Startups
  3. Coaching Centers

For each entity it tries to collect:
  Name, Website, Phone Numbers, Emails, Location (city/area), State

Output: india_education_companies.xlsx with three sheets.

Sources used (public HTML pages, no API keys required):
  * DuckDuckGo HTML search (to discover candidate sites)
  * Each candidate site's homepage + /contact / /about pages
  * Wikipedia list of Indian EdTech companies (seed list)

NOTE
----
Web scraping depends on remote sites being reachable and their HTML layouts.
Run the script with internet access. Re-runs may return slightly different
result sets because search engines rotate results.
"""

from __future__ import annotations

import re
import time
import random
import logging
from dataclasses import dataclass, field, asdict
from urllib.parse import urlparse, urljoin, quote_plus

import requests
from bs4 import BeautifulSoup
import pandas as pd
from ddgs import DDGS

# ---------------------------------------------------------------------------
# Configuration
# ---------------------------------------------------------------------------

OUTPUT_FILE = "india_education_companies.xlsx"

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0.0.0 Safari/537.36"
    ),
    "Accept-Language": "en-IN,en;q=0.9",
}

REQUEST_TIMEOUT = 15
SLEEP_BETWEEN_REQUESTS = (0.8, 1.8)   # random.uniform range, polite delay
MAX_RESULTS_PER_QUERY = 25            # candidates pulled from search per query
MAX_CONTACT_PAGES_PER_SITE = 3        # homepage + a couple of inner pages
CHECKPOINT_EVERY = 25                 # save xlsx after every N successful rows
TARGET_ROWS = 10000                   # stop early once we hit this total
RESUME_FROM_EXISTING = True           # skip domains already in OUTPUT_FILE

INDIAN_STATES = [
    "Andhra Pradesh", "Arunachal Pradesh", "Assam", "Bihar", "Chhattisgarh",
    "Goa", "Gujarat", "Haryana", "Himachal Pradesh", "Jharkhand", "Karnataka",
    "Kerala", "Madhya Pradesh", "Maharashtra", "Manipur", "Meghalaya",
    "Mizoram", "Nagaland", "Odisha", "Punjab", "Rajasthan", "Sikkim",
    "Tamil Nadu", "Telangana", "Tripura", "Uttar Pradesh", "Uttarakhand",
    "West Bengal", "Delhi", "Jammu and Kashmir", "Ladakh", "Puducherry",
    "Chandigarh", "Andaman and Nicobar Islands", "Dadra and Nagar Haveli",
    "Daman and Diu", "Lakshadweep",
]

# Major Indian cities -> state lookup (helps infer state from a city mention)
CITY_TO_STATE = {
    "mumbai": "Maharashtra", "pune": "Maharashtra", "nagpur": "Maharashtra",
    "nashik": "Maharashtra", "thane": "Maharashtra",
    "bengaluru": "Karnataka", "bangalore": "Karnataka", "mysuru": "Karnataka",
    "mysore": "Karnataka", "mangalore": "Karnataka", "hubli": "Karnataka",
    "hyderabad": "Telangana", "warangal": "Telangana",
    "chennai": "Tamil Nadu", "coimbatore": "Tamil Nadu", "madurai": "Tamil Nadu",
    "trichy": "Tamil Nadu", "salem": "Tamil Nadu",
    "kolkata": "West Bengal", "howrah": "West Bengal", "siliguri": "West Bengal",
    "ahmedabad": "Gujarat", "surat": "Gujarat", "vadodara": "Gujarat",
    "rajkot": "Gujarat", "gandhinagar": "Gujarat",
    "jaipur": "Rajasthan", "jodhpur": "Rajasthan", "udaipur": "Rajasthan",
    "kota": "Rajasthan", "ajmer": "Rajasthan",
    "lucknow": "Uttar Pradesh", "kanpur": "Uttar Pradesh",
    "varanasi": "Uttar Pradesh", "agra": "Uttar Pradesh",
    "noida": "Uttar Pradesh", "ghaziabad": "Uttar Pradesh",
    "allahabad": "Uttar Pradesh", "prayagraj": "Uttar Pradesh",
    "patna": "Bihar", "gaya": "Bihar",
    "bhopal": "Madhya Pradesh", "indore": "Madhya Pradesh",
    "gwalior": "Madhya Pradesh", "jabalpur": "Madhya Pradesh",
    "thiruvananthapuram": "Kerala", "kochi": "Kerala", "kozhikode": "Kerala",
    "ernakulam": "Kerala", "trivandrum": "Kerala",
    "chandigarh": "Chandigarh", "mohali": "Punjab", "ludhiana": "Punjab",
    "amritsar": "Punjab", "jalandhar": "Punjab",
    "gurgaon": "Haryana", "gurugram": "Haryana", "faridabad": "Haryana",
    "panipat": "Haryana", "rohtak": "Haryana",
    "delhi": "Delhi", "new delhi": "Delhi",
    "guwahati": "Assam", "dispur": "Assam",
    "bhubaneswar": "Odisha", "cuttack": "Odisha",
    "ranchi": "Jharkhand", "jamshedpur": "Jharkhand", "dhanbad": "Jharkhand",
    "raipur": "Chhattisgarh", "bilaspur": "Chhattisgarh",
    "dehradun": "Uttarakhand", "haridwar": "Uttarakhand",
    "shimla": "Himachal Pradesh", "manali": "Himachal Pradesh",
    "panaji": "Goa", "vasco": "Goa",
    "srinagar": "Jammu and Kashmir", "jammu": "Jammu and Kashmir",
    "vijayawada": "Andhra Pradesh", "visakhapatnam": "Andhra Pradesh",
    "vizag": "Andhra Pradesh", "tirupati": "Andhra Pradesh",
}

# Regex patterns
EMAIL_RE = re.compile(r"[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}")
# Indian phone numbers: +91 / 0 / 91 prefix, 10-digit mobile, or landlines
PHONE_RE = re.compile(
    r"(?:(?:\+?91[\s\-]?)|(?:0))?[\s\-]?[6-9]\d{4}[\s\-]?\d{5}"
    r"|(?:\+?91[\s\-]?)?\d{2,4}[\s\-]\d{6,8}"
)

CONTACT_HINTS = ("contact", "about", "reach", "support", "help")

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)-7s | %(message)s",
    datefmt="%H:%M:%S",
)
log = logging.getLogger("scraper")


# ---------------------------------------------------------------------------
# Data model
# ---------------------------------------------------------------------------

@dataclass
class Company:
    name: str = ""
    website: str = ""
    phone_numbers: str = ""
    emails: str = ""
    location: str = ""
    state: str = ""
    category: str = ""
    source: str = ""
    notes: str = ""

    # internal sets used during scraping (excluded from output)
    _phones: set = field(default_factory=set, repr=False)
    _emails: set = field(default_factory=set, repr=False)

    def finalize(self) -> None:
        self.phone_numbers = ", ".join(sorted(self._phones))
        self.emails = ", ".join(sorted(self._emails))


# ---------------------------------------------------------------------------
# HTTP helper
# ---------------------------------------------------------------------------

session = requests.Session()
session.headers.update(HEADERS)


def polite_sleep() -> None:
    time.sleep(random.uniform(*SLEEP_BETWEEN_REQUESTS))


def fetch(url: str) -> str | None:
    try:
        resp = session.get(url, timeout=REQUEST_TIMEOUT, allow_redirects=True)
        if resp.status_code == 200 and resp.text:
            return resp.text
        log.debug("Non-200 (%s) for %s", resp.status_code, url)
    except requests.RequestException as exc:
        log.debug("Fetch error for %s: %s", url, exc)
    return None


# ---------------------------------------------------------------------------
# Search: DuckDuckGo HTML endpoint (no API key)
# ---------------------------------------------------------------------------

def ddg_search(query: str, max_results: int = MAX_RESULTS_PER_QUERY) -> list[str]:
    """Return a de-duplicated list of result URLs via the `ddgs` library."""
    results: list[str] = []
    try:
        with DDGS() as ddgs:
            for r in ddgs.text(query, max_results=max_results, region="in-en"):
                href = r.get("href") or r.get("url") or ""
                if href.startswith("http") and href not in results:
                    results.append(href)
    except Exception as exc:
        log.warning("Search failed for %r: %s", query, exc)
    return results


# ---------------------------------------------------------------------------
# Extractors
# ---------------------------------------------------------------------------

def clean_phone(raw: str) -> str | None:
    digits = re.sub(r"\D", "", raw)
    if digits.startswith("91") and len(digits) == 12:
        digits = digits[2:]
    if digits.startswith("0") and len(digits) == 11:
        digits = digits[1:]
    if len(digits) == 10 and digits[0] in "6789":
        return "+91-" + digits
    if 10 <= len(digits) <= 11:
        return digits
    return None


def extract_emails(text: str) -> set[str]:
    found = set()
    for m in EMAIL_RE.findall(text):
        # Skip image/asset-looking matches
        if any(m.lower().endswith(ext) for ext in (".png", ".jpg", ".jpeg",
                                                    ".gif", ".webp", ".svg")):
            continue
        if "example.com" in m.lower() or "yourdomain" in m.lower():
            continue
        found.add(m.strip(".,;: "))
    return found


def extract_phones(text: str) -> set[str]:
    found = set()
    for m in PHONE_RE.findall(text):
        cleaned = clean_phone(m)
        if cleaned:
            found.add(cleaned)
    return found


def detect_state_and_city(text: str) -> tuple[str, str]:
    """Return (city, state) inferred from a free-text blob."""
    lower = text.lower()
    found_city = ""
    found_state = ""

    for city, state in CITY_TO_STATE.items():
        if re.search(rf"\b{re.escape(city)}\b", lower):
            found_city = city.title()
            found_state = state
            break

    if not found_state:
        for state in INDIAN_STATES:
            if re.search(rf"\b{re.escape(state.lower())}\b", lower):
                found_state = state
                break

    return found_city, found_state


def discover_contact_pages(base_url: str, html: str) -> list[str]:
    soup = BeautifulSoup(html, "html.parser")
    pages: list[str] = []
    for a in soup.find_all("a", href=True):
        href = a["href"].lower()
        text = (a.get_text() or "").lower()
        if any(hint in href or hint in text for hint in CONTACT_HINTS):
            full = urljoin(base_url, a["href"])
            if full not in pages and urlparse(full).netloc == urlparse(base_url).netloc:
                pages.append(full)
        if len(pages) >= MAX_CONTACT_PAGES_PER_SITE:
            break
    return pages


def derive_name_from_html(html: str, fallback_url: str) -> str:
    soup = BeautifulSoup(html, "html.parser")
    if soup.title and soup.title.string:
        title = soup.title.string.strip()
        # Trim trailing site-tagline noise
        title = re.split(r"\s[\|\-–:]\s", title)[0]
        if 2 <= len(title) <= 120:
            return title
    # Fallback: site domain
    netloc = urlparse(fallback_url).netloc.replace("www.", "")
    return netloc.split(".")[0].title()


def scrape_company_site(url: str, category: str) -> Company | None:
    log.info("  -> visiting %s", url)
    html = fetch(url)
    if not html:
        return None
    polite_sleep()

    company = Company(category=category, website=url, source="DuckDuckGo + site crawl")
    company.name = derive_name_from_html(html, url)

    # Visible text for state/city detection
    visible_text = BeautifulSoup(html, "html.parser").get_text(" ", strip=True)

    company._emails.update(extract_emails(html))
    company._phones.update(extract_phones(visible_text))

    city, state = detect_state_and_city(visible_text)

    # Visit a couple of contact/about pages
    for page in discover_contact_pages(url, html):
        sub = fetch(page)
        polite_sleep()
        if not sub:
            continue
        sub_text = BeautifulSoup(sub, "html.parser").get_text(" ", strip=True)
        company._emails.update(extract_emails(sub))
        company._phones.update(extract_phones(sub_text))
        if not city or not state:
            c2, s2 = detect_state_and_city(sub_text)
            city = city or c2
            state = state or s2

    company.location = city
    company.state = state
    company.finalize()

    # Drop entries with zero useful contact data
    if not company.emails and not company.phone_numbers:
        return None
    return company


# ---------------------------------------------------------------------------
# Category drivers
# ---------------------------------------------------------------------------

# Large query matrix per category. Combined with INDIAN_STATES + city list,
# this expands to thousands of unique searches.
COACHING_SUBJECTS = [
    "IIT JEE", "NEET", "UPSC", "SSC", "Bank PO", "CAT", "GATE", "CLAT",
    "CA foundation", "NDA", "CDS", "Class 10 board", "Class 12 board",
    "spoken English", "computer training","Programming languages", "coding", "data science", "AI", "machine learning","web development", "app development", "digital marketing", "graphic design", "foreign languages",
    "competitive exams", "entrance exams", "academic subjects","skill development", "vernacular coaching",
]

EDTECH_KEYWORDS = [
    "edtech company", "online learning startup", "e-learning company",
    "online tutoring platform", "k-12 edtech", "skill development startup",
    "vernacular edtech", "test prep startup", "coding bootcamp",
    "education SaaS company","digital education platform", "learning management system", "education app", "online course provider", "virtual classroom platform", "education marketplace", "personalized learning startup", "adaptive learning company", "education analytics startup", "edtech for higher education", "edtech for vocational training", "edtech for competitive exams", "edtech for language learning", "edtech for skill development", "edtech for K-12", "edtech for test prep", "edtech for coding", "edtech for AI/ML", "edtech for digital marketing", "edtech for graphic design", "edtech for foreign languages", "edtech for competitive exams", "edtech for entrance exams", "edtech for academic subjects", "edtech for skill development", "edtech for vernacular learning",
]

STARTUP_KEYWORDS = [
    "edtech startup", "education startup", "ed-tech startup",
    "online education startup", "learning startup",
    "tutoring startup", "exam prep startup","skill development startup", "vernacular edtech startup", "coding bootcamp startup", "education SaaS startup","digital education platform startup", "education app startup", "online course provider startup", "virtual classroom platform startup", "education marketplace startup", "personalized learning startup", "adaptive learning startup", "education analytics startup", "edtech for higher education startup", "edtech for vocational training startup", "edtech for competitive exams startup", "edtech for language learning startup", "edtech for skill development startup", "edtech for K-12 startup", "edtech for test prep startup", "edtech for coding startup", "edtech for AI/ML startup", "edtech for digital marketing startup", "edtech for graphic design startup", "edtech for foreign languages startup", "edtech for competitive exams startup", "edtech for entrance exams startup", "edtech for academic subjects startup", "edtech for skill development startup", "edtech for vernacular learning startup",
]

# Baseline city list used only if dynamic discovery from Sulekha fails.
# Live runs replace this via `_resolve_cities()` below.
TOP_CITIES_FALLBACK = [
    "Mumbai", "Delhi", "Bengaluru", "Hyderabad", "Chennai", "Kolkata",
    "Pune", "Ahmedabad", "Jaipur", "Lucknow", "Kanpur", "Nagpur", "Indore",
    "Bhopal", "Patna", "Ranchi", "Chandigarh", "Gurgaon", "Noida",
    "Faridabad", "Ghaziabad", "Coimbatore", "Kochi", "Thiruvananthapuram",
    "Visakhapatnam", "Vijayawada", "Surat", "Vadodara", "Rajkot",
    "Bhubaneswar", "Guwahati", "Dehradun", "Allahabad", "Varanasi",
    "Agra", "Meerut", "Ludhiana", "Amritsar", "Jodhpur", "Kota",
    "Mysuru", "Mangalore", "Nashik", "Aurangabad", "Raipur", "Jamshedpur",
]


def _resolve_cities() -> list[str]:
    """Discover the live city list from Sulekha; fall back to the baseline
    if discovery fails (e.g. offline). Cached for the run."""
    try:
        import directory_fetcher as df_mod
        discovered = df_mod.discover_all_sulekha_cities()
    except Exception as exc:
        log.warning("City discovery failed (%s) — using fallback", exc)
        discovered = []
    if not discovered:
        return TOP_CITIES_FALLBACK
    # Map Sulekha slugs ("bangalore", "greaternoida") to display names
    fixups = {
        "bangalore": "Bengaluru", "greaternoida": "Greater Noida",
        "vizag": "Visakhapatnam", "trivandrum": "Thiruvananthapuram",
    }
    cities = []
    for slug in discovered:
        cities.append(fixups.get(slug, slug.replace("-", " ").title()))
    log.info("City discovery -> %d cities used for Phase 1", len(cities))
    return cities


# Resolved lazily by main() — avoids launching Playwright on import.
TOP_CITIES: list[str] = []


def _build_queries() -> dict[str, list[str]]:
    """Expand keyword templates over states + cities → thousands of queries."""
    out: dict[str, list[str]] = {
        "EdTech Companies": [],
        "Startups": [],
        "Coaching Centers": [],
    }
    locations = TOP_CITIES + INDIAN_STATES  # both, for breadth

    for kw in EDTECH_KEYWORDS:
        out["EdTech Companies"].append(f"{kw} India contact email")
        for loc in locations:
            out["EdTech Companies"].append(f"{kw} in {loc} contact email")

    for kw in STARTUP_KEYWORDS:
        out["Startups"].append(f"{kw} India contact us")
        for loc in locations:
            out["Startups"].append(f"{kw} in {loc} contact email")

    for subj in COACHING_SUBJECTS:
        out["Coaching Centers"].append(
            f"{subj} coaching center India contact email phone")
        for loc in locations:
            out["Coaching Centers"].append(
                f"{subj} coaching in {loc} contact email phone")

    return out


# Built lazily by main() once TOP_CITIES has been resolved.
CATEGORY_QUERIES: dict[str, list[str]] = {
    "EdTech Companies": [],
    "Startups": [],
    "Coaching Centers": [],
}


def is_skippable_host(url: str) -> bool:
    host = urlparse(url).netloc.lower()
    blocked = (
        "wikipedia.org", "linkedin.com", "facebook.com", "twitter.com",
        "x.com", "youtube.com", "instagram.com", "crunchbase.com",
        "tracxn.com", "indeed.com", "naukri.com", "glassdoor.com",
        "quora.com", "reddit.com", "medium.com", "blogspot.",
        "amazon.", "flipkart.com", "play.google.com", "apps.apple.com",
        "duckduckgo.com", "google.com", "bing.com",
        "yourstory.com", "inc42.com", "economictimes",
    )
    return any(b in host for b in blocked)


def _run_one_query(
    category: str,
    q: str,
    buckets: dict[str, list[Company]],
    counter: list[int],
    seen_hosts: set[str],
) -> None:
    """Run a single search query and crawl any new candidate sites."""
    buckets.setdefault(category, [])
    urls = ddg_search(q)
    polite_sleep()
    for url in urls:
        if counter[0] >= TARGET_ROWS:
            return
        if is_skippable_host(url):
            continue
        host = urlparse(url).netloc.lower().replace("www.", "")
        if host in seen_hosts:
            continue
        seen_hosts.add(host)
        try:
            c = scrape_company_site(f"https://{host}", category)
        except Exception as exc:
            log.debug("Site crawl failed for %s: %s", host, exc)
            c = None
        if c:
            buckets[category].append(c)
            counter[0] += 1
            log.info("    + [%d] %s :: %s | %s | %s",
                     counter[0], category[:8], c.name[:35],
                     c.location or "-", c.state or "-")
            if counter[0] % CHECKPOINT_EVERY == 0:
                try:
                    write_excel(buckets, OUTPUT_FILE)
                    log.info("    >>> checkpoint saved (%d rows)",
                             counter[0])
                except Exception as exc:
                    log.warning("Checkpoint write failed: %s", exc)


def _round_robin(d: dict[str, list[str]]) -> list[tuple[str, str]]:
    """Build a single (category, query) schedule that interleaves all
    categories, so every category gets attention from the first iteration.
    Example output order:
      (EdTech, q1) (Startups, q1) (Coaching, q1)
      (EdTech, q2) (Startups, q2) (Coaching, q2) ...
    Shorter category lists end naturally; the rest keep going.
    """
    iters = {k: iter(v) for k, v in d.items()}
    schedule: list[tuple[str, str]] = []
    while iters:
        done: list[str] = []
        for k, it in iters.items():
            try:
                schedule.append((k, next(it)))
            except StopIteration:
                done.append(k)
        for k in done:
            iters.pop(k, None)
    return schedule


# ---------------------------------------------------------------------------
# Excel writer
# ---------------------------------------------------------------------------

OUTPUT_COLUMNS = [
    "name", "website", "phone_numbers", "emails",
    "location", "state", "category", "source", "notes",
]


def write_excel(buckets: dict[str, list[Company]], path: str) -> None:
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        for sheet_name, rows in buckets.items():
            df = pd.DataFrame(
                [{k: v for k, v in asdict(c).items() if not k.startswith("_")}
                 for c in rows],
                columns=OUTPUT_COLUMNS,
            )
            # Excel sheet name limit = 31 chars
            df.to_excel(writer, sheet_name=sheet_name[:31], index=False)
            ws = writer.sheets[sheet_name[:31]]
            for col_cells in ws.columns:
                max_len = max((len(str(c.value)) for c in col_cells if c.value),
                              default=12)
                ws.column_dimensions[col_cells[0].column_letter].width = \
                    min(max_len + 2, 60)
    log.info("Wrote %s", path)


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def _load_existing(path: str) -> tuple[dict[str, list[Company]], set[str], int]:
    """If OUTPUT_FILE exists, load it so re-runs accumulate rather than reset."""
    import os
    buckets: dict[str, list[Company]] = {c: [] for c in CATEGORY_QUERIES}
    seen_hosts: set[str] = set()
    if not (RESUME_FROM_EXISTING and os.path.exists(path)):
        return buckets, seen_hosts, 0
    try:
        xl = pd.ExcelFile(path)
        for sheet in xl.sheet_names:
            df = pd.read_excel(xl, sheet_name=sheet).fillna("")
            cat = sheet
            for cat_key in buckets:
                if cat_key.startswith(sheet) or sheet.startswith(cat_key[:30]):
                    cat = cat_key
                    break
            for _, row in df.iterrows():
                c = Company(
                    name=str(row.get("name", "")),
                    website=str(row.get("website", "")),
                    phone_numbers=str(row.get("phone_numbers", "")),
                    emails=str(row.get("emails", "")),
                    location=str(row.get("location", "")),
                    state=str(row.get("state", "")),
                    category=str(row.get("category", cat)),
                    source=str(row.get("source", "")),
                    notes=str(row.get("notes", "")),
                )
                buckets.setdefault(cat, []).append(c)
                if c.website:
                    host = urlparse(c.website).netloc.lower().replace("www.", "")
                    if host:
                        seen_hosts.add(host)
        total = sum(len(v) for v in buckets.values())
        log.info("Resumed from %s — %d existing rows, %d known hosts",
                 path, total, len(seen_hosts))
        return buckets, seen_hosts, total
    except Exception as exc:
        log.warning("Could not resume from %s: %s", path, exc)
        return {c: [] for c in CATEGORY_QUERIES}, set(), 0


def main() -> None:
    # Resolve cities + build the search-query matrix (defers Playwright
    # launch out of module import).
    global TOP_CITIES, CATEGORY_QUERIES
    TOP_CITIES = _resolve_cities()
    CATEGORY_QUERIES = _build_queries()
    log.info("Phase 1 queries: %d total across %d categories",
             sum(len(v) for v in CATEGORY_QUERIES.values()),
             len(CATEGORY_QUERIES))

    buckets, seen_hosts, existing = _load_existing(OUTPUT_FILE)
    counter = [existing]  # mutable shared counter for checkpointing
    log.info("Target rows: %d (already have %d)", TARGET_ROWS, existing)

    # Interleave categories so all three progress in parallel from the
    # first iteration — no more "EdTech for 3 hours then Startups".
    schedule = _round_robin(CATEGORY_QUERIES)
    log.info("Round-robin schedule built: %d query slots", len(schedule))
    for i, (category, q) in enumerate(schedule, 1):
        if counter[0] >= TARGET_ROWS:
            log.info("Reached TARGET_ROWS=%d, stopping Phase 1.", TARGET_ROWS)
            break
        log.info("Q [%d/%d] %s :: %s",
                 i, len(schedule), category[:8], q[:80])
        try:
            _run_one_query(category, q, buckets, counter, seen_hosts)
        except Exception as exc:
            log.warning("Query failed (%s): %s", q, exc)
    for cat, rows in buckets.items():
        log.info("%s -> %d companies", cat, len(rows))

    # ---- Phase 2: directory listing pages ----
    if counter[0] < TARGET_ROWS:
        try:
            _run_directory_phase(buckets, counter,
                                 _collect_known_phones(buckets))
        except Exception as exc:
            log.exception("Directory phase failed: %s", exc)

    write_excel(buckets, OUTPUT_FILE)
    log.info("Final save complete (%d total rows).", counter[0])


def _collect_known_phones(buckets: dict[str, list[Company]]) -> set[str]:
    seen: set[str] = set()
    for rows in buckets.values():
        for c in rows:
            for p in str(c.phone_numbers).split(","):
                p = p.strip()
                if p:
                    seen.add(p)
    return seen


def _run_directory_phase(buckets: dict[str, list[Company]],
                         counter: list[int],
                         seen_phones: set[str]) -> None:
    """Phase 2: scrape Justdial / Sulekha / IndiaMART listing pages.

    Dedups by phone fingerprint (directory rows usually lack websites).
    """
    try:
        import directory_fetcher as df_mod
    except ImportError as exc:
        log.warning("directory_fetcher unavailable: %s", exc)
        return

    log.info("=== Phase 2: directory listing pages ===")
    # state lookup keyed by Sulekha's city slug ("bangalore", "greaternoida")
    state_lookup = dict(CITY_TO_STATE)
    state_lookup.update({
        "bangalore": "Karnataka", "greaternoida": "Uttar Pradesh",
        "vizag": "Andhra Pradesh", "trivandrum": "Kerala",
    })

    def add_row(row: dict) -> None:
        phone = (row.get("phone") or "").strip()
        first_phone = phone.split(",")[0].strip() if phone else ""
        if not first_phone or first_phone in seen_phones:
            return
        seen_phones.add(first_phone)

        cat = row.get("category") or "Coaching Centers"
        location = row.get("location") or ""
        state = (row.get("state")
                 or CITY_TO_STATE.get(location.lower(), ""))

        c = Company(
            name=row.get("name", "") or "",
            website=row.get("website", "") or "",
            phone_numbers=phone,
            emails="",
            location=location,
            state=state,
            category=cat,
            source=row.get("source", "") or "",
            notes=row.get("notes", "") or "",
        )
        buckets.setdefault(cat, []).append(c)
        counter[0] += 1
        log.info("    + [%d] %s | %s | %s (dir:%s)",
                 counter[0], c.name[:40], c.location or "-",
                 c.state or "-", c.source)
        if counter[0] % CHECKPOINT_EVERY == 0:
            try:
                write_excel(buckets, OUTPUT_FILE)
                log.info("    >>> checkpoint saved (%d rows)", counter[0])
            except Exception as exc:
                log.warning("Checkpoint write failed: %s", exc)

    for _ in df_mod.run_all_directories(
        state_lookup=state_lookup,
        max_pages_per_listing=8,
        target_rows=TARGET_ROWS,
        starting_count=counter[0],
        on_row=add_row,
    ):
        if counter[0] >= TARGET_ROWS:
            break


if __name__ == "__main__":
    main()
