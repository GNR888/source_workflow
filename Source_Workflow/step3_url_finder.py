"""
Step 3: Find a website URL for each high-scoring company.

Usage:
    python step3_url_finder.py [input_file] [output_file] [--limit N] [--skip-validation]

Defaults:
    input_file  = step2_send_list.xlsx
    output_file = step3_with_urls.xlsx
    failures    = step3_url_failures.txt
    --limit     = all companies
"""

import argparse
import random
import re
import sys
import threading
import time
import warnings
from concurrent.futures import ThreadPoolExecutor, as_completed
from urllib.parse import urlparse

import pandas as pd
import requests

warnings.filterwarnings("ignore", category=requests.packages.urllib3.exceptions.InsecureRequestWarning,
                        module="urllib3")

# ── Configuration ─────────────────────────────────────────────────────────────

# Base delay between Google/DDG queries (seconds). Randomised ±50%.
SEARCH_DELAY = 0.5

# How long to back off when rate-limited.
BACKOFF_DELAY = 10.0

# Maximum retries before marking a company as not found.
MAX_RETRIES = 2

# Maximum parallel workers for URL search (cap to avoid DDG rate-limiting).
MAX_WORKERS = 5

# HTTP timeout for HEAD and GET validation requests.
HTTP_TIMEOUT = 10

# Domains to filter out from search results (directories, social, aggregators).
BLACKLIST_DOMAINS = {
    "youtube.com",
    "tiktok.com",
    "kompass.com",
    "europages.com",
    "europages.it",
    "europages.co.uk",
    "infobel.com",
    "dnb.com",
    "dnbcredit.com",
    "registroimprese.it",
    "atoka.io",
    "cerved.com",
    "infoimprese.it",
    "italyexport.com",
    "opencorporates.com",
    "golden.com",
    "crunchbase.com",
    "trustpilot.com",
    "glassdoor.com",
    "indeed.com",
    "orbis.bvdinfo.com",
    "bvdinfo.com",
    "ansa.it",
    "wikidata.org",
    "wikipedia.org",
}

# Rotating user-agents to reduce the chance of being blocked.
USER_AGENTS = [
    "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36",
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/123.0.0.0 Safari/537.36",
    "Mozilla/5.0 (Macintosh; Intel Mac OS X 13_4) AppleWebKit/605.1.15 "
    "(KHTML, like Gecko) Version/16.5 Safari/605.1.15",
    "Mozilla/5.0 (X11; Linux x86_64; rv:124.0) Gecko/20100101 Firefox/124.0",
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64; rv:125.0) Gecko/20100101 Firefox/125.0",
]


# ── Helpers ───────────────────────────────────────────────────────────────────

def random_delay(base: float = SEARCH_DELAY) -> None:
    """Sleep for base ± 50% seconds to vary request timing."""
    time.sleep(base * (0.5 + random.random()))


def get_headers() -> dict:
    return {
        "User-Agent": random.choice(USER_AGENTS),
        "Accept-Language": "it-IT,it;q=0.9,en;q=0.8",
        "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    }


def is_blacklisted(url: str) -> bool:
    """Return True if the URL's domain is on the blacklist."""
    try:
        host = urlparse(url).netloc.lower()
        # Strip www. prefix
        host = host.removeprefix("www.")
        return any(host == bd or host.endswith("." + bd) for bd in BLACKLIST_DOMAINS)
    except Exception:
        return True


def is_placeholder(url) -> bool:
    """Return True if the URL looks like an Orbis placeholder or missing value."""
    if not isinstance(url, str):
        return True
    url = url.strip().lower()
    if not url or url in ("n.a.", "na", "n/a", "-", "none", "nan", "not available"):
        return True
    if not url.startswith(("http://", "https://", "www.")):
        return True
    return False


def validate_url(url: str) -> bool:
    """
    Make a HEAD request to the URL; return True if we get any HTTP response
    (2xx, 3xx, even 4xx). Return False on connection errors or timeouts.
    """
    if not url.startswith(("http://", "https://")):
        url = "https://" + url
    try:
        resp = requests.head(
            url,
            timeout=HTTP_TIMEOUT,
            allow_redirects=True,
            headers=get_headers(),
            verify=False,
        )
        # Accept any response that reached a server (even 403/404 means the domain is alive)
        return resp.status_code < 500
    except requests.exceptions.SSLError:
        # Try plain HTTP fallback
        try:
            http_url = url.replace("https://", "http://", 1)
            resp = requests.head(http_url, timeout=HTTP_TIMEOUT,
                                 allow_redirects=True, headers=get_headers(), verify=False)
            return resp.status_code < 500
        except Exception:
            return False
    except Exception:
        return False


def pick_best_url(candidates: list[str], prefer_it: bool = True) -> str | None:
    """
    From a list of candidate URLs, return the best non-blacklisted one.
    Prefers .it domains when prefer_it=True.
    """
    if not candidates:
        return None

    def domain_of(u):
        try:
            return urlparse(u).netloc.lower().removeprefix("www.")
        except Exception:
            return ""

    clean = [u for u in candidates if u and not is_blacklisted(u)]
    if not clean:
        return None

    if prefer_it:
        it_only = [u for u in clean if domain_of(u).endswith(".it")]
        if it_only:
            return it_only[0]

    return clean[0]


# ── Search backends ───────────────────────────────────────────────────────────

def search_duckduckgo(query: str, max_results: int = 10) -> list[str]:
    """Search via DuckDuckGo. Returns list of result URLs."""
    try:
        from ddgs import DDGS
        results = DDGS(headers=get_headers()).text(query, max_results=max_results)
        return [r["href"] for r in results if "href" in r]
    except Exception:
        return []


def search_google(query: str, num_results: int = 10) -> list[str]:
    """Search via googlesearch-python. Returns list of result URLs."""
    try:
        from googlesearch import search
        return list(search(query, num_results=num_results, lang="it",
                           advanced=False, sleep_interval=0))
    except Exception:
        return []


def find_url_for_company(
    company_name: str,
    orbis_url: str | None,
    skip_validation: bool,
    verbose: bool = False,
) -> tuple[str, str]:
    """
    Return (url, source) where source is one of:
        "orbis_validated"  — Orbis URL passed HEAD check
        "orbis_trusted"    — Orbis URL accepted without validation (--skip-validation)
        "google_found"     — found via search
        "not_found"        — all attempts failed

    Search strategy:
        1. Validate Orbis URL if present.
        2. DuckDuckGo: "{name}" site:.it
        3. DuckDuckGo: "{name}" (no site filter)
        4. Google:     "{name}" site:.it
        5. Google:     "{name}" (no site filter)
    """

    # ── Step 1: Validate existing Orbis URL ──────────────────────────────────
    if not is_placeholder(orbis_url):
        url = orbis_url.strip()
        if not url.startswith(("http://", "https://")):
            url = "https://" + url
        if skip_validation:
            return url, "orbis_trusted"
        if validate_url(url):
            return url, "orbis_validated"
        # Orbis URL is dead — fall through to search

    # ── Step 2–5: Search ─────────────────────────────────────────────────────
    # Strip legal suffixes for a cleaner search query
    clean_name = re.sub(
        r"\b(s\.?r\.?l\.?|s\.?p\.?a\.?|s\.?n\.?c\.?|s\.?a\.?s\.?|s\.?s\.?|"
        r"ltd\.?|llc\.?|gmbh\.?|&\s*c\.?)\b",
        "", company_name, flags=re.IGNORECASE
    ).strip().strip(".")

    queries_it  = [f'"{clean_name}" site:.it', f'"{company_name}" site:.it']
    queries_any = [f'"{clean_name}"',           f'"{company_name}"']

    for backend_name, search_fn in [("DDG", search_duckduckgo), ("Google", search_google)]:
        source_label = "ddg_found" if backend_name == "DDG" else "google_found"
        # Try .it filter first, then open
        for queries, prefer_it in [(queries_it, True), (queries_any, False)]:
            for query in queries:
                for attempt in range(1, MAX_RETRIES + 1):
                    if verbose:
                        print(f"      [{backend_name}] attempt {attempt}: {query}")
                    results = search_fn(query)
                    if results:
                        best = pick_best_url(results, prefer_it=prefer_it)
                        if best:
                            return best, source_label
                        # Results but all blacklisted — try next query
                        break
                    # Empty results may mean rate limit — back off then retry
                    if attempt < MAX_RETRIES:
                        if verbose:
                            print(f"      Rate-limited or empty. Waiting {BACKOFF_DELAY}s …")
                        time.sleep(BACKOFF_DELAY)
                    random_delay()
                random_delay()

    return "not_found", "not_found"


# ── Column detection ──────────────────────────────────────────────────────────

def find_column(df: pd.DataFrame, *keywords: str) -> str | None:
    for col in df.columns:
        col_lower = str(col).lower()
        if any(kw.lower() in col_lower for kw in keywords):
            return col
    return None


# ── Main ──────────────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(description="Step 3: Find website URLs for scored companies.")
    parser.add_argument("input_file",     nargs="?", default="step2_send_list.xlsx")
    parser.add_argument("output_file",    nargs="?", default="step3_with_urls.xlsx")
    parser.add_argument("failures_file",  nargs="?", default="step3_url_failures.txt")
    parser.add_argument("--limit",        type=int,  default=None,
                        help="Only process the top N companies (useful for testing)")
    parser.add_argument("--skip-validation", action="store_true",
                        help="Trust Orbis URLs without making a HEAD request")
    parser.add_argument("--verbose",      action="store_true",
                        help="Print per-query details")
    args = parser.parse_args()

    # ── Load ─────────────────────────────────────────────────────────────────
    print(f"Loading {args.input_file} …")
    try:
        df = pd.read_excel(args.input_file, engine="calamine")
    except Exception:
        df = pd.read_excel(args.input_file, engine="openpyxl")

    if args.limit:
        df = df.head(args.limit).copy()
        print(f"  Limiting to top {args.limit} companies.")

    total = len(df)
    print(f"  {total} companies to process.\n")

    col_name    = find_column(df, "company name", "name", "ragione")
    col_website = find_column(df, "website", "web", "url", "homepage", "sito")
    col_city    = find_column(df, "city", "città", "comune", "town", "municipality",
                               "province", "region", "registered")

    if col_name is None:
        raise RuntimeError("Cannot detect company name column. Aborting.")

    print(f"  Name column    : {col_name}")
    print(f"  Website column : {col_website or '(none — will search for all)'}")
    print(f"  City column    : {col_city or '(none)'}\n")

    # ── Process (parallel) ────────────────────────────────────────────────────
    results_map  = {}   # pos → (url_str, source)
    failures     = []

    n_orbis      = 0
    n_search     = 0
    n_not_found  = 0

    print_lock = threading.Lock()

    def process_one(task):
        pos, company, orbis_url = task
        url, source = find_url_for_company(
            company_name=company,
            orbis_url=orbis_url,
            skip_validation=args.skip_validation,
            verbose=args.verbose,
        )
        url_str = url if source != "not_found" else "not found"
        with print_lock:
            if source in ("orbis_validated", "orbis_trusted"):
                print(f"[{pos:>3}/{total}] {company[:55]}  ✓ orbis  → {url[:55]}")
            elif source in ("ddg_found", "google_found"):
                print(f"[{pos:>3}/{total}] {company[:55]}  ✓ search ({source}) → {url[:45]}")
            else:
                print(f"[{pos:>3}/{total}] {company[:55]}  ✗ not found")
        return pos, company, url_str, source

    tasks = [
        (df.index.get_loc(idx) + 1, str(row[col_name]).strip(),
         row[col_website] if col_website else None)
        for idx, row in df.iterrows()
    ]

    with ThreadPoolExecutor(max_workers=MAX_WORKERS) as executor:
        futures = {executor.submit(process_one, t): t for t in tasks}
        for future in as_completed(futures):
            pos, company, url_str, source = future.result()
            results_map[pos] = (url_str, source)
            if source in ("orbis_validated", "orbis_trusted"):
                n_orbis += 1
            elif source in ("ddg_found", "google_found"):
                n_search += 1
            else:
                n_not_found += 1
                failures.append(company)

    # Reassemble in original order
    urls_found = [results_map[i + 1][0] for i in range(total)]
    sources    = [results_map[i + 1][1] for i in range(total)]

    # ── Attach columns ────────────────────────────────────────────────────────
    df["website_found"] = urls_found
    df["url_source"]    = sources

    # ── Save outputs ──────────────────────────────────────────────────────────
    print(f"\nSaving {args.output_file} …")
    df.to_excel(args.output_file, index=False, engine="openpyxl")

    print(f"Saving {args.failures_file} ({len(failures)} failures) …")
    with open(args.failures_file, "w", encoding="utf-8") as f:
        f.write("\n".join(failures))

    # ── Summary ───────────────────────────────────────────────────────────────
    print()
    print("=" * 60)
    print("STEP 3 SUMMARY")
    print("=" * 60)
    print(f"  Companies processed    : {total:>5,}")
    print(f"  URLs from Orbis        : {n_orbis:>5,}")
    print(f"  URLs found via search  : {n_search:>5,}  (DDG + Google)")
    print(f"  Not found              : {n_not_found:>5,}")
    print("=" * 60)
    if failures:
        print(f"\n  Failures written to: {args.failures_file}")
    print(f"  Output: {args.output_file}\n")


if __name__ == "__main__":
    main()
