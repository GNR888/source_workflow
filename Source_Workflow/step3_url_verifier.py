"""
Step 3 (revised): Verify that each Orbis-provided URL belongs to the listed company.

Replaces step3_url_finder.py. No more DDG/Google search — Orbis now exports the
website URL directly. This step verifies that the URL is actually the company's
own operating website, not a directory, aggregator, or wrong entity.

Usage:
    python step3_url_verifier.py [input_file] [output_file]

Defaults:
    input_file  = step2_send_list.xlsx
    output_file = step3_verified.xlsx
    cache       = step3_cache.json
"""

import argparse
import json
import re
import time
from pathlib import Path
from urllib.parse import urljoin, urlparse

import anthropic
import os
import pandas as pd
import requests
from bs4 import BeautifulSoup

# ── Config ────────────────────────────────────────────────────────────────────

PIPELINE_VERSION = "1.0"          # increment when prompt or logic changes
HTTP_TIMEOUT     = 12
DELAY_PER_URL    = 1.5
MAX_PAGES        = 3              # homepage + up to 2 identity pages
MAX_CHARS        = 10000
CLAUDE_MODEL     = "claude-haiku-4-5-20251001"

# Pages to look for after homepage (ordered by identity-evidence quality)
IDENTITY_PAGE_KEYWORDS = [
    "privacy", "informativa", "note-legali", "legal",
    "contatti", "contacts", "chi-siamo", "about",
    "cookie",
]

# Domains that are directories, aggregators, or social — never the company site
DIRECTORY_DOMAINS = {
    "kompass.com", "europages.com", "europages.it", "infobel.com",
    "dnb.com", "registroimprese.it", "atoka.io", "cerved.com",
    "infoimprese.it", "opencorporates.com", "crunchbase.com",
    "trustpilot.com", "glassdoor.com", "linkedin.com", "facebook.com",
    "instagram.com", "twitter.com", "x.com", "wikidata.org",
    "wikipedia.org", "ansa.it", "italyexport.com", "golden.com",
    "infocamere.it", "imprese.it", "impresaitalia.info",
    "paginegialle.it", "tuttitalia.it", "qualityiq.it",
    "businessinformationgroup.it", "coface.com",
}

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
    ),
    "Accept-Language": "it-IT,it;q=0.9,en;q=0.8",
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
}

# Regex to find Italian VAT numbers in page text
VAT_REGEX = re.compile(
    r"[Pp]\.?\s*[Ii][Vv][Aa]\.?\s*:?\s*(IT\s*)?\d[\d\s]{9,11}\d",
    re.IGNORECASE,
)

PLACEHOLDER_VALUES = {"n.a.", "na", "n/a", "-", "none", "nan", "not available", ""}


# ── Helpers ───────────────────────────────────────────────────────────────────

def is_directory_domain(url: str) -> bool:
    try:
        host = urlparse(url).netloc.lower().removeprefix("www.")
        return any(host == d or host.endswith("." + d) for d in DIRECTORY_DOMAINS)
    except Exception:
        return False


def is_placeholder(val) -> bool:
    if not isinstance(val, str):
        return True
    return val.strip().lower() in PLACEHOLDER_VALUES or not val.strip().startswith(("http", "www"))


def clean_url(url: str) -> str:
    url = url.strip()
    if url.lower().startswith("www."):
        url = "https://" + url
    elif not url.lower().startswith(("http://", "https://")):
        url = "https://" + url
    return url


_LEGAL_SUFFIX_RE_V = re.compile(
    r"\b(srl|spa|snc|sas|ss|ltd|llc|gmbh|bv|sa|ag|inc|corp|holding|group)\b",
    re.IGNORECASE,
)
_URL_MIN_SIMILARITY_V = 0.4


def _select_best_url_candidate(cell: str, company_name: str) -> str:
    """
    When Orbis provides multiple URLs in one cell (newline/semicolon separated),
    return the one whose domain best matches the company name.
    Falls back to the first candidate if no URL clears the similarity threshold.
    Returns the original cell value unchanged if it contains only one URL.
    """
    parts = re.split(r"[\n;,]+", cell.strip())
    candidates = [p.strip() for p in parts
                  if p.strip() and p.strip().lower() not in ("", "nan", "none", "n/a", "-")]
    if len(candidates) <= 1:
        return cell  # unchanged — let the existing is_placeholder / clean_url path handle it

    def _domain_core(url):
        try:
            s = re.sub(r"^https?://", "", url.lower().strip())
            s = re.sub(r"^www\.", "", s)
            host = s.split("/")[0]
            parts = host.split(".")
            core = ".".join(parts[:-1]) if len(parts) > 1 else parts[0]
            return re.sub(r"[^a-z0-9]", "", core)
        except Exception:
            return ""

    def _name_core(name):
        s = _LEGAL_SUFFIX_RE_V.sub("", name.lower())
        return re.sub(r"[^a-z0-9]", "", s)

    def _similarity(dc, nc):
        if not dc or not nc:
            return 0.0
        shorter, longer = sorted([dc, nc], key=len)
        return sum(1 for ch in shorter if ch in longer) / len(shorter)

    co_core = _name_core(company_name)
    scored = [(c, _similarity(_domain_core(c), co_core)) for c in candidates]
    best_url, best_score = max(scored, key=lambda x: x[1])

    if best_score >= _URL_MIN_SIMILARITY_V:
        return best_url
    return candidates[0]  # no clear match — keep first


def find_col(df: pd.DataFrame, *keywords) -> str | None:
    for col in df.columns:
        if any(k.lower() in str(col).lower() for k in keywords):
            return col
    return None


def extract_text(soup: BeautifulSoup) -> str:
    for tag in soup(["script", "style", "noscript"]):
        tag.decompose()
    title = soup.title.string.strip() if soup.title and soup.title.string else ""
    meta = ""
    mt = soup.find("meta", attrs={"name": re.compile(r"description", re.I)})
    if mt and mt.get("content"):
        meta = mt["content"].strip()
    lines = []
    for tag in soup.find_all(["h1", "h2", "h3", "p", "li", "span", "address", "footer"]):
        t = tag.get_text(separator=" ", strip=True)
        if t and len(t) > 10:
            lines.append(t)
    parts = []
    if title:
        parts.append(f"TITLE: {title}")
    if meta:
        parts.append(f"META: {meta}")
    parts.extend(lines)
    return "\n".join(parts)


def find_identity_subpages(base_url: str, soup: BeautifulSoup) -> list[str]:
    """Return up to 2 internal links that are likely identity pages (privacy, contacts)."""
    base_domain = urlparse(base_url).netloc
    found = []
    scored = []
    for a in soup.find_all("a", href=True):
        href = a["href"].strip()
        abs_url = urljoin(base_url, href)
        if urlparse(abs_url).netloc != base_domain:
            continue
        if "#" in href or href.lower().endswith((".pdf", ".jpg", ".png", ".zip")):
            continue
        path = urlparse(abs_url).path.lower().rstrip("/")
        link_text = a.get_text(strip=True).lower()
        combined = path + " " + link_text
        score = sum(1 for kw in IDENTITY_PAGE_KEYWORDS if kw in combined)
        if score > 0:
            scored.append((score, abs_url))
    scored.sort(reverse=True)
    seen = set()
    for _, u in scored:
        if u not in seen:
            found.append(u)
            seen.add(u)
        if len(found) >= 2:
            break
    return found


def scrape_pages(url: str) -> tuple[str, list[str]]:
    """
    Scrape homepage + up to 2 identity sub-pages.
    Returns (combined_text, pages_scraped).
    """
    texts = []
    pages_scraped = []

    try:
        resp = requests.get(url, headers=HEADERS, timeout=HTTP_TIMEOUT,
                            allow_redirects=True, verify=False)
        if resp.status_code >= 400:
            return "", []
        soup = BeautifulSoup(resp.content, "html.parser")
        texts.append(extract_text(soup))
        pages_scraped.append(url)

        # Find identity sub-pages from homepage nav
        subpages = find_identity_subpages(url, soup)
        for sp in subpages[:MAX_PAGES - 1]:
            try:
                sr = requests.get(sp, headers=HEADERS, timeout=HTTP_TIMEOUT,
                                  allow_redirects=True, verify=False)
                if sr.status_code < 400:
                    ssoup = BeautifulSoup(sr.content, "html.parser")
                    texts.append(f"\n\n--- [{sp}] ---\n" + extract_text(ssoup))
                    pages_scraped.append(sp)
            except Exception:
                pass
            time.sleep(0.5)
    except Exception:
        return "", []

    combined = "\n".join(texts)[:MAX_CHARS]
    return combined, pages_scraped


# ── Regex pre-checks (fast, no LLM) ──────────────────────────────────────────

def regex_identity_checks(text: str, company_name: str, vat: str, city: str) -> dict:
    """
    Run fast regex-based identity checks before calling Claude.
    Returns partial results dict.
    """
    result = {
        "vat_match": None,
        "vat_evidence": None,
        "name_match": None,
        "city_match": None,
    }

    # VAT check
    if vat and str(vat).strip().lower() not in PLACEHOLDER_VALUES:
        # Normalise: remove spaces and "IT" prefix
        vat_digits = re.sub(r"[^0-9]", "", str(vat))[-11:]
        vat_hits = VAT_REGEX.findall(text)
        for hit in vat_hits:
            hit_digits = re.sub(r"[^0-9]", "", hit)[-11:]
            if vat_digits and hit_digits == vat_digits:
                result["vat_match"] = True
                result["vat_evidence"] = f"Found VAT digits {vat_digits} on page"
                break
        if result["vat_match"] is None and vat_hits:
            result["vat_match"] = False  # VAT found but doesn't match

    # Company name check (fuzzy)
    if company_name:
        # Strip legal suffixes for matching
        clean = re.sub(
            r"\b(s\.?r\.?l\.?|s\.?p\.?a\.?|s\.?n\.?c\.?|s\.?a\.?s\.?|ltd\.?|gmbh\.?)\b",
            "", company_name, flags=re.IGNORECASE
        ).strip()
        # Check if 2+ consecutive words of the name appear in the text
        words = [w for w in clean.split() if len(w) > 3]
        if len(words) >= 2:
            pattern = re.compile(
                r"\b" + re.escape(words[0]) + r"\b.{0,60}\b" + re.escape(words[-1]) + r"\b",
                re.IGNORECASE
            )
            if pattern.search(text):
                result["name_match"] = True

    # City check
    if city and str(city).strip().lower() not in PLACEHOLDER_VALUES:
        city_clean = str(city).strip()
        if re.search(r"\b" + re.escape(city_clean) + r"\b", text, re.IGNORECASE):
            result["city_match"] = True

    return result


# ── Claude verification ───────────────────────────────────────────────────────

VERIFY_PROMPT = """You are verifying whether a URL belongs to a specific Italian legal entity.

COMPANY DATA FROM ORBIS:
- Legal name: {company_name}
- VAT number: {vat_number}
- City: {city}
- Address: {address}
- NACE / sector description: {nace_label}

SCRAPED PAGE CONTENT (from {url} and associated identity pages):
{page_content}

TASK:
Determine whether this website belongs to the company listed above.
For each identity signal found, quote the EXACT text from the page.
Do not paraphrase. Do not infer. If a signal is not present, return null.

Return ONLY valid JSON with exactly these keys:

{{
  "is_company_website": true,
  "confidence": 0.0,
  "vat_match": null,
  "vat_evidence": null,
  "name_match": null,
  "name_evidence": null,
  "city_match": null,
  "city_evidence": null,
  "mismatch_flags": [],
  "page_type": "company_website",
  "verification_notes": ""
}}

Rules:
- Set is_company_website to false if the page is a directory, aggregator, trade fair
  listing, social profile, or marketplace (e.g. Kompass, Atoka, LinkedIn, Europages,
  Cerved, Registroimprese, Infocamere portals).
- Set confidence below 0.5 if content is too thin to verify (fewer than 200 words,
  or mostly navigation and boilerplate).
- Do NOT set is_company_website to true based on sector consistency alone.
  At least one of vat_match, name_match, or city_match must be true with quoted evidence.
- page_type must be one of: company_website | directory | social_profile |
  marketplace | article | unknown
"""


def call_claude_verify(client, url, company_name, vat, city, address, nace_label,
                       page_content) -> dict:
    prompt = VERIFY_PROMPT.format(
        company_name=company_name or "Unknown",
        vat_number=vat or "N/A",
        city=city or "N/A",
        address=address or "N/A",
        nace_label=nace_label or "N/A",
        url=url,
        page_content=page_content[:8000],
    )
    msg = client.messages.create(
        model=CLAUDE_MODEL,
        max_tokens=600,
        messages=[{"role": "user", "content": prompt}],
    )
    raw = msg.content[0].text.strip()
    m = re.search(r"\{.*\}", raw, re.DOTALL)
    if m:
        return json.loads(m.group())
    raise ValueError(f"Could not parse JSON: {raw[:300]}")


# ── Cache ─────────────────────────────────────────────────────────────────────

CACHE_FILE = "step3_cache.json"
LOW_CONFIDENCE_THRESHOLD = 0.7   # re-verify entries below this on next run


def cache_key(url: str) -> str:
    return f"{url}__v{PIPELINE_VERSION}"


def load_cache(path: str) -> dict:
    if Path(path).exists():
        with open(path, "r", encoding="utf-8") as f:
            return json.load(f)
    return {}


def save_cache(cache: dict, path: str) -> None:
    with open(path, "w", encoding="utf-8") as f:
        json.dump(cache, f, ensure_ascii=False, indent=2)


def should_use_cache(entry: dict) -> bool:
    """Don't reuse low-confidence entries unless human-approved."""
    if entry.get("human_approved"):
        return True
    return float(entry.get("confidence", 0)) >= LOW_CONFIDENCE_THRESHOLD


# ── Main ──────────────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(description="Step 3: Verify Orbis-provided URLs.")
    parser.add_argument("input_file",  nargs="?", default="step2_send_list.xlsx")
    parser.add_argument("output_file", nargs="?", default="step3_verified.xlsx")
    parser.add_argument("--limit",     type=int, default=None)
    args = parser.parse_args()

    import urllib3
    urllib3.disable_warnings()

    api_key = os.environ.get("ANTHROPIC_API_KEY")
    if not api_key:
        raise EnvironmentError("ANTHROPIC_API_KEY is not set.")
    client = anthropic.Anthropic(api_key=api_key)

    # Load
    try:
        df = pd.read_excel(args.input_file, engine="calamine")
    except Exception:
        df = pd.read_excel(args.input_file, engine="openpyxl")

    if args.limit:
        df = df.head(args.limit).copy()

    total = len(df)
    print(f"Loaded {total} companies from {args.input_file}\n")

    # Detect columns
    col_name    = find_col(df, "company name", "name", "ragione")
    col_url     = find_col(df, "website", "web", "url", "homepage", "sito")
    col_vat     = find_col(df, "vat number", "vat", "partita iva", "fiscal", "p.iva")
    col_city    = find_col(df, "city", "città", "comune", "town", "municipality")
    col_address = find_col(df, "address", "indirizzo", "street", "via")
    col_nace    = find_col(df, "nace_label", "nace", "ateco")

    print(f"Columns: name={col_name}, url={col_url}, vat={col_vat}, "
          f"city={col_city}, address={col_address}, nace={col_nace}\n")

    cache = load_cache(CACHE_FILE)

    # Output columns
    out_cols = [
        "website_url", "url_verified", "url_confidence",
        "vat_match", "name_match", "city_match",
        "identity_evidence", "mismatch_flags", "page_type",
        "url_verification_notes", "pages_scraped",
    ]
    for c in out_cols:
        if c not in df.columns:
            df[c] = None

    n_verified = 0
    n_unverified = 0
    n_no_url = 0
    n_directory = 0
    n_cached = 0

    for i, (idx, row) in enumerate(df.iterrows()):
        company = str(row.get(col_name) or "Unknown").strip()
        _raw_url = str(row.get(col_url) or "") if col_url else ""
        raw_url = _select_best_url_candidate(_raw_url, company) if _raw_url else ""
        vat     = str(row.get(col_vat)     or "") if col_vat     else ""
        city    = str(row.get(col_city)    or "") if col_city    else ""
        address = str(row.get(col_address) or "") if col_address else ""
        nace_lbl= str(row.get(col_nace)    or "") if col_nace    else ""

        print(f"[{i+1:>3}/{total}] {company[:55]}", end="  ")

        # No URL provided
        if is_placeholder(raw_url):
            df.at[idx, "website_url"]            = None
            df.at[idx, "url_verified"]            = False
            df.at[idx, "url_confidence"]          = 0.0
            df.at[idx, "url_verification_notes"]  = "No URL in Orbis export"
            df.at[idx, "page_type"]               = "no_url"
            print("✗ no URL in Orbis")
            n_no_url += 1
            continue

        url = clean_url(raw_url)
        df.at[idx, "website_url"] = url

        # Quick domain check — skip Claude for obvious directories
        if is_directory_domain(url):
            df.at[idx, "url_verified"]           = False
            df.at[idx, "url_confidence"]          = 0.0
            df.at[idx, "page_type"]               = "directory"
            df.at[idx, "url_verification_notes"]  = f"URL is a known directory domain"
            print(f"✗ directory domain → {url[:50]}")
            n_directory += 1
            continue

        # Cache lookup
        ck = cache_key(url)
        if ck in cache and should_use_cache(cache[ck]):
            res = cache[ck]
            print(f"✓ cached (conf={res.get('confidence', 0):.2f}) → {url[:45]}")
            n_cached += 1
        else:
            # Scrape
            page_text, pages = scrape_pages(url)
            time.sleep(DELAY_PER_URL)

            if not page_text.strip():
                res = {
                    "is_company_website": False,
                    "confidence": 0.0,
                    "vat_match": None,
                    "vat_evidence": None,
                    "name_match": None,
                    "name_evidence": None,
                    "city_match": None,
                    "city_evidence": None,
                    "mismatch_flags": ["Page returned no content"],
                    "page_type": "unknown",
                    "verification_notes": "Scrape returned no content — site may be down or JS-rendered",
                    "pages_scraped": [],
                    "pipeline_version": PIPELINE_VERSION,
                }
            else:
                # Fast regex checks first
                regex_res = regex_identity_checks(page_text, company, vat, city)

                # If VAT matches exactly, no need for Claude
                if regex_res.get("vat_match") is True:
                    res = {
                        "is_company_website": True,
                        "confidence": 0.95,
                        "vat_match": True,
                        "vat_evidence": regex_res["vat_evidence"],
                        "name_match": regex_res.get("name_match"),
                        "name_evidence": None,
                        "city_match": regex_res.get("city_match"),
                        "city_evidence": None,
                        "mismatch_flags": [],
                        "page_type": "company_website",
                        "verification_notes": "VAT number matched via regex — high confidence",
                        "pages_scraped": pages,
                        "pipeline_version": PIPELINE_VERSION,
                    }
                else:
                    # Claude for remaining cases
                    try:
                        claude_res = call_claude_verify(
                            client, url, company, vat, city, address, nace_lbl, page_text
                        )
                        # Merge regex findings (regex VAT check is more reliable than Claude's)
                        if regex_res.get("vat_match") is False:
                            claude_res["vat_match"] = False
                            if claude_res.get("vat_match") is True:
                                # Regex found a VAT but it didn't match — downgrade confidence
                                claude_res["confidence"] = min(claude_res.get("confidence", 0.5), 0.4)
                                claude_res["mismatch_flags"] = claude_res.get("mismatch_flags", []) + [
                                    "VAT number found on page does not match Orbis record"
                                ]
                        res = {**claude_res, "pages_scraped": pages, "pipeline_version": PIPELINE_VERSION}
                    except Exception as e:
                        res = {
                            "is_company_website": False,
                            "confidence": 0.0,
                            "mismatch_flags": [f"Claude error: {e}"],
                            "page_type": "unknown",
                            "verification_notes": "Claude classification failed",
                            "pages_scraped": pages,
                            "pipeline_version": PIPELINE_VERSION,
                        }

            cache[ck] = res
            save_cache(cache, CACHE_FILE)
            conf = res.get("confidence", 0)
            verified = res.get("is_company_website", False)
            print(f"{'✓' if verified else '✗'} verified={verified}, conf={conf:.2f} → {url[:40]}")

        # Write back
        res = cache[ck] if ck in cache else res
        verified = res.get("is_company_website", False)
        conf     = float(res.get("confidence", 0))

        df.at[idx, "url_verified"]           = bool(verified)
        df.at[idx, "url_confidence"]         = conf
        df.at[idx, "vat_match"]              = res.get("vat_match")
        df.at[idx, "name_match"]             = res.get("name_match")
        df.at[idx, "city_match"]             = res.get("city_match")
        df.at[idx, "identity_evidence"]      = json.dumps(
            [x for x in [res.get("vat_evidence"), res.get("name_evidence"),
                          res.get("city_evidence")] if x],
            ensure_ascii=False
        )
        df.at[idx, "mismatch_flags"]         = json.dumps(res.get("mismatch_flags", []), ensure_ascii=False)
        df.at[idx, "page_type"]              = res.get("page_type", "unknown")
        df.at[idx, "url_verification_notes"] = res.get("verification_notes", "")
        df.at[idx, "pages_scraped"]          = "; ".join(res.get("pages_scraped", []))

        if verified:
            n_verified += 1
        else:
            n_unverified += 1

    df.to_excel(args.output_file, index=False, engine="openpyxl")

    print()
    print("=" * 62)
    print("STEP 3 SUMMARY")
    print("=" * 62)
    print(f"  Total companies          : {total:>5,}")
    print(f"  No URL in Orbis          : {n_no_url:>5,}")
    print(f"  Skipped (directory URL)  : {n_directory:>5,}")
    print(f"  Loaded from cache        : {n_cached:>5,}")
    print(f"  URL verified             : {n_verified:>5,}")
    print(f"  URL unverified           : {n_unverified:>5,}")
    print(f"  Output                   : {args.output_file}")
    print("=" * 62)


if __name__ == "__main__":
    main()
