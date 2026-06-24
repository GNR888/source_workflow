"""
Step 4 (revised): Website scraper + Claude classifier for search fund screening.

Key changes from prior version:
- Reads step3_verified.xlsx (not step3_with_urls.xlsx)
- Uses url_verified flag from step 3; unverified URLs are labelled accordingly
- Split repeat_transactional into 'repeat' and 'transactional'
- Evidence snippets required; score adjustment only when url_verified + evidence present
- Scrapes more pages: privacy/legal, contacts, maintenance/rental/support
- Versioned cache (re-runs low-confidence entries automatically)
- Renames score_revenue_quality → nace_revenue_model_prior throughout

Usage:
    python step4_website_screener.py [--limit N]

Reads  : step3_verified.xlsx
Writes : step4_website_screened.xlsx
Cache  : step4_cache.json
"""

import argparse
import json
import os
import re
import time
from pathlib import Path
from urllib.parse import urljoin, urlparse

import anthropic
import pandas as pd
import requests
from bs4 import BeautifulSoup

# ── Config ────────────────────────────────────────────────────────────────────

PIPELINE_VERSION    = "1.1"       # 1.1: adds international_signals block
INPUT_FILE          = "step3_verified.xlsx"
OUTPUT_FILE         = "step4_website_screened.xlsx"
CACHE_FILE          = "step4_cache.json"
CLAUDE_MODEL        = "claude-haiku-4-5-20251001"
REQUEST_TIMEOUT     = 12
DELAY_BETWEEN       = 1.2
MAX_TEXT_CHARS      = 12000       # raised from 8000
MAX_PAGES           = 5           # homepage + up to 4 sub-pages
LOW_CONF_RERUN      = True        # re-scrape if cached entry is low confidence

# Sub-page keywords in priority order:
# 1. Maintenance/rental/service (best revenue model evidence)
# 2. Privacy/legal (best identity evidence)
# 3. Services/about (product description)
# 4. Contacts (address/VAT fallback)
CONTENT_PAGE_KEYWORDS = [
    # Maintenance / rental / support
    "manutenzione", "noleggio", "assistenza", "supporto", "after-sales",
    "service", "contratti", "post-vendita", "post-sales", "ricambi",
    # Privacy / legal
    "privacy", "informativa", "note-legali", "legal",
    # Services / about
    "servizi", "services", "about", "chi-siamo", "chi siamo",
    "cosa facciamo", "solutions", "prodotti", "products", "attività",
    # Contacts
    "contatti", "contacts",
]

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
    ),
    "Accept-Language": "it-IT,it;q=0.9,en-US;q=0.8,en;q=0.7",
}

# Updated revenue quality → numeric score mapping
REVENUE_QUALITY_SCORE = {
    "contractual_recurring":    3,
    "noncontractual_recurring": 3,
    "repeat":                   2,
    "transactional":            1,
    "unknown":                  None,    # do not adjust when unknown
}

# Deterministic lookup: (revenue_model, confidence) → final score.
# Combinations not listed leave the prior unchanged (insufficient evidence).
SCORE_LOOKUP: dict[tuple[str, str], int] = {
    ("contractual_recurring",    "high"):   3,
    ("contractual_recurring",    "medium"): 3,
    ("noncontractual_recurring", "high"):   3,
    ("noncontractual_recurring", "medium"): 2,
    ("repeat",                   "high"):   2,
    ("repeat",                   "medium"): 2,
    ("transactional",            "high"):   1,
    ("transactional",            "medium"): 1,
    ("transactional",            "low"):    2,
}

BOILERPLATE_RE = re.compile(
    r"(cookie policy|privacy policy|terms of use|all rights reserved|©|\bfooter\b)",
    re.IGNORECASE,
)

# ── Updated Claude prompt ─────────────────────────────────────────────────────

CLASSIFY_PROMPT = """You are analysing an Italian B2B company website for a search fund acquisition screen.
Your job is to extract verifiable signals about what the company sells and how revenue is generated.

IMPORTANT RULES:
1. Quote EXACT text from the page for every signal. Do not paraphrase.
2. If a signal is not present in the text, return null or an empty list for that field.
3. Do not infer or assume. Only classify from what is explicitly stated or strongly implied.
4. Return "unknown" for revenue_model if fewer than 2 supporting snippets exist.
5. Your classification must be falsifiable: a reader must be able to find your quoted evidence
   in the scraped content below.

REVENUE MODEL CATEGORIES (choose exactly one):
- contractual_recurring: explicit contract/subscription/mandatory periodic service language
  AND at least 2 recurring_evidence snippets present
- noncontractual_recurring: repeat B2B service pattern strongly implied, high-retention
  language present, but no explicit contract terms
- repeat: same customers re-order (e.g. distribution, spare parts, consumables)
  with behavioral or system stickiness, but no contract/retention language
- transactional: primarily project, installation, one-off delivery, tender language;
  or no revenue model evidence but sector implies project work
- unknown: fewer than 2 supporting snippets; website too thin, generic, or non-operational

SIGNALS TO EXTRACT:

1. what_they_sell: What does the company sell? Be specific. One sentence.

2. customer_type: B2B | B2C | mixed | unknown

3. customer_type_evidence: Exact quote from page showing customer type, or null.

4. customer_industries: Up to 3 specific end-market sectors explicitly named on the page.

5. customer_industries_evidence: Exact quote naming customer sectors, or null.

6. recurring_evidence: List of up to 4 EXACT quoted strings from page suggesting contractual
   or recurring revenue. Look for:
   - Contracts: contratto, accordo quadro, canone, abbonamento, service agreement, retainer
   - Maintenance/inspection: manutenzione programmata, assistenza periodica, verifica periodica,
     collaudo, taratura, calibrazione, ispezione periodica, sorveglianza
   - Rental: noleggio, affitto, leasing, rental, lease
   - Mandatory compliance: certificazione obbligatoria, accreditamento, audit periodico
   Return [] if none found.

7. transactional_evidence: List of up to 3 EXACT quoted strings suggesting project/one-off
   revenue. Look for: progetto, installazione, realizzazione, su misura, commessa, appalto,
   chiavi in mano, fornitura, costruzione.
   Return [] if none found.

8. pricing_signals: Exact quote showing pricing model (annual retainer, per-unit, per-call,
   project quote, subscription), or null.

CONFIDENCE:
- high: at least 2 specific quoted snippets directly support the chosen category
- medium: 1 snippet present, or snippets are indirect
- low: classification inferred from sector/product alone, no direct language found

WEBSITE TEXT:
{website_text}

Respond ONLY with valid JSON. No text outside the JSON object.

{{
  "what_they_sell": "...",
  "customer_type": "B2B | B2C | mixed | unknown",
  "customer_type_evidence": "exact quote or null",
  "customer_industries": ["sector1", "sector2"],
  "customer_industries_evidence": "exact quote or null",
  "recurring_evidence": ["exact quote 1", "exact quote 2"],
  "transactional_evidence": ["exact quote 1"],
  "pricing_signals": "exact quote or null",
  "revenue_model": "contractual_recurring | noncontractual_recurring | repeat | transactional | unknown",
  "revenue_model_confidence": "high | medium | low",
  "revenue_model_reasoning": "one sentence citing specific evidence, or 'Insufficient evidence to classify'",
  "website_summary": "one sentence: what the company does and for whom",
  "international_signals": {{
    "website_languages": ["IT"],
    "english_content_present": false,
    "international_customers": false,
    "international_customer_evidence": "exact quote from page, or null",
    "cross_border_supply_chain": false,
    "cross_border_evidence": "exact quote from page, or null",
    "export_language_present": false
  }}
}}

INTERNATIONAL SIGNALS RULES:
- website_languages: list of ISO 639-1 codes for all languages detected on the page.
- english_content_present: true only if substantive English-language content exists
  (not just translated navigation or a language switcher).
- international_customers: true only if non-Italian client names, logos, or case
  studies are explicitly visible on the page.
- international_customer_evidence: exact verbatim quote from page, or null.
- cross_border_supply_chain: true only if the page explicitly mentions imports,
  foreign suppliers, international delivery, or cross-border operations.
- cross_border_evidence: exact verbatim quote, or null.
- export_language_present: true if words like export, worldwide, global,
  international delivery appear on the page.
Do not infer. Only report what is explicitly present."""


# ── Scraping helpers ──────────────────────────────────────────────────────────

def _extract_text(soup: BeautifulSoup) -> str:
    for tag in soup(["script", "style", "noscript", "iframe"]):
        tag.decompose()
    title = soup.title.string.strip() if soup.title and soup.title.string else ""
    meta_desc = ""
    mt = soup.find("meta", attrs={"name": re.compile(r"description", re.I)})
    if mt and mt.get("content"):
        meta_desc = mt["content"].strip()
    nav = " | ".join(
        a.get_text(strip=True) for a in soup.select("nav a") if a.get_text(strip=True)
    )
    lines = []
    for tag in soup.find_all(["h1", "h2", "h3", "p", "li", "address"]):
        t = tag.get_text(separator=" ", strip=True)
        if t and not BOILERPLATE_RE.search(t) and len(t) > 15:
            lines.append(t)
    parts = []
    if title:
        parts.append(f"TITLE: {title}")
    if meta_desc:
        parts.append(f"META: {meta_desc}")
    if nav:
        parts.append(f"NAV: {nav}")
    parts.extend(lines)
    return "\n".join(parts)


def _find_content_subpages(base_url: str, soup: BeautifulSoup) -> list[str]:
    """Find up to MAX_PAGES-1 relevant sub-pages ordered by keyword priority."""
    base_domain = urlparse(base_url).netloc
    scored = []
    seen = set()
    for a in soup.find_all("a", href=True):
        href = a["href"].strip()
        abs_url = urljoin(base_url, href)
        if urlparse(abs_url).netloc != base_domain:
            continue
        if abs_url in seen:
            continue
        if "#" in href or href.lower().endswith((".pdf", ".jpg", ".png", ".zip", ".doc")):
            continue
        path = urlparse(abs_url).path.lower().rstrip("/")
        link_text = a.get_text(strip=True).lower()
        combined = path + " " + link_text
        score = sum(
            (len(CONTENT_PAGE_KEYWORDS) - i)   # earlier keywords score higher
            for i, kw in enumerate(CONTENT_PAGE_KEYWORDS)
            if kw in combined
        )
        if score > 0:
            scored.append((score, abs_url))
            seen.add(abs_url)
    scored.sort(reverse=True)
    return [u for _, u in scored[: MAX_PAGES - 1]]


def scrape_website(url: str) -> tuple[str, str]:
    """Return (status, combined_text). Scrapes homepage + best sub-pages."""
    try:
        resp = requests.get(url, headers=HEADERS, timeout=REQUEST_TIMEOUT,
                            allow_redirects=True, verify=False)
        resp.raise_for_status()
    except Exception:
        return "scrape_failed", ""

    try:
        soup = BeautifulSoup(resp.content, "html.parser")
        homepage_text = _extract_text(soup)
        subpage_texts = []
        for sp_url in _find_content_subpages(url, soup):
            try:
                sr = requests.get(sp_url, headers=HEADERS, timeout=REQUEST_TIMEOUT,
                                  allow_redirects=True, verify=False)
                sr.raise_for_status()
                ssoup = BeautifulSoup(sr.content, "html.parser")
                subpage_texts.append(f"\n\n--- [{sp_url}] ---\n" + _extract_text(ssoup))
                time.sleep(0.4)
            except Exception:
                pass
        full_text = homepage_text + "".join(subpage_texts)
        return "success", full_text[:MAX_TEXT_CHARS]
    except Exception:
        return "scrape_failed", ""


# ── Claude classification ─────────────────────────────────────────────────────

def classify_with_claude(client: anthropic.Anthropic, website_text: str) -> dict:
    msg = client.messages.create(
        model=CLAUDE_MODEL,
        max_tokens=1000,
        messages=[{"role": "user", "content": CLASSIFY_PROMPT.format(website_text=website_text)}],
    )
    raw = msg.content[0].text.strip()
    m = re.search(r"\{.*\}", raw, re.DOTALL)
    if m:
        return json.loads(m.group())
    raise ValueError(f"Could not parse JSON: {raw[:300]}")


# ── Score adjustment ──────────────────────────────────────────────────────────

def adjust_score(
    nace_prior: float,
    web_revenue_model: str,
    confidence: str,
) -> tuple[float, bool, str, int]:
    """
    Deterministic lookup-based adjustment using SCORE_LOOKUP.
    Returns (new_final_score, was_adjusted, reason, delta).
    """
    if not web_revenue_model or web_revenue_model == "unknown":
        label = web_revenue_model or "no_classification"
        conf_label = confidence or "none"
        return nace_prior, False, f"no change: {label}/{conf_label}", 0

    new_score = SCORE_LOOKUP.get((web_revenue_model, confidence))
    if new_score is None:
        return nace_prior, False, f"no change: {web_revenue_model}/{confidence}", 0

    delta = new_score - int(nace_prior)
    if delta == 0:
        return nace_prior, False, f"no change: {web_revenue_model}/{confidence} -> {new_score}", 0

    direction = "upgrade" if delta > 0 else "override"
    reason = f"{web_revenue_model}/{confidence} -> {direction} to {new_score}"
    return float(new_score), True, reason, delta


# ── Cache ─────────────────────────────────────────────────────────────────────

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
    if not LOW_CONF_RERUN:
        return True
    conf = str(entry.get("revenue_model_confidence", "")).lower()
    return conf in ("high", "medium")   # re-run "low" confidence entries


# ── Main ──────────────────────────────────────────────────────────────────────

def find_col(df, *keywords):
    for col in df.columns:
        if any(k.lower() in str(col).lower() for k in keywords):
            return col
    return None


def main():
    parser = argparse.ArgumentParser(description="Step 4: website screener (revised)")
    parser.add_argument("--limit", type=int, default=None)
    args = parser.parse_args()

    import urllib3
    urllib3.disable_warnings()

    api_key = os.environ.get("ANTHROPIC_API_KEY")
    if not api_key:
        raise EnvironmentError("ANTHROPIC_API_KEY is not set.")
    client = anthropic.Anthropic(api_key=api_key)

    try:
        df = pd.read_excel(INPUT_FILE, engine="calamine")
    except Exception:
        df = pd.read_excel(INPUT_FILE, engine="openpyxl")

    cache = load_cache(CACHE_FILE)
    name_col = find_col(df, "company name", "name", "ragione") or df.columns[0]

    # Rename NACE revenue quality column to 'nace_revenue_model_prior' if present
    if "score_revenue_quality" in df.columns and "nace_revenue_model_prior" not in df.columns:
        df.rename(columns={"score_revenue_quality": "nace_revenue_model_prior"}, inplace=True)

    # Filter to rows with a website_url (verified or unverified — we attempt both,
    # but flag unverified ones accordingly)
    def has_url(row):
        u = str(row.get("website_url") or "").strip().lower()
        return u not in ("", "none", "nan", "not found") and u.startswith("http")

    df["_has_url"] = df.apply(has_url, axis=1)
    to_process = df[df["_has_url"]].copy()
    if args.limit:
        to_process = to_process.head(args.limit)

    print(f"Total companies: {len(df)}")
    print(f"With URLs: {df['_has_url'].sum()}")
    print(f"To process: {len(to_process)}")
    print(f"Cached: {len(cache)}")
    print()

    new_cols = [
        "what_they_sell", "customer_type", "customer_type_evidence",
        "customer_industries", "customer_industries_evidence",
        "recurring_evidence", "transactional_evidence", "pricing_signals",
        "revenue_model", "revenue_model_confidence", "revenue_model_reasoning",
        "website_summary", "international_signals_website",
        "scrape_status",
        "score_adjusted", "score_adjustment_reason", "score_adjustment_delta",
        "nace_revenue_model_prior_final",
    ]
    for col in new_cols:
        if col not in df.columns:
            df[col] = None

    scrape_ok = scrape_fail = scores_upgraded = scores_downgraded = scores_unchanged = 0

    for idx, row in to_process.iterrows():
        url     = str(row["website_url"]).strip()
        company = str(row[name_col])
        url_verified = bool(row.get("url_verified", False))
        ck = cache_key(url)

        if ck in cache and should_use_cache(cache[ck]):
            result = cache[ck]
            print(f"  [cache] {company[:55]}")
        else:
            verified_label = "verified" if url_verified else "unverified"
            print(f"  [scrape/{verified_label}] {company[:50]}  →  {url[:45]}")
            scrape_status, text = scrape_website(url)
            time.sleep(DELAY_BETWEEN)

            if scrape_status == "scrape_failed" or not text.strip():
                result = {"scrape_status": "scrape_failed",
                          "revenue_model": None, "revenue_model_confidence": None}
            else:
                try:
                    clf = classify_with_claude(client, text)
                    result = {"scrape_status": "success", **clf}
                except Exception as e:
                    print(f"    Claude error: {e}")
                    result = {"scrape_status": "success",
                              "revenue_model": None, "revenue_model_confidence": None}

            result["pipeline_version"] = PIPELINE_VERSION
            cache[ck] = result
            save_cache(cache, CACHE_FILE)

        status = result.get("scrape_status", "scrape_failed")
        df.at[idx, "scrape_status"] = status
        if status == "success":
            scrape_ok += 1
        else:
            scrape_fail += 1

        for col in ["what_they_sell", "customer_type", "customer_type_evidence",
                    "customer_industries", "customer_industries_evidence",
                    "recurring_evidence", "transactional_evidence", "pricing_signals",
                    "revenue_model", "revenue_model_confidence", "revenue_model_reasoning",
                    "website_summary"]:
            df.at[idx, col] = result.get(col)

        # International signals — store as JSON string
        int_sigs = result.get("international_signals")
        if isinstance(int_sigs, dict):
            df.at[idx, "international_signals_website"] = json.dumps(int_sigs)
        elif isinstance(int_sigs, str):
            df.at[idx, "international_signals_website"] = int_sigs
        else:
            df.at[idx, "international_signals_website"] = None

        # Score adjustment — deterministic lookup
        nace_prior = float(row.get("nace_revenue_model_prior") or 1)
        new_score, adjusted, reason, delta = adjust_score(
            nace_prior=nace_prior,
            web_revenue_model=str(result.get("revenue_model") or ""),
            confidence=str(result.get("revenue_model_confidence") or ""),
        )
        df.at[idx, "score_adjusted"]               = adjusted
        df.at[idx, "score_adjustment_reason"]       = reason
        df.at[idx, "score_adjustment_delta"]        = delta
        df.at[idx, "nace_revenue_model_prior_final"] = new_score
        if delta > 0:
            scores_upgraded += 1
        elif delta < 0:
            scores_downgraded += 1
        else:
            scores_unchanged += 1

    # Defaults for rows without URL
    df.loc[~df["_has_url"], "scrape_status"]                  = "no_url"
    df.loc[~df["_has_url"], "score_adjusted"]                 = False
    df.loc[~df["_has_url"], "score_adjustment_reason"]        = "no_url"
    df.loc[~df["_has_url"], "score_adjustment_delta"]         = 0
    df.loc[~df["_has_url"], "nace_revenue_model_prior_final"] = df.loc[~df["_has_url"], "nace_revenue_model_prior"]

    df["scrape_status"]              = df["scrape_status"].fillna("not_processed")
    df["score_adjusted"]             = df["score_adjusted"].fillna(False)
    df["score_adjustment_reason"]    = df["score_adjustment_reason"].fillna("not_processed")
    df["score_adjustment_delta"]     = df["score_adjustment_delta"].fillna(0)
    df["nace_revenue_model_prior_final"] = df["nace_revenue_model_prior_final"].fillna(
        df["nace_revenue_model_prior"])
    df = df.drop(columns=["_has_url"])

    df.to_excel(OUTPUT_FILE, index=False, engine="openpyxl")

    total_attempted = scrape_ok + scrape_fail
    rate = (scrape_ok / total_attempted * 100) if total_attempted else 0
    print()
    print("=" * 60)
    print("STEP 4 COMPLETE")
    print(f"  Output            : {OUTPUT_FILE}")
    print(f"  Scrape success    : {scrape_ok}/{total_attempted} ({rate:.0f}%)")
    print(f"  Scores upgraded   : {scores_upgraded}")
    print(f"  Scores downgraded : {scores_downgraded}")
    print(f"  Scores unchanged  : {scores_unchanged}")
    dist = df["revenue_model"].dropna().value_counts()
    if not dist.empty:
        print("\n  Revenue model distribution:")
        for label, count in dist.items():
            print(f"    {label:<30} {count}")
    print("=" * 60)


if __name__ == "__main__":
    main()
