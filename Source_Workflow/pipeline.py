#!/usr/bin/env python3
"""
pipeline.py — Search Fund Sourcing Pipeline (single-file rebuild)

Usage:
    python pipeline.py --orbis FILE --prefix PREFIX [options]

Options:
    --orbis        Path to Orbis/AIDA Excel export
    --prefix       Short prefix for output file names (e.g. "FPP")
    --skip-web     Skip web intelligence entirely (fast mode, no API calls)
    --no-rationale Skip Claude rationale generation (web scraping still runs)
    --limit N      Limit web processing to top N send-list companies
    --master-db    Path to master database CSV/Excel (auto-detected if omitted)
"""

import argparse
import json
import os
import random
import re
import sys
import threading
import time
import warnings
from concurrent.futures import ThreadPoolExecutor, as_completed
from pathlib import Path
from typing import Optional
from urllib.parse import urljoin, urlparse

import anthropic
import numpy as np
import pandas as pd
import requests
from bs4 import BeautifulSoup
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from rapidfuzz import fuzz, process

warnings.filterwarnings("ignore")


# ══════════════════════════════════════════════════════════════════════════════
# ── Stage 1: Financial filter constants ───────────────────────────────────────
# ══════════════════════════════════════════════════════════════════════════════

EBITDA_MIN    = 0.6     # EUR million
EBITDA_MAX    = 9.0
REVENUE_MIN   = 3.0
REVENUE_MAX   = 40.0
MARGIN_GOOD   = 15.0    # % — preferred threshold
MARGIN_FLOOR  = 10.0    # % — absolute floor
FUZZY_THRESHOLD  = 85   # rapidfuzz score 0–100
DECLINING_YEARS  = 3

ITALIAN_SUFFIXES = [
    r"\bs\.?r\.?l\.?\b",
    r"\bs\.?p\.?a\.?\b",
    r"\bs\.?n\.?c\.?\b",
    r"\bs\.?a\.?s\.?\b",
    r"\bs\.?s\.?\b",
    r"\b&\s*c\.?\b",
    r"\bc\.?\s*s\.?\b",
    r"\bsocietà\b",
    r"\bsoc\b",
    r"\bcooperativa\b",
    r"\bcoop\b",
    r"\bltd\.?\b",
    r"\bllc\.?\b",
    r"\bgmbh\.?\b",
    r"\bag\.?\b",
    r"\bbv\.?\b",
    r"\bsarl\.?\b",
    r"\bsa\.?\b",
    r"\bsrl\.?\b",
]
SUFFIX_PATTERN = re.compile("|".join(ITALIAN_SUFFIXES), flags=re.IGNORECASE)


# ══════════════════════════════════════════════════════════════════════════════
# ── Stage 2: Scoring weights, thresholds, NACE table ─────────────────────────
# ══════════════════════════════════════════════════════════════════════════════

WEIGHTS = {
    "industry":        2.0,
    "revenue_quality": 2.0,
    "size":            1.0,
    "margin":          1.0,
    "growth":          1.0,
    "employees":       0.5,
}
MAX_RAW = sum(3 * w for w in WEIGHTS.values())  # 22.5

SEND_THRESHOLD   = 65.0
REVIEW_THRESHOLD = 45.0

NACE_SCORES = {
    # ── 4-digit specific overrides ───────────────────────────────────────────

    # Division 10 — Food manufacturing (specific codes)
    "1039": {"industry": 2, "revenue_quality": 2,
              "label": "Processing/preserving of fruit and vegetables"},
    "1051": {"industry": 2, "revenue_quality": 2,
              "label": "Dairy and cheese making"},
    "1061": {"industry": 1, "revenue_quality": 1,
              "label": "Grain mill products (commodity)"},
    "1062": {"industry": 1, "revenue_quality": 1,
              "label": "Starches and starch products (commodity)"},
    "1084": {"industry": 2, "revenue_quality": 2,
              "label": "Condiments and seasonings (specialty food)"},
    "1089": {"industry": 2, "revenue_quality": 2,
              "label": "Other food products (specialty)"},

    # Division 20 — Chemical manufacturing
    "2053": {"industry": 2, "revenue_quality": 3,
              "label": "Essential oils (niche specialty, long-term B2B supplier)"},
    "2059": {"industry": 2, "revenue_quality": 2,
              "label": "Other chemical products (specialty)"},

    # Division 22 — Rubber and plastic
    "2219": {"industry": 2, "revenue_quality": 2,
              "label": "Other rubber products (specialty B2B)"},

    # Division 27 — Electrical equipment
    "2712": {"industry": 2, "revenue_quality": 2,
              "label": "Electricity distribution equipment (B2B capital goods)"},

    # Division 28 — Machinery manufacturing
    "2893": {"industry": 2, "revenue_quality": 1,
              "label": "Food/beverage machinery (B2B capital goods, project-based)"},

    # Division 33 — Repair and installation of machinery
    "3312": {"industry": 3, "revenue_quality": 3,
              "label": "Repair of machinery (recurring maintenance)"},
    "3314": {"industry": 3, "revenue_quality": 3,
              "label": "Repair of electrical equipment (recurring)"},
    "3320": {"industry": 2, "revenue_quality": 2,
              "label": "Installation of industrial machinery"},

    # Division 37–39 — Waste, sewerage, remediation
    "3700": {"industry": 3, "revenue_quality": 3,
              "label": "Sewerage (infrastructure, mandatory recurring)"},
    "3811": {"industry": 3, "revenue_quality": 3,
              "label": "Non-hazardous waste collection (contracted recurring)"},
    "3812": {"industry": 3, "revenue_quality": 3,
              "label": "Hazardous waste collection (contracted, compliance-driven)"},
    "3821": {"industry": 3, "revenue_quality": 3,
              "label": "Non-hazardous waste treatment"},
    "3822": {"industry": 3, "revenue_quality": 3,
              "label": "Hazardous waste treatment (compliance-driven)"},
    "3832": {"industry": 3, "revenue_quality": 2,
              "label": "Recovery of sorted materials (recycling)"},
    "3900": {"industry": 3, "revenue_quality": 3,
              "label": "Remediation / environmental services"},

    # Division 43 — Specialized construction
    "4311": {"industry": 1, "revenue_quality": 1,
              "label": "Demolition (project-based)"},
    "4321": {"industry": 3, "revenue_quality": 2,
              "label": "Electrical installation and maintenance (compliance/safety — fire, lift, HVAC)"},
    "4322": {"industry": 3, "revenue_quality": 2,
              "label": "Plumbing, HVAC installation and maintenance"},
    "4329": {"industry": 1, "revenue_quality": 1,
              "label": "Other construction installation (project-based)"},
    "4391": {"industry": 1, "revenue_quality": 1,
              "label": "Roofing (project-based)"},
    "4399": {"industry": 1, "revenue_quality": 1,
              "label": "Other specialized construction (project-based)"},

    # Division 45 — Motor vehicles wholesale/repair
    "4511": {"industry": 1, "revenue_quality": 1,
              "label": "Motor vehicle sale (discretionary)"},
    "4520": {"industry": 2, "revenue_quality": 2,
              "label": "Motor vehicle repair (recurring maintenance)"},
    "4531": {"industry": 2, "revenue_quality": 2,
              "label": "Motor vehicle parts wholesale (B2B repeat)"},

    # Division 46 — Wholesale trade (B2B)
    "4638": {"industry": 2, "revenue_quality": 2,
              "label": "Wholesale of food (specialty, B2B repeat)"},
    "4639": {"industry": 1, "revenue_quality": 2,
              "label": "Non-specialised food wholesale (commodity risk)"},
    "4690": {"industry": 1, "revenue_quality": 2,
              "label": "Non-specialised wholesale trade (commodity risk)"},
    "4672": {"industry": 2, "revenue_quality": 2,
              "label": "Wholesale of metals and metal ores (B2B)"},
    "4673": {"industry": 2, "revenue_quality": 2,
              "label": "Wholesale of wood/building materials (B2B)"},
    "4675": {"industry": 2, "revenue_quality": 2,
              "label": "Wholesale of chemicals (B2B, specialty)"},

    # Division 47 — Retail (mostly unattractive)
    "4711": {"industry": 1, "revenue_quality": 1,
              "label": "Non-specialised food retail"},
    "4719": {"industry": 1, "revenue_quality": 1,
              "label": "Other non-specialised retail"},
    "4776": {"industry": 1, "revenue_quality": 1,
              "label": "Retail of flowers/garden (discretionary)"},

    # Division 52 — Warehousing / logistics support
    "5210": {"industry": 2, "revenue_quality": 3,
              "label": "Warehousing (recurring B2B contracts)"},
    "5224": {"industry": 2, "revenue_quality": 2,
              "label": "Cargo handling"},
    "5229": {"industry": 2, "revenue_quality": 2,
              "label": "Other transportation support (B2B)"},

    # Division 55–56 — Hospitality
    "5510": {"industry": 1, "revenue_quality": 1,
              "label": "Hotels (discretionary consumer)"},
    "5629": {"industry": 1, "revenue_quality": 1,
              "label": "Other food service (hospitality, discretionary)"},

    # Division 62–63 — IT
    "6201": {"industry": 3, "revenue_quality": 2,
              "label": "Computer programming / vertical software (SaaS possible — confirm via website)"},
    "6202": {"industry": 3, "revenue_quality": 3,
              "label": "IT consultancy / managed services"},
    "6203": {"industry": 3, "revenue_quality": 3,
              "label": "Computer facilities management (recurring)"},
    "6209": {"industry": 3, "revenue_quality": 3,
              "label": "Other IT service (recurring managed services)"},
    "6311": {"industry": 3, "revenue_quality": 3,
              "label": "Data processing (contracted, recurring)"},
    "6312": {"industry": 2, "revenue_quality": 2,
              "label": "Web portals"},

    # Division 71 — Engineering and technical testing (TIC sector)
    "7110": {"industry": 3, "revenue_quality": 2,
              "label": "Architectural/engineering (project-based but specialized)"},
    "7120": {"industry": 3, "revenue_quality": 3,
              "label": "Technical testing and analysis (TIC — mandatory/recurring)"},

    # Division 72 — R&D
    "7211": {"industry": 2, "revenue_quality": 2,
              "label": "R&D in natural sciences"},
    "7219": {"industry": 2, "revenue_quality": 2,
              "label": "Other R&D in natural sciences"},
    "7220": {"industry": 2, "revenue_quality": 2,
              "label": "R&D in social sciences"},

    # Division 74 — Other professional services
    "7410": {"industry": 2, "revenue_quality": 2,
              "label": "Specialised design (project-based)"},
    "7420": {"industry": 2, "revenue_quality": 2,
              "label": "Photography (transactional)"},
    "7490": {"industry": 3, "revenue_quality": 2,
              "label": "Other professional/technical services (energy audits, compliance consulting, B2B)"},

    # Division 75 — Veterinary
    "7500": {"industry": 3, "revenue_quality": 3,
              "label": "Veterinary activities (recurring, non-discretionary)"},

    # Division 77 — Rental / leasing
    "7711": {"industry": 3, "revenue_quality": 3,
              "label": "Car rental (recurring B2B fleet)"},
    "7721": {"industry": 2, "revenue_quality": 2,
              "label": "Recreational equipment rental"},
    "7732": {"industry": 3, "revenue_quality": 3,
              "label": "Construction/civil engineering machinery rental"},
    "7733": {"industry": 3, "revenue_quality": 3,
              "label": "Office machinery and equipment rental (B2B)"},
    "7739": {"industry": 3, "revenue_quality": 3,
              "label": "Other machinery and equipment rental (recurring, contractual)"},

    # Division 80 — Security and investigation
    "8010": {"industry": 3, "revenue_quality": 3,
              "label": "Private security guarding (contracted recurring)"},
    "8020": {"industry": 3, "revenue_quality": 3,
              "label": "Security systems service (contracted, recurring)"},
    "8030": {"industry": 3, "revenue_quality": 3,
              "label": "Investigation activities"},

    # Division 81 — Facility services
    "8110": {"industry": 3, "revenue_quality": 3,
              "label": "Facility management services (contracted recurring)"},
    "8121": {"industry": 3, "revenue_quality": 3,
              "label": "General cleaning (contracted recurring)"},
    "8122": {"industry": 3, "revenue_quality": 3,
              "label": "Industrial cleaning (contracted, compliance-driven)"},
    "8129": {"industry": 3, "revenue_quality": 3,
              "label": "Other building/industrial cleaning"},
    "8130": {"industry": 3, "revenue_quality": 3,
              "label": "Landscape service activities (contracted recurring)"},

    # Division 82 — Business support services
    "8211": {"industry": 2, "revenue_quality": 3,
              "label": "Combined office admin services (BPO, recurring)"},
    "8219": {"industry": 2, "revenue_quality": 2,
              "label": "Photocopying, document preparation"},
    "8220": {"industry": 2, "revenue_quality": 2,
              "label": "Call centre activities"},
    "8291": {"industry": 2, "revenue_quality": 3,
              "label": "Credit collection (B2B contracted)"},
    "8299": {"industry": 2, "revenue_quality": 2,
              "label": "Other business support (B2B)"},

    # Division 86 — Human health activities
    "8621": {"industry": 3, "revenue_quality": 3,
              "label": "General medical practice (recurring visits)"},
    "8622": {"industry": 3, "revenue_quality": 3,
              "label": "Specialist medical practice"},
    "8690": {"industry": 3, "revenue_quality": 3,
              "label": "Other human health activities (recurring)"},

    # Division 96 — Personal service activities
    "9601": {"industry": 2, "revenue_quality": 2,
              "label": "Washing and dry cleaning (recurring)"},
    "9602": {"industry": 1, "revenue_quality": 1,
              "label": "Hairdressing (discretionary consumer)"},
    "9609": {"industry": 2, "revenue_quality": 2,
              "label": "Other personal service (B2B possible)"},

    # ── 2-digit division fallbacks ────────────────────────────────────────────
    "10": {"industry": 2, "revenue_quality": 2,  "label": "Food manufacturing"},
    "11": {"industry": 2, "revenue_quality": 2,  "label": "Beverages manufacturing"},
    "13": {"industry": 2, "revenue_quality": 2,  "label": "Textiles manufacturing"},
    "14": {"industry": 1, "revenue_quality": 1,  "label": "Apparel (fashion risk)"},
    "20": {"industry": 2, "revenue_quality": 2,  "label": "Chemical manufacturing"},
    "21": {"industry": 3, "revenue_quality": 3,  "label": "Pharmaceutical manufacturing (regulated, recurring)"},
    "22": {"industry": 2, "revenue_quality": 2,  "label": "Rubber and plastic products"},
    "23": {"industry": 1, "revenue_quality": 1,  "label": "Non-metallic mineral products (construction-linked)"},
    "24": {"industry": 1, "revenue_quality": 1,  "label": "Basic metals (commodity)"},
    "25": {"industry": 2, "revenue_quality": 2,  "label": "Fabricated metal products (B2B specialty)"},
    "26": {"industry": 2, "revenue_quality": 2,  "label": "Electronic components and equipment"},
    "27": {"industry": 2, "revenue_quality": 2,  "label": "Electrical equipment manufacturing"},
    "28": {"industry": 2, "revenue_quality": 1,  "label": "Machinery manufacturing (capital goods, project-based)"},
    "29": {"industry": 1, "revenue_quality": 1,  "label": "Motor vehicles (commodity/OEM)"},
    "33": {"industry": 2, "revenue_quality": 3,  "label": "Repair and installation of machinery (recurring maintenance)"},
    "35": {"industry": 2, "revenue_quality": 3,  "label": "Electricity/gas supply (regulated recurring)"},
    "36": {"industry": 3, "revenue_quality": 3,  "label": "Water collection and supply (infrastructure recurring)"},
    "37": {"industry": 3, "revenue_quality": 3,  "label": "Sewerage (infrastructure mandatory)"},
    "38": {"industry": 3, "revenue_quality": 3,  "label": "Waste management (compliance-driven recurring)"},
    "39": {"industry": 3, "revenue_quality": 3,  "label": "Remediation / environmental services"},
    "41": {"industry": 1, "revenue_quality": 1,  "label": "Building construction (project-based)"},
    "42": {"industry": 1, "revenue_quality": 1,  "label": "Civil engineering (project-based, cyclical)"},
    "43": {"industry": 1, "revenue_quality": 1,  "label": "Specialised construction (project-based)"},
    "45": {"industry": 2, "revenue_quality": 2,  "label": "Motor vehicle trade and repair"},
    "46": {"industry": 2, "revenue_quality": 2,  "label": "Wholesale trade (B2B)"},
    "47": {"industry": 1, "revenue_quality": 1,  "label": "Retail trade (consumer-facing)"},
    "49": {"industry": 1, "revenue_quality": 2,  "label": "Land transport (commodity, cyclical)"},
    "52": {"industry": 2, "revenue_quality": 3,  "label": "Warehousing and transport support"},
    "55": {"industry": 1, "revenue_quality": 1,  "label": "Accommodation (hospitality, discretionary)"},
    "56": {"industry": 1, "revenue_quality": 1,  "label": "Food service activities (hospitality, discretionary)"},
    "58": {"industry": 2, "revenue_quality": 2,  "label": "Publishing (niche B2B possible)"},
    "62": {"industry": 2, "revenue_quality": 2,  "label": "IT programming and consultancy"},
    "63": {"industry": 3, "revenue_quality": 3,  "label": "Information service activities (data/SaaS)"},
    "68": {"industry": 1, "revenue_quality": 1,  "label": "Real estate (capital-intensive, cyclical)"},
    "69": {"industry": 2, "revenue_quality": 3,  "label": "Legal and accounting (recurring retainers)"},
    "70": {"industry": 2, "revenue_quality": 2,  "label": "Management consultancy (project risk)"},
    "71": {"industry": 3, "revenue_quality": 3,  "label": "Technical testing and engineering (TIC / inspection)"},
    "72": {"industry": 2, "revenue_quality": 2,  "label": "Scientific R&D"},
    "73": {"industry": 2, "revenue_quality": 2,  "label": "Advertising and market research"},
    "74": {"industry": 2, "revenue_quality": 2,  "label": "Other professional and technical activities"},
    "75": {"industry": 3, "revenue_quality": 3,  "label": "Veterinary activities"},
    "77": {"industry": 3, "revenue_quality": 3,  "label": "Rental and leasing (contractual recurring)"},
    "78": {"industry": 2, "revenue_quality": 2,  "label": "Employment activities (B2B services)"},
    "79": {"industry": 1, "revenue_quality": 1,  "label": "Travel agencies (discretionary, cyclical)"},
    "80": {"industry": 3, "revenue_quality": 3,  "label": "Security and investigation (contracted recurring)"},
    "81": {"industry": 3, "revenue_quality": 3,  "label": "Facility services and cleaning (contracted recurring)"},
    "82": {"industry": 2, "revenue_quality": 2,  "label": "Business support services (B2B)"},
    "85": {"industry": 2, "revenue_quality": 3,  "label": "Education (recurring enrolment)"},
    "86": {"industry": 3, "revenue_quality": 3,  "label": "Human health activities (recurring, non-discretionary)"},
    "87": {"industry": 2, "revenue_quality": 3,  "label": "Residential care (recurring)"},
    "96": {"industry": 2, "revenue_quality": 2,  "label": "Other personal service activities"},
}


# ══════════════════════════════════════════════════════════════════════════════
# ── Stage 3: Web intelligence constants ───────────────────────────────────────
# ══════════════════════════════════════════════════════════════════════════════

MAX_WORKERS       = 10
HTTP_TIMEOUT      = 10
MAX_TEXT_CHARS    = 8000
SEARCH_DELAY_MIN  = 0.5
SEARCH_DELAY_MAX  = 1.2
GOOGLE_RETRY_WAIT = 4.0

# Global semaphore: serialise search calls to avoid rate-limiting
_SEARCH_SEM = threading.Semaphore(2)

BLACKLIST_DOMAINS = {
    "youtube.com", "tiktok.com", "kompass.com", "europages.com",
    "europages.it", "europages.co.uk", "infobel.com", "dnb.com",
    "dnbcredit.com", "registroimprese.it", "atoka.io", "cerved.com",
    "infoimprese.it", "italyexport.com", "opencorporates.com", "golden.com",
    "crunchbase.com", "trustpilot.com", "glassdoor.com", "indeed.com",
    "orbis.bvdinfo.com", "bvdinfo.com", "ansa.it", "wikidata.org", "wikipedia.org",
}

CONTENT_PAGE_KEYWORDS = [
    "servizi", "services", "about", "chi-siamo", "chi siamo",
    "cosa facciamo", "solutions", "prodotti", "products", "attività",
    "what-we-do", "our-services", "azienda",
]

SCRAPE_HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0.0.0 Safari/537.36"
    ),
    "Accept-Language": "it-IT,it;q=0.9,en-US;q=0.8,en;q=0.7",
}

BOILERPLATE_RE = re.compile(
    r"(cookie|privacy policy|terms of use|all rights reserved|©|\bfooter\b)",
    re.IGNORECASE,
)

REVENUE_QUALITY_SCORE = {
    "contractual_recurring":    3,
    "noncontractual_recurring": 3,
    "repeat_transactional":     2,
    "project_based":            1,
    "unclear":                  None,
}

CLASSIFY_PROMPT = """You are analyzing an Italian B2B company website for a search fund acquisition screening. Extract the following signals from the website text below, then classify the company.

SIGNALS TO EXTRACT:
1. What does the company sell? (product, service, or both — be specific, name the activity)
2. Who are their customers? (B2B, B2C, or mixed — any specific industries or sectors named)
3. Any language suggesting recurring or contractual revenue? Look for:
   - General: contratto, manutenzione, canone, abbonamento, service agreement, gestione, noleggio, affitto, subscription, retainer, managed service, framework contract, accordo quadro
   - TIC-specific: calibrazione, taratura, verifica periodica, ispezione periodica, collaudo, metrologia, accreditamento, audit periodico, sorveglianza, manutenzione programmata, certificazione periodica, vigilanza
4. Any language suggesting project or transactional revenue? Look for: progetto, fornitura, installazione, costruzione, realizzazione, su misura, commessa, appalto, chiavi in mano.
5. Up to 3 specific customer industries or sectors mentioned (e.g. "pharmaceutical, food & beverage, aerospace").
6. Any pricing model signals: annual retainer, per-unit pricing, subscription pricing, project quote.

REVENUE QUALITY CLASSIFICATION (choose one):
- contractual_recurring: clear contract or subscription language, maintenance agreements, mandatory periodic services (e.g. calibration, inspection, compliance audits)
- noncontractual_recurring: repeat B2B customers implied but no explicit contract language; high-retention service model
- repeat_transactional: clear repeat purchase pattern but transactional (e.g. distribution, consumable supplies)
- project_based: primarily project, installation, or one-off delivery revenue
- unclear: website too thin or generic to classify

CONFIDENCE: high (website clearly describes the business model) / medium (some signals present) / low (very thin or generic website)

Respond ONLY with valid JSON and no other text, using exactly these keys:
{{
  "what_they_sell": "...",
  "customer_type": "...",
  "customer_industries": "...",
  "recurring_signals": "...",
  "transactional_signals": "...",
  "revenue_quality": "...",
  "confidence": "...",
  "one_line_summary": "..."
}}

WEBSITE TEXT:
{website_text}"""


# ══════════════════════════════════════════════════════════════════════════════
# ── Stage 4: Output constants ─────────────────────────────────────────────────
# ══════════════════════════════════════════════════════════════════════════════

CLAUDE_MODEL        = "claude-haiku-4-5-20251001"
SEND_QUALITIES      = {"contractual_recurring", "noncontractual_recurring", "repeat_transactional"}
NO_SIGNAL_QUALITIES = {"unclear", "", "nan"}

RATIONALE_SYSTEM = (
    "You are a search fund analyst writing concise acquisition rationales "
    "for senior executives. Be specific, factual, and direct. No filler. No bullets."
)

RATIONALE_TEMPLATE = """\
Company: {name}
NACE: {nace_label}
What they sell: {what_they_sell}
Website revenue quality: {web_quality}
Revenue: {revenue}
EBITDA: {ebitda}
EBITDA margin: {margin}
Final screening score: {final_score}/100
Recommended action: {action}

Write exactly two sentences:
1. What the company does and why its niche is attractive (or unattractive).
2. The strongest financial or revenue quality signal that supports or opposes the send decision.

Output only the two sentences, nothing else."""

CLR_HEADER = "1F7A4D"
CLR_GREEN  = "C6EFCE"
CLR_YELLOW = "FFEB9C"
CLR_GREY   = "D9D9D9"
CLR_WHITE  = "FFFFFF"


# ══════════════════════════════════════════════════════════════════════════════
# ── Generic helpers ───────────────────────────────────────────────────────────
# ══════════════════════════════════════════════════════════════════════════════

def normalize_name(name: str) -> str:
    if not isinstance(name, str):
        return ""
    name = name.lower().strip()
    name = SUFFIX_PATTERN.sub("", name)
    name = re.sub(r"[^\w\s]", " ", name)
    name = re.sub(r"\s+", " ", name).strip()
    return name


def find_column(df: pd.DataFrame, *keywords: str) -> Optional[str]:
    for col in df.columns:
        col_clean = str(col).lower()
        if any(kw.lower() in col_clean for kw in keywords):
            return col
    return None


def find_year_cols(df: pd.DataFrame, *keywords: str,
                   exclude: list = None, require_year: bool = False) -> list:
    exclude_lower = [e.lower() for e in (exclude or [])]
    matches = [
        c for c in df.columns
        if any(kw.lower() in str(c).lower() for kw in keywords)
        and not any(ex in str(c).lower() for ex in exclude_lower)
        and (not require_year or bool(re.search(r"20\d{2}", str(c))))
    ]
    def year_key(c):
        m = re.search(r"(20\d{2})", str(c))
        return int(m.group(1)) if m else 0
    return sorted(matches, key=year_key, reverse=True)


def to_numeric_millions(series: pd.Series, col_name: str) -> pd.Series:
    cleaned = series.astype(str).str.replace(r"[€$£\s]", "", regex=True)
    cleaned = cleaned.str.replace(",", ".", regex=False)
    cleaned = cleaned.str.replace(r"\.(?=\D|$)", "", regex=True)
    numeric = pd.to_numeric(cleaned, errors="coerce")
    col_lower = str(col_name).lower()
    if "th eur" in col_lower or "thousands" in col_lower or "th." in col_lower:
        numeric = numeric / 1_000
    return numeric


def is_declining(values: list) -> bool:
    valid = [v for v in values if pd.notna(v) and v != 0]
    if len(valid) < DECLINING_YEARS:
        return False
    count = 0
    for i in range(1, len(valid)):
        if valid[i] < valid[i - 1]:
            count += 1
            if count >= DECLINING_YEARS - 1:
                return True
        else:
            count = 0
    return False


def safe_f(val, default: float = 1.0) -> float:
    """Convert val to float, returning default for None/NaN (preserves 0)."""
    if val is None:
        return float(default)
    try:
        v = float(val)
        return v if not np.isnan(v) else float(default)
    except (TypeError, ValueError):
        return float(default)


def detect_orbis_columns(df: pd.DataFrame) -> dict:
    cols = {}
    cols["name"]      = find_column(df, "company name", "name", "ragione")
    cols["bvd_id"]    = find_column(df, "bvd id", "bvdid", "bvd number")
    cols["vat"]       = find_column(df, "vat number", "vat", "partita iva", "tax id", "fiscal")
    cols["country"]   = find_column(df, "country", "paese", "nation")
    cols["nace"]      = find_column(df, "nace", "ateco", "sic", "industry code")
    cols["employees"] = find_column(df, "employees", "dipendenti", "staff", "headcount")
    cols["city"]      = find_column(df, "city", "region", "province", "città", "provincia",
                                    "comune", "municipality", "registered")
    cols["website"]   = find_column(df, "website", "web", "url", "homepage", "sito")

    cols["revenue_cols"] = find_year_cols(df, "operating revenue", "revenue", "turnover",
                                          "ricavi", "fatturato",
                                          exclude=["ebitda", "ebit", "margin", "profit"])
    cols["ebitda_cols"]  = find_year_cols(df, "ebitda", exclude=["margin"])
    cols["margin_cols"]  = find_year_cols(df, "ebitda margin", "margin")

    # With require_year=True for growth trend (avoids pandas .1 duplicate columns)
    cols["revenue_year_cols"] = find_year_cols(df, "operating revenue", "revenue", "turnover",
                                               exclude=["ebitda", "margin", "profit"],
                                               require_year=True)
    cols["ebitda_year_cols"]  = find_year_cols(df, "ebitda", exclude=["margin"],
                                               require_year=True)
    return cols


def detect_master_columns(df: pd.DataFrame) -> dict:
    cols = {}
    cols["name"] = find_column(df, "company name", "company", "name", "ragione", "società")
    cols["vat"]  = find_column(df, "vat", "partita iva", "tax id", "fiscal", "p.iva")
    return cols


def load_orbis(path: str) -> pd.DataFrame:
    print(f"  Loading Orbis file: {path}")
    last_exc = None
    for engine in ("calamine", "openpyxl", "xlrd"):
        try:
            xl = pd.ExcelFile(path, engine=engine)
            data_sheet = None
            for sheet in xl.sheet_names:
                if any(kw in sheet.lower() for kw in ("result", "data", "company", "companies", "export")):
                    data_sheet = sheet
                    break
            if data_sheet is None:
                data_sheet = xl.sheet_names[-1]
            df = pd.read_excel(xl, sheet_name=data_sheet, header=0)
            if str(df.columns[0]).startswith("Unnamed"):
                df = df.iloc[:, 1:]
            name_col = find_column(df, "company name", "company", "name", "ragione")
            if name_col:
                df = df[df[name_col].notna()].reset_index(drop=True)
            print(f"    Sheet '{data_sheet}' via engine='{engine}': {len(df)} rows.")
            return df
        except Exception as exc:
            last_exc = exc
    raise RuntimeError(f"Could not read {path}. Last error: {last_exc}")


def load_master(path: str) -> pd.DataFrame:
    print(f"  Loading master database: {path}")
    p = str(path).lower()
    if p.endswith(".csv"):
        raw = pd.read_csv(path, header=None, encoding="latin-1", low_memory=False)
        header_row = 0
        for i, row in raw.iterrows():
            row_str = " ".join(str(v).lower() for v in row if pd.notna(v))
            if "company" in row_str or "ragione" in row_str:
                header_row = i
                break
        df = pd.read_csv(path, skiprows=header_row, encoding="latin-1", low_memory=False)
    else:
        df = None
        for engine in ("calamine", "openpyxl", "xlrd"):
            try:
                df = pd.read_excel(path, engine=engine)
                break
            except Exception:
                continue
        if df is None:
            raise RuntimeError(f"Could not read master database: {path}")
        if all(str(c).startswith("Unnamed") for c in df.columns[:3]):
            for i, row in df.iterrows():
                row_str = " ".join(str(v).lower() for v in row if pd.notna(v))
                if "company" in row_str or "ragione" in row_str:
                    df = pd.read_excel(path, skiprows=i, engine="openpyxl")
                    break
    print(f"    Loaded {len(df)} rows.")
    return df


def find_master_db(orbis_dir: Path) -> Optional[Path]:
    for search_dir in [orbis_dir, orbis_dir.parent]:
        for pattern in ["Niche_Database*.csv", "Niche_Database*.xlsx", "master_database*"]:
            matches = list(search_dir.glob(pattern))
            if matches:
                return matches[0]
    return None


def print_stage_banner(title: str, lines: list):
    bar = "━" * 62
    print(f"\n{bar}")
    print(f"  {title}")
    for line in lines:
        print(f"  {line}")
    print(f"{bar}\n")


# ══════════════════════════════════════════════════════════════════════════════
# ── Stage 1: Financial Screen ─────────────────────────────────────────────────
# ══════════════════════════════════════════════════════════════════════════════

def classify_company(row_data: dict) -> tuple:
    ebitda     = row_data.get("ebitda")
    revenue    = row_data.get("revenue")
    margin     = row_data.get("margin")
    ebitda_dec = row_data.get("ebitda_declining", False)
    rev_dec    = row_data.get("revenue_declining", False)

    if pd.isna(ebitda) and pd.isna(revenue):
        return "review", "Missing financials — manual check required"

    if pd.notna(ebitda) and ebitda < 0:
        return "reject", f"Negative EBITDA ({ebitda:.2f}M EUR)"

    if pd.notna(revenue) and (revenue < REVENUE_MIN * 0.5 or revenue > REVENUE_MAX * 2):
        return "reject", f"Revenue {revenue:.1f}M EUR far outside range"

    if ebitda_dec or rev_dec:
        what = []
        if ebitda_dec: what.append("EBITDA")
        if rev_dec:    what.append("revenue")
        return "declining", f"Declining {' and '.join(what)} trend ({DECLINING_YEARS}+ consecutive years)"

    concerns = []
    if pd.notna(revenue):
        if revenue < REVENUE_MIN or revenue > REVENUE_MAX:
            concerns.append(f"Revenue {revenue:.1f}M EUR outside {REVENUE_MIN}–{REVENUE_MAX}M EUR")
    else:
        concerns.append("Missing revenue")

    if pd.notna(ebitda):
        if ebitda < EBITDA_MIN or ebitda > EBITDA_MAX:
            concerns.append(f"EBITDA {ebitda:.2f}M EUR outside {EBITDA_MIN}–{EBITDA_MAX}M EUR")
    else:
        concerns.append("Missing EBITDA")

    if pd.notna(margin):
        if margin < MARGIN_FLOOR:
            concerns.append(f"Margin {margin:.1f}% below floor ({MARGIN_FLOOR}%)")
        elif margin < MARGIN_GOOD:
            concerns.append(f"Margin {margin:.1f}% below preferred ({MARGIN_GOOD}%)")
    else:
        concerns.append("Missing margin")

    if concerns:
        return "review", "; ".join(concerns)

    return "send", (
        f"EBITDA {ebitda:.2f}M EUR, Revenue {revenue:.1f}M EUR, "
        f"Margin {margin:.1f}% — all filters pass"
    )


def stage1_financial_screen(orbis_path: str, master_path: Optional[str]) -> tuple:
    """Load Orbis, apply financial filters, dedup against master DB.
    Returns (all_df, orbis_cols).
    """
    print("STAGE 1: Financial Screen")

    orbis = load_orbis(orbis_path)
    orbis_cols = detect_orbis_columns(orbis)

    name_col = orbis_cols["name"]
    if name_col is None:
        raise RuntimeError("Cannot detect company name column. Check Orbis file has 'name' or 'company' column.")

    # ── Normalize names ───────────────────────────────────────────────────────
    orbis["normalized_name"] = orbis[name_col].apply(normalize_name)

    # ── Load master DB for dedup ──────────────────────────────────────────────
    master_names: list = []
    master_vat_set: set = set()

    if master_path:
        master = load_master(master_path)
        master_cols = detect_master_columns(master)
        if master_cols["name"]:
            master["_norm"] = master[master_cols["name"]].apply(normalize_name)
            master_names = master["_norm"].dropna().tolist()
        vat_col = master_cols.get("vat")
        if vat_col and vat_col in master.columns:
            master_vat_set = {
                str(v).strip().upper()
                for v in master[vat_col].dropna()
                if str(v).strip()
            }
    else:
        print("  No master database found — skipping duplicate check.")

    orbis_vat_col = orbis_cols.get("vat")

    # ── Duplicate detection ───────────────────────────────────────────────────
    dup_flags = []
    for _, row in orbis.iterrows():
        norm = row["normalized_name"]
        is_dup = False

        if norm and norm in master_names:
            is_dup = True

        if not is_dup and orbis_vat_col and orbis_vat_col in orbis.columns:
            vat_val = str(row.get(orbis_vat_col, "")).strip().upper()
            if vat_val and vat_val in master_vat_set:
                is_dup = True

        if not is_dup and norm and master_names:
            result = process.extractOne(
                norm, master_names,
                scorer=fuzz.token_sort_ratio,
                score_cutoff=FUZZY_THRESHOLD,
            )
            if result is not None:
                is_dup = True

        dup_flags.append(is_dup)

    orbis["duplicate_flag"] = dup_flags

    # ── Extract financial values ──────────────────────────────────────────────
    def get_latest(df, col_list):
        for col in col_list:
            s = to_numeric_millions(df[col], col)
            if s.notna().any():
                return s
        return pd.Series([np.nan] * len(df), index=df.index)

    rev_cols    = orbis_cols["revenue_cols"]
    ebitda_cols = orbis_cols["ebitda_cols"]
    margin_cols = orbis_cols["margin_cols"]

    orbis["ebitda_m"]  = get_latest(orbis, ebitda_cols)  if ebitda_cols  else np.nan
    orbis["revenue_m"] = get_latest(orbis, rev_cols)     if rev_cols     else np.nan
    orbis["margin_pct"]= get_latest(orbis, margin_cols)  if margin_cols  else np.nan

    # Derive margin from EBITDA/revenue if missing
    missing_margin = orbis["margin_pct"].isna()
    have_both = orbis["ebitda_m"].notna() & orbis["revenue_m"].notna() & (orbis["revenue_m"] != 0)
    orbis.loc[missing_margin & have_both, "margin_pct"] = (
        orbis.loc[missing_margin & have_both, "ebitda_m"]
        / orbis.loc[missing_margin & have_both, "revenue_m"] * 100
    )

    # Rescale ratio-form margin (e.g. 0.185 → 18.5)
    if orbis["margin_pct"].notna().any() and orbis["margin_pct"].dropna().abs().median() < 2:
        orbis["margin_pct"] = orbis["margin_pct"] * 100

    # ── Declining trend detection ─────────────────────────────────────────────
    rev_year_cols    = orbis_cols["revenue_year_cols"]
    ebitda_year_cols = orbis_cols["ebitda_year_cols"]

    rev_declining_flags    = [False] * len(orbis)
    ebitda_declining_flags = [False] * len(orbis)

    if len(rev_year_cols) >= DECLINING_YEARS:
        rev_matrix = [to_numeric_millions(orbis[c], c) for c in rev_year_cols]
        for i in range(len(orbis)):
            rev_declining_flags[i] = is_declining([m.iloc[i] for m in rev_matrix])

    if len(ebitda_year_cols) >= DECLINING_YEARS:
        ebitda_matrix = [to_numeric_millions(orbis[c], c) for c in ebitda_year_cols]
        for i in range(len(orbis)):
            ebitda_declining_flags[i] = is_declining([m.iloc[i] for m in ebitda_matrix])

    orbis["revenue_declining"] = rev_declining_flags
    orbis["ebitda_declining"]  = ebitda_declining_flags

    # ── Classify each company ────────────────────────────────────────────────
    statuses, reasons = [], []
    for _, row in orbis.iterrows():
        if row["duplicate_flag"]:
            statuses.append("duplicate")
            reasons.append("Already in master database")
            continue
        status, reason = classify_company({
            "ebitda":             row["ebitda_m"],
            "revenue":            row["revenue_m"],
            "margin":             row["margin_pct"],
            "ebitda_declining":   row["ebitda_declining"],
            "revenue_declining":  row["revenue_declining"],
        })
        statuses.append(status)
        reasons.append(reason)

    orbis["preliminary_status"] = statuses
    orbis["status_reason"]      = reasons

    # ── Summary ───────────────────────────────────────────────────────────────
    counts = orbis["preliminary_status"].value_counts()
    n_pass = counts.get("send", 0) + counts.get("review", 0)
    n_dup  = counts.get("duplicate", 0)
    n_rej  = counts.get("reject", 0)
    n_dec  = counts.get("declining", 0)
    n_fail = len(orbis) - n_pass - n_dup - n_rej - n_dec

    print_stage_banner("STAGE 1 COMPLETE — Financial Screen", [
        f"Input:       {len(orbis):,} companies",
        f"Pass (send/review): {n_pass:,} companies",
        f"Duplicates:  {n_dup:,}",
        f"Rejected:    {n_rej:,}",
        f"Declining:   {n_dec:,}",
        f"Other:       {n_fail:,}",
    ])

    return orbis, orbis_cols


# ══════════════════════════════════════════════════════════════════════════════
# ── Stage 2: Score ────────────────────────────────────────────────────────────
# ══════════════════════════════════════════════════════════════════════════════

def lookup_nace(code) -> dict:
    code_str = str(code).strip().split(".")[0].zfill(4)
    if code_str in NACE_SCORES:
        return NACE_SCORES[code_str]
    division = code_str[:2]
    if division in NACE_SCORES:
        return NACE_SCORES[division]
    return {"industry": 1, "revenue_quality": 1, "label": f"Unknown NACE {code_str}"}


def score_size(ebitda_m: float, revenue_m: float) -> int:
    if pd.isna(ebitda_m) or pd.isna(revenue_m):
        return 1
    ebitda_ok  = 1.0 <= ebitda_m  <= 5.0
    revenue_ok = 5.0 <= revenue_m <= 25.0
    if ebitda_ok and revenue_ok:
        return 3
    ebitda_edge  = 0.6 <= ebitda_m  <= 9.0
    revenue_edge = 3.0 <= revenue_m <= 40.0
    if ebitda_edge and revenue_edge:
        return 2
    return 1


def score_margin(margin_pct: float) -> int:
    if pd.isna(margin_pct):
        return 1
    if margin_pct >= 20.0:
        return 3
    if margin_pct >= 15.0:
        return 2
    if margin_pct >= 10.0:
        return 1
    return 1


def score_growth(rev_vals: list, ebitda_vals: list) -> int:
    def is_growing(values):
        valid = [v for v in values if pd.notna(v)]
        if len(valid) < 2:
            return None
        seq = list(reversed(valid))
        return all(seq[i + 1] >= seq[i] for i in range(len(seq) - 1))

    rev_growth    = is_growing(rev_vals)
    ebitda_growth = is_growing(ebitda_vals)

    if rev_growth is None and ebitda_growth is None:
        return 1
    if rev_growth is False or ebitda_growth is False:
        return 0
    if rev_growth is True and ebitda_growth is True:
        return 3
    return 2


def score_employees(count) -> int:
    if pd.isna(count):
        return 1
    count = float(count)
    if 10 <= count <= 100:
        return 3
    if 100 < count <= 250:
        return 2
    return 1


def stage2_score(all_df: pd.DataFrame, orbis_cols: dict) -> pd.DataFrame:
    """Score companies with preliminary_status 'send' or 'review'. Modifies all_df in place."""
    print("STAGE 2: Score")

    scored_mask = all_df["preliminary_status"].isin(["send", "review"])
    scored_idx  = all_df[scored_mask].index

    if len(scored_idx) == 0:
        print("  No companies to score.")
        return all_df

    col_nace      = orbis_cols["nace"]
    col_employees = orbis_cols["employees"]

    rev_year_cols    = orbis_cols["revenue_year_cols"]
    ebitda_year_cols = orbis_cols["ebitda_year_cols"]

    rev_matrix    = [to_numeric_millions(all_df[c], c) for c in rev_year_cols]    if len(rev_year_cols) >= 2    else []
    ebitda_matrix = [to_numeric_millions(all_df[c], c) for c in ebitda_year_cols] if len(ebitda_year_cols) >= 2 else []

    employees_s = pd.to_numeric(all_df[col_employees], errors="coerce") if col_employees else pd.Series(np.nan, index=all_df.index)

    score_cols = {
        "score_industry":        [],
        "score_revenue_quality": [],
        "score_size":            [],
        "score_margin":          [],
        "score_growth":          [],
        "score_employees":       [],
        "total_score":           [],
        "recommended_action":    [],
        "nace_label":            [],
    }

    for idx in scored_idx:
        row = all_df.loc[idx]
        nace_val   = row[col_nace] if col_nace else None
        nace_entry = lookup_nace(nace_val) if nace_val else {"industry": 1, "revenue_quality": 1, "label": "Unknown"}

        s_industry = nace_entry["industry"]
        s_rev_qual = nace_entry["revenue_quality"]
        s_size     = score_size(row["ebitda_m"], row["revenue_m"])
        s_margin   = score_margin(row["margin_pct"])

        rev_vals    = [m.loc[idx] for m in rev_matrix]    if rev_matrix    else []
        ebitda_vals = [m.loc[idx] for m in ebitda_matrix] if ebitda_matrix else []
        s_growth    = score_growth(rev_vals, ebitda_vals)

        s_employees = score_employees(employees_s.loc[idx])

        raw = (
            s_industry  * WEIGHTS["industry"]        +
            s_rev_qual  * WEIGHTS["revenue_quality"] +
            s_size      * WEIGHTS["size"]            +
            s_margin    * WEIGHTS["margin"]          +
            s_growth    * WEIGHTS["growth"]          +
            s_employees * WEIGHTS["employees"]
        )
        total = round((raw / MAX_RAW) * 100, 1)

        action = "send" if total >= SEND_THRESHOLD else ("review" if total >= REVIEW_THRESHOLD else "deprioritize")

        score_cols["score_industry"].append(s_industry)
        score_cols["score_revenue_quality"].append(s_rev_qual)
        score_cols["score_size"].append(s_size)
        score_cols["score_margin"].append(s_margin)
        score_cols["score_growth"].append(s_growth)
        score_cols["score_employees"].append(s_employees)
        score_cols["total_score"].append(total)
        score_cols["recommended_action"].append(action)
        score_cols["nace_label"].append(nace_entry["label"])

    for col, vals in score_cols.items():
        all_df.loc[scored_idx, col] = vals

    counts = all_df.loc[scored_idx, "recommended_action"].value_counts()
    print_stage_banner("STAGE 2 COMPLETE — Scoring", [
        f"Companies scored:  {len(scored_idx):,}",
        f"  → SEND (≥{SEND_THRESHOLD:.0f}):       {counts.get('send', 0):,}",
        f"  → REVIEW ({REVIEW_THRESHOLD:.0f}–{SEND_THRESHOLD-1:.0f}):  {counts.get('review', 0):,}",
        f"  → DEPRIORITIZE (<{REVIEW_THRESHOLD:.0f}): {counts.get('deprioritize', 0):,}",
    ])

    return all_df


# ══════════════════════════════════════════════════════════════════════════════
# ── Stage 3: Web Intelligence (parallel) ─────────────────────────────────────
# ══════════════════════════════════════════════════════════════════════════════

def is_placeholder(url) -> bool:
    if not isinstance(url, str):
        return True
    url = url.strip().lower()
    if not url or url in ("n.a.", "na", "n/a", "-", "none", "nan", "not available"):
        return True
    if not url.startswith(("http://", "https://", "www.")):
        return True
    return False


def validate_url(url: str) -> bool:
    if not url.startswith(("http://", "https://")):
        url = "https://" + url
    for verify_ssl in (True, False):
        try:
            resp = requests.head(url, timeout=HTTP_TIMEOUT, allow_redirects=True,
                                 headers=SCRAPE_HEADERS, verify=verify_ssl)
            return resp.status_code < 500
        except requests.exceptions.SSLError:
            if verify_ssl:
                continue
            return False
        except Exception:
            return False
    return False


def is_blacklisted(url: str) -> bool:
    try:
        host = urlparse(url).netloc.lower().removeprefix("www.")
        return any(host == bd or host.endswith("." + bd) for bd in BLACKLIST_DOMAINS)
    except Exception:
        return True


def pick_best_url(candidates: list, prefer_it: bool = True) -> Optional[str]:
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


def strip_suffixes_for_search(name: str) -> str:
    cleaned = SUFFIX_PATTERN.sub("", name).strip().strip(".,")
    return re.sub(r"\s+", " ", cleaned).strip()


def _search_ddg(query: str, num_results: int = 10) -> list:
    """DuckDuckGo search via ddgs. Returns list of URLs."""
    try:
        from ddgs import DDGS
        results = list(DDGS().text(query, max_results=num_results))
        return [r["href"] for r in results if "href" in r]
    except Exception:
        return []


def _search_google(query: str, num_results: int = 10) -> list:
    """Google search via googlesearch-python. Returns list of URLs."""
    try:
        from googlesearch import search
        return list(search(query, num_results=num_results))
    except Exception:
        return []


def web_search(query: str, num_results: int = 10) -> list:
    """Run search query, DDG first then Google fallback. Thread-safe."""
    with _SEARCH_SEM:
        time.sleep(random.uniform(SEARCH_DELAY_MIN, SEARCH_DELAY_MAX))
        results = _search_ddg(query, num_results)
        if results:
            return results
        time.sleep(GOOGLE_RETRY_WAIT)
        results = _search_google(query, num_results)
        return results


def find_url(company_name: str, orbis_url=None) -> tuple:
    """Return (url, source). Source: 'orbis' | 'google' | 'not_found'."""
    if not is_placeholder(orbis_url):
        url = str(orbis_url).strip()
        if not url.startswith(("http://", "https://")):
            url = "https://" + url
        if validate_url(url):
            return url, "orbis"

    clean = strip_suffixes_for_search(company_name)

    # Try site:.it first
    results = web_search(f'"{clean}" site:.it')
    best = pick_best_url(results, prefer_it=True)
    if best:
        return best, "search"

    # Fall back to open search
    results = web_search(f'"{clean}"')
    best = pick_best_url(results, prefer_it=False)
    if best:
        return best, "search"

    return None, "not_found"


def extract_text(soup: BeautifulSoup) -> str:
    for tag in soup(["script", "style", "noscript", "iframe"]):
        tag.decompose()

    title = soup.title.string.strip() if soup.title and soup.title.string else ""
    meta_desc = ""
    meta_tag = soup.find("meta", attrs={"name": re.compile(r"description", re.I)})
    if meta_tag and meta_tag.get("content"):
        meta_desc = meta_tag["content"].strip()

    nav_items = " | ".join(
        a.get_text(strip=True) for a in soup.select("nav a") if a.get_text(strip=True)
    )

    body_lines = []
    for tag in soup.find_all(["h1", "h2", "h3", "p", "li"]):
        text = tag.get_text(separator=" ", strip=True)
        if text and not BOILERPLATE_RE.search(text) and len(text) > 15:
            body_lines.append(text)

    parts = []
    if title:    parts.append(f"TITLE: {title}")
    if meta_desc: parts.append(f"META: {meta_desc}")
    if nav_items: parts.append(f"NAV: {nav_items}")
    parts.extend(body_lines)
    return "\n".join(parts)


def find_content_subpage(base_url: str, soup: BeautifulSoup) -> Optional[str]:
    base_domain = urlparse(base_url).netloc
    best_url, best_score = None, 0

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
        score = sum(1 for kw in CONTENT_PAGE_KEYWORDS if kw in combined)
        if score > best_score:
            best_score, best_url = score, abs_url

    return best_url if best_score > 0 else None


def scrape_website(url: str) -> tuple:
    """Return (status, text). Scrapes homepage + best content subpage."""
    for verify_ssl in (True, False):
        try:
            resp = requests.get(url, headers=SCRAPE_HEADERS, timeout=HTTP_TIMEOUT, verify=verify_ssl)
            resp.raise_for_status()
            break
        except requests.exceptions.SSLError:
            if verify_ssl:
                continue
            return "scrape_failed", ""
        except Exception:
            return "scrape_failed", ""
    else:
        return "scrape_failed", ""

    try:
        soup = BeautifulSoup(resp.content, "html.parser")
        homepage_text = extract_text(soup)

        subpage_text = ""
        subpage_url  = find_content_subpage(url, soup)
        if subpage_url:
            try:
                sub = requests.get(subpage_url, headers=SCRAPE_HEADERS,
                                   timeout=HTTP_TIMEOUT, verify=False)
                sub.raise_for_status()
                subpage_text = extract_text(BeautifulSoup(sub.content, "html.parser"))
            except Exception:
                pass

        full_text = homepage_text
        if subpage_text:
            full_text += "\n\n--- [services/about page] ---\n\n" + subpage_text
        return "success", full_text[:MAX_TEXT_CHARS]
    except Exception:
        return "scrape_failed", ""


def classify_with_claude(client: anthropic.Anthropic, website_text: str) -> dict:
    prompt = CLASSIFY_PROMPT.format(website_text=website_text)
    msg = client.messages.create(
        model=CLAUDE_MODEL,
        max_tokens=512,
        messages=[{"role": "user", "content": prompt}],
    )
    raw = msg.content[0].text.strip()
    json_match = re.search(r"\{.*\}", raw, re.DOTALL)
    if json_match:
        return json.loads(json_match.group())
    raise ValueError(f"Could not parse JSON from Claude response: {raw[:200]}")


def process_one_company(
    company_name: str,
    orbis_url,
    cache: dict,
    cache_lock: threading.Lock,
    client: Optional[anthropic.Anthropic],
) -> dict:
    """Full pipeline for one company: find URL → scrape → classify. Returns result dict."""
    result = {
        "website_found":             None,
        "url_source":                "not_found",
        "scrape_status":             "not_found",
        "what_they_sell":            None,
        "customer_type":             None,
        "customer_industries":       None,
        "recurring_signals":         None,
        "transactional_signals":     None,
        "website_revenue_quality":   None,
        "website_confidence":        None,
        "website_summary":           None,
        "score_revenue_quality_final": None,
    }

    url, source = find_url(company_name, orbis_url)
    result["url_source"] = source

    if url is None:
        result["scrape_status"] = "not_found"
        return result

    result["website_found"] = url

    # Check cache
    with cache_lock:
        cached = cache.get(url)

    if cached is not None:
        result.update(cached)
        return result

    # Scrape
    scrape_status, website_text = scrape_website(url)
    result["scrape_status"] = scrape_status

    if scrape_status == "success" and website_text.strip() and client is not None:
        try:
            classification = classify_with_claude(client, website_text)
            result["what_they_sell"]          = classification.get("what_they_sell")
            result["customer_type"]           = classification.get("customer_type")
            result["customer_industries"]     = classification.get("customer_industries")
            result["recurring_signals"]       = classification.get("recurring_signals")
            result["transactional_signals"]   = classification.get("transactional_signals")
            result["website_revenue_quality"] = classification.get("revenue_quality")
            result["website_confidence"]      = classification.get("confidence")
            result["website_summary"]         = classification.get("one_line_summary")
        except Exception as e:
            pass  # leave classification fields as None; don't crash

    # Write to cache (scrape result, regardless of classification success)
    cache_entry = {k: result[k] for k in result if k != "score_revenue_quality_final"}
    with cache_lock:
        cache[url] = cache_entry
    return result


def stage3_web_intelligence(
    all_df: pd.DataFrame,
    name_col: str,
    orbis_cols: dict,
    pipeline_dir: Path,
    limit: Optional[int],
    client: Optional[anthropic.Anthropic],
) -> pd.DataFrame:
    """Parallel URL discovery + scraping + classification for send-list companies."""
    print("STAGE 3: Web Intelligence")

    send_mask = all_df["recommended_action"] == "send"
    send_df   = all_df[send_mask].sort_values("total_score", ascending=False)

    if limit:
        send_df = send_df.head(limit)

    total = len(send_df)
    if total == 0:
        print("  No companies in send list — skipping web intelligence.")
        return all_df

    print(f"  Processing {total} companies with {MAX_WORKERS} parallel workers.\n")

    website_col = orbis_cols.get("website")

    # Load cache
    cache_path = pipeline_dir / "cache.json"
    cache: dict = {}
    if cache_path.exists():
        try:
            cache = json.loads(cache_path.read_text(encoding="utf-8"))
        except Exception:
            cache = {}

    cache_lock   = threading.Lock()
    counter      = [0]
    counter_lock = threading.Lock()
    print_lock   = threading.Lock()
    failures     = []

    def save_cache():
        try:
            cache_path.write_text(json.dumps(cache, ensure_ascii=False, indent=2), encoding="utf-8")
        except Exception:
            pass

    def process_task(args):
        idx, company, orbis_url = args
        result = process_one_company(company, orbis_url, cache, cache_lock, client)

        with cache_lock:
            save_cache()

        with counter_lock:
            counter[0] += 1
            n = counter[0]

        url_str  = result.get("website_found") or "not found"
        web_qual = result.get("website_revenue_quality") or ""
        conf     = result.get("website_confidence") or ""
        qual_str = f"{web_qual} ({conf})" if web_qual else "not classified"

        with print_lock:
            if url_str != "not found":
                print(f"[{n:>3}/{total}] {company[:55]:<55}  →  {url_str[:50]:<50}  →  {qual_str}")
            else:
                print(f"[{n:>3}/{total}] {company[:55]:<55}  →  not found")

        return idx, result

    tasks = [
        (idx, str(row[name_col]).strip(), row[website_col] if website_col else None)
        for idx, row in send_df.iterrows()
    ]

    results_map = {}
    with ThreadPoolExecutor(max_workers=MAX_WORKERS) as executor:
        futures = {executor.submit(process_task, t): t for t in tasks}
        for future in as_completed(futures):
            idx, result = future.result()
            results_map[idx] = result

    # Write results back to all_df
    web_cols = [
        "website_found", "url_source", "scrape_status",
        "what_they_sell", "customer_type", "customer_industries",
        "recurring_signals", "transactional_signals",
        "website_revenue_quality", "website_confidence", "website_summary",
    ]
    for col in web_cols:
        if col not in all_df.columns:
            all_df[col] = None
        # Ensure object dtype so string values can be written back (fixes rerun from processed.xlsx)
        if all_df[col].dtype != object:
            all_df[col] = all_df[col].astype(object)

    for idx, result in results_map.items():
        for col in web_cols:
            all_df.at[idx, col] = result.get(col)

        # Ensure score_revenue_quality_final column exists with numeric dtype
        if "score_revenue_quality_final" not in all_df.columns:
            all_df["score_revenue_quality_final"] = np.nan

        # Adjust revenue quality score if high-confidence website signal
        nace_score = safe_f(all_df.at[idx, "score_revenue_quality"], 1)
        web_qual   = str(result.get("website_revenue_quality") or "").strip().lower()
        conf       = str(result.get("website_confidence")      or "").strip().lower()
        mapped     = REVENUE_QUALITY_SCORE.get(web_qual)

        if conf == "high" and mapped is not None:
            all_df.at[idx, "score_revenue_quality_final"] = float(mapped)
        else:
            all_df.at[idx, "score_revenue_quality_final"] = nace_score

        if result.get("website_found") is None:
            failures.append(str(all_df.at[idx, name_col]))

    # Fill score_revenue_quality_final for companies not processed in stage 3
    all_df["score_revenue_quality_final"] = all_df["score_revenue_quality_final"].fillna(
        all_df["score_revenue_quality"]
    )

    # Write failures list
    failures_path = pipeline_dir / "url_failures.txt"
    try:
        failures_path.write_text("\n".join(failures), encoding="utf-8")
    except Exception:
        pass

    n_found    = sum(1 for r in results_map.values() if r.get("website_found"))
    n_scrape_ok = sum(1 for r in results_map.values() if r.get("scrape_status") == "success")
    n_not_found = len(failures)

    print_stage_banner("STAGE 3 COMPLETE — Web Intelligence", [
        f"Companies processed:  {total:,}",
        f"  URLs found:         {n_found:,}",
        f"  Scraped OK:         {n_scrape_ok:,}",
        f"  Not found:          {n_not_found:,}",
    ])

    return all_df


# ══════════════════════════════════════════════════════════════════════════════
# ── Stage 4: Final Output ─────────────────────────────────────════════════════
# ══════════════════════════════════════════════════════════════════════════════

def compute_final_score(row) -> float:
    rev_qual = safe_f(row.get("score_revenue_quality_final") or row.get("score_revenue_quality"), 1)
    raw = (
        safe_f(row.get("score_industry"))  * WEIGHTS["industry"]        +
        rev_qual                           * WEIGHTS["revenue_quality"] +
        safe_f(row.get("score_size"))      * WEIGHTS["size"]            +
        safe_f(row.get("score_margin"))    * WEIGHTS["margin"]          +
        safe_f(row.get("score_growth"))    * WEIGHTS["growth"]          +
        safe_f(row.get("score_employees")) * WEIGHTS["employees"]
    )
    return round((raw / MAX_RAW) * 100, 1)


def get_action(row) -> str:
    fs       = row.get("final_score", 0) or 0
    web_qual = str(row.get("website_revenue_quality") or "").strip().lower()
    status   = str(row.get("scrape_status")           or "").strip().lower()

    if fs >= SEND_THRESHOLD:
        if status in ("scrape_failed", "not_found", "not_processed", "") or web_qual in NO_SIGNAL_QUALITIES:
            return "SEND (no website)"
        if web_qual in SEND_QUALITIES:
            return "SEND"
        return "REVIEW"
    if fs >= REVIEW_THRESHOLD:
        return "REVIEW"
    return "DEPRIORITIZE"


def format_eur_m(val_millions) -> str:
    try:
        v = float(val_millions)
        if v >= 1.0:
            return f"EUR {v:,.1f}M"
        return f"EUR {v * 1000:,.0f}K"
    except (TypeError, ValueError):
        return "N/A"


def build_rationale_prompt(row, name_col, revenue_col, ebitda_col, margin_col) -> str:
    def safe(key, default="N/A"):
        v = row.get(key)
        return str(v) if v is not None and str(v).lower() not in ("nan", "none", "") else default

    margin_val = row.get(margin_col) if margin_col else None
    try:
        margin_str = f"{float(margin_val):.1f}%"
    except (TypeError, ValueError):
        margin_str = "N/A"

    rev_raw = row.get(revenue_col) if revenue_col else None
    ebt_raw = row.get(ebitda_col)  if ebitda_col  else None

    return RATIONALE_TEMPLATE.format(
        name           = str(row.get(name_col) or "Unknown")[:80],
        nace_label     = safe("nace_label"),
        what_they_sell = safe("what_they_sell"),
        web_quality    = safe("website_revenue_quality", "not assessed"),
        revenue        = format_eur_m(rev_raw),
        ebitda         = format_eur_m(ebt_raw),
        margin         = margin_str,
        final_score    = f"{row.get('final_score', 0):.1f}",
        action         = row.get("recommended_action_final", ""),
    )


def generate_rationales(send_df: pd.DataFrame, client: anthropic.Anthropic,
                        name_col, revenue_col, ebitda_col, margin_col) -> list:
    rationales = []
    total = len(send_df)
    batch_size = 20
    for i, (_, row) in enumerate(send_df.iterrows()):
        prompt = build_rationale_prompt(row, name_col, revenue_col, ebitda_col, margin_col)
        try:
            msg = client.messages.create(
                model=CLAUDE_MODEL,
                max_tokens=200,
                system=RATIONALE_SYSTEM,
                messages=[{"role": "user", "content": prompt}],
            )
            text = msg.content[0].text.strip()
        except Exception as exc:
            text = f"[Error: {exc}]"
        rationales.append(text)
        name_preview = str(row.get(name_col, ""))[:50]
        print(f"  [{i + 1}/{total}] {name_preview}")
        if (i + 1) % batch_size == 0 and (i + 1) < total:
            print(f"  — batch of {batch_size} done, pausing 2s …")
            time.sleep(2.0)
    return rationales


def _fill(hex_color: str) -> PatternFill:
    return PatternFill(start_color=hex_color, end_color=hex_color, fill_type="solid")


ACTION_FILLS = {
    "SEND":              _fill(CLR_GREEN),
    "SEND (no website)": _fill(CLR_YELLOW),
    "REVIEW":            _fill(CLR_YELLOW),
    "DEPRIORITIZE":      _fill(CLR_GREY),
    "send":              _fill(CLR_GREEN),
    "review":            _fill(CLR_YELLOW),
    "deprioritize":      _fill(CLR_GREY),
}


def format_sheet(ws, action_col_letter: str):
    max_row = ws.max_row
    max_col = ws.max_column

    for cell in ws[1]:
        cell.fill      = _fill(CLR_HEADER)
        cell.font      = Font(bold=True, color=CLR_WHITE)
        cell.alignment = Alignment(wrap_text=True, vertical="center")
    ws.row_dimensions[1].height = 30
    ws.freeze_panes = "A2"

    for row_num in range(2, max_row + 1):
        action_val = str(ws[f"{action_col_letter}{row_num}"].value or "").strip()
        row_fill   = ACTION_FILLS.get(action_val)
        if row_fill is None:
            continue
        for col_num in range(1, max_col + 1):
            ws.cell(row=row_num, column=col_num).fill = row_fill

    for col_cells in ws.columns:
        col_letter = get_column_letter(col_cells[0].column)
        max_len = max(
            (len(str(cell.value)) for cell in col_cells if cell.value is not None),
            default=8,
        )
        ws.column_dimensions[col_letter].width = min(max_len + 2, 55)


def stage4_output(
    all_df: pd.DataFrame,
    scored_mask: pd.Series,
    prefix: str,
    out_dir: Path,
    name_col: str,
    orbis_cols: dict,
    no_rationale: bool,
    client: Optional[anthropic.Anthropic],
) -> None:
    print("STAGE 4: Final Output")

    # Detect display columns
    nace_col    = orbis_cols.get("nace")
    city_col    = orbis_cols.get("city")
    revenue_col = (orbis_cols["revenue_cols"] or [None])[0]
    ebitda_col  = (orbis_cols["ebitda_cols"]  or [None])[0]
    margin_col  = (orbis_cols["margin_cols"]  or [None])[0]

    # Use computed columns for display where original is in th EUR (already in millions)
    use_rev_col = "revenue_m"
    use_ebt_col = "ebitda_m"
    use_mrg_col = "margin_pct"

    # Recalculate final score for all scored companies
    for idx in all_df[scored_mask].index:
        all_df.at[idx, "final_score"] = compute_final_score(all_df.loc[idx])

    # Assign final action
    for idx in all_df[scored_mask].index:
        all_df.at[idx, "recommended_action_final"] = get_action(all_df.loc[idx])

    # Generate rationales for SEND companies
    send_final_mask = all_df["recommended_action_final"].isin(["SEND", "SEND (no website)"])
    if not no_rationale and client is not None and send_final_mask.any():
        send_for_rationale = all_df[send_final_mask].sort_values("final_score", ascending=False)
        print(f"\n  Generating rationales for {len(send_for_rationale)} SEND companies …")
        rationales = generate_rationales(
            send_for_rationale, client, name_col,
            use_rev_col, use_ebt_col, use_mrg_col,
        )
        all_df.loc[send_for_rationale.index, "final_rationale"] = rationales
    else:
        if "final_rationale" not in all_df.columns:
            all_df["final_rationale"] = ""

    all_df.sort_values("final_score", ascending=False, inplace=True, na_position="last")

    # ── Write processed.xlsx (update with web + final columns) ───────────────
    processed_path = out_dir / f"{prefix} processed.xlsx"
    all_df.to_excel(str(processed_path), index=False, engine="openpyxl")
    print(f"  Updated processed.xlsx: {processed_path.name}")

    # ── Build SEND LIST display df ────────────────────────────────────────────
    scored_df   = all_df[scored_mask].copy()
    send_df_out = scored_df[scored_df["recommended_action_final"].isin(["SEND", "SEND (no website)"])].copy()

    # Format monetary columns
    send_df_out["_rev_fmt"]  = send_df_out[use_rev_col].apply(format_eur_m)
    send_df_out["_ebt_fmt"]  = send_df_out[use_ebt_col].apply(format_eur_m)
    send_df_out["_mrg_fmt"]  = send_df_out[use_mrg_col].apply(
        lambda x: f"{x:.1f}%" if pd.notna(x) else "N/A"
    )

    send_col_map = [
        ("Company Name",       name_col),
        ("City / Region",      city_col),
        ("NACE Code",          nace_col),
        ("NACE Description",   "nace_label"),
        ("Revenue (EUR)",      "_rev_fmt"),
        ("EBITDA (EUR)",       "_ebt_fmt"),
        ("EBITDA Margin (%)",  "_mrg_fmt"),
        ("Final Score",        "final_score"),
        ("Recommended Action", "recommended_action_final"),
        ("Website",            "website_found"),
        ("What They Sell",     "what_they_sell"),
        ("Customer Type",      "customer_type"),
        ("Revenue Quality",    "website_revenue_quality"),
        ("Final Rationale",    "final_rationale"),
    ]

    selected_src, selected_labels = [], []
    for label, src in send_col_map:
        if src and src in send_df_out.columns:
            selected_src.append(src)
            selected_labels.append(label)

    send_display = send_df_out[selected_src].copy()
    send_display.columns = selected_labels

    # ALL COMPANIES sheet: all scored, all columns
    all_display = scored_df.copy()

    # ── Write output.xlsx ─────────────────────────────────────────────────────
    output_path = out_dir / f"{prefix} output.xlsx"
    with pd.ExcelWriter(str(output_path), engine="openpyxl") as writer:
        send_display.to_excel(writer, sheet_name="SEND LIST",     index=False)
        all_display.to_excel( writer, sheet_name="ALL COMPANIES", index=False)

    wb = load_workbook(str(output_path))

    ws_send = wb["SEND LIST"]
    if "Recommended Action" in list(send_display.columns):
        send_action_letter = get_column_letter(list(send_display.columns).index("Recommended Action") + 1)
        format_sheet(ws_send, send_action_letter)

    ws_all = wb["ALL COMPANIES"]
    if "recommended_action_final" in list(all_display.columns):
        all_action_letter = get_column_letter(list(all_display.columns).index("recommended_action_final") + 1)
        format_sheet(ws_all, all_action_letter)

    wb.save(str(output_path))

    # ── Summary ───────────────────────────────────────────────────────────────
    counts   = scored_df["recommended_action_final"].value_counts()
    n_send   = counts.get("SEND", 0)
    n_nw     = counts.get("SEND (no website)", 0)
    n_review = counts.get("REVIEW", 0)
    n_depri  = counts.get("DEPRIORITIZE", 0)

    print_stage_banner("STAGE 4 COMPLETE — Final Output", [
        f"SEND:               {n_send:,}",
        f"SEND (no website):  {n_nw:,}",
        f"REVIEW:             {n_review:,}",
        f"DEPRIORITIZE:       {n_depri:,}",
        f"",
        f"→ {output_path.name}",
        f"→ {processed_path.name}",
    ])


# ══════════════════════════════════════════════════════════════════════════════
# ── Main ──────────────────────────────────────────────────────────────────────
# ══════════════════════════════════════════════════════════════════════════════

def main():
    parser = argparse.ArgumentParser(
        description="Search Fund Sourcing Pipeline — single-script rebuild",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  python pipeline.py --orbis "Food Production Processing (orbis).xlsx" --prefix FPP
  python pipeline.py --orbis myfile.xlsx --prefix XYZ --skip-web
  python pipeline.py --orbis myfile.xlsx --prefix XYZ --limit 20
  python pipeline.py --orbis myfile.xlsx --prefix XYZ --master-db ../Niche_Database.csv
        """,
    )
    parser.add_argument("--orbis",       required=True, help="Path to Orbis/AIDA Excel export")
    parser.add_argument("--prefix",      required=True, help="Short output file prefix (e.g. FPP)")
    parser.add_argument("--skip-web",    action="store_true", help="Skip web intelligence (no API calls)")
    parser.add_argument("--no-rationale",action="store_true", help="Skip rationale generation")
    parser.add_argument("--limit",       type=int, default=None, help="Limit web processing to top N companies")
    parser.add_argument("--master-db",   default=None, help="Path to master database (auto-detected if omitted)")
    args = parser.parse_args()

    # ── Resolve paths ─────────────────────────────────────────────────────────
    orbis_path = Path(args.orbis).resolve()
    if not orbis_path.exists():
        print(f"ERROR: Orbis file not found: {orbis_path}")
        sys.exit(1)

    out_dir      = orbis_path.parent
    pipeline_dir = out_dir / ".pipeline"
    pipeline_dir.mkdir(exist_ok=True)

    processed_path = out_dir / f"{args.prefix} processed.xlsx"

    # ── Master DB ─────────────────────────────────────────────────────────────
    master_path = None
    if args.master_db:
        master_path = Path(args.master_db).resolve()
        if not master_path.exists():
            print(f"WARNING: Master DB not found at {master_path} — skipping dedup.")
            master_path = None
    else:
        master_path = find_master_db(out_dir)
        if master_path:
            print(f"Auto-detected master database: {master_path}")
        else:
            print("No master database found — skipping duplicate check.")

    # ── API key check ─────────────────────────────────────────────────────────
    api_key  = os.environ.get("ANTHROPIC_API_KEY")
    need_api = not (args.skip_web and args.no_rationale)

    if need_api and not api_key:
        print("\nERROR: ANTHROPIC_API_KEY environment variable is not set.")
        print("  Set it with:  export ANTHROPIC_API_KEY=sk-ant-...")
        print("  Or use --skip-web --no-rationale to run without API access.\n")
        sys.exit(1)

    client = anthropic.Anthropic(api_key=api_key) if api_key else None

    print(f"\n{'═' * 62}")
    print(f"  Search Fund Sourcing Pipeline")
    print(f"  Orbis file : {orbis_path.name}")
    print(f"  Prefix     : {args.prefix}")
    print(f"  Output dir : {out_dir}")
    print(f"  Skip web   : {args.skip_web}")
    print(f"  No rationale: {args.no_rationale}")
    if args.limit:
        print(f"  Limit      : {args.limit} companies")
    print(f"{'═' * 62}\n")

    # ── Stage 1: Financial Screen ─────────────────────────────────────────────
    all_df, orbis_cols = stage1_financial_screen(str(orbis_path), str(master_path) if master_path else None)
    name_col = orbis_cols["name"]

    # ── Stage 2: Score ────────────────────────────────────────────────────────
    all_df = stage2_score(all_df, orbis_cols)

    # Write initial processed.xlsx after stage 2
    all_df.to_excel(str(processed_path), index=False, engine="openpyxl")
    print(f"  → {processed_path.name} written (stage 1+2 complete)\n")

    # ── Stage 3: Web Intelligence ─────────────────────────────────────────────
    if not args.skip_web:
        all_df = stage3_web_intelligence(
            all_df, name_col, orbis_cols, pipeline_dir, args.limit, client
        )
    else:
        print("STAGE 3: Skipped (--skip-web)\n")
        all_df["score_revenue_quality_final"] = all_df.get("score_revenue_quality", pd.Series(dtype=float))

    # ── Stage 4: Final Output ─────────────────────────────────────────────────
    scored_mask = all_df["preliminary_status"].isin(["send", "review"])
    stage4_output(
        all_df, scored_mask, args.prefix, out_dir,
        name_col, orbis_cols,
        no_rationale=args.no_rationale,
        client=client if not args.no_rationale else None,
    )

    print(f"\nDone. Output files are in: {out_dir}\n")


if __name__ == "__main__":
    main()
