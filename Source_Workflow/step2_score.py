"""
Step 2: Score each non-duplicate, non-rejected company on key investment dimensions.

Usage:
    python step2_score.py [input_file] [output_scored] [output_send] [--min-score N]

Defaults:
    input_file    = step1_processed.xlsx
    output_scored = step2_scored.xlsx
    output_send   = step2_send_list.xlsx
    --min-score   = 65
"""

import argparse
import json
import re
import sys
from pathlib import Path
import pandas as pd
import numpy as np

# ── NACE Lookup Table ─────────────────────────────────────────────────────────
#
# Each entry maps a NACE code (4-digit preferred, 2-digit division fallback)
# to industry attractiveness score (1–3) and revenue quality score (1–3).
#
# Lookup priority: exact 4-digit match → 2-digit division match → default (1, 1).
# Edit this table freely; the rest of the script reads from it automatically.
#
# industry_score:
#   3 = structurally attractive: recurring B2B services, TIC, facility, compliance,
#       waste/environmental, rental, infrastructure maintenance, safety/security
#   2 = moderately attractive: specialty manufacturing (B2B, some repeat),
#       general B2B services, specialty wholesale, IT/software, health services
#   1 = unattractive: project-based, commodity, retail, hospitality, construction
#
# revenue_quality_score:
#   3 = contractual or near-contractual recurring: maintenance contracts, SaaS,
#       inspection mandates, cleaning contracts, rentals, waste collection
#   2 = repeat but not contractual: specialty distribution, B2B repeat purchase,
#       recurring visits without formal contracts
#   1 = transactional / project: custom orders, construction, one-off services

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

    # Division 37–39 — Waste, sewerage, remediation (all highly attractive)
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

    # Division 55–56 — Hospitality (unattractive)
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

    # Division 71 — Engineering and technical testing (TIC sector — very attractive)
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

    # Division 81 — Facility services (all very attractive)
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
    # Used only when no 4-digit match is found.

    "10": {"industry": 2, "revenue_quality": 2,
            "label": "Food manufacturing"},
    "11": {"industry": 2, "revenue_quality": 2,
            "label": "Beverages manufacturing"},
    "13": {"industry": 2, "revenue_quality": 2,
            "label": "Textiles manufacturing"},
    "14": {"industry": 1, "revenue_quality": 1,
            "label": "Apparel (fashion risk)"},
    "20": {"industry": 2, "revenue_quality": 2,
            "label": "Chemical manufacturing"},
    "21": {"industry": 3, "revenue_quality": 3,
            "label": "Pharmaceutical manufacturing (regulated, recurring)"},
    "22": {"industry": 2, "revenue_quality": 2,
            "label": "Rubber and plastic products"},
    "23": {"industry": 1, "revenue_quality": 1,
            "label": "Non-metallic mineral products (construction-linked)"},
    "24": {"industry": 1, "revenue_quality": 1,
            "label": "Basic metals (commodity)"},
    "25": {"industry": 2, "revenue_quality": 2,
            "label": "Fabricated metal products (B2B specialty)"},
    "26": {"industry": 2, "revenue_quality": 2,
            "label": "Electronic components and equipment"},
    "27": {"industry": 2, "revenue_quality": 2,
            "label": "Electrical equipment manufacturing"},
    "28": {"industry": 2, "revenue_quality": 1,
            "label": "Machinery manufacturing (capital goods, project-based)"},
    "29": {"industry": 1, "revenue_quality": 1,
            "label": "Motor vehicles (commodity/OEM)"},
    "33": {"industry": 2, "revenue_quality": 3,
            "label": "Repair and installation of machinery (recurring maintenance)"},
    "35": {"industry": 2, "revenue_quality": 3,
            "label": "Electricity/gas supply (regulated recurring)"},
    "36": {"industry": 3, "revenue_quality": 3,
            "label": "Water collection and supply (infrastructure recurring)"},
    "37": {"industry": 3, "revenue_quality": 3,
            "label": "Sewerage (infrastructure mandatory)"},
    "38": {"industry": 3, "revenue_quality": 3,
            "label": "Waste management (compliance-driven recurring)"},
    "39": {"industry": 3, "revenue_quality": 3,
            "label": "Remediation / environmental services"},
    "41": {"industry": 1, "revenue_quality": 1,
            "label": "Building construction (project-based)"},
    "42": {"industry": 1, "revenue_quality": 1,
            "label": "Civil engineering (project-based, cyclical)"},
    "43": {"industry": 1, "revenue_quality": 1,
            "label": "Specialised construction (project-based)"},
    "45": {"industry": 2, "revenue_quality": 2,
            "label": "Motor vehicle trade and repair"},
    "46": {"industry": 2, "revenue_quality": 2,
            "label": "Wholesale trade (B2B)"},
    "47": {"industry": 1, "revenue_quality": 1,
            "label": "Retail trade (consumer-facing)"},
    "49": {"industry": 1, "revenue_quality": 2,
            "label": "Land transport (commodity, cyclical)"},
    "52": {"industry": 2, "revenue_quality": 3,
            "label": "Warehousing and transport support"},
    "55": {"industry": 1, "revenue_quality": 1,
            "label": "Accommodation (hospitality, discretionary)"},
    "56": {"industry": 1, "revenue_quality": 1,
            "label": "Food service activities (hospitality, discretionary)"},
    "58": {"industry": 2, "revenue_quality": 2,
            "label": "Publishing (niche B2B possible)"},
    "62": {"industry": 2, "revenue_quality": 2,
            "label": "IT programming and consultancy"},
    "63": {"industry": 3, "revenue_quality": 3,
            "label": "Information service activities (data/SaaS)"},
    "68": {"industry": 1, "revenue_quality": 1,
            "label": "Real estate (capital-intensive, cyclical)"},
    "69": {"industry": 2, "revenue_quality": 3,
            "label": "Legal and accounting (recurring retainers)"},
    "70": {"industry": 2, "revenue_quality": 2,
            "label": "Management consultancy (project risk)"},
    "71": {"industry": 3, "revenue_quality": 3,
            "label": "Technical testing and engineering (TIC / inspection)"},
    "72": {"industry": 2, "revenue_quality": 2,
            "label": "Scientific R&D"},
    "73": {"industry": 2, "revenue_quality": 2,
            "label": "Advertising and market research"},
    "74": {"industry": 2, "revenue_quality": 2,
            "label": "Other professional and technical activities"},
    "75": {"industry": 3, "revenue_quality": 3,
            "label": "Veterinary activities"},
    "77": {"industry": 3, "revenue_quality": 3,
            "label": "Rental and leasing (contractual recurring)"},
    "78": {"industry": 2, "revenue_quality": 2,
            "label": "Employment activities (B2B services)"},
    "79": {"industry": 1, "revenue_quality": 1,
            "label": "Travel agencies (discretionary, cyclical)"},
    "80": {"industry": 3, "revenue_quality": 3,
            "label": "Security and investigation (contracted recurring)"},
    "81": {"industry": 3, "revenue_quality": 3,
            "label": "Facility services and cleaning (contracted recurring)"},
    "82": {"industry": 2, "revenue_quality": 2,
            "label": "Business support services (B2B)"},
    "85": {"industry": 2, "revenue_quality": 3,
            "label": "Education (recurring enrolment)"},
    "86": {"industry": 3, "revenue_quality": 3,
            "label": "Human health activities (recurring, non-discretionary)"},
    "87": {"industry": 2, "revenue_quality": 3,
            "label": "Residential care (recurring)"},
    "96": {"industry": 2, "revenue_quality": 2,
            "label": "Other personal service activities"},
}

# ── Scoring weights ───────────────────────────────────────────────────────────

WEIGHTS = {
    "industry":          1.5,   # reduced: Orbis exports are pre-filtered by industry
    "revenue_quality":   2.5,   # highest weight: primary criterion for this fund
    "size":              1.5,   # key financial discriminator
    "margin":            1.5,   # key financial discriminator
    "growth":            2.0,   # rate-based (CAGR or 1-yr); excluded from denominator when None
    "ownership":         2.5,   # acquirability + succession profile — raised: PE/multinational is a hard blocker
    "employees":         0.5,
}

MAX_RAW = sum(3 * w for w in WEIGHTS.values())   # 33.0
EBITDA_TREND_WEIGHT = 2.0   # same as growth; active only when prior-year EBITDA data is present


# ── Helpers ───────────────────────────────────────────────────────────────────

def lookup_nace(code) -> dict:
    """Return NACE scores dict for a 4-digit code, falling back to division."""
    code_str = str(code).strip().split(".")[0].zfill(4)
    if code_str in NACE_SCORES:
        return NACE_SCORES[code_str]
    division = code_str[:2]
    if division in NACE_SCORES:
        return NACE_SCORES[division]
    return {"industry": 1, "revenue_quality": 1, "label": f"Unknown NACE {code_str}"}


def score_size(ebitda_m: float, revenue_m: float) -> int:
    """
    Financial size fit: 1–3.
      3 = EBITDA EUR 2–5m AND revenue EUR 5–25m  (ideal sweet spot)
      2 = EBITDA EUR 0.6–9m AND revenue EUR 3–40m (edge of range; exceptions with
          high margin or consistent cash conversion may still be worth pursuing)
      1 = outside either bound
    """
    if pd.isna(ebitda_m) or pd.isna(revenue_m):
        return 1
    ebitda_ok = 2.0 <= ebitda_m <= 5.0
    revenue_ok = 5.0 <= revenue_m <= 25.0
    if ebitda_ok and revenue_ok:
        return 3
    ebitda_edge = 0.6 <= ebitda_m <= 9.0
    revenue_edge = 3.0 <= revenue_m <= 40.0
    if ebitda_edge and revenue_edge:
        return 2
    return 1


def score_margin(margin_pct: float) -> int:
    """
    EBITDA margin quality: 1–3.

    Sweet spot is 10–30% per Yale 'On the Nature of Economic Characteristics':
    margins below 10% leave no room for error; margins above 30% are suspect
    for underinvestment and leave nowhere to go but down.
      3 = 15–30%  (ideal)
      2 = 10–15%  (acceptable) or 30–40% (elevated, monitor for underinvestment)
      1 = <10%    (too thin) or >40% (alarm — likely underinvestment)
    """
    if pd.isna(margin_pct):
        return 1
    if 15.0 <= margin_pct <= 30.0:
        return 3
    if (10.0 <= margin_pct < 15.0) or (30.0 < margin_pct <= 40.0):
        return 2
    return 1


def score_growth(rev_cols_data: list, ebitda_cols_data: list) -> int | None:
    """
    Revenue growth score: 1–3, or None if insufficient data.

    Priority (rev_cols_data newest-first, e.g. [2025, 2024, 2023]):
      1. y0 (index 0) and y2 (index 2) both positive → 2-year CAGR = (y0/y2)^0.5 - 1
      2. y0 null/zero, y1 (index 1) and y2 (index 2) both positive → 1-yr = (y1-y2)/y2
      3. Fewer than 2 valid revenue years → 1 (penalised, not excluded)

    Returning 1 for missing data reflects Yale 'On the Nature of Economic
    Characteristics': "an absence of historical revenue growth makes any
    go-forward growth strategy less tenable and riskier." Unknown trajectory
    is a risk signal, not a neutral gap.

    Score thresholds: >= 5% → 3 | >= 0% → 2 | < 0% → 1
    """
    def _parse(v):
        try:
            f = float(v)
            return f if pd.notna(f) and f > 0 else None
        except (TypeError, ValueError):
            return None

    y0 = _parse(rev_cols_data[0]) if len(rev_cols_data) > 0 else None
    y1 = _parse(rev_cols_data[1]) if len(rev_cols_data) > 1 else None
    y2 = _parse(rev_cols_data[2]) if len(rev_cols_data) > 2 else None

    if y0 is not None and y2 is not None:
        rate = (y0 / y2) ** 0.5 - 1
    elif y0 is None and y1 is not None and y2 is not None:
        rate = (y1 - y2) / y2
    else:
        return 1  # insufficient data — unknown trajectory treated as risk

    if rate >= 0.05:
        return 3
    if rate >= 0.0:
        return 2
    return 1


def score_ebitda_trend(ebitda_vals: list) -> int | None:
    """
    EBITDA level trend: 2=improving or flat, 1=declining >10%, None=insufficient data.
    Takes EBITDA values newest-first; uses the first two valid (non-null) entries.
    """
    valid = []
    for v in ebitda_vals:
        try:
            f = float(v)
            if pd.notna(f):
                valid.append(f)
        except (TypeError, ValueError):
            pass
        if len(valid) == 2:
            break
    if len(valid) < 2:
        return None
    recent, prior = valid[0], valid[1]
    if prior <= 0:
        return None
    if recent < prior * 0.9:
        return 1
    return 2




def score_employees(count) -> int:
    """Employee count fit: 1–3."""
    if pd.isna(count):
        return 1
    count = float(count)
    if 10 <= count <= 100:
        return 3
    if 100 < count <= 250:
        return 2
    return 1


FAMILY_HOLDING_PATTERNS = [
    r'\bholding\b',
    r'\bfiduciaria\b',
    r'\bpartecipazioni\b',
    r'\bgestioni\b',
    r'\bfamiglia\b',
    r'\bimmobiliare\b',
    r'\binvestimenti\b',
    r'\bpatrimoniale\b',
]

# Second-pass PE detection used inside score_ownership.
# Catches fund-like names that weren't caught at classification time
# (e.g. Orbis SH-Type blank, or a less-known fund name not in _PE_KEYWORDS).
_PE_SOFT_PATTERNS = [
    " sgr", "sicav",
    "capital partners", "equity partners",
    "private equity", "buyout", " lbo",
    "fondo di", "fondo d'",
    "equity fund", "capital fund",
]

# Keywords that appear in Orbis GUO-Type when the ultimate owner is a company,
# not a natural person.
_GUO_COMPANY_KEYWORDS = (
    "industrial", "company", "bank", "financial", "insurance",
    "mutual", "pension", "private equity", "institutional",
    "foundation", "public authority", "state", "government",
    "self owned", "fund",
)
_GUO_PE_KEYWORDS = (
    "private equity", "bank", "financial", "insurance", "mutual", "pension",
)
_GUO_INDIVIDUAL_KEYWORDS = (
    "individual", "named", "famil", "one or more named",
    "employee", "manager", "director",
)


def _guo_entity_type(guo_type) -> str:
    """
    Classify the GUO type field into 'individual', 'company', or 'unknown'.

    Orbis GUO-Type values include strings like "One or more named individuals",
    "Industrial company", "Bank", "Private equity firms", etc.
    Returns 'individual' only when the ultimate owner is a natural person.
    Returns 'company' when it is any kind of legal entity or institution.
    Returns 'unknown' when the field is blank or unrecognised.
    """
    if not guo_type:
        return "unknown"
    guo_t = str(guo_type).lower().strip()
    if not guo_t or guo_t in ("nan", "none"):
        return "unknown"
    if any(kw in guo_t for kw in _GUO_INDIVIDUAL_KEYWORDS):
        return "individual"
    if any(kw in guo_t for kw in _GUO_COMPANY_KEYWORDS):
        return "company"
    return "unknown"


def is_family_holding(sh_name: str, guo_type: str, guo_name: str,
                      n_shareholders: int | None) -> bool:
    """
    Returns True if the direct shareholder is likely an Italian family holding vehicle.

    Conditions (all must hold):
      - GUO type is individual (the real owner is a person)
      - At most 2 recorded shareholders (no complex multi-party structure)
      - Shareholder name matches known holding patterns OR shares a surname with the GUO

    This detects the common Italian structure: individual → SRL holding → operating company.
    Treat such cases as equivalent to direct individual ownership for scoring purposes.
    """
    if not sh_name or not guo_type:
        return False

    guo_t = str(guo_type).lower().strip()
    guo_is_individual = any(kw in guo_t for kw in
                            ("individual", "named", "famil", "one or more named"))
    if not guo_is_individual:
        return False

    if n_shareholders is not None and n_shareholders > 2:
        return False

    sh_lower = str(sh_name).lower()

    if any(re.search(p, sh_lower, re.IGNORECASE) for p in FAMILY_HOLDING_PATTERNS):
        return True

    # Surname match: GUO surname appears in the shareholder company name
    # e.g. GUO "Spartaco Monica" → shareholder "Monica S.r.l."
    if guo_name:
        guo_clean = str(guo_name).strip()
        guo_parts = [p for p in guo_clean.split() if len(p) > 2]
        if any(part.lower() in sh_lower for part in guo_parts):
            return True

    return False


def get_manager_succession_flag(sh_also_manager_val) -> str:
    """
    Interprets the Orbis 'SH - Also a manager' field.

    Returns:
      'FOUNDER_ACTIVE'  — shareholder is a current manager (founder still running business)
      'FOUNDER_EXITED'  — shareholder was a previous manager (partial/full exit already)
      'UNKNOWN'         — field is empty or not present
    """
    val = str(sh_also_manager_val or "").lower().strip()
    if not val or val in ("nan", "none", ""):
        return "UNKNOWN"
    if "previous" in val:
        return "FOUNDER_EXITED"
    if "current" in val or "yes" in val:
        return "FOUNDER_ACTIVE"
    return "UNKNOWN"


def score_ownership(entity_type, n_group, n_shareholders, shareholder_type,
                    bvd_indicator=None, sh_name=None, guo_name=None,
                    guo_type=None, manager_flag="UNKNOWN") -> float:
    """
    Ownership attractiveness score: 0–3 (float).

    Core question: can we identify, reach, negotiate with, and buy control from
    the economic decision-maker through a proprietary process?

    Step 1 — resolve corporate shareholder structures.
    A single corporate shareholder where the GUO is an individual almost always
    indicates a family holding vehicle in Italian company law. Detect and reclassify
    before scoring.

    Step 2 — score on reclassified type. The GUO entity type is the decisive
    signal for corporate shareholders: if the ultimate owner is a company (not a
    person), the target is a subsidiary and is not acquirable through a proprietary
    process. Group size escalates the penalty.

    Step 3 — apply manager succession adjustment.
    A shareholder who has already exited management has reduced key-person risk
    and increased succession readiness — a marginal positive signal (+0.2, capped at 3).

    Score reference:
      3.0   Single individual or confirmed family holding vehicle — cleanest structure
      3.0   2–3 individual shareholders — small family/co-founder, straightforward
      2.5   BvD A independent, no majority shareholder recorded — likely founder-owned SME
      2.0   4–6 individual shareholders — some complexity, workable
      2.0   Corporate SH, GUO confirmed individual (family structure not pattern-matched)
      1.5   Corporate SH, GUO unknown — investigate (could still be family vehicle)
      1.5   7–10 individual shareholders — fragmented cap table
      1.0   11+ individual shareholders — institutional-level complexity
      1.0   Corporate SH, GUO is a company, small/unknown group
      0.5   PE / institutional owner (explicit SH type or GUO type = financial/PE)
      0.5   Corporate SH, GUO is a company, mid-size group (4–10 entities)
      0.0   Large corporate group (>10 entities) with corporate GUO — multinational subsidiary
      0.0   Very large group (>25 entities) regardless of GUO type
    """
    sh_type = str(shareholder_type or "unknown").lower().strip()
    bvd     = str(bvd_indicator    or "").strip().upper()

    try:
        nsh = int(float(n_shareholders))
    except (TypeError, ValueError):
        nsh = None

    try:
        grp = int(float(n_group))
    except (TypeError, ValueError):
        grp = None

    entity = str(entity_type or "").lower().strip()
    is_controlled  = "controlled" in entity or "sub" in entity
    is_independent = "independent" in entity or "single location" in entity or entity == "guo"

    # ── Hard zero: large corporate group — not an SME, not acquirable ─────────
    if grp is not None and grp > 25:
        return 0.0

    # ── Institutional / PE shareholder type (explicit Orbis classification) ───
    if sh_type == "institutional":
        return 0.5

    # ── Resolve corporate shareholder: detect Italian family holding vehicles ──
    # A single corporate SH where the GUO is an individual is almost always a
    # family holding SRL. Reclassify to individual before scoring.
    effective_type = sh_type
    if sh_type == "corporate":
        if is_family_holding(sh_name, guo_type, guo_name, nsh):
            effective_type = "individual"
            if nsh is None or nsh <= 1:
                nsh = 1

    # ── Individual owner (including reclassified family holding vehicles) ──────
    if effective_type == "individual":
        if nsh is None or nsh <= 1:
            base = 3.0    # sole owner — cleanest possible structure
        elif nsh <= 3:
            base = 3.0    # small family/co-founders — still straightforward
        elif nsh <= 6:
            base = 2.0    # multiple parties — some negotiation complexity
        elif nsh <= 10:
            base = 1.5    # fragmented cap table
        else:
            base = 1.0    # 11+ individuals — institutional-level complexity

        if manager_flag == "FOUNDER_EXITED":
            base = min(3.0, base + 0.2)  # succession already started, lower key-person risk

        return base

    # ── BvD A: fully independent, no majority shareholder recorded ────────────
    if bvd.startswith("A"):
        if nsh is None or nsh <= 2:
            return 2.5   # very likely founder-owned SME, decision-maker unconfirmed
        return 2.0       # more shareholders — more diffuse

    # ── Corporate shareholder (not reclassified as family holding) ────────────
    if effective_type == "corporate":
        sh_lower  = str(sh_name  or "").lower()
        sh_looks_pe = any(p in sh_lower for p in _PE_SOFT_PATTERNS)

        guo_class = _guo_entity_type(guo_type)
        guo_t_lower = str(guo_type or "").lower()
        guo_is_pe = any(kw in guo_t_lower for kw in _GUO_PE_KEYWORDS)

        if nsh is None or nsh <= 1:
            if guo_class == "individual":
                # GUO is a person but holding not pattern-matched (e.g. complex name,
                # >2 recorded shareholders). Likely still a family vehicle.
                return 2.0

            if guo_class == "company":
                # The ultimate owner is a corporate entity → subsidiary, not founder-owned.
                if guo_is_pe or sh_looks_pe:
                    return 0.5   # PE / financial institution — competitive auction only
                if grp is not None and grp > 10:
                    return 0.0   # large multinational subsidiary — not acquirable
                if grp is not None and grp > 3:
                    return 0.5   # mid-size group subsidiary — very low probability
                return 1.0       # small group or group size unknown — investigate

            # guo_class == "unknown" (GUO type field is blank in Orbis)
            if sh_looks_pe:
                return 0.5
            if is_controlled and grp is not None and grp > 10:
                return 0.0   # entity type confirms subsidiary + large group
            return 1.5       # could still be a family vehicle — flag for manual check

        # Multiple corporate shareholders → complex structure, hard to reach
        return 1.0

    # ── BvD B: semi-independent ───────────────────────────────────────────────
    if bvd.startswith("B"):
        if nsh is None or nsh <= 5:
            return 2.0
        return 1.5

    # ── BvD D: fully owned by one entity ─────────────────────────────────────
    if bvd.startswith("D"):
        guo_class = _guo_entity_type(guo_type)
        if guo_class == "company":
            return 0.5   # confirmed subsidiary with corporate ultimate owner
        return 1.0       # single owner but nature unclear

    # ── Legacy entity_type path (fallback when BvD data is absent) ───────────
    if is_independent:
        if nsh is None or nsh <= 2:
            return 2.0
        return 1.5

    if is_controlled:
        if grp is None or grp <= 2:
            return 2.0
        if grp <= 5:
            return 1.5
        return 1.0

    # ── Catch-all ─────────────────────────────────────────────────────────────
    if nsh is None or nsh <= 2:
        return 1.5
    return 1.0


def find_column(df: pd.DataFrame, *keywords: str) -> str | None:
    """Return first column containing any keyword (case-insensitive)."""
    for col in df.columns:
        col_lower = str(col).lower()
        if any(kw.lower() in col_lower for kw in keywords):
            return col
    return None


def find_year_cols(df: pd.DataFrame, *keywords: str, exclude=None,
                   require_year: bool = False) -> list:
    """
    Return all columns matching keywords, sorted newest year first.
    If require_year=True, only include columns that contain an explicit 4-digit year
    (e.g. '2023') in their name — prevents Orbis duplicate columns (.1 suffix) from
    being treated as a second time period.
    """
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


def to_float_millions(series: pd.Series, col_name: str) -> pd.Series:
    """Parse series to float in EUR millions; rescale th EUR columns."""
    cleaned = series.astype(str).str.replace(r"[€$£\s]", "", regex=True)
    cleaned = cleaned.str.replace(",", ".", regex=False)
    numeric = pd.to_numeric(cleaned, errors="coerce")
    col_lower = str(col_name).lower()
    if "th eur" in col_lower or "thousands" in col_lower:
        numeric = numeric / 1_000
    return numeric


def build_rationale(scores: dict, nace_label: str, growth_score: int) -> str:
    """
    Build a one-sentence rationale combining the top two positive signals
    and any major negative.
    """
    dim_labels = {
        "industry":         "industry attractiveness",
        "revenue_quality":  "revenue quality",
        "size":             "financial size fit",
        "margin":           "margin profile",
        "cash_conversion":  "cash conversion ratio",
        "ownership":        "ownership/acquirability",
        "owner_age":        "owner succession readiness",
        "employees":        "team size",
    }
    contributions = {
        dim: scores[dim] * WEIGHTS.get(dim, 0)
        for dim in dim_labels
        if scores.get(dim) is not None
    }
    # Sort by weighted contribution descending
    ranked = sorted(contributions.items(), key=lambda x: x[1], reverse=True)
    positives = [(dim, sc) for dim, sc in ranked if scores[dim] == 3]
    moderate  = [(dim, sc) for dim, sc in ranked if scores[dim] == 2]
    negatives = [dim for dim in contributions if scores[dim] == 1]

    top_signals = (positives + moderate)[:2]
    pos_text = " and ".join(dim_labels[d] for d, _ in top_signals) if top_signals else "no strong signals"

    neg_text = ""
    if growth_score == 0:
        neg_text = "; declining revenue/EBITDA trend is a concern"
    elif negatives:
        neg_labels = [dim_labels[d] for d in negatives[:2]]
        neg_text = f"; weak {' and '.join(neg_labels)}"

    nace_context = f"({nace_label})" if nace_label else ""
    return f"Strongest signals: {pos_text} {nace_context}{neg_text}."


def format_size(row):
    rev = row.get('revenue_latest') or row.get('revenue_y0')
    ebitda = row.get('ebitda_latest') or row.get('ebitda_y0')
    if rev and ebitda:
        return f"Rev {rev:.1f}M EUR / EBITDA {ebitda:.1f}M EUR"
    return "n/a"


def format_growth(row):
    try:
        r0 = float(row['revenue_y0'])
        r2 = float(row['revenue_y2'])
        if r2 > 0:
            cagr = ((r0 / r2) ** 0.5 - 1) * 100
            return f"{cagr:+.1f}% 2yr CAGR"
    except Exception:
        pass
    return "n/a"


def build_scoring_rationale(row):
    score_map = {
        'score_industry':        ('Industry',        row.get('nace_label', 'unknown')),
        'score_revenue_quality': ('Revenue quality', 'NACE prior'),
        'score_size':            ('Size',            format_size(row)),
        'score_margin':          ('Margin',          f"{row.get('EBITDA margin Last avail. yr', 0):.1f}%"),
        'score_growth':          ('Growth',          format_growth(row)),
        'score_ownership':       ('Ownership',       str(row.get('ownership_profile', ''))[:60]),
    }

    strengths = []
    risks = []
    flags = []

    for col, (label, detail) in score_map.items():
        score_val = row.get(col)
        if score_val is None:
            continue
        if score_val >= 3:
            strengths.append(f"{label}: {detail}")
        elif score_val <= 1:
            risks.append(f"{label}: {detail}")
        # score = 2 is neutral, omit from rationale

    lev = row.get('leverage_flag', 'unknown')
    lev_ratio = row.get('leverage_ratio')
    if lev in ('high_leverage', 'overleveraged') and lev_ratio is not None:
        flags.append(f"Leverage {lev_ratio:.1f}x NFP/EBITDA — verify before outreach")

    parts = []
    if strengths:
        parts.append("Strengths: " + "; ".join(strengths))
    if risks:
        parts.append("Risks: " + "; ".join(risks))
    if flags:
        parts.append("Flags: " + "; ".join(flags))

    return " | ".join(parts) if parts else "No strong signals in either direction."


# ── Main ──────────────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(description="Step 2: Score companies from Step 1 output.")
    parser.add_argument("input_file",    nargs="?", default="step1_processed.xlsx")
    parser.add_argument("output_scored", nargs="?", default="step2_scored.xlsx")
    parser.add_argument("output_send",   nargs="?", default="step2_send_list.xlsx")
    parser.add_argument("--min-score",   type=float, default=65.0,
                        help="Score threshold for 'send' recommendation (default: 65)")
    parser.add_argument("--niche",       default=None, metavar="NAME",
                        help="Niche key from niche_config.json (e.g. TIC, fire_safety). "
                             "Adds niche_name, niche_attractiveness_score, and nace_flag columns.")
    parser.add_argument("--config",      default=None, metavar="PATH",
                        help="Path to run_config_[date].json from onboarding_agent.py. "
                             "Overrides scoring weights and thresholds. Falls back to defaults when absent.")
    args = parser.parse_args()

    send_threshold   = args.min_score
    review_threshold = 45.0

    # ── Load run config from onboarding agent (optional) ─────────────────────
    if args.config:
        try:
            run_cfg = json.loads(Path(args.config).read_text(encoding="utf-8"))
            partner = run_cfg.get("meta", {}).get("partner_name", "?")
            mandate = run_cfg.get("meta", {}).get("mandate_description", "")
            print(f"\n  Run config  : {Path(args.config).name}")
            print(f"  Partner     : {partner}")
            if mandate:
                print(f"  Mandate     : {mandate[:80]}")
            scoring = run_cfg.get("scoring", {})
            send_threshold   = scoring.get("send_threshold",   send_threshold)
            review_threshold = scoring.get("review_threshold", review_threshold)
            _KEY_MAP = {
                "revenue_quality":         "revenue_quality",
                "ebitda_margin_fit":       "margin",
                "financial_size_fit":      "size",
                "revenue_growth":          "growth",
                "ownership_succession":    "ownership",
                "industry_attractiveness": "industry",
                "employees":               "employees",
            }
            cfg_weights = scoring.get("weights", {})
            if cfg_weights:
                for cfg_key, w2_key in _KEY_MAP.items():
                    if cfg_key in cfg_weights:
                        WEIGHTS[w2_key] = float(cfg_weights[cfg_key])
                print(f"  Weights     : {WEIGHTS}")
            print(f"  Thresholds  : send ≥ {send_threshold}, review ≥ {review_threshold}")
        except Exception as e:
            print(f"  Warning: could not load --config {args.config}: {e}", file=sys.stderr)

    # ── Load niche context (optional) ────────────────────────────────────────
    niche_cfg = None
    if args.niche:
        cfg_path = Path(__file__).parent / "niche_config.json"
        try:
            all_niches = json.loads(cfg_path.read_text(encoding="utf-8"))
            niche_cfg = all_niches.get(args.niche)
            if niche_cfg is None:
                print(f"  Warning: niche '{args.niche}' not found in {cfg_path.name}. "
                      f"Available: {', '.join(all_niches.keys())}")
            else:
                print(f"  Niche context: {niche_cfg['display_name']}  "
                      f"[score {niche_cfg['indicative_score']}]")
        except FileNotFoundError:
            print(f"  Warning: {cfg_path} not found — niche context skipped.")

    # ── 1. Load and filter ────────────────────────────────────────────────────
    print(f"Loading {args.input_file} …")
    try:
        df = pd.read_excel(args.input_file, engine="calamine")
    except Exception:
        df = pd.read_excel(args.input_file, engine="openpyxl")

    total_rows = len(df)
    df = df[df["preliminary_status"].isin(["send", "review"])].copy().reset_index(drop=True)
    print(f"  {total_rows} total rows → {len(df)} non-duplicate/non-rejected companies to score.")

    # ── 2. Detect columns ────────────────────────────────────────────────────
    col_name     = find_column(df, "company name", "name", "ragione")
    col_nace     = find_column(df, "nace", "ateco", "sic")
    col_employees = find_column(df, "employees", "dipendenti", "staff")
    col_margin   = find_column(df, "ebitda margin", "margin")
    col_ebitda   = find_column(df, "ebitda th", "ebitda (m", "ebitda lav", "ebitda last",
                                "ebitda (lay", "ebitda\nth")
    col_revenue  = find_column(df, "operating revenue", "turnover", "ricavi", "revenue (m",
                                "revenues lay", "revenue last")
    col_entity        = find_column(df, "entity type")
    col_n_group       = find_column(df, "companies in corporate group", "corporate group size", "group size")
    col_n_sh          = find_column(df, "no of shareholders", "number of shareholders")
    col_sh_type       = find_column(df, "shareholder_type")   # computed by Step 1
    col_bvd           = find_column(df, "bvd independence indicator", "independence indicator")
    col_sh_name    = find_column(df, "sh - name", "shareholder name")
    col_guo_name   = find_column(df, "guo - name", "guo - last name")
    col_guo_type   = find_column(df, "guo - type")
    col_sh_manager = find_column(df, "sh - also a manager", "also a manager", "also manager")

    # Multi-year columns for growth trend — require_year=True prevents Orbis
    # duplicate columns (pandas .1 suffix) from being treated as separate periods.
    rev_cols    = find_year_cols(df, "operating revenue", "revenue", "turnover",
                                  exclude=["ebitda", "margin", "profit"],
                                  require_year=True)
    ebitda_cols = find_year_cols(df, "ebitda", exclude=["margin"],
                                  require_year=True)

    print(f"\n  Columns detected:")
    print(f"    name      : {col_name}")
    print(f"    nace      : {col_nace}")
    print(f"    employees : {col_employees}")
    print(f"    margin    : {col_margin}")
    print(f"    ebitda    : {col_ebitda}")
    print(f"    revenue   : {col_revenue}")
    print(f"    rev_cols (multi-yr) : {rev_cols}")
    print(f"    ebitda_cols (multi-yr): {ebitda_cols}")
    print(f"    entity_type      : {col_entity}")
    print(f"    n_group          : {col_n_group}")
    print(f"    n_shareholders   : {col_n_sh}")
    print(f"    shareholder_type : {col_sh_type}")
    print(f"    bvd_indicator    : {col_bvd}")
    print(f"    sh_name          : {col_sh_name}")
    print(f"    guo_name         : {col_guo_name}")
    print(f"    guo_type         : {col_guo_type}")
    print(f"    sh_also_manager  : {col_sh_manager}")

    # ── 3. Parse financials ───────────────────────────────────────────────────
    ebitda_s  = to_float_millions(df[col_ebitda],  col_ebitda)  if col_ebitda  else pd.Series(np.nan, index=df.index)
    revenue_s = to_float_millions(df[col_revenue], col_revenue) if col_revenue else pd.Series(np.nan, index=df.index)
    margin_s  = pd.to_numeric(df[col_margin], errors="coerce")  if col_margin  else pd.Series(np.nan, index=df.index)

    # If margin appears to be in ratio form (median < 2), scale to percent
    if margin_s.notna().any() and margin_s.dropna().abs().median() < 2:
        margin_s = margin_s * 100

    employees_s = pd.to_numeric(df[col_employees], errors="coerce") if col_employees else pd.Series(np.nan, index=df.index)

    # Multi-year matrices for growth and EBITDA trend (newest year first)
    rev_matrix    = [to_float_millions(df[c], c) for c in rev_cols]
    ebitda_matrix = [to_float_millions(df[c], c) for c in ebitda_cols]

    print(f"\n  Revenue year columns  : {len(rev_cols)}  {rev_cols}")
    print(f"  EBITDA year columns   : {len(ebitda_cols)}  {ebitda_cols}")
    print(f"  score_growth: CAGR if y0+y2 available, 1-yr if y0 null+y1+y2, else None")
    print(f"  score_ebitda_trend: per-row absolute comparison (None if <2 EBITDA years)")

    # ── 4. Score each company ────────────────────────────────────────────────
    print("\nScoring …")
    niche_top_codes = set(niche_cfg["top_nace_codes"]) if niche_cfg else set()

    results = {
        "score_industry":        [],
        "score_revenue_quality": [],
        "score_size":            [],
        "score_margin":          [],
        "score_growth":          [],
        "score_ebitda_trend":    [],
        "score_ownership":       [],
        "score_employees":       [],
        "total_score":           [],
        "recommended_action":    [],
        "scoring_rationale":     [],
        "nace_label":            [],
        "ownership_holding_type": [],
        "manager_succession_flag": [],
    }

    for i in range(len(df)):
        nace_entry = lookup_nace(df[col_nace].iloc[i]) if col_nace else {"industry": 1, "revenue_quality": 1, "label": "Unknown"}

        s_industry = nace_entry["industry"]
        s_rev_qual = nace_entry["revenue_quality"]
        s_size     = score_size(ebitda_s.iloc[i], revenue_s.iloc[i])
        s_margin   = score_margin(margin_s.iloc[i])

        rev_vals    = [m.iloc[i] for m in rev_matrix]
        ebitda_vals = [m.iloc[i] for m in ebitda_matrix]
        s_growth    = score_growth(rev_vals, ebitda_vals)

        s_ebitda_trend = score_ebitda_trend(ebitda_vals)

        manager_flag_val = get_manager_succession_flag(
            df[col_sh_manager].iloc[i] if col_sh_manager else None
        )

        s_ownership = score_ownership(
            df[col_entity].iloc[i]    if col_entity    else None,
            df[col_n_group].iloc[i]   if col_n_group   else None,
            df[col_n_sh].iloc[i]      if col_n_sh      else None,
            df[col_sh_type].iloc[i]   if col_sh_type   else None,
            df[col_bvd].iloc[i]       if col_bvd       else None,
            sh_name      = df[col_sh_name].iloc[i]    if col_sh_name    else None,
            guo_name     = df[col_guo_name].iloc[i]   if col_guo_name   else None,
            guo_type     = df[col_guo_type].iloc[i]   if col_guo_type   else None,
            manager_flag = manager_flag_val,
        )

        s_employees = score_employees(employees_s.iloc[i])

        # Per-row denominator: exclude growth if None, add ebitda_trend (max 2) if available
        active_max = MAX_RAW
        if s_growth is None:
            active_max -= 3 * WEIGHTS["growth"]
        if s_ebitda_trend is not None:
            active_max += 2 * EBITDA_TREND_WEIGHT

        raw = (
            s_industry  * WEIGHTS["industry"]          +
            s_rev_qual  * WEIGHTS["revenue_quality"]   +
            s_size      * WEIGHTS["size"]              +
            s_margin    * WEIGHTS["margin"]            +
            (s_growth   * WEIGHTS["growth"] if s_growth is not None else 0) +
            (s_ebitda_trend * EBITDA_TREND_WEIGHT if s_ebitda_trend is not None else 0) +
            s_ownership * WEIGHTS["ownership"]         +
            s_employees * WEIGHTS["employees"]
        )
        total = round((raw / active_max) * 100, 1)

        if total >= send_threshold:
            action = "send"
        elif total >= review_threshold:
            action = "review"
        else:
            action = "deprioritize"

        rationale = ""  # replaced below by build_scoring_rationale applied per-row

        results["score_industry"].append(s_industry)
        results["score_revenue_quality"].append(s_rev_qual)
        results["score_size"].append(s_size)
        results["score_margin"].append(s_margin)
        results["score_growth"].append(s_growth)
        results["score_ebitda_trend"].append(s_ebitda_trend)
        results["score_ownership"].append(s_ownership)
        results["score_employees"].append(s_employees)
        results["total_score"].append(total)
        results["recommended_action"].append(action)
        results["scoring_rationale"].append(rationale)
        results["nace_label"].append(nace_entry["label"])

        sh_t   = str(df[col_sh_type].iloc[i] if col_sh_type else "unknown").lower().strip()
        guo_t  = df[col_guo_type].iloc[i]  if col_guo_type  else None
        guo_n  = df[col_guo_name].iloc[i]  if col_guo_name  else None
        sh_n   = df[col_sh_name].iloc[i]   if col_sh_name   else None
        nsh_v  = df[col_n_sh].iloc[i]      if col_n_sh      else None
        try:
            nsh_int = int(float(nsh_v))
        except (TypeError, ValueError):
            nsh_int = None

        if sh_t == "individual":
            holding_label = "direct_individual"
        elif sh_t == "corporate" and is_family_holding(sh_n, guo_t, guo_n, nsh_int):
            holding_label = "family_holding_confirmed"
        elif sh_t == "institutional":
            holding_label = "institutional_pe"
        elif sh_t == "corporate":
            guo_t_lower  = str(guo_t or "").lower()
            sh_lower     = str(sh_n  or "").lower()
            guo_class    = _guo_entity_type(guo_t)
            guo_is_pe    = any(kw in guo_t_lower for kw in _GUO_PE_KEYWORDS)
            sh_looks_pe  = any(p in sh_lower for p in _PE_SOFT_PATTERNS)
            try:
                grp_int = int(float(df[col_n_group].iloc[i] if col_n_group else None))
            except (TypeError, ValueError):
                grp_int = None

            if guo_class == "individual":
                holding_label = "corporate_family_unconfirmed"
            elif guo_class == "company":
                if guo_is_pe or sh_looks_pe:
                    holding_label = "pe_or_financial"
                elif grp_int is not None and grp_int > 10:
                    holding_label = "multinational_subsidiary"
                elif grp_int is not None and grp_int > 3:
                    holding_label = "group_subsidiary"
                else:
                    holding_label = "corporate_subsidiary_small"
            else:
                holding_label = "corporate_guo_unknown"
        else:
            holding_label = sh_t  # 'unknown', etc.

        results["ownership_holding_type"].append(holding_label)
        results["manager_succession_flag"].append(manager_flag_val)

    for col, vals in results.items():
        df[col] = vals

    print(f"\n  score_ebitda_trend distribution:")
    print(df["score_ebitda_trend"].value_counts(dropna=False).sort_index().to_string())

    # ── Leverage fallback (compute if not already present from an earlier step) ─
    if 'leverage_ratio' not in df.columns:
        col_nfp = find_column(df, "net financial position", "nfp", "net debt",
                               "financial debt", "posizione finanziaria")
        if col_nfp and col_ebitda:
            nfp_s = to_float_millions(df[col_nfp], col_nfp)
            df['leverage_ratio'] = (nfp_s / ebitda_s.replace(0, np.nan)).round(2)
        else:
            df['leverage_ratio'] = np.nan

    if 'leverage_flag' not in df.columns:
        def _classify_lev(r):
            if pd.isna(r):
                return 'unknown'
            if r > 5:
                return 'overleveraged'
            if r > 3:
                return 'high_leverage'
            return 'normal'
        df['leverage_flag'] = df['leverage_ratio'].apply(_classify_lev)

    # ── Company-specific rationale (replaces template text from build_rationale) ─
    df["scoring_rationale"] = df.apply(build_scoring_rationale, axis=1)

    # ── Niche context columns (only when --niche is active) ───────────────────
    if niche_cfg:
        df["niche_name"]                = niche_cfg["display_name"]
        df["niche_attractiveness_score"] = niche_cfg["indicative_score"]
        if col_nace:
            nace_4digit = df[col_nace].astype(str).str.strip().str.split(".").str[0].str.zfill(4)
            df["nace_flag"] = ~nace_4digit.isin(niche_top_codes)
        else:
            df["nace_flag"] = False

    df.sort_values("total_score", ascending=False, inplace=True)
    df.reset_index(drop=True, inplace=True)

    # ── scoring_rationale preview (first 5 send-list rows) ───────────────────
    send_preview = df[df["recommended_action"] == "send"].head(5)
    if not send_preview.empty:
        print("\n  scoring_rationale preview (first 5 send-list rows):")
        for _, r in send_preview.iterrows():
            name = str(r.get(col_name, "—"))[:40]
            print(f"    [{name}]")
            print(f"      {r['scoring_rationale']}")

    # ── 5. Save outputs ───────────────────────────────────────────────────────
    print(f"\nSaving {args.output_scored} …")
    df.to_excel(args.output_scored, index=False, engine="openpyxl")

    send_df = df[df["recommended_action"] == "send"].copy()
    print(f"Saving {args.output_send} ({len(send_df)} companies) …")
    send_df.to_excel(args.output_send, index=False, engine="openpyxl")

    # ── 6. Console summary ────────────────────────────────────────────────────
    counts = df["recommended_action"].value_counts()
    print()
    print("=" * 60)
    print("STEP 2 SUMMARY")
    print("=" * 60)
    if niche_cfg:
        print(f"  Niche                     : {niche_cfg['display_name']}  [{niche_cfg['indicative_score']}]")
        if "nace_flag" in df.columns:
            n_flagged = int(df["nace_flag"].sum())
            print(f"  NACE outliers (nace_flag) : {n_flagged:>6,}  (NACE not in niche top codes — check manually)")
    print(f"  Companies scored          : {len(df):>6,}")
    print(f"  Recommended: send         : {counts.get('send', 0):>6,}  (score >= {send_threshold:.0f})")
    print(f"  Recommended: review       : {counts.get('review', 0):>6,}  (score {review_threshold:.0f}–{send_threshold - 1:.0f})")
    print(f"  Recommended: deprioritize : {counts.get('deprioritize', 0):>6,}  (score < {review_threshold:.0f})")
    print()
    print("  Score distribution:")
    print(f"    Mean  : {df['total_score'].mean():.1f}")
    print(f"    Median: {df['total_score'].median():.1f}")
    print(f"    Min   : {df['total_score'].min():.1f}")
    print(f"    Max   : {df['total_score'].max():.1f}")
    print()
    print("  Top 5 companies:")
    for _, row in df.head(5).iterrows():
        name = row.get(col_name, "—")[:45]
        score = row["total_score"]
        action = row["recommended_action"]
        label = row["nace_label"][:35]
        holding = row.get("ownership_holding_type", "")[:25] if "ownership_holding_type" in df.columns else ""
        print(f"    {score:5.1f}  {action:<13}  {name:<46}  {label:<36}  {holding}")
    print("=" * 60)
    print(f"\nOutputs: {args.output_scored}, {args.output_send}\n")


if __name__ == "__main__":
    main()
