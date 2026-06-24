"""
Step 2b: Partner fit scoring.

Reads partner_profile.yaml (single source of truth) and scores every send/review
company across 5 dimensions: sector fit, customer type, size, revenue model, and
international exposure. Outputs are appended as new columns to step2_scored.xlsx.

Usage:
    python step2_partner_fit.py [--input FILE] [--output FILE] [--profile FILE]

Defaults:
    --input    step2_scored.xlsx
    --output   step2_scored.xlsx   (in-place update)
    --profile  partner_profile.yaml

Also importable:
    from step2_partner_fit import score_partner_fit, load_profile
"""

import argparse
import json
import re
import sys
from pathlib import Path

import numpy as np
import pandas as pd
import yaml

# ── Profile loader ─────────────────────────────────────────────────────────────

def load_profile(path: str | Path) -> dict:
    p = Path(path)
    if not p.exists():
        raise FileNotFoundError(f"Partner profile not found: {p}")
    with open(p, "r", encoding="utf-8") as f:
        return yaml.safe_load(f)


# ── NACE helpers ───────────────────────────────────────────────────────────────

def get_nace_division(nace_code) -> str:
    """Extract the 2-digit NACE division string (zero-padded) from any code format."""
    if nace_code is None or (isinstance(nace_code, float) and np.isnan(nace_code)):
        return ""
    raw = str(nace_code).strip().split(".")[0]   # e.g. "28.22" → "28"
    digits = re.sub(r"\D", "", raw)              # keep only digits
    if len(digits) >= 4:
        digits = digits[:2]                       # 4-digit NACE → 2-digit division
    return digits.zfill(2) if digits else ""      # zero-pad: "1" → "01"


def _nace_div_list(codes) -> list[str]:
    """Normalise a list of codes from the YAML (may be int or string) to padded strings."""
    return [str(c).strip().zfill(2) for c in (codes or [])]


# ── Individual dimension scorers ──────────────────────────────────────────────

def score_sector_fit(
    nace_code,
    website_text: str | None,
    profile: dict,
) -> tuple[int, str, bool, str]:
    """
    Returns (score 0–3, best_partner_match, hard_excluded, fallback_used).
    score=0 means NACE in hard_exclusions.
    """
    division = get_nace_division(nace_code)
    hard_exc = _nace_div_list(profile.get("hard_exclusions", {}).get("nace_codes", []))
    if division and division in hard_exc:
        return 0, "neither", True, "none"

    # Build per-partner NACE lists dynamically from however many partners are defined
    partner_nace: dict[str, tuple[list, list]] = {}
    for pname, pdata in profile["partners"].items():
        partner_nace[pname] = (
            _nace_div_list(pdata.get("sectors_high", [])),
            _nace_div_list(pdata.get("sectors_medium", [])),
        )

    if division:
        p_scores: dict[str, int] = {}
        for pname, (high, med) in partner_nace.items():
            if division in high:
                p_scores[pname] = 3
            elif division in med:
                p_scores[pname] = 2

        matched = [p for p, s in p_scores.items() if s > 0]
        if matched:
            partner = "+".join(matched) if len(matched) > 1 else matched[0]
            return max(p_scores[m] for m in matched), partner, False, "nace"

    # Keyword fallback (score stays 1; only assigns partner match)
    text = str(website_text or "").lower()
    if text:
        kw_matches: list[str] = []
        for pname, pdata in profile["partners"].items():
            kws = [k.lower() for k in pdata.get("keywords_high", [])]
            if any(kw in text for kw in kws):
                kw_matches.append(pname)
        if kw_matches:
            partner = "+".join(kw_matches) if len(kw_matches) > 1 else kw_matches[0]
            return 1, partner, False, "keyword"

    return 1, "neither", False, "none"


def score_customer_fit(customer_type: str | None) -> int:
    """
    3 = B2B confirmed
    2 = mixed
    1 = B2C or unknown
    """
    ct = str(customer_type or "").strip().lower()
    if ct in ("b2b",):
        return 3
    if ct in ("mixed",):
        return 2
    return 1    # B2C, unknown, or not yet classified


def score_size_fit(size_score_from_step2: int | float | None) -> int:
    """
    Reuse the step2 score_size column (same sweet-spot definition as profile).
    1–3 directly.
    """
    try:
        v = int(float(size_score_from_step2))
        return max(1, min(3, v))
    except (TypeError, ValueError):
        return 1


def score_revenue_model_fit(revenue_model: str | None, profile: dict) -> int:
    """
    3 = contractual_recurring or noncontractual_recurring
    2 = repeat
    1 = transactional or unknown
    """
    preferred = set(profile.get("shared", {}).get("preferred_revenue_models", [
        "contractual_recurring", "noncontractual_recurring"
    ]))
    rm = str(revenue_model or "").strip().lower()
    if rm in preferred:
        return 3
    if rm == "repeat":
        return 2
    return 1


def score_international_fit(
    int_signals_orbis: dict | str | None,
    int_signals_web: dict | str | None,
) -> tuple[int, list]:
    """
    Count active international signals; map to score 1–3.
    Returns (score, [list of active signal names]).

    Graceful degradation: missing signals default to 1, not 0.
    """
    def _parse(raw) -> dict:
        if isinstance(raw, dict):
            return raw
        if isinstance(raw, str) and raw.strip():
            try:
                return json.loads(raw)
            except (json.JSONDecodeError, ValueError):
                pass
        return {}

    orbis = _parse(int_signals_orbis)
    web   = _parse(int_signals_web)

    active = []

    # Orbis signals
    if orbis.get("export_flag") or orbis.get("foreign_guo"):
        active.append("export_revenue")
    if orbis.get("foreign_shareholder"):
        active.append("foreign_shareholder")

    # Website signals (step4)
    if web.get("english_content_present"):
        active.append("english_website")
    if web.get("international_customers"):
        active.append("international_customers")
    if web.get("cross_border_supply_chain") or web.get("export_language_present"):
        active.append("cross_border_supply_chain")

    n = len(active)
    if n == 0:
        return 1, active
    if n <= 2:
        return 2, active
    return 3, active


# ── Master scoring function ────────────────────────────────────────────────────

def score_partner_fit(
    nace_code,
    size_score,              # int 1–3 from step2 score_size column
    customer_type,           # str or None (from step4 customer_type)
    revenue_model,           # str or None (from step4 revenue_model)
    website_text,            # str or None (combined step4 text for keyword fallback)
    int_signals_orbis,       # dict/JSON/None (from step1 international_signals_orbis)
    int_signals_web,         # dict/JSON/None (from step4 international_signals_website)
    profile: dict,
) -> dict:
    """
    Score a company on partner fit across 5 dimensions.

    Returns a dict suitable for direct column assignment:
        partner_fit_score, fit_tier, best_partner_match,
        sector_fit, customer_fit, size_fit, revenue_model_fit,
        international_fit, international_signals (list),
        hard_excluded, sector_nace_fallback, fit_breakdown_json
    """
    weights = profile.get("scoring_weights", {
        "sector_fit": 2.5, "customer_fit": 1.5, "size_fit": 1.5,
        "revenue_model_fit": 2.0, "international_fit": 1.5,
    })

    s_sector, partner, hard_exc, fallback = score_sector_fit(
        nace_code, website_text, profile
    )
    s_customer  = score_customer_fit(customer_type)
    s_size      = score_size_fit(size_score)
    s_rev       = score_revenue_model_fit(revenue_model, profile)
    s_intl, active_signals = score_international_fit(int_signals_orbis, int_signals_web)

    if hard_exc:
        # Short-circuit: hard excluded
        return {
            "partner_fit_score":    0.0,
            "fit_tier":             "WEAK",
            "best_partner_match":   "neither",
            "sector_fit":           0,
            "customer_fit":         s_customer,
            "size_fit":             s_size,
            "revenue_model_fit":    s_rev,
            "international_fit":    s_intl,
            "international_signals": active_signals,
            "hard_excluded":        True,
            "sector_nace_fallback": fallback,
            "fit_breakdown_json": json.dumps({
                "sector_fit": 0, "customer_fit": s_customer,
                "size_fit": s_size, "revenue_model_fit": s_rev,
                "international_fit": s_intl, "hard_excluded": True,
                "nace_division": get_nace_division(nace_code),
                "fallback": fallback, "partner": "neither",
            }),
        }

    max_possible = sum(3 * w for w in weights.values())
    raw = (
        s_sector   * weights.get("sector_fit",        2.5) +
        s_customer * weights.get("customer_fit",       1.5) +
        s_size     * weights.get("size_fit",           1.5) +
        s_rev      * weights.get("revenue_model_fit",  2.0) +
        s_intl     * weights.get("international_fit",  1.5)
    )
    fit_score = round((raw / max_possible) * 100, 1)

    if fit_score >= 70:
        tier = "STRONG"
    elif fit_score >= 50:
        tier = "MODERATE"
    else:
        tier = "WEAK"

    breakdown = {
        "sector_fit": s_sector,
        "customer_fit": s_customer,
        "size_fit": s_size,
        "revenue_model_fit": s_rev,
        "international_fit": s_intl,
        "hard_excluded": False,
        "nace_division": get_nace_division(nace_code),
        "fallback": fallback,
        "partner": partner,
        "active_int_signals": active_signals,
    }

    return {
        "partner_fit_score":    fit_score,
        "fit_tier":             tier,
        "best_partner_match":   partner,
        "sector_fit":           s_sector,
        "customer_fit":         s_customer,
        "size_fit":             s_size,
        "revenue_model_fit":    s_rev,
        "international_fit":    s_intl,
        "international_signals": active_signals,
        "hard_excluded":        hard_exc,
        "sector_nace_fallback": fallback,
        "fit_breakdown_json":   json.dumps(breakdown),
    }


def build_key_signals(fit_result: dict) -> str:
    """Build a compact human-readable signal tag string for display."""
    tags = []
    if fit_result.get("customer_fit", 0) == 3:
        tags.append("B2B")
    elif fit_result.get("customer_fit", 0) == 2:
        tags.append("mixed B2B/B2C")
    for sig in (fit_result.get("international_signals") or []):
        tags.append(sig)
    if fit_result.get("sector_nace_fallback") == "keyword":
        tags.append("keyword_match")
    return " · ".join(tags)


# ── Column detection helpers ───────────────────────────────────────────────────

def _find_col(df: pd.DataFrame, *keywords: str) -> str | None:
    for col in df.columns:
        if any(kw.lower() in str(col).lower() for kw in keywords):
            return col
    return None


def _find_financial_cols(df: pd.DataFrame) -> tuple[str | None, str | None]:
    """Return (ebitda_col, revenue_col) for step2-style data."""
    ebitda = _find_col(df, "ebitda th", "ebitda (m", "ebitda lav", "ebitda last", "ebitda\nth")
    if ebitda is None:
        ebitda = _find_col(df, "ebitda")
    rev = _find_col(df, "operating revenue", "turnover", "ricavi", "revenue th", "revenue (m")
    if rev is None:
        rev = _find_col(df, "revenue", "turnover")
    return ebitda, rev


# ── Main ───────────────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(description="Step 2b: Partner fit scoring")
    parser.add_argument("--input",   default="step2_scored.xlsx",
                        help="Step 2 scored output (default: step2_scored.xlsx)")
    parser.add_argument("--output",  default=None,
                        help="Output file (default: same as input)")
    parser.add_argument("--profile", default=None,
                        help="Path to partner_profile.yaml "
                             "(default: partner_profile.yaml in same directory)")
    parser.add_argument("--send-output", default="step2_send_list.xlsx",
                        help="Send-list output (default: step2_send_list.xlsx)")
    args = parser.parse_args()

    output_file   = args.output or args.input
    profile_path  = args.profile or (Path(__file__).parent / "partner_profile.yaml")

    print(f"Loading profile: {profile_path}")
    profile = load_profile(profile_path)
    print(f"  Profile version: {profile.get('profile_version', 'unknown')}  "
          f"date: {profile.get('profile_date', 'unknown')}")

    # Load data
    print(f"\nLoading: {args.input}")
    try:
        df = pd.read_excel(args.input, engine="calamine")
    except Exception:
        df = pd.read_excel(args.input, engine="openpyxl")
    print(f"  {len(df):,} rows loaded.")

    # If step4 data exists (file passed contains step4 columns), use it
    has_step4 = "revenue_model" in df.columns or "customer_type" in df.columns

    # Detect columns
    col_nace     = _find_col(df, "nace", "ateco", "sic")
    col_size     = _find_col(df, "score_size")
    col_ctype    = _find_col(df, "customer_type")
    col_revmod   = _find_col(df, "revenue_model")
    col_website  = _find_col(df, "website_summary", "what_they_sell")
    col_int_orb  = _find_col(df, "international_signals_orbis")
    col_int_web  = _find_col(df, "international_signals_website")

    print(f"\n  Columns detected:")
    print(f"    nace          : {col_nace}")
    print(f"    score_size    : {col_size}")
    print(f"    customer_type : {col_ctype}  (step4 data: {has_step4})")
    print(f"    revenue_model : {col_revmod}")
    print(f"    int_signals_orbis : {col_int_orb}")
    print(f"    int_signals_web   : {col_int_web}")

    profile_version = profile.get("profile_version", "unknown")
    profile_date    = profile.get("profile_date", "unknown")

    # Score every row
    print(f"\nScoring {len(df):,} companies …")
    result_cols = [
        "partner_fit_score", "fit_tier", "best_partner_match",
        "sector_fit", "customer_fit", "size_fit", "revenue_model_fit",
        "international_fit", "international_signals",
        "hard_excluded", "sector_nace_fallback",
        "fit_breakdown_json", "key_fit_signals",
        "partner_profile_version", "partner_profile_date",
    ]
    rows_fit = {c: [] for c in result_cols}

    for _, row in df.iterrows():
        nace_val    = row[col_nace]          if col_nace    else None
        size_val    = row[col_size]          if col_size    else 1
        ctype_val   = row[col_ctype]         if col_ctype   else None
        revmod_val  = row[col_revmod]        if col_revmod  else None
        web_text    = row[col_website]       if col_website else None
        orb_sigs    = row[col_int_orb]       if col_int_orb else None
        web_sigs    = row[col_int_web]       if col_int_web else None

        fit = score_partner_fit(
            nace_code           = nace_val,
            size_score          = size_val,
            customer_type       = ctype_val,
            revenue_model       = revmod_val,
            website_text        = web_text,
            int_signals_orbis   = orb_sigs,
            int_signals_web     = web_sigs,
            profile             = profile,
        )

        for c in result_cols[:-3]:    # populate all except key_signals + version cols
            rows_fit[c].append(fit.get(c))

        rows_fit["key_fit_signals"].append(build_key_signals(fit))
        rows_fit["partner_profile_version"].append(profile_version)
        rows_fit["partner_profile_date"].append(profile_date)

    for c, vals in rows_fit.items():
        df[c] = vals

    df["international_signals"] = df["international_signals"].apply(
        lambda x: json.dumps(x) if isinstance(x, list) else x
    )

    # Write output
    print(f"\nWriting {output_file} …")
    df.to_excel(output_file, index=False, engine="openpyxl")

    # Update send list (keep same set of actions as step2)
    action_col = _find_col(df, "recommended_action")
    if action_col:
        send_df = df[df[action_col].str.lower() == "send"].copy()
        send_df.to_excel(args.send_output, index=False, engine="openpyxl")
        print(f"Updated {args.send_output}: {len(send_df):,} send companies.")

    # Summary
    total = len(df)
    strong  = (df["fit_tier"] == "STRONG").sum()
    mod     = (df["fit_tier"] == "MODERATE").sum()
    weak    = (df["fit_tier"] == "WEAK").sum()
    hard_ex = df["hard_excluded"].sum()
    print()
    print("=" * 60)
    print("STEP 2b SUMMARY — PARTNER FIT")
    print("=" * 60)
    print(f"  Profile: v{profile_version}  ({profile_date})")
    print(f"  Companies scored  : {total:>6,}")
    print(f"  Fit tier STRONG   : {strong:>6,}  (score ≥ 70)")
    print(f"  Fit tier MODERATE : {mod:>6,}  (score 50–69)")
    print(f"  Fit tier WEAK     : {weak:>6,}  (score < 50)")
    print(f"  Hard excluded     : {hard_ex:>6,}  (NACE in exclusion list)")
    print(f"\n  Partner match distribution:")
    for pm, n in df["best_partner_match"].value_counts().items():
        print(f"    {pm:<12} : {n:>4,}")
    if df["partner_fit_score"].notna().any():
        print(f"\n  Fit score stats:")
        print(f"    Mean   : {df['partner_fit_score'].mean():.1f}")
        print(f"    Median : {df['partner_fit_score'].median():.1f}")
        print(f"    Min    : {df['partner_fit_score'].min():.1f}")
        print(f"    Max    : {df['partner_fit_score'].max():.1f}")
    print(f"\n  Output: {output_file}")
    print("=" * 60)


if __name__ == "__main__":
    main()
