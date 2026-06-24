#!/usr/bin/env python3
"""
onboarding_agent.py — Partner thesis interview for the search fund sourcing pipeline.

Interviews a partner to extract their investment mandate and writes:
  - thesis_config_[YYYYMMDD].md   human-readable, shareable audit trail
  - run_config_[YYYYMMDD].json    machine-readable, consumed by downstream steps

Usage:
    python3 onboarding_agent.py --mapped output/mapped_20260624.csv
    python3 onboarding_agent.py --mapped output/mapped_20260624.csv --config run_config_20260624.json

Framework: Yale Track (industry) → Horse (business) → Jockey (operator fit).
           Defaults anchored to Wasserstein et al. (Yale 2020) and IESE (2024).
"""

import argparse
import json
import os
import re
import sys
from datetime import datetime
from pathlib import Path

try:
    import pandas as pd
    HAS_PANDAS = True
except ImportError:
    HAS_PANDAS = False

try:
    import yaml
    HAS_YAML = True
except ImportError:
    HAS_YAML = False

# ── Paths ──────────────────────────────────────────────────────────────────────

SCRIPT_DIR           = Path(__file__).resolve().parent
PARTNER_PROFILE_PATH = SCRIPT_DIR / "partner_profile.yaml"
NICHE_CONFIG_PATH    = SCRIPT_DIR / "niche_config.json"
DEFAULT_OUTPUT_DIR   = SCRIPT_DIR / "pipeline_output"

# ── Canonical constants ────────────────────────────────────────────────────────

REVENUE_TIERS = {
    1: ("contractual_recurring",    "Contractual recurring",       "+238% CLV ROI  (2% churn)"),
    2: ("noncontractual_recurring", "Non-contractual recurring",   " +92% CLV ROI (15% churn)"),
    3: ("repeat",                   "Repeat with switching costs", " +28% CLV ROI (30% churn)"),
    4: ("actuarial",                "Actuarial recurring",         " -50% CLV ROI"),
    5: ("transactional",            "Transactional / project",     " -70% CLV ROI"),
}

DEFAULTS = {
    "revenue_min_m":         5.0,
    "revenue_max_m":         30.0,
    "ebitda_min_m":          0.6,
    "ebitda_max_m":          9.0,
    "ebitda_sweet_min_m":    1.0,
    "ebitda_sweet_max_m":    5.0,
    "margin_min_pct":        0.10,
    "margin_preferred_pct":  0.15,
    "margin_flag_above_pct": 0.30,
    "ev_ebitda_max":         7.0,
    "send_threshold":        65,
    "review_threshold":      45,
}

DEFAULT_WEIGHTS = {
    "revenue_quality":         2.5,
    "ebitda_margin_fit":       1.5,
    "financial_size_fit":      1.5,
    "revenue_growth":          2.0,
    "ownership_succession":    1.5,
    "industry_attractiveness": 1.5,
    "employees":               0.5,
    "partner_fit":             0.0,
}

# ── Utility helpers ─────────────────────────────────────────────────────────────

def _find_col(df, *keywords):
    for col in df.columns:
        if any(k.lower() in str(col).lower() for k in keywords):
            return col
    return None


def _find_year_cols(df, *keywords, exclude=None):
    excl = [e.lower() for e in (exclude or [])]
    matches = [
        c for c in df.columns
        if any(k.lower() in str(c).lower() for k in keywords)
        and not any(ex in str(c).lower() for ex in excl)
        and re.search(r"20\d{2}", str(c))
    ]
    return sorted(matches, key=lambda c: int(re.search(r"(20\d{2})", c).group(1)), reverse=True)


def load_partners():
    """Return dict of partner_name → one-line description from partner_profile.yaml."""
    if not HAS_YAML or not PARTNER_PROFILE_PATH.exists():
        return {}
    with open(PARTNER_PROFILE_PATH, encoding="utf-8") as f:
        profile = yaml.safe_load(f)
    result = {}
    for name, data in profile.get("partners", {}).items():
        high = data.get("sectors_high", [])
        kws  = data.get("keywords_high", [])
        hint = ", ".join(str(c) for c in high[:4]) + (" …" if len(high) > 4 else "")
        result[name] = hint
    return result


def load_niche_config():
    if not NICHE_CONFIG_PATH.exists():
        return {}
    with open(NICHE_CONFIG_PATH, encoding="utf-8") as f:
        return json.load(f)


def compute_field_coverage(df):
    """Return dict of dimension → (coverage_pct, n_present, n_total)."""
    n = len(df)
    if n == 0:
        return {}

    def cov(*cols):
        for c in cols:
            s = df[c] if c else None
            if s is not None:
                filled = s.notna().sum() + (s.astype(str).str.strip().ne("").sum() - s.notna().sum()).clip(0)
                return round(int(filled) / n * 100), int(filled), n
        return 0, 0, n

    rev_col  = _find_col(df, "operating revenue", "turnover", "ricavi", "revenue")
    ebt_col  = _find_col(df, "ebitda")
    mgn_col  = _find_col(df, "ebitda margin", "margin")
    own_col  = _find_col(df, "shareholder", "entity type", "bvd independence")
    url_col  = _find_col(df, "website", "url", "sito")
    cpx_col  = _find_col(df, "capex", "capital expenditure", "investimento")
    age_col  = _find_col(df, "owner age", "director age", "manager age", "age")
    nace_col = _find_col(df, "nace", "ateco")

    rev_yr_cols  = _find_year_cols(df, "operating revenue", "revenue", "turnover",
                                    exclude=["ebitda", "margin"])
    ebt_yr_cols  = _find_year_cols(df, "ebitda", exclude=["margin"])
    has_growth   = len(rev_yr_cols) >= 2 or len(ebt_yr_cols) >= 2

    coverage = {
        "revenue":           cov(rev_col),
        "ebitda":            cov(ebt_col),
        "ebitda_margin":     cov(mgn_col),
        "revenue_growth":    (cov(rev_yr_cols[0])[0] if has_growth else 0,
                              cov(rev_yr_cols[0])[1] if has_growth else 0, n),
        "ownership_detail":  cov(own_col),
        "website_url":       cov(url_col),
        "nace_code":         cov(nace_col),
        "capex":             cov(cpx_col),
        "owner_age":         cov(age_col),
    }
    return coverage


# ── UI helpers ─────────────────────────────────────────────────────────────────

def hr(char="─", width=64):
    print(char * width)


def ask(prompt, default=None):
    suffix = f"  [{default}]" if default is not None else ""
    val = input(f"\n{prompt}{suffix}: ").strip()
    return val if val else (default or "")


def ask_float(prompt, default, lo=None, hi=None):
    while True:
        raw = input(f"\n{prompt}  [{default}]: ").strip()
        if not raw:
            return default
        try:
            v = float(raw)
            if lo is not None and v < lo:
                print(f"  Must be ≥ {lo}. Try again.")
                continue
            if hi is not None and v > hi:
                print(f"  Must be ≤ {hi}. Try again.")
                continue
            return v
        except ValueError:
            print("  Please enter a number.")


def ask_choice(prompt, options, default_idx=None):
    """Present numbered options, return (index_0based, value)."""
    print(f"\n{prompt}")
    for i, opt in enumerate(options, 1):
        marker = " ← default" if default_idx is not None and i - 1 == default_idx else ""
        print(f"  {i}. {opt}{marker}")
    while True:
        raw = input("  Choice: ").strip()
        if not raw and default_idx is not None:
            return default_idx, options[default_idx]
        try:
            idx = int(raw) - 1
            if 0 <= idx < len(options):
                return idx, options[idx]
        except ValueError:
            pass
        print(f"  Enter a number 1–{len(options)}.")


def ask_yesno(prompt, default=True):
    hint = "[Y/n]" if default else "[y/N]"
    raw = input(f"\n{prompt} {hint}: ").strip().lower()
    if not raw:
        return default
    return raw.startswith("y")


def banner(title):
    hr("═")
    print(f"  {title}")
    hr("═")


# ── Q1 — Partner identity ──────────────────────────────────────────────────────

def q1_partner_info(prior=None):
    banner("Q1 / 6  —  THE JOCKEY: Who is running this search?")
    print("  Identifies whose thesis this run is configured for.")

    name  = ask("Your name",                prior.get("partner_name")  if prior else None)
    fund  = ask("Fund / entity name",       prior.get("fund")          if prior else "Albatross Partners")
    mand  = ask("One-line mandate for this run (e.g. 'JP – waste/water focus, Italy, EBITDA ≥ 1M')",
                prior.get("mandate_description") if prior else None)
    return {"partner_name": name, "fund": fund, "mandate_description": mand}


# ── Q2 — The Track (industry) ──────────────────────────────────────────────────

def q2_industry_focus(niche_cfg, prior=None):
    banner("Q2 / 6  —  THE TRACK: Industry focus")
    print(
        "  Yale principle: industry selection comes before company selection.\n"
        "  A good company in a bad industry is less attractive than a decent\n"
        "  company in a structurally attractive niche."
    )

    niche_keys  = list(niche_cfg.keys())
    niche_names = [f"{niche_cfg[k]['display_name']}  (score {niche_cfg[k]['indicative_score']})" for k in niche_keys]
    all_opts = (
        ["Open mandate — score all industries, let NACE quality decide"] +
        [f"Focus niche: {n}" for n in niche_names] +
        ["Custom NACE codes — enter manually"]
    )

    idx, _ = ask_choice("Industry focus mode:", all_opts,
                        default_idx=0 if (not prior or prior.get("mode") == "open") else None)

    if idx == 0:
        return {
            "mode": "open",
            "niches": [],
            "nace_codes_include": [],
            "nace_codes_exclude": [],
            "selected_niche_key": None,
        }

    if idx == len(all_opts) - 1:
        raw = ask("NACE codes to include (comma-separated, e.g. '38,71,80')", "")
        inc = [c.strip() for c in raw.split(",") if c.strip()]
        raw2 = ask("NACE codes to hard-exclude (comma-separated, or blank)", "")
        exc = [c.strip() for c in raw2.split(",") if c.strip()]
        return {
            "mode": "include" if inc else "open",
            "niches": inc,
            "nace_codes_include": inc,
            "nace_codes_exclude": exc,
            "selected_niche_key": None,
        }

    # Selected a named niche
    niche_key = niche_keys[idx - 1]
    niche      = niche_cfg[niche_key]
    print(f"\n  Selected: {niche['display_name']}")
    print(f"  Thesis:   {niche['thesis_summary']}")
    print(f"  Revenue signals to look for: {niche['revenue_model_note']}")
    add_exc = ask("Any additional NACE codes to hard-exclude? (comma-separated, or blank)", "")
    exc = [c.strip() for c in add_exc.split(",") if c.strip()]
    return {
        "mode": "include",
        "niches": [niche["display_name"]],
        "nace_codes_include": niche["top_nace_codes"],
        "nace_codes_exclude": exc,
        "selected_niche_key": niche_key,
    }


# ── Q3 — The Horse: financial dimensions ──────────────────────────────────────

def q3_financial_profile(prior=None):
    banner("Q3 / 6  —  THE HORSE (financials): Size & valuation sweet spot")
    p = prior or {}
    print(
        "  Defaults: CLAUDE.md investment thesis + IESE 2024 empirical benchmarks\n"
        "  (median completed acquisition: €7.8M revenue, 24% EBITDA margin, 5.7× EV/EBITDA,\n"
        "  11% revenue growth). Press Enter to accept each default.\n"
        "\n"
        "  NOTE: EBITDA margin >30% is a yellow flag (Yale 2020). High margins can signal\n"
        "  underinvestment or unsustainability — 'margins can only go down from there.'"
    )

    rev_min  = ask_float("Revenue minimum  (EUR M)",  p.get("revenue_min_m",       DEFAULTS["revenue_min_m"]),       lo=0.1)
    rev_max  = ask_float("Revenue maximum  (EUR M)",  p.get("revenue_max_m",       DEFAULTS["revenue_max_m"]),       lo=rev_min)
    ebt_smin = ask_float("EBITDA sweet spot min (EUR M)", p.get("ebitda_sweet_min_m", DEFAULTS["ebitda_sweet_min_m"]),  lo=0.1)
    ebt_smax = ask_float("EBITDA sweet spot max (EUR M)", p.get("ebitda_sweet_max_m", DEFAULTS["ebitda_sweet_max_m"]),  lo=ebt_smin)
    ebt_min  = ask_float("EBITDA outer min (EUR M) — below this is usually too small",
                         p.get("ebitda_min_m", DEFAULTS["ebitda_min_m"]), lo=0.1)
    ebt_max  = ask_float("EBITDA outer max (EUR M) — above this risks PE competition",
                         p.get("ebitda_max_m", DEFAULTS["ebitda_max_m"]), lo=ebt_min)
    mgn_min  = ask_float("EBITDA margin minimum  (%)",  p.get("margin_min_pct",  DEFAULTS["margin_min_pct"])  * 100, lo=0) / 100
    ev_max   = ask_float("Maximum EV/EBITDA multiple  (Yale range: 4–7×, median 5.7×)",
                         p.get("ev_ebitda_max", DEFAULTS["ev_ebitda_max"]), lo=1.0)
    growth_req = ask_yesno("Require positive multi-year revenue growth?",
                           p.get("revenue_growth_required", False))

    return {
        "revenue_min_m":          rev_min,
        "revenue_max_m":          rev_max,
        "ebitda_sweet_min_m":     ebt_smin,
        "ebitda_sweet_max_m":     ebt_smax,
        "ebitda_min_m":           ebt_min,
        "ebitda_max_m":           ebt_max,
        "margin_min_pct":         mgn_min,
        "margin_preferred_pct":   DEFAULTS["margin_preferred_pct"],
        "margin_flag_above_pct":  DEFAULTS["margin_flag_above_pct"],
        "ev_ebitda_max":          ev_max,
        "revenue_growth_required": growth_req,
    }


# ── Q4 — The Horse: revenue quality ───────────────────────────────────────────

def q4_revenue_model(prior=None):
    banner("Q4 / 6  —  THE HORSE (revenue model): Quality floor")
    p = prior or {}
    print(
        "  Yale 2020 — Customer Lifetime Value ROI by revenue type:\n"
    )
    for n, (key, label, roi) in REVENUE_TIERS.items():
        print(f"    {n}. {label:<36}  {roi}")
    print(
        "\n  Contractual recurring gives the highest protection: you begin the year\n"
        "  with revenue already locked in. Transactional forces full revenue replacement\n"
        "  every year — more execution risk for a first-time CEO."
    )

    prior_tier_key = p.get("min_tier", "repeat")
    prior_tier_num = next((n for n, (k, _, _) in REVENUE_TIERS.items() if k == prior_tier_key), 3)

    while True:
        raw = input(f"\n  Lowest revenue tier you would accept  [default: {prior_tier_num}]: ").strip()
        if not raw:
            min_tier_num = prior_tier_num
            break
        try:
            v = int(raw)
            if 1 <= v <= 5:
                min_tier_num = v
                break
        except ValueError:
            pass
        print("  Enter a number 1–5.")

    min_tier_key = REVENUE_TIERS[min_tier_num][0]
    print(f"  → Minimum tier: {REVENUE_TIERS[min_tier_num][1]}")

    b2b = ask_yesno("B2B required (exclude consumer-facing businesses)?",
                    p.get("b2b_required", True))

    print(
        "\n  Yale investor benchmark: institutional buyers typically require\n"
        "  ≥60% of revenue from recurring sources. Leave at 0% for no floor."
    )
    rec_floor = ask_float("Recurring revenue floor  (%)", p.get("recurring_floor_pct", 0) * 100, lo=0, hi=100) / 100

    return {
        "min_tier":           min_tier_key,
        "min_tier_num":       min_tier_num,
        "recurring_floor_pct": rec_floor,
        "b2b_required":       b2b,
        "preferred":          ["contractual_recurring", "noncontractual_recurring"],
    }


# ── Q5 — Hard exclusions ───────────────────────────────────────────────────────

def q5_hard_exclusions(prior=None):
    banner("Q5 / 6  —  Hard exclusions (auto-reject regardless of score)")
    p = prior or {}
    print(
        "  The following are always on — they reflect PE competition, acquirability,\n"
        "  and Yale's structural disqualifiers for first-time owner-operators:\n"
        "\n"
        "  ✓  PE-owned or institutional GUO\n"
        "  ✓  Subsidiary of large corporate group (BvD A/B independence)\n"
        "  ✓  Public concession utility (NACE 36/37/38 with public GUO)\n"
        "  ✓  Camera di commercio / trade association ownership\n"
        "  ✓  Already contacted and replied NO\n"
    )

    extras = [
        ("union_present",          "Union presence / collective bargaining complexity"),
        ("high_reimbursement_risk","High public reimbursement dependency (healthcare SSN, DRG)"),
        ("high_rd_dependency",     "Heavy R&D dependency (technology reinvention risk)"),
        ("construction_cyclicality","Construction cyclicality (NACE 41–43)"),
    ]

    print("  Additional exclusions — select any to add (comma-separated numbers, or Enter for none):")
    for i, (key, label) in enumerate(extras, 1):
        active = p.get(key, False)
        marker = " ← currently ON" if active else ""
        print(f"    {i}. {label}{marker}")

    raw = input("\n  Add (numbers) / toggle: ").strip()
    selected_indices = set()
    if raw:
        for tok in raw.split(","):
            try:
                v = int(tok.strip())
                if 1 <= v <= len(extras):
                    selected_indices.add(v - 1)
            except ValueError:
                pass

    result = {
        "pe_institutional_owned":   True,
        "large_group_subsidiary":   True,
        "public_concession_utility":True,
        "camera_di_commercio":      True,
        "already_rejected":         True,
    }
    for i, (key, _) in enumerate(extras):
        result[key] = (i in selected_indices) or p.get(key, False)

    raw_kw = ask("Custom keywords to always reject (comma-separated, or blank)", "")
    result["custom_keywords"] = [k.strip() for k in raw_kw.split(",") if k.strip()]

    raw_nace = ask("Custom NACE codes to always reject (comma-separated, or blank)", "")
    result["custom_nace_exclusions"] = [c.strip() for c in raw_nace.split(",") if c.strip()]

    return result


# ── Q6 — The Jockey: partner fit (optional) ────────────────────────────────────

def q6_partner_fit(partners, prior=None):
    banner("Q6 / 6  —  THE JOCKEY: Partner sector fit (optional)")
    p = prior or {}
    print(
        "  If a specific operator/CEO candidate is associated with this search,\n"
        "  the pipeline can score sector fit using their industry profile.\n"
        "  If not, this dimension is removed from scoring.\n"
    )

    pnames = list(partners.keys())
    if not pnames:
        print("  (No partner profiles found in partner_profile.yaml — skipping.)")
        return {"enabled": False, "partner_name": None, "profile_source": "partner_profile.yaml"}

    print("  Available partner profiles:")
    for i, name in enumerate(pnames, 1):
        hint = partners[name]
        print(f"    {i}. {name}  —  NACE divisions: {hint}")
    print(f"    {len(pnames)+1}. No partner fit scoring (remove dimension)")

    prior_name = p.get("partner_name")
    default_idx = len(pnames)
    if prior_name and prior_name in pnames:
        default_idx = pnames.index(prior_name)

    opts = pnames + ["No partner fit scoring"]
    idx, _ = ask_choice("Partner for this run:", opts, default_idx=default_idx)

    if idx >= len(pnames):
        return {"enabled": False, "partner_name": None, "profile_source": "partner_profile.yaml"}

    return {"enabled": True, "partner_name": pnames[idx], "profile_source": "partner_profile.yaml"}


# ── Data availability report ───────────────────────────────────────────────────

def show_data_availability(coverage, n_total):
    hr()
    print("  DATA COVERAGE FOR THIS RUN\n")
    rows = [
        ("revenue",          "Revenue",           True),
        ("ebitda",           "EBITDA",            True),
        ("ebitda_margin",    "EBITDA margin",      True),
        ("revenue_growth",   "Revenue growth",     True),
        ("ownership_detail", "Ownership detail",   True),
        ("nace_code",        "NACE code",          True),
        ("website_url",      "Website URL",        False),
        ("capex",            "Capex data",         False),
        ("owner_age",        "Owner age",          False),
    ]
    disabled = []
    for key, label, required in rows:
        pct, n, total = coverage.get(key, (0, 0, n_total))
        if pct >= 50:
            mark  = "✓"
            note  = "scoreable"
            if pct < 80:
                note += " — incomplete scores flagged"
        else:
            mark = "✗"
            note = "DISABLED — insufficient coverage"
            if required:
                disabled.append(key)
        print(f"  {mark}  {label:<24} {pct:>3}%  ({n:,}/{total:,})  {note}")

    if disabled:
        print(f"\n  Dimensions disabled: {', '.join(disabled)}")
    hr()
    return disabled


# ── Config preview ─────────────────────────────────────────────────────────────

def show_config_preview(state, coverage, n_total):
    banner("CONFIG PREVIEW  —  type 'yes' to save, 'no' to restart")
    p1, p2, p3, p4, p5, p6 = (state["q1"], state["q2"], state["q3"],
                                state["q4"], state["q5"], state["q6"])

    print(f"\n  Partner         : {p1['partner_name']}  ({p1['fund']})")
    print(f"  Mandate         : {p1['mandate_description']}")
    print(f"\n  Industry focus  : {p2['mode'].upper()}")
    if p2["niches"]:
        print(f"  Niches          : {', '.join(str(x) for x in p2['niches'])}")
    if p2["nace_codes_include"]:
        print(f"  NACE include    : {', '.join(p2['nace_codes_include'])}")
    if p2["nace_codes_exclude"]:
        print(f"  NACE exclude    : {', '.join(p2['nace_codes_exclude'])}")

    print(f"\n  Revenue         : €{p3['revenue_min_m']}M – €{p3['revenue_max_m']}M")
    print(f"  EBITDA sweet    : €{p3['ebitda_sweet_min_m']}M – €{p3['ebitda_sweet_max_m']}M")
    print(f"  EBITDA outer    : €{p3['ebitda_min_m']}M – €{p3['ebitda_max_m']}M")
    print(f"  Margin floor    : {p3['margin_min_pct']*100:.0f}%   (>30% flagged as yellow)")
    print(f"  EV/EBITDA max   : {p3['ev_ebitda_max']}×")
    print(f"  Growth required : {'yes' if p3['revenue_growth_required'] else 'no'}")

    tier_label = REVENUE_TIERS[p4["min_tier_num"]][1]
    print(f"\n  Revenue quality : min tier {p4['min_tier_num']} — {tier_label}")
    if p4["recurring_floor_pct"] > 0:
        print(f"  Recurring floor : {p4['recurring_floor_pct']*100:.0f}%")
    print(f"  B2B required    : {'yes' if p4['b2b_required'] else 'no'}")

    active_excl = [k for k, v in p5.items()
                   if isinstance(v, bool) and v and k not in ("custom_keywords", "custom_nace_exclusions")]
    print(f"\n  Hard exclusions : {', '.join(active_excl)}")
    if p5.get("custom_keywords"):
        print(f"  Custom keywords : {', '.join(p5['custom_keywords'])}")

    if p6["enabled"]:
        print(f"\n  Partner fit     : {p6['partner_name']}  (scoring enabled)")
    else:
        print(f"\n  Partner fit     : disabled (not scored)")

    print(f"\n  Send threshold  : ≥ {DEFAULTS['send_threshold']}")
    print(f"  Review threshold: ≥ {DEFAULTS['review_threshold']}")
    hr()


# ── Build run_config dict ──────────────────────────────────────────────────────

def build_run_config(state, coverage, ts, mapped_file):
    p1, p2, p3, p4, p5, p6 = (state["q1"], state["q2"], state["q3"],
                                state["q4"], state["q5"], state["q6"])

    weights = dict(DEFAULT_WEIGHTS)
    if not p6["enabled"]:
        weights["partner_fit"] = 0.0

    disabled_dims = []
    for key, dim in [("capex", "cash_conversion"), ("owner_age", "owner_age")]:
        pct, _, _ = coverage.get(key, (0, 0, 0))
        if pct < 10:
            disabled_dims.append(dim)

    data_avail = {
        "revenue":          coverage.get("revenue",         (0,0,0))[0] >= 30,
        "ebitda":           coverage.get("ebitda",          (0,0,0))[0] >= 30,
        "ebitda_margin":    coverage.get("ebitda_margin",   (0,0,0))[0] >= 30,
        "growth_trajectory":coverage.get("revenue_growth",  (0,0,0))[0] >= 30,
        "ownership_detail": coverage.get("ownership_detail",(0,0,0))[0] >= 30,
        "website_url":      coverage.get("website_url",     (0,0,0))[0] >= 10,
        "nace_code":        coverage.get("nace_code",       (0,0,0))[0] >= 30,
        "capex":            coverage.get("capex",           (0,0,0))[0] >= 30,
        "owner_age":        coverage.get("owner_age",       (0,0,0))[0] >= 30,
    }

    return {
        "meta": {
            "run_id":              ts,
            "partner_name":        p1["partner_name"],
            "fund":                p1["fund"],
            "mandate_description": p1["mandate_description"],
            "created_at":          datetime.now().isoformat(timespec="seconds"),
            "onboarding_source":   "agent_v1",
            "mapped_file":         str(mapped_file),
        },
        "size_range": {
            "revenue_min_m":       p3["revenue_min_m"],
            "revenue_max_m":       p3["revenue_max_m"],
            "ebitda_min_m":        p3["ebitda_min_m"],
            "ebitda_max_m":        p3["ebitda_max_m"],
            "ebitda_sweet_spot_min_m": p3["ebitda_sweet_min_m"],
            "ebitda_sweet_spot_max_m": p3["ebitda_sweet_max_m"],
        },
        "financial_thresholds": {
            "ebitda_margin_min_pct":       p3["margin_min_pct"],
            "ebitda_margin_preferred_pct": p3["margin_preferred_pct"],
            "ebitda_margin_flag_above_pct":p3["margin_flag_above_pct"],
            "ev_ebitda_max":               p3["ev_ebitda_max"],
            "revenue_growth_required":     p3["revenue_growth_required"],
            "recurring_revenue_min_pct":   p4["recurring_floor_pct"],
        },
        "industry_focus": {
            "mode":                p2["mode"],
            "niches":              p2["niches"],
            "nace_codes_include":  p2["nace_codes_include"],
            "nace_codes_exclude":  p2["nace_codes_exclude"],
            "selected_niche_key":  p2.get("selected_niche_key"),
        },
        "revenue_model": {
            "min_tier":            p4["min_tier"],
            "min_tier_num":        p4["min_tier_num"],
            "recurring_floor_pct": p4["recurring_floor_pct"],
            "b2b_required":        p4["b2b_required"],
            "preferred":           p4["preferred"],
        },
        "hard_exclusions": p5,
        "scoring": {
            "mode":             "balanced",
            "weights":          weights,
            "send_threshold":   DEFAULTS["send_threshold"],
            "review_threshold": DEFAULTS["review_threshold"],
        },
        "partner_fit": p6,
        "data_availability":  data_avail,
        "dimensions_disabled": disabled_dims,
    }


# ── Write output files ─────────────────────────────────────────────────────────

def write_run_config(cfg, out_dir, date_str):
    out_dir.mkdir(parents=True, exist_ok=True)
    path = out_dir / f"run_config_{date_str}.json"
    path.write_text(json.dumps(cfg, indent=2, ensure_ascii=False), encoding="utf-8")
    return path


def write_thesis_config(state, cfg, coverage, out_dir, date_str, n_total):
    p1, p2, p3, p4, p5, p6 = (state["q1"], state["q2"], state["q3"],
                                state["q4"], state["q5"], state["q6"])
    out_dir.mkdir(parents=True, exist_ok=True)
    path = out_dir / f"thesis_config_{date_str}.md"

    tier_label = REVENUE_TIERS[p4["min_tier_num"]][1]
    tier_roi   = REVENUE_TIERS[p4["min_tier_num"]][2]

    active_excl = [k for k, v in p5.items()
                   if isinstance(v, bool) and v and k not in ("custom_keywords", "custom_nace_exclusions")]

    cov_lines = []
    for key, label in [("revenue","Revenue"), ("ebitda","EBITDA"), ("ebitda_margin","EBITDA margin"),
                        ("revenue_growth","Revenue growth"), ("ownership_detail","Ownership"),
                        ("nace_code","NACE code"), ("website_url","Website URL"),
                        ("capex","Capex"), ("owner_age","Owner age")]:
        pct, n, t = coverage.get(key, (0, 0, n_total))
        mark = "✓" if pct >= 50 else "✗"
        cov_lines.append(f"- {mark} {label}: {pct}% ({n:,}/{t:,} companies)")

    disabled_str = (", ".join(cfg["dimensions_disabled"]) or "none")

    lines = [
        f"# Thesis Config — {p1['partner_name']} — {date_str}",
        "",
        "## Mandate",
        f"{p1['mandate_description']}",
        f"Fund: {p1['fund']}",
        "",
        "## Framework Applied",
        "Track (industry) → Horse (business) → Jockey (fit). Source: Wasserstein et al., Yale 2020.",
        "",
        "## Size Range",
        "| Metric | Sweet Spot | Outer Range |",
        "|---|---|---|",
        f"| Revenue | €{p3['revenue_min_m']}M–€{p3['revenue_max_m']}M | — |",
        f"| EBITDA | €{p3['ebitda_sweet_min_m']}M–€{p3['ebitda_sweet_max_m']}M | €{p3['ebitda_min_m']}M–€{p3['ebitda_max_m']}M |",
        "",
        f"EBITDA margin: ≥{p3['margin_min_pct']*100:.0f}% preferred ({p3['margin_preferred_pct']*100:.0f}%+ ideal). "
        f">30% flagged as yellow (Yale: potential underinvestment — margins can only go down).",
        f"Valuation: ≤ {p3['ev_ebitda_max']}× EV/EBITDA (Yale range 4–7×, IESE 2024 median 5.7×).",
        f"Growth: {'positive multi-year required' if p3['revenue_growth_required'] else 'preferred but not required'}.",
        "",
        "## Industry Focus",
        f"Mode: {p2['mode'].upper()}",
    ]
    if p2["niches"]:
        lines.append(f"Niches: {', '.join(str(x) for x in p2['niches'])}")
    if p2["nace_codes_include"]:
        lines.append(f"NACE include: {', '.join(p2['nace_codes_include'])}")
    if p2["nace_codes_exclude"]:
        lines.append(f"NACE exclude: {', '.join(p2['nace_codes_exclude'])}")

    lines += [
        "",
        "## Revenue Quality Floor",
        f"Minimum tier accepted: {tier_label}  ({tier_roi})",
        f"Recurring floor: {p4['recurring_floor_pct']*100:.0f}%"
        + (" (Yale investor benchmark: ≥60%)" if p4["recurring_floor_pct"] >= 0.60 else ""),
        f"B2B required: {'yes' if p4['b2b_required'] else 'no'}",
        "",
        "## Hard Exclusions",
    ]
    for excl in active_excl:
        lines.append(f"- {excl.replace('_', ' ').title()}")
    if p5.get("custom_keywords"):
        lines.append(f"- Custom keywords: {', '.join(p5['custom_keywords'])}")
    if p5.get("custom_nace_exclusions"):
        lines.append(f"- Custom NACE: {', '.join(p5['custom_nace_exclusions'])}")

    lines += [
        "",
        "## Scoring Weights",
        "| Dimension | Weight |",
        "|---|---|",
    ]
    for dim, w in cfg["scoring"]["weights"].items():
        lines.append(f"| {dim.replace('_', ' ').title()} | {w} |")

    lines += [
        "",
        "## Thresholds",
        f"Send: ≥ {cfg['scoring']['send_threshold']} | "
        f"Watch: ≥ {cfg['scoring']['review_threshold']} | "
        f"Pass: < {cfg['scoring']['review_threshold']}",
        "",
        "## Partner Fit",
        f"{'Enabled — ' + p6['partner_name'] if p6['enabled'] else 'Disabled (not scored)'}",
        "",
        "## Data Availability",
    ]
    lines += cov_lines
    lines.append(f"Disabled dimensions: {disabled_str}")
    lines += [
        "",
        "---",
        f"*Generated by onboarding_agent.py v1 — {datetime.now().strftime('%Y-%m-%d %H:%M')}*",
    ]

    path.write_text("\n".join(lines), encoding="utf-8")
    return path


# ── Prior config loader ────────────────────────────────────────────────────────

def load_prior_config(config_path: Path):
    """Load a prior run_config.json (or find its companion if given a thesis_config.md)."""
    p = Path(config_path)
    if not p.exists():
        print(f"  Warning: --config file not found: {p}", file=sys.stderr)
        return None

    if p.suffix == ".md":
        # Look for companion run_config_[date].json in same directory
        date_match = re.search(r"(\d{8})", p.name)
        if date_match:
            companion = p.parent / f"run_config_{date_match.group(1)}.json"
            if companion.exists():
                p = companion
                print(f"  Loaded prior config from companion: {companion.name}")
            else:
                print(f"  No companion run_config found for {p.name} — starting fresh.")
                return None
        else:
            print(f"  Could not parse date from {p.name} — starting fresh.")
            return None

    try:
        data = json.loads(p.read_text(encoding="utf-8"))
        return data
    except Exception as e:
        print(f"  Warning: could not parse {p.name}: {e}", file=sys.stderr)
        return None


def prior_to_state(data):
    """Convert run_config.json back into the Q1–Q6 state dict for pre-filling."""
    if not data:
        return {}
    m  = data.get("meta", {})
    sz = data.get("size_range", {})
    ft = data.get("financial_thresholds", {})
    ind = data.get("industry_focus", {})
    rv  = data.get("revenue_model", {})
    he  = data.get("hard_exclusions", {})
    pf  = data.get("partner_fit", {})

    return {
        "q1": {
            "partner_name":        m.get("partner_name"),
            "fund":                m.get("fund"),
            "mandate_description": m.get("mandate_description"),
        },
        "q2": {
            "mode":               ind.get("mode", "open"),
            "niches":             ind.get("niches", []),
            "nace_codes_include": ind.get("nace_codes_include", []),
            "nace_codes_exclude": ind.get("nace_codes_exclude", []),
            "selected_niche_key": ind.get("selected_niche_key"),
        },
        "q3": {
            "revenue_min_m":         sz.get("revenue_min_m",       DEFAULTS["revenue_min_m"]),
            "revenue_max_m":         sz.get("revenue_max_m",       DEFAULTS["revenue_max_m"]),
            "ebitda_sweet_min_m":    sz.get("ebitda_sweet_spot_min_m", DEFAULTS["ebitda_sweet_min_m"]),
            "ebitda_sweet_max_m":    sz.get("ebitda_sweet_spot_max_m", DEFAULTS["ebitda_sweet_max_m"]),
            "ebitda_min_m":          sz.get("ebitda_min_m",        DEFAULTS["ebitda_min_m"]),
            "ebitda_max_m":          sz.get("ebitda_max_m",        DEFAULTS["ebitda_max_m"]),
            "margin_min_pct":        ft.get("ebitda_margin_min_pct",       DEFAULTS["margin_min_pct"]),
            "margin_preferred_pct":  ft.get("ebitda_margin_preferred_pct", DEFAULTS["margin_preferred_pct"]),
            "margin_flag_above_pct": ft.get("ebitda_margin_flag_above_pct",DEFAULTS["margin_flag_above_pct"]),
            "ev_ebitda_max":         ft.get("ev_ebitda_max",       DEFAULTS["ev_ebitda_max"]),
            "revenue_growth_required": ft.get("revenue_growth_required", False),
        },
        "q4": {
            "min_tier":            rv.get("min_tier",    "repeat"),
            "min_tier_num":        rv.get("min_tier_num", 3),
            "recurring_floor_pct": rv.get("recurring_floor_pct", 0.0),
            "b2b_required":        rv.get("b2b_required", True),
            "preferred":           rv.get("preferred",   ["contractual_recurring", "noncontractual_recurring"]),
        },
        "q5": he,
        "q6": pf,
    }


# ── Main ──────────────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(
        description="Onboarding agent — interview a partner to configure the pipeline.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=__doc__,
    )
    parser.add_argument(
        "--mapped", required=True,
        help="Path to mapped CSV/XLSX (schema_mapper output, or step1_processed.xlsx).",
    )
    parser.add_argument(
        "--config", default=None,
        help="Path to a prior run_config_[date].json or thesis_config_[date].md to reload.",
    )
    parser.add_argument(
        "--output-dir", default=None,
        help="Output directory (default: pipeline_output/[partner_name]/[timestamp]/).",
    )
    args = parser.parse_args()

    # ── Load mapped file ───────────────────────────────────────────────────────
    mapped_path = Path(args.mapped).resolve()
    if not mapped_path.exists():
        print(f"Error: mapped file not found: {mapped_path}", file=sys.stderr)
        sys.exit(1)

    df = None
    n_total = 0
    coverage = {}
    if HAS_PANDAS:
        try:
            if mapped_path.suffix.lower() in (".xlsx", ".xls"):
                try:
                    df = pd.read_excel(mapped_path, engine="calamine")
                except Exception:
                    df = pd.read_excel(mapped_path, engine="openpyxl")
            else:
                df = pd.read_csv(mapped_path, low_memory=False)
            n_total  = len(df)
            coverage = compute_field_coverage(df)
        except Exception as e:
            print(f"  Warning: could not read mapped file ({e}) — coverage skipped.", file=sys.stderr)

    # ── Load prior config (optional) ──────────────────────────────────────────
    prior_data  = load_prior_config(args.config) if args.config else None
    prior_state = prior_to_state(prior_data)

    # ── Banner ─────────────────────────────────────────────────────────────────
    banner("SEARCH FUND SOURCING PIPELINE — THESIS ONBOARDING")
    print(
        "  Framework: Yale Track → Horse → Jockey  (Wasserstein et al. 2020)\n"
        f"  Mapped file : {mapped_path.name}  ({n_total:,} companies)\n"
    )
    if prior_state:
        print(f"  Loaded prior config for: {prior_state.get('q1', {}).get('partner_name', '?')}")
        print("  (Defaults pre-filled — press Enter to accept, or type new values)\n")

    if n_total:
        print("  Field coverage summary:")
        for key, label in [("revenue","Revenue"), ("ebitda","EBITDA"), ("nace_code","NACE"),
                            ("website_url","Website"), ("ownership_detail","Ownership")]:
            pct, n, t = coverage.get(key, (0, 0, n_total))
            bar = "█" * (pct // 10) + "░" * (10 - pct // 10)
            print(f"    {label:<14} {bar}  {pct:>3}%")
    hr()

    # ── Interview ──────────────────────────────────────────────────────────────
    niche_cfg = load_niche_config()
    partners  = load_partners()

    while True:
        state = {
            "q1": q1_partner_info(prior_state.get("q1")),
            "q2": q2_industry_focus(niche_cfg, prior_state.get("q2")),
            "q3": q3_financial_profile(prior_state.get("q3")),
            "q4": q4_revenue_model(prior_state.get("q4")),
            "q5": q5_hard_exclusions(prior_state.get("q5")),
            "q6": q6_partner_fit(partners, prior_state.get("q6")),
        }

        # Data availability
        hr()
        print()
        disabled = show_data_availability(coverage, n_total)

        # Config preview
        show_config_preview(state, coverage, n_total)

        confirm = input("  Save and proceed? [yes / no / restart]: ").strip().lower()
        if confirm.startswith("y"):
            break
        if confirm.startswith("r"):
            prior_state = {}
            continue
        print("\n  Aborted — no files written.")
        sys.exit(0)

    # ── Resolve output directory ──────────────────────────────────────────────
    ts       = datetime.now().strftime("%Y%m%d_%H%M%S")
    date_str = ts[:8]
    pname    = re.sub(r"[^a-z0-9_]", "_", state["q1"]["partner_name"].lower())[:20]

    if args.output_dir:
        out_dir = Path(args.output_dir).resolve()
    else:
        out_dir = DEFAULT_OUTPUT_DIR / pname / ts

    # ── Build and write config ────────────────────────────────────────────────
    cfg       = build_run_config(state, coverage, ts, mapped_path)
    rc_path   = write_run_config(cfg, out_dir, date_str)
    thm_path  = write_thesis_config(state, cfg, coverage, out_dir, date_str, n_total)

    hr("═")
    print("  CONFIG SAVED\n")
    print(f"  run_config  : {rc_path}")
    print(f"  thesis_config: {thm_path}")
    print(f"\n  Next step:")
    print(f"    python3 step2_score.py step1_processed.xlsx step2_scored.xlsx step2_send_list.xlsx \\")
    print(f"           --config \"{rc_path}\"")
    hr("═")


if __name__ == "__main__":
    main()
