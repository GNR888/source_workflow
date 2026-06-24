"""
Step 5 (v3): Composite scoring + 4-tier outreach output.

Scoring:
  step5_score = 0.60 * total_score + 0.25 * revenue_model_bonus + 0.15 * leverage_bonus

Tiers:
  Tier 1 — Outreach now  (step5_score >= 70, non-confirmed-transactional, cap 20)
  Tier 2 — Monitor       (step5_score >= 55, cap 30)
  Tier 3 — Held for future
  Excluded               (failed scrape + no revenue evidence, or overleveraged)

Usage:
    python step5_final_output.py [--output-name NAME] [--profile PATH]
"""

import argparse
import json
import os
import re
import sys
import time
from pathlib import Path

import anthropic
import numpy as np
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# Partner fit module (same directory)
sys.path.insert(0, str(Path(__file__).parent))
try:
    from step2_partner_fit import score_partner_fit, load_profile, build_key_signals
    _PARTNER_FIT_AVAILABLE = True
except ImportError:
    _PARTNER_FIT_AVAILABLE = False
    print("Warning: step2_partner_fit.py not found — partner fit scoring disabled.")

# ── Constants ──────────────────────────────────────────────────────────────────

INPUT_FILE           = "step4_website_screened.xlsx"
DEFAULT_OUT          = "step5_final_output.xlsx"
DEFAULT_PROFILE_PATH = Path(__file__).parent / "partner_profile.yaml"

TIER1_SCORE_MIN = 70.0
TIER2_SCORE_MIN = 55.0
TIER1_CAP       = 20
TIER2_CAP       = 30

# (revenue_model, confidence) → bonus points (0–100)
_RM_BONUS_MAP = {
    ("contractual_recurring",    "high"):   100,
    ("contractual_recurring",    "medium"):  80,
    ("noncontractual_recurring", "high"):    80,
    ("noncontractual_recurring", "medium"):  60,
    ("repeat",                   "high"):    60,
    ("repeat",                   "medium"):  40,
    ("transactional",            None):       0,
}

_LEV_BONUS_MAP = {
    "net_cash":          100,
    "low_leverage":       90,
    "moderate_leverage":  70,
    "high_leverage":      30,
    "overleveraged":       0,
    "unknown":            50,
}

# Composite weights — must sum to 1.0
W_TOTAL_SCORE   = 0.60
W_REVENUE_MODEL = 0.25
W_LEVERAGE      = 0.15

# Excel colours
CLR_HEADER = "1F3864"
CLR_T1     = "C6EFCE"
CLR_T2     = "FFEB9C"
CLR_T3     = "DAE8FC"
CLR_EXCL   = "FFCCCC"
CLR_WHITE  = "FFFFFF"


# ── Helpers ────────────────────────────────────────────────────────────────────

def find_col(df, *keywords):
    for col in df.columns:
        if any(k.lower() in str(col).lower() for k in keywords):
            return col
    return None


def to_pct(series):
    s = pd.to_numeric(series, errors="coerce")
    if s.notna().any() and s.dropna().abs().median() < 2:
        s = s * 100
    return s


def fmt_eur(val):
    try:
        v = float(val)
        if v >= 1_000:
            return f"EUR {v / 1_000:,.1f}M"
        return f"EUR {v:,.0f}K"
    except (TypeError, ValueError):
        return "N/A"


def safe_list_str(val) -> list:
    if isinstance(val, list):
        return val
    if isinstance(val, str) and val.strip().startswith("["):
        try:
            return [x for x in json.loads(val) if x]
        except Exception:
            pass
    if isinstance(val, str) and val.strip():
        return [val.strip()]
    return []


# ── Step 5 Scoring ─────────────────────────────────────────────────────────────

def _revenue_model_bonus(revenue_model, revenue_model_confidence, scrape_status) -> float:
    ss = str(scrape_status or "").strip().lower()
    if ss in ("scrape_failed", "no_url"):
        return 30.0

    rm = str(revenue_model or "").strip().lower()
    rc = str(revenue_model_confidence or "").strip().lower()

    if rm == "transactional":
        return 0.0
    if not rm or rm == "unknown":
        return 20.0

    # Try exact (model, confidence) match first, then (model, None) wildcard
    for conf in (rc, None):
        key = (rm, conf)
        if key in _RM_BONUS_MAP:
            return float(_RM_BONUS_MAP[key])

    return 20.0


def _leverage_bonus(leverage_flag) -> float:
    flag = str(leverage_flag or "").strip().lower()
    return float(_LEV_BONUS_MAP.get(flag, _LEV_BONUS_MAP["unknown"]))


def compute_step5_score(row) -> float:
    try:
        ts = float(row.get("total_score") or 0)
    except (TypeError, ValueError):
        ts = 0.0

    rm_bonus  = _revenue_model_bonus(
        row.get("revenue_model"),
        row.get("revenue_model_confidence"),
        row.get("scrape_status"),
    )
    lev_bonus = _leverage_bonus(row.get("leverage_flag"))

    return round(W_TOTAL_SCORE * ts + W_REVENUE_MODEL * rm_bonus + W_LEVERAGE * lev_bonus, 1)


def _get_rev_model_component(row) -> float:
    """Return the numeric revenue model score component used in step5."""
    for k in ("nace_revenue_model_prior_final", "nace_revenue_model_prior",
              "score_revenue_quality"):
        v = row.get(k)
        if v is not None:
            try:
                f = float(v)
                if not np.isnan(f):
                    return f
            except (TypeError, ValueError):
                pass
    return 1.0


def _build_score_breakdown(row) -> str:
    """Short audit string showing how step5_score was computed."""
    def _v(k):
        val = row.get(k)
        if val is None:
            return "?"
        try:
            f = float(val)
            if np.isnan(f):
                return "?"
            return str(int(f)) if f == int(f) else f"{f:.1f}"
        except (TypeError, ValueError):
            return "?"

    rv = _get_rev_model_component(row)
    rv_str = str(int(rv)) if rv == int(rv) else f"{rv:.1f}"
    sc = row.get("step5_score", "?")
    return (f"ind={_v('score_industry')} sz={_v('score_size')} "
            f"mg={_v('score_margin')} gr={_v('score_growth')} "
            f"own={_v('score_ownership')} emp={_v('score_employees')} "
            f"rev_q={rv_str} → {sc}")


def _is_hard_excluded(row) -> bool:
    lf = str(row.get("leverage_flag") or "").strip().lower()
    if lf == "overleveraged":
        return True
    return False


def _build_exclusion_reason(row) -> str:
    lf = str(row.get("leverage_flag") or "").strip().lower()
    if lf == "overleveraged":
        return "overleveraged — structurally un-financeable without restructure"
    return "unknown"


def assign_tiers(df_sorted: pd.DataFrame) -> pd.Series:
    """
    Assign tier to each row. df_sorted must be pre-sorted by step5_score descending.
    Returns a Series of tier strings aligned to df_sorted.index.
    """
    tiers     = []
    t1_count  = 0
    t2_count  = 0

    for _, row in df_sorted.iterrows():
        if _is_hard_excluded(row):
            tiers.append("excluded")
            continue

        rm    = str(row.get("revenue_model") or "").strip().lower()
        rc    = str(row.get("revenue_model_confidence") or "").strip().lower()
        ss    = str(row.get("scrape_status") or "").strip().lower()
        lf    = str(row.get("leverage_flag") or "").strip().lower()
        score = float(row.get("step5_score") or 0)

        confirmed_transactional = (rm == "transactional" and rc != "low")

        # Cap at Tier3: scrape failures (Bug 4), high leverage (Bug 5),
        # successful scrape but unknown revenue model (Bug 6)
        force_tier3 = (
            ss == "scrape_failed"
            or lf == "high_leverage"
            or (ss == "success" and rm == "unknown")
        )

        if force_tier3:
            tiers.append("tier3")
        elif score >= TIER1_SCORE_MIN and not confirmed_transactional and t1_count < TIER1_CAP:
            tiers.append("tier1")
            t1_count += 1
        elif score >= TIER2_SCORE_MIN and t2_count < TIER2_CAP:
            tiers.append("tier2")
            t2_count += 1
        else:
            tiers.append("tier3")

    return pd.Series(tiers, index=df_sorted.index)


# ── Fallback total_score computation (if column absent from step4 output) ──────

_SCORE_WEIGHTS = {
    "score_industry":              2.0,
    "nace_revenue_model_prior":    2.0,
    "score_size":                  1.0,
    "score_margin":                1.0,
    "score_growth":                1.0,
    "score_ownership":             1.5,
    "score_employees":             0.5,
}
_MAX_RAW = sum(3 * w for w in _SCORE_WEIGHTS.values())   # 27.0


def _compute_total_score_fallback(row) -> float:
    def _adj_rev(r):
        for k in ("nace_revenue_model_prior_final", "nace_revenue_model_prior",
                  "score_revenue_quality"):
            v = r.get(k)
            if v is not None:
                try:
                    return float(v)
                except Exception:
                    pass
        return 1.0

    raw = (
        float(row.get("score_industry")  or 1) * _SCORE_WEIGHTS["score_industry"] +
        _adj_rev(row)                           * _SCORE_WEIGHTS["nace_revenue_model_prior"] +
        float(row.get("score_size")      or 1) * _SCORE_WEIGHTS["score_size"] +
        float(row.get("score_margin")    or 1) * _SCORE_WEIGHTS["score_margin"] +
        float(row.get("score_growth")    or 1) * _SCORE_WEIGHTS["score_growth"] +
        float(row.get("score_ownership") or 1) * _SCORE_WEIGHTS["score_ownership"] +
        float(row.get("score_employees") or 1) * _SCORE_WEIGHTS["score_employees"]
    )
    return round((raw / _MAX_RAW) * 100, 1)


# ── Excel formatting ───────────────────────────────────────────────────────────

def _fill(hex_color):
    return PatternFill(start_color=hex_color, end_color=hex_color, fill_type="solid")


def _format_sheet(ws, row_color=None):
    # Header row
    for cell in ws[1]:
        cell.fill      = _fill(CLR_HEADER)
        cell.font      = Font(bold=True, color=CLR_WHITE, name="Calibri", size=10)
        cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    ws.row_dimensions[1].height = 30
    ws.freeze_panes = "A2"

    # Optional row background
    if row_color and ws.max_row > 1:
        row_fill = _fill(row_color)
        for row_num in range(2, ws.max_row + 1):
            for col_num in range(1, ws.max_column + 1):
                ws.cell(row=row_num, column=col_num).fill = row_fill

    # Auto-width
    for col_cells in ws.columns:
        col_letter = get_column_letter(col_cells[0].column)
        max_len = max(
            (len(str(c.value)) for c in col_cells if c.value is not None), default=8
        )
        ws.column_dimensions[col_letter].width = min(max_len + 2, 55)

    # Hyperlink website column
    headers = [c.value for c in ws[1]]
    url_idx = next(
        (i + 1 for i, h in enumerate(headers)
         if str(h or "").lower() in ("website_url", "website")),
        None,
    )
    if url_idx:
        for row_num in range(2, ws.max_row + 1):
            cell    = ws.cell(row=row_num, column=url_idx)
            url_val = str(cell.value or "").strip()
            if url_val.startswith("http"):
                cell.hyperlink = url_val
                cell.font      = Font(name="Calibri", size=9, color="0563C1", underline="single")

    # Wrap + tall rows for narrative columns
    wrap_col_indices = [
        i + 1 for i, h in enumerate(headers)
        if any(kw in str(h or "").lower()
               for kw in ("summary", "rationale", "reason", "profile", "ownership"))
    ]
    if wrap_col_indices and ws.max_row > 1:
        for row_num in range(2, ws.max_row + 1):
            for ci in wrap_col_indices:
                ws.cell(row=row_num, column=ci).alignment = Alignment(
                    wrap_text=True, vertical="top"
                )
            ws.row_dimensions[row_num].height = 60


# ── Main ───────────────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(description="Step 5: Composite scoring + 4-tier output")
    parser.add_argument("--output-name", default=None)
    parser.add_argument("--profile",     default=str(DEFAULT_PROFILE_PATH),
                        help="Path to partner_profile.yaml")
    args        = parser.parse_args()
    output_file = args.output_name or DEFAULT_OUT

    # ── Load partner profile ──────────────────────────────────────────────────
    profile         = None
    profile_version = "N/A"
    profile_date    = "N/A"
    if _PARTNER_FIT_AVAILABLE:
        try:
            profile         = load_profile(args.profile)
            profile_version = profile.get("profile_version", "N/A")
            profile_date    = profile.get("profile_date", "N/A")
            # Confirm named partners exist before enabling fit scoring
            if not profile.get("partners"):
                profile = None
                print("Warning: partner_profile.yaml has no named partners — "
                      "partner fit scoring disabled.")
            else:
                print(f"Partner profile loaded: v{profile_version}  ({profile_date})")
        except FileNotFoundError:
            print(f"Warning: partner_profile.yaml not found at {args.profile} — "
                  "partner fit scoring disabled.")

    # ── Load data ──────────────────────────────────────────────────────────────
    try:
        df = pd.read_excel(INPUT_FILE, engine="calamine")
    except Exception:
        df = pd.read_excel(INPUT_FILE, engine="openpyxl")
    print(f"Loaded {len(df):,} rows from {INPUT_FILE}")

    # Backward-compat: rename older score column names
    if "score_revenue_quality" in df.columns and "nace_revenue_model_prior" not in df.columns:
        df.rename(columns={"score_revenue_quality": "nace_revenue_model_prior"}, inplace=True)

    # Backward-compat: step4 older vocabulary → canonical column names
    _legacy_aliases = {
        "revenue_model":            "website_revenue_quality",
        "revenue_model_confidence": "website_confidence",
    }
    for canonical, legacy in _legacy_aliases.items():
        if canonical not in df.columns and legacy in df.columns:
            df[canonical] = df[legacy]
            print(f"  Aliased '{legacy}' → '{canonical}'")

    # Normalise revenue_model values from older step4 vocabulary
    _RM_NORMALIZE = {
        "project_based":        "transactional",
        "unclear":              "unknown",
        "mixed":                "unknown",
        "repeat_transactional": "repeat",
        "service_contracts":    "contractual_recurring",
    }
    if "revenue_model" in df.columns:
        df["revenue_model"] = df["revenue_model"].apply(
            lambda v: _RM_NORMALIZE.get(str(v or "").strip().lower(),
                                        str(v or "").strip().lower())
            if pd.notna(v) else v
        )

    # Ensure total_score exists — compute from components if absent
    if "total_score" not in df.columns:
        ts_col = find_col(df, "total_score")
        if ts_col and ts_col != "total_score":
            df["total_score"] = pd.to_numeric(df[ts_col], errors="coerce").fillna(0)
        else:
            print("  'total_score' not found — computing from step-2 score components.")
            df["total_score"] = df.apply(_compute_total_score_fallback, axis=1)

    # Normalise margin column to percentage
    margin_col = find_col(df, "ebitda margin")
    if margin_col:
        df[margin_col] = to_pct(df[margin_col])

    # ── Detect key columns ────────────────────────────────────────────────────
    name_col    = find_col(df, "company name", "name", "ragione")
    nace_col    = find_col(df, "nace_label")  or find_col(df, "nace", "ateco")
    revenue_col = find_col(df, "revenue_latest") or find_col(df, "revenue_y0") or find_col(df, "operating revenue", "turnover", "ricavi")
    ebitda_col  = find_col(df, "ebitda_latest")  or find_col(df, "ebitda_y0")  or find_col(df, "ebitda th", "ebitda (m", "ebitda lav", "ebitda last")
    col_size    = find_col(df, "score_size")
    col_ctype   = find_col(df, "customer_type")
    col_revmod  = find_col(df, "revenue_model")
    col_website = find_col(df, "website_summary", "what_they_sell")
    col_int_orb = find_col(df, "international_signals_orbis")
    col_int_web = find_col(df, "international_signals_website")

    # ── Partner fit scoring ───────────────────────────────────────────────────
    partner_fit_computed = False
    if profile is not None and _PARTNER_FIT_AVAILABLE:
        print("\nRunning partner fit scoring …")
        fit_rows = {
            "partner_fit_score": [], "fit_tier": [], "best_partner_match": [],
            "sector_fit": [], "customer_fit": [], "size_fit": [],
            "revenue_model_fit": [], "international_fit": [],
            "international_signals": [], "hard_excluded": [],
            "sector_nace_fallback": [], "fit_breakdown_json": [],
            "key_fit_signals": [],
        }
        for _, row in df.iterrows():
            fit = score_partner_fit(
                nace_code         = row.get(nace_col)    if nace_col    else None,
                size_score        = row.get(col_size)    if col_size    else 1,
                customer_type     = row.get(col_ctype)   if col_ctype   else None,
                revenue_model     = row.get(col_revmod)  if col_revmod  else None,
                website_text      = row.get(col_website) if col_website else None,
                int_signals_orbis = row.get(col_int_orb) if col_int_orb else None,
                int_signals_web   = row.get(col_int_web) if col_int_web else None,
                profile           = profile,
            )
            for k in fit_rows:
                if k == "key_fit_signals":
                    fit_rows[k].append(build_key_signals(fit))
                elif k == "international_signals":
                    sigs = fit.get("international_signals", [])
                    fit_rows[k].append(json.dumps(sigs) if isinstance(sigs, list) else sigs)
                else:
                    fit_rows[k].append(fit.get(k))

        for k, vals in fit_rows.items():
            df[k] = vals
        df["partner_profile_version"] = profile_version
        df["partner_profile_date"]    = profile_date
        partner_fit_computed = True
        print(f"  Fit scores computed. STRONG: "
              f"{(df['fit_tier'] == 'STRONG').sum()}  "
              f"MODERATE: {(df['fit_tier'] == 'MODERATE').sum()}  "
              f"WEAK: {(df['fit_tier'] == 'WEAK').sum()}")

    # ── Compute step5_score ───────────────────────────────────────────────────
    df["step5_score"] = df.apply(compute_step5_score, axis=1)

    # ── Sort + assign tiers ───────────────────────────────────────────────────
    df.sort_values("step5_score", ascending=False, inplace=True)
    df.reset_index(drop=True, inplace=True)

    df["tier"]             = assign_tiers(df)
    df["exclusion_reason"] = df.apply(
        lambda r: _build_exclusion_reason(r) if r["tier"] == "excluded" else "",
        axis=1,
    )

    # Bug 2: auditability columns
    df["revenue_model_score_component"] = df.apply(_get_rev_model_component, axis=1)
    df["step5_score_breakdown"]         = df.apply(_build_score_breakdown, axis=1)

    # Bug 4 + Bug 6: manual review flags
    def _manual_review_flag(row):
        ss = str(row.get("scrape_status") or "").strip().lower()
        rm = str(row.get("revenue_model") or "").strip().lower()
        if ss == "scrape_failed":
            return "scrape_failed"
        if ss == "success" and rm == "unknown":
            return "website_too_thin"
        return ""

    df["manual_review_flag"] = df.apply(_manual_review_flag, axis=1)

    # Bug 5: flag high_leverage companies with a hold action
    if "leverage_flag" in df.columns:
        mask_hl = df["leverage_flag"].str.lower().str.strip() == "high_leverage"
        if mask_hl.any() and "recommended_action" in df.columns:
            df.loc[mask_hl, "recommended_action"] = "hold — verify leverage before outreach"

    # ── Slice tiers ───────────────────────────────────────────────────────────
    tier1_df    = df[df["tier"] == "tier1"].copy()
    tier2_df    = df[df["tier"] == "tier2"].copy()
    tier3_df    = df[df["tier"] == "tier3"].copy()
    excluded_df = df[df["tier"] == "excluded"].copy()

    # ── Column resolution helpers ─────────────────────────────────────────────
    def _resolve(cols):
        return [c for c in cols if c in df.columns]

    name_c   = name_col   or "Company name Latin alphabet"
    nace_c   = nace_col   or "nace_label"
    rev_c    = revenue_col or "revenue_y0"
    ebitda_c = ebitda_col  or "ebitda_y0"
    margin_c = margin_col  or "EBITDA margin Last avail. yr"

    tier12_cols_base = [
        name_c, nace_c,
        rev_c, ebitda_c, margin_c,
        "revenue_model", "revenue_model_confidence",
        "step5_score", "total_score", "leverage_flag",
        "website_url",
        "ownership_profile",
        "score_adjustment_reason",
        "website_summary", "scoring_rationale",
        "revenue_model_score_component", "step5_score_breakdown",
    ]
    if partner_fit_computed:
        tier12_cols_base.append("best_partner_match")

    tier12_cols = _resolve(tier12_cols_base)

    tier3_cols = _resolve([
        name_c, nace_c,
        rev_c, ebitda_c, margin_c,
        "revenue_model",
        "step5_score", "total_score",
        "manual_review_flag",
    ])

    excl_cols = _resolve([
        name_c, nace_c,
        "step5_score", "leverage_flag", "scrape_status", "revenue_model",
        "exclusion_reason",
    ])

    col_renames = {
        rev_c:    "Revenue EUR M",
        ebitda_c: "EBITDA EUR M",
        margin_c: "Margin %",
    }

    def _build_sheet(source, cols, renames=None):
        out = source[cols].copy()
        if renames:
            out.rename(columns={k: v for k, v in renames.items() if k in out.columns},
                       inplace=True)
        return out

    t1_display   = _build_sheet(tier1_df,    tier12_cols, col_renames)
    t2_display   = _build_sheet(tier2_df,    tier12_cols, col_renames)
    t3_display   = _build_sheet(tier3_df,    tier3_cols,  col_renames)
    excl_display = _build_sheet(excluded_df, excl_cols)
    all_display  = df.copy()

    # ── Write Excel ────────────────────────────────────────────────────────────
    print(f"\nWriting {output_file} …")
    with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
        t1_display.to_excel(   writer, sheet_name="Tier1_Outreach", index=False)
        t2_display.to_excel(   writer, sheet_name="Tier2_Monitor",  index=False)
        t3_display.to_excel(   writer, sheet_name="Tier3_Held",     index=False)
        excl_display.to_excel( writer, sheet_name="Excluded",       index=False)
        all_display.to_excel(  writer, sheet_name="All_Scored",     index=False)

    wb = load_workbook(output_file)
    _format_sheet(wb["Tier1_Outreach"], row_color=CLR_T1)
    _format_sheet(wb["Tier2_Monitor"],  row_color=CLR_T2)
    _format_sheet(wb["Tier3_Held"],     row_color=CLR_T3)
    _format_sheet(wb["Excluded"],       row_color=CLR_EXCL)
    _format_sheet(wb["All_Scored"])
    wb.save(output_file)
    print(f"  Saved: {output_file}")

    # ── Summary ────────────────────────────────────────────────────────────────
    print()
    print("=" * 70)
    print("STEP 5 SUMMARY")
    print("=" * 70)
    if profile_version != "N/A":
        print(f"  Partner profile : v{profile_version}  ({profile_date})")
    print(f"  Tier 1 — Outreach now : {len(tier1_df):>4,}")
    print(f"  Tier 2 — Monitor      : {len(tier2_df):>4,}")
    print(f"  Tier 3 — Held         : {len(tier3_df):>4,}")
    print(f"  Excluded              : {len(excluded_df):>4,}")
    print(f"  Total                 : {len(df):>4,}")
    print()
    print(f"  step5_score range : {df['step5_score'].min():.1f} – {df['step5_score'].max():.1f}")
    print(f"  step5_score mean  : {df['step5_score'].mean():.1f}")
    print()
    if len(tier1_df) > 0:
        print("  Tier 1 companies (step5_score desc):")
        for _, row in tier1_df.iterrows():
            cname = str(row.get(name_c) or "")[:55]
            sc    = row.get("step5_score", 0)
            print(f"    {sc:5.1f}  {cname}")
    else:
        print("  Tier 1: (none)")
    print("=" * 70)


if __name__ == "__main__":
    main()
