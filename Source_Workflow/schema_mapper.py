"""
schema_mapper.py
----------------
Translates any uploaded company database into the pipeline's internal standard schema.

This is the FIRST step in the pipeline. It runs before any filtering or scoring.
Its only job: take whatever file the user uploads and produce a clean, consistently
named DataFrame that the rest of the pipeline can work with reliably.

Supports: CSV, XLSX, XLS (any Orbis, AIDA, Cerved, or manual database export)
Output:   A clean pandas DataFrame + a mapping report the user can review before proceeding.

Usage:
    python schema_mapper.py --file path/to/database.csv
    python schema_mapper.py --file path/to/database.xlsx --output output/mapped.csv
"""

import pandas as pd
import numpy as np
import json
import re
import os
import sys
import argparse
import unicodedata
from pathlib import Path
from datetime import datetime


# ── Configuration ──────────────────────────────────────────────────────────────

SCHEMA_PATH = Path(__file__).parent / "config" / "standard_schema.json"
OUTPUT_DIR  = Path(__file__).parent / "output"

# Known column aliases: maps common source column names → internal field name
# Add new aliases here when you encounter a new data source format.
COLUMN_ALIASES = {
    # ── Company identity ──
    "company_name": [
        "company name", "company", "nome", "ragione sociale", "denominazione",
        "name", "società", "societa", "azienda", "impresa", "company name clean"
    ],
    "nace_code": [
        "nace", "nace code", "nace rev2", "ateco", "ateco code", "sic", "sic code",
        "primary code", "industry code", "codice ateco", "codice nace"
    ],
    "niche": [
        "niche", "sector", "industry", "settore", "vertical", "category",
        "sub-sector", "subsector", "niche label", "industry label"
    ],

    # ── Financials ──
    "revenue_m": [
        "revenues lay (millions)", "revenue", "revenues", "ricavi", "fatturato",
        "turnover", "sales", "net sales", "revenue (eur m)", "rev", "revenue eur",
        "revenues eur", "ricavi (m)", "fatturato (m)", "revenues last avail yr",
        "revenue last avail", "total revenues", "operating revenues"
    ],
    "ebitda_m": [
        "ebitda (lay)", "ebitda", "ebitda eur", "ebitda (eur m)", "ebitda m",
        "ebitda last avail yr", "gross operating profit", "mol", "margine operativo lordo",
        "ebitda (millions)", "ebitda last available year"
    ],
    "ebitda_margin_pct": [
        "margin", "ebitda margin", "ebitda margin %", "margine ebitda",
        "ebitda %", "margin %", "ebitda margin pct", "profitability"
    ],
    "revenue_growth_positive_3y": [
        "positive revenue growth (3 years)", "revenue growth positive", "growth positive",
        "positive growth", "crescita positiva", "3y growth positive", "multi-year growth"
    ],
    "revenue_growth_pct": [
        "growth", "revenue growth", "growth %", "growth rate", "cagr",
        "revenue cagr", "rev growth", "crescita ricavi", "yoy growth"
    ],
    "ev_m": [
        "ev", " ev ", "enterprise value", "estimated ev", "ev (eur m)",
        "enterprise value (m)", "valore d'impresa"
    ],
    "nfp_m": [
        "nfp (cash)", "nfp", "net financial position", "net debt", "net cash",
        "posizione finanziaria netta", "pfn", "net financial debt"
    ],
    "equity_value_m": [
        " equity ", "equity", "equity value", "equity value (m)", "valore equity",
        "equity (eur m)", "shareholders equity"
    ],

    # ── Ownership & contact ──
    "owner_name": [
        "name", "owner name", "owner", "proprietario", "titolare", "founder",
        "contact name", "key contact", "nome proprietario", "ceo", "managing director"
    ],
    "ownership_detail": [
        "ownership", "ownership detail", "shareholders", "azionisti", "soci",
        "ownership structure", "shareholder detail", "ownership breakdown",
        "guo", "ultimate owner", "beneficial owner"
    ],
    "website": [
        "website", "web", "url", "sito web", "sito", "homepage",
        "company website", "web address", "link"
    ],
    "email": [
        "email", "e-mail", "mail", "contact email", "owner email",
        "email address", "indirizzo email", "posta elettronica"
    ],
    "responsible": [
        "responsible", "analyst", "assigned to", "owner analyst", "initials",
        "team member", "handled by", "sourced by"
    ],
    "hubspot_enrolled": [
        "hubspot?", "hubspot", "enrolled", "outreach sent", "contacted",
        "in sequence", "crm", "sent"
    ],
    "comments": [
        "comments", "notes", "note", "commenti", "observations", "memo",
        "analyst notes", "remarks", "flags", "status"
    ]
}

# Disqualification patterns (from standard_schema.json, duplicated here for speed)
HARD_DISQUALIFY_PATTERNS = [
    r"owned by pe\b", r"owned by cvc", r"private equity", r"pe already",
    r"owned by fund", r"part of.{0,20}group", r"part of.{0,10}bn group",
    r"camera di commercio", r"tuv owner", r"\bconsortium\b",
    r"trade association", r"\bduplicate\b"
]
SOFT_DISQUALIFY_PATTERNS = [
    r"\btoo small\b", r"too technical", r"construction company",
    r"incorrect numbers", r"replied no", r"stake already sold",
    r"unable to find owner"
]
WATCH_PATTERNS = [
    r"mainly residential", r"project.based", r"no email found",
    r"low margins", r"negative growth", r"dormant"
]


# ── File loading ────────────────────────────────────────────────────────────────

def load_file(filepath: str) -> tuple[pd.DataFrame, str]:
    """
    Load any supported file format. Returns (DataFrame, source_format).
    Handles encoding issues, header row detection, and multi-header files
    like the Albatross Niche Database (which has 6 metadata rows before headers).
    """
    path = Path(filepath)
    ext  = path.suffix.lower()

    if ext in (".xlsx", ".xlsm"):
        return _load_excel(path), "xlsx"
    elif ext == ".xls":
        df = pd.read_excel(path, engine="xlrd", nrows=5)
        return _load_excel(path, engine="xlrd"), "xls"
    elif ext in (".csv", ".tsv"):
        sep = "\t" if ext == ".tsv" else ","
        return _load_csv(path, sep=sep), "csv"
    else:
        raise ValueError(f"Unsupported file type: {ext}. Supported: csv, tsv, xlsx, xls")


def _load_csv(path: Path, sep=",") -> pd.DataFrame:
    """Load CSV, trying multiple encodings and auto-detecting the header row."""
    encodings = ["utf-8", "latin-1", "cp1252", "iso-8859-1"]
    for enc in encodings:
        try:
            header_row = _detect_header_row(path, sep=sep, encoding=enc)
            df = pd.read_csv(path, skiprows=header_row, header=0,
                             sep=sep, encoding=enc, on_bad_lines="skip")
            print(f"  ✓ Loaded CSV with encoding={enc}, header at row {header_row+1}")
            return df
        except UnicodeDecodeError:
            continue
    raise ValueError(f"Could not decode {path.name} with any known encoding.")


def _load_excel(path: Path, engine=None) -> pd.DataFrame:
    """Load Excel, auto-detecting the header row."""
    kwargs = {"engine": engine} if engine else {}
    # Quick peek to find header row
    peek = pd.read_excel(path, nrows=15, header=None, **kwargs)
    header_row = _detect_header_row_df(peek)
    df = pd.read_excel(path, skiprows=header_row, header=0, **kwargs)
    print(f"  ✓ Loaded Excel, header at row {header_row+1}")
    return df


def _detect_header_row(path: Path, sep=",", encoding="utf-8") -> int:
    """
    Scan the first 15 rows to find which row looks like a header.
    A header row has many non-numeric string values and few nulls.
    Returns 0-indexed row number to skip to.
    """
    peek = pd.read_csv(path, nrows=15, header=None, sep=sep,
                       encoding=encoding, on_bad_lines="skip")
    return _detect_header_row_df(peek)


def _detect_header_row_df(peek: pd.DataFrame) -> int:
    """Find header row in a peeked DataFrame."""
    best_row = 0
    best_score = -1
    for i, row in peek.iterrows():
        vals = row.dropna().astype(str)
        # Score: high fraction of string-like values, low fraction of numeric-only
        string_like = sum(1 for v in vals if not _is_numeric(v))
        score = string_like / max(len(vals), 1)
        # Bonus if row has many cells filled
        fill_bonus = len(vals) / max(len(row), 1)
        total = score + fill_bonus
        if total > best_score and len(vals) >= 3:
            best_score = total
            best_row = i
    return best_row


def _is_numeric(val: str) -> bool:
    try:
        float(val.replace(",", ".").replace("%", "").strip())
        return True
    except ValueError:
        return False


# ── Column mapping ──────────────────────────────────────────────────────────────

def _normalise(s: str) -> str:
    """Lowercase, strip accents, collapse whitespace."""
    s = unicodedata.normalize("NFKD", str(s))
    s = s.encode("ascii", "ignore").decode("ascii")
    return re.sub(r"\s+", " ", s).strip().lower()


def map_columns(df: pd.DataFrame) -> tuple[dict, list]:
    """
    Map source DataFrame columns to internal standard field names.

    Returns:
        mapping    : {internal_field: source_column_name}
        unmapped   : [source_column_names that could not be matched]
    """
    source_cols = list(df.columns)
    normalised  = {_normalise(c): c for c in source_cols}
    mapping     = {}
    used_sources = set()

    for internal_field, aliases in COLUMN_ALIASES.items():
        matched = None
        for alias in aliases:
            norm_alias = _normalise(alias)
            if norm_alias in normalised:
                matched = normalised[norm_alias]
                break
        if matched and matched not in used_sources:
            mapping[internal_field] = matched
            used_sources.add(matched)

    unmapped = [c for c in source_cols if c not in used_sources]
    return mapping, unmapped


# ── Data cleaning ───────────────────────────────────────────────────────────────

def _parse_pct(val) -> float | None:
    """Parse '18%' → 0.18, '-2%' → -0.02, '0.18' → 0.18, '18' → 0.18 (assume pct if abs > 1)."""
    if pd.isna(val):
        return None
    s = str(val).strip().replace(",", ".")
    has_pct_sign = "%" in s
    s = s.replace("%", "").strip()
    try:
        f = float(s)
        # If it had a % sign OR abs value > 1, treat as percentage points → divide by 100
        if has_pct_sign or abs(f) > 1.0:
            f = f / 100
        return round(f, 4)
    except ValueError:
        return None


def _parse_float(val) -> float | None:
    """Parse financial value, handling trailing spaces and comma decimals."""
    if pd.isna(val):
        return None
    s = str(val).strip().replace(",", ".")
    s = re.sub(r"[^\d.\-]", "", s)
    try:
        return float(s)
    except ValueError:
        return None


def _parse_bool(val) -> bool | None:
    """Parse YES/Y/True/1 → True, NO/N/False/0 → False."""
    if pd.isna(val):
        return None
    s = str(val).strip().upper()
    if s in ("YES", "Y", "TRUE", "1", "SI", "SÌ"):
        return True
    if s in ("NO", "N", "FALSE", "0"):
        return False
    return None


def _parse_url(val) -> str | None:
    """Clean and validate URL. Return None if clearly not a URL."""
    if pd.isna(val):
        return None
    s = str(val).strip()
    if not s or s.lower() in ("nan", "none", "n/a", "-", ""):
        return None
    if not s.startswith("http"):
        s = "https://" + s
    return s


def _parse_email(val) -> str | None:
    """Extract first valid-looking email from a cell (may contain multiple)."""
    if pd.isna(val):
        return None
    s = str(val).strip()
    # Find first email-like token
    matches = re.findall(r"[\w.\-+]+@[\w.\-]+\.\w+", s)
    if matches:
        return matches[0].lower()
    return None


def _parse_hubspot(val) -> bool | None:
    return _parse_bool(val)


def clean_row(row: pd.Series, mapping: dict) -> dict:
    """Apply type-specific cleaning to a single row using the column mapping."""
    def get(field):
        col = mapping.get(field)
        return row[col] if col and col in row.index else None

    return {
        "nace_code":               str(get("nace_code")).strip() if get("nace_code") and not pd.isna(get("nace_code")) else None,
        "niche":                   str(get("niche")).strip() if get("niche") and not pd.isna(get("niche")) else None,
        "company_name":            str(get("company_name")).strip() if get("company_name") and not pd.isna(get("company_name")) else None,
        "revenue_m":               _parse_float(get("revenue_m")),
        "ebitda_m":                _parse_float(get("ebitda_m")),
        "ebitda_margin_pct":       _parse_pct(get("ebitda_margin_pct")),
        "revenue_growth_positive_3y": _parse_bool(get("revenue_growth_positive_3y")),
        "revenue_growth_pct":      _parse_pct(get("revenue_growth_pct")),
        "ev_m":                    _parse_float(get("ev_m")),
        "nfp_m":                   _parse_float(get("nfp_m")),
        "equity_value_m":          _parse_float(get("equity_value_m")),
        "owner_name":              str(get("owner_name")).strip() if get("owner_name") and not pd.isna(get("owner_name")) else None,
        "ownership_detail":        str(get("ownership_detail")).strip() if get("ownership_detail") and not pd.isna(get("ownership_detail")) else None,
        "website":                 _parse_url(get("website")),
        "email":                   _parse_email(get("email")),
        "responsible":             str(get("responsible")).strip() if get("responsible") and not pd.isna(get("responsible")) else None,
        "hubspot_enrolled":        _parse_hubspot(get("hubspot_enrolled")),
        "comments":                str(get("comments")).strip() if get("comments") and not pd.isna(get("comments")) else None,
    }


# ── Derived fields ──────────────────────────────────────────────────────────────

def derive_margin(row: dict) -> dict:
    """If margin is missing but revenue and EBITDA are present, calculate it."""
    if row["ebitda_margin_pct"] is None:
        if row["revenue_m"] and row["ebitda_m"] and row["revenue_m"] > 0:
            row["ebitda_margin_pct"] = round(row["ebitda_m"] / row["revenue_m"], 4)
    return row


def derive_ev(row: dict, ev_multiple: float = 4.2) -> dict:
    """If EV is missing, estimate it from EBITDA × default multiple."""
    if row["ev_m"] is None or row["ev_m"] == 0:
        if row["ebitda_m"] and row["ebitda_m"] > 0:
            row["ev_m"] = round(row["ebitda_m"] * ev_multiple, 2)
            row["_ev_estimated"] = True
    return row


# ── Disqualification detection ──────────────────────────────────────────────────

def detect_disqualifiers(row: dict) -> str:
    """
    Scan comments and ownership fields for known disqualifying patterns.
    Returns: 'HARD' | 'SOFT' | 'WATCH' | None
    """
    text = " ".join(filter(None, [
        str(row.get("comments") or ""),
        str(row.get("ownership_detail") or ""),
        str(row.get("owner_name") or ""),
    ])).lower()

    for p in HARD_DISQUALIFY_PATTERNS:
        if re.search(p, text):
            return "HARD"
    for p in SOFT_DISQUALIFY_PATTERNS:
        if re.search(p, text):
            return "SOFT"
    for p in WATCH_PATTERNS:
        if re.search(p, text):
            return "WATCH"
    return None


# ── Coverage report ─────────────────────────────────────────────────────────────

def coverage_report(df: pd.DataFrame) -> dict:
    """
    Calculate data coverage for key fields.
    Returns a dict of field → pct_populated.
    """
    key_fields = [
        "company_name", "revenue_m", "ebitda_m", "ebitda_margin_pct",
        "revenue_growth_pct", "owner_name", "ownership_detail",
        "website", "email", "nace_code"
    ]
    total = len(df)
    report = {}
    for f in key_fields:
        if f in df.columns:
            non_null = df[f].notna().sum()
            report[f] = round(non_null / total * 100, 1) if total > 0 else 0
    return report


# ── Missing URL detection ───────────────────────────────────────────────────────

def flag_missing_urls(df: pd.DataFrame) -> pd.DataFrame:
    """
    Flag companies where website is missing.
    Web scraping will be slow or impossible without a URL.
    """
    df["_url_missing"] = df["website"].isna()
    return df


# ── Main mapper ─────────────────────────────────────────────────────────────────

def run_mapper(filepath: str, ev_multiple: float = 4.2,
               output_path: str = None) -> pd.DataFrame:
    """
    Full pipeline: load → map columns → clean → derive → flag → report.

    Args:
        filepath    : Path to the uploaded database file
        ev_multiple : EV/EBITDA multiple to use when EV is missing (default 4.2)
        output_path : If provided, save the mapped CSV here

    Returns:
        Mapped and cleaned DataFrame in the standard schema.
    """
    print("\n" + "="*60)
    print("  SCHEMA MAPPER")
    print("="*60)
    print(f"\n  File: {filepath}")

    # 1. Load
    print("\n[1/6] Loading file...")
    raw_df, fmt = load_file(filepath)
    print(f"  → {len(raw_df):,} rows, {len(raw_df.columns)} columns ({fmt.upper()})")

    # Drop entirely empty rows
    raw_df = raw_df.dropna(how="all")
    print(f"  → {len(raw_df):,} rows after dropping empty rows")

    # 2. Map columns
    print("\n[2/6] Mapping columns to internal schema...")
    mapping, unmapped = map_columns(raw_df)

    print(f"\n  ✓ Mapped fields ({len(mapping)}):")
    for internal, source in mapping.items():
        print(f"    {internal:<30} ← \"{source}\"")

    if unmapped:
        unmapped_display = [c for c in unmapped if str(c).strip() not in ("", "nan", "Unnamed")]
        if unmapped_display:
            print(f"\n  ⚠ Unmapped columns ({len(unmapped_display)}) — preserved as-is:")
            for c in unmapped_display:
                print(f"    · {c}")

    # Critical field check
    missing_critical = []
    for f in ["company_name", "revenue_m", "ebitda_m"]:
        if f not in mapping:
            missing_critical.append(f)
    if missing_critical:
        print(f"\n  ✗ CRITICAL FIELDS NOT FOUND: {missing_critical}")
        print("    The pipeline cannot score without these. Please check your file.")

    # 3. Clean rows
    print("\n[3/6] Cleaning and standardising values...")
    cleaned_rows = []
    for _, row in raw_df.iterrows():
        cleaned = clean_row(row, mapping)
        cleaned = derive_margin(cleaned)
        cleaned = derive_ev(cleaned, ev_multiple)
        cleaned_rows.append(cleaned)
    df = pd.DataFrame(cleaned_rows)

    # 4. Disqualification flags
    print("\n[4/6] Running disqualification detection...")
    df["_disqualify_flag"] = df.apply(detect_disqualifiers, axis=1)
    hard_count = (df["_disqualify_flag"] == "HARD").sum()
    soft_count = (df["_disqualify_flag"] == "SOFT").sum()
    watch_count = (df["_disqualify_flag"] == "WATCH").sum()
    print(f"  HARD (auto-exclude suggested): {hard_count}")
    print(f"  SOFT (review before including): {soft_count}")
    print(f"  WATCH (flag for attention):      {watch_count}")
    print(f"  Clean (no flags):               {len(df) - hard_count - soft_count - watch_count}")

    # 5. URL flags
    print("\n[5/6] Checking URL coverage...")
    df = flag_missing_urls(df)
    missing_url = df["_url_missing"].sum()
    print(f"  Companies missing website URL: {missing_url} / {len(df)}")
    if missing_url > 0:
        print("  ⚠ Web scraping will be skipped for these — add URLs before running the scraper.")

    # 6. Coverage report
    print("\n[6/6] Data coverage report:")
    cov = coverage_report(df)
    for field, pct in cov.items():
        bar = "█" * int(pct / 5) + "░" * (20 - int(pct / 5))
        status = "✓" if pct >= 80 else ("⚠" if pct >= 50 else "✗")
        print(f"  {status} {field:<30} {bar} {pct:.0f}%")

    # Scoring viability warning
    print("\n  Scoring viability:")
    if cov.get("revenue_m", 0) < 50:
        print("  ✗ Revenue coverage <50% — financial scoring will be unreliable.")
    if cov.get("ebitda_m", 0) < 50:
        print("  ✗ EBITDA coverage <50% — financial scoring will be unreliable.")
    if cov.get("ownership_detail", 0) < 30:
        print("  ⚠ Ownership data <30% — ownership scoring dimension will be excluded.")
    if cov.get("website", 0) < 70:
        print("  ⚠ Website coverage <70% — web scraping step will have limited coverage.")
    if cov.get("revenue_m", 0) >= 80 and cov.get("ebitda_m", 0) >= 80:
        print("  ✓ Financial data sufficient for scoring.")

    # 7. Save output
    if output_path is None:
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        output_path = OUTPUT_DIR / f"mapped_{timestamp}.csv"
    OUTPUT_DIR.mkdir(exist_ok=True)
    df.to_csv(output_path, index=False, encoding="utf-8-sig")
    print(f"\n  ✓ Mapped file saved: {output_path}")

    # Summary
    print("\n" + "="*60)
    print("  MAPPING COMPLETE")
    print("="*60)
    print(f"  Input rows:        {len(raw_df):,}")
    print(f"  Output rows:       {len(df):,}")
    print(f"  Fields mapped:     {len(mapping)} / {len(COLUMN_ALIASES)}")
    print(f"  Hard disqualify:   {hard_count}")
    print(f"  Ready to score:    {len(df) - hard_count:,}")
    print()

    return df


# ── CLI ─────────────────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(
        description="Schema Mapper — translate any company database into the pipeline's standard format."
    )
    parser.add_argument("--file",    required=True,  help="Path to the uploaded database file (CSV or XLSX)")
    parser.add_argument("--output",  default=None,   help="Output path for the mapped CSV (optional)")
    parser.add_argument("--ev-multiple", type=float, default=4.2,
                        help="EV/EBITDA multiple to use when EV is missing (default: 4.2)")
    args = parser.parse_args()

    if not os.path.exists(args.file):
        print(f"Error: file not found: {args.file}")
        sys.exit(1)

    df = run_mapper(args.file, ev_multiple=args.ev_multiple, output_path=args.output)
    return df


if __name__ == "__main__":
    main()
