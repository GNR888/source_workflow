"""
Step 1: Import Orbis/AIDA export and check for duplicates against master database.

Usage:
    python step1_import.py [orbis_file] [master_db_file] [output_file]

Defaults:
    orbis_file   = orbis_export.xlsx
    master_db    = master_database.xlsx  (also accepts .csv)
    output_file  = step1_processed.xlsx
"""

import sys
import re
import argparse
import pandas as pd
import numpy as np
from rapidfuzz import fuzz, process

# ── Constants ───────────────────────────────────────────────────────────────

EBITDA_MIN = 0.6        # EUR million
EBITDA_MAX = 9.0
REVENUE_MIN = 3.0
REVENUE_MAX = 40.0
MARGIN_GOOD = 15.0      # % — preferred threshold
MARGIN_FLOOR = 10.0     # % — absolute floor
FUZZY_THRESHOLD = 85    # rapidfuzz score out of 100
DECLINING_YEARS = 3     # consecutive declining years to flag
HARD_REJECT_GROUP_SIZE = 25  # subsidiaries of groups larger than this are treated as not acquirable

# Legal suffixes common in Italian company names (and rough international equivalents)
ITALIAN_SUFFIXES = [
    r"\bs\.?r\.?l\.?\b",
    r"\bs\.?p\.?a\.?\b",
    r"\bs\.?n\.?c\.?\b",
    r"\bs\.?a\.?s\.?\b",
    r"\bs\.?s\.?\b",
    r"\b&\s*c\.?\b",
    r"\bc\.?\s*s\.?\b",      # consorzio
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

# ── Ownership classification ──────────────────────────────────────────────────

_CORPORATE_OWNERSHIP_KEYWORDS = [
    "holding", "holdings", "group", "b.v.", " bv", " nv", "n.v.", "gmbh", " ag",
    "inc.", " inc", "corp.", "corporation", " ltd", "l.l.c", " llc", "s.a.", " sa",
    "s.r.l", " srl", "s.p.a", " spa", " snc", " sas", "sarl", " plc", " pty",
    "foundation", "stiftung", "stiftelsen", "fondazione", "enterprises", "industries",
    "international", "capital", "invest", "finance", "management", "conseil",
    "consult", "registro", "federaz", "associaz", "consorz", "cooperat",
    "parent", "partners", "ventures",
]
_PE_KEYWORDS = [
    "private equity", "equity fund", "capital fund", "venture fund",
    "kkr", "blackrock", "carlyle", "bain capital", "permira", "apax",
    "cinven", "advent", "warburg", "general atlantic", "thoma bravo",
    "vista equity", "silver lake", "bc partners", "cvc capital",
    "pai partners", " eqt", "ardian", "hg capital", "bridgepoint",
    "triton", "pai ", "charterhouse", "investindustrial",
    # Broader fund/PE naming conventions (Italian and European)
    " sgr",                   # Società di Gestione del Risparmio (Italian fund manager)
    "sicav",                  # investment vehicle
    "capital partners",       # e.g. "Ergon Capital Partners"
    "equity partners",        # e.g. "XYZ Equity Partners"
    "buyout",                 # generic buyout fund names
    " lbo",                   # leveraged-buyout funds
    "fondo di investimento",  # Italian investment fund
]
_INDIVIDUAL_PREFIXES = [
    "mr ", "mr.", "mrs ", "mrs.", "ms ", "ms.", "dr ", "dr.", "prof ",
    "sig. ", "sig ", "dott. ", "dott ", "ing. ", "ing ",
]


def classify_shareholder_type(names_val, ish_first=None, ish_last=None,
                              orbis_sh_type=None) -> str:
    """
    Classify the primary shareholder as 'individual', 'corporate',
    'institutional', or 'unknown'.

    Priority order:
    1. Orbis SH - Type column (most reliable)
    2. SH/ISH First/Last name columns (Orbis-verified individual)
    3. Salutation prefixes in SH-Name
    4. Corporate/PE keyword matching
    5. Name-shape heuristic (2–3 words, no digits)
    """
    # Use Orbis SH - Type directly when available — most reliable source
    if isinstance(orbis_sh_type, str) and orbis_sh_type.strip() and \
       orbis_sh_type.strip().lower() not in ("nan", "none", "-"):
        t = orbis_sh_type.lower()
        if "individual" in t or "named" in t or "famil" in t:
            return "individual"
        if "private equity" in t:
            return "institutional"
        if any(kw in t for kw in ("bank", "insurance", "mutual", "pension", "nominee", "trust")):
            return "institutional"
        if "public authority" in t or "state" in t or "government" in t:
            return "institutional"
        if "financial company" in t or "financial" in t:
            return "institutional"
        if "corporate" in t:
            return "corporate"

    # Orbis SH/ISH First/Last name columns explicitly identify individuals
    if (isinstance(ish_first, str) and ish_first.strip()) or \
       (isinstance(ish_last,  str) and ish_last.strip()):
        return "individual"

    if not isinstance(names_val, str) or not names_val.strip():
        return "unknown"
    text = names_val.lower()
    if any(kw in text for kw in _PE_KEYWORDS):
        return "institutional"
    if any(pfx in text for pfx in _INDIVIDUAL_PREFIXES):
        return "individual"
    if any(kw in text for kw in _CORPORATE_OWNERSHIP_KEYWORDS):
        return "corporate"
    # Heuristic: 2–3 words, no digits → likely a person name
    words = names_val.strip().split()
    if 2 <= len(words) <= 3 and not re.search(r"\d", names_val):
        return "individual"
    return "unknown"


def build_ownership_profile(entity_type, n_group, n_shareholders,
                            shareholder_type, bvd_indicator=None,
                            guo_name=None, guo_type=None,
                            manager_status=None) -> str:
    """Build a compact human-readable ownership summary for display."""
    parts = []
    bvd = str(bvd_indicator or "").strip().upper()
    bvd_clean = bvd if bvd not in ("NAN", "NONE", "") else ""

    # GUO-based lead description (new SH/GUO schema)
    guo_t = str(guo_type or "").lower().strip()
    guo_n = str(guo_name or "").strip()
    guo_n = "" if guo_n.lower() in ("nan", "none", "") else guo_n

    if guo_t and guo_t not in ("nan", "none", ""):
        if "individual" in guo_t or "named" in guo_t or "famil" in guo_t:
            parts.append("Family / individual owned")
        elif "private equity" in guo_t:
            parts.append(f"PE-backed{(' — ' + guo_n) if guo_n else ''}")
        elif "corporate" in guo_t:
            label = f"Corporate subsidiary"
            if guo_n:
                label += f" ({guo_n})"
            parts.append(label)
        elif "bank" in guo_t or "financial" in guo_t or "mutual" in guo_t:
            parts.append(f"Institutional owner{(' — ' + guo_n) if guo_n else ''}")
        elif "public authority" in guo_t or "state" in guo_t:
            parts.append(f"State-owned{(' — ' + guo_n) if guo_n else ''}")
        else:
            if guo_n:
                parts.append(guo_n)
    else:
        # Legacy entity_type path
        entity = str(entity_type or "").strip()
        if entity:
            if n_group is not None and str(n_group) not in ("nan", "None", ""):
                try:
                    grp = int(float(n_group))
                    if "controlled" in entity.lower() or "sub" in entity.lower():
                        parts.append(f"Corp. subsidiary (group: {grp})")
                    else:
                        parts.append(entity)
                except (TypeError, ValueError):
                    parts.append(entity)
            else:
                parts.append(entity)
        if shareholder_type and shareholder_type != "unknown":
            parts.append(f"{shareholder_type} owner")

    if n_shareholders is not None and str(n_shareholders) not in ("nan", "None", ""):
        try:
            nsh = int(float(n_shareholders))
            parts.append(f"{nsh} shareholder{'s' if nsh != 1 else ''}")
        except (TypeError, ValueError):
            pass

    if bvd_clean:
        parts.append(f"BvD: {bvd_clean}")

    if manager_status:
        ms = str(manager_status).lower().strip()
        if "previous" in ms:
            parts.append("founder exited mgmt")
        elif "current" in ms or "yes" in ms:
            parts.append("founder active")

    return " | ".join(parts) if parts else "Unknown"


# ── Helpers ──────────────────────────────────────────────────────────────────

def normalize_name(name: str) -> str:
    """Lowercase, strip whitespace, remove legal suffixes, collapse spaces."""
    if not isinstance(name, str):
        return ""
    name = name.lower().strip()
    name = SUFFIX_PATTERN.sub("", name)
    name = re.sub(r"[^\w\s]", " ", name)   # punctuation → space
    name = re.sub(r"\s+", " ", name).strip()
    return name


def find_column(df: pd.DataFrame, *keywords: str) -> str | None:
    """Return the first column name that contains any of the keywords (case-insensitive)."""
    for col in df.columns:
        col_clean = str(col).lower()
        if any(kw.lower() in col_clean for kw in keywords):
            return col
    return None


def to_numeric_millions(series: pd.Series, col_name: str) -> pd.Series:
    """
    Convert a series to float (EUR millions).
    Orbis often exports in thousands (th EUR) — detect and rescale.
    Also handles values already in millions or plain strings with commas/spaces.
    """
    if series is None:
        return pd.Series(dtype=float)

    # Clean: remove currency symbols and thousand-separators
    cleaned = series.astype(str).str.replace(r"[€$£\s]", "", regex=True)
    cleaned = cleaned.str.replace(",", ".", regex=False)   # EU decimal comma
    # Remove trailing dots that are not decimal separators
    cleaned = cleaned.str.replace(r"\.(?=\D|$)", "", regex=True)

    numeric = pd.to_numeric(cleaned, errors="coerce")

    # Orbis uses "th EUR" in column headers; if column name mentions "th" rescale
    col_lower = str(col_name).lower()
    if "th eur" in col_lower or "thousands" in col_lower or "th." in col_lower:
        numeric = numeric / 1_000   # thousands → millions

    return numeric


def load_orbis(path: str) -> pd.DataFrame:
    """
    Load Orbis/AIDA export, trying multiple Excel engines.
    Orbis exports often contain two sheets: 'Search summary' and 'Results'.
    The script detects and reads the data sheet automatically.
    """
    print(f"Loading Orbis file: {path}")
    last_exc = None
    for engine in ("calamine", "openpyxl", "xlrd"):
        try:
            xl = pd.ExcelFile(path, engine=engine)
            # Prefer a sheet whose name suggests it contains company rows
            data_sheet = None
            for sheet in xl.sheet_names:
                if any(kw in sheet.lower() for kw in ("result", "data", "company", "companies", "export")):
                    data_sheet = sheet
                    break
            if data_sheet is None:
                # Fall back to the last sheet (Orbis puts results last)
                data_sheet = xl.sheet_names[-1]

            # Row 0 of the Results sheet is the header
            df = pd.read_excel(xl, sheet_name=data_sheet, header=0)

            # Drop fully-unnamed leading column (Orbis row-number column)
            if df.columns[0] in ("Unnamed: 0",) or str(df.columns[0]).startswith("Unnamed"):
                df = df.iloc[:, 1:]

            # Drop rows where the company name column is null (footer rows, etc.)
            name_col = find_column(df, "company name", "company", "name", "ragione")
            if name_col:
                df = df[df[name_col].notna()].reset_index(drop=True)

            print(f"  Sheet '{data_sheet}' via engine='{engine}': {len(df)} rows, {len(df.columns)} columns.")
            return df
        except Exception as exc:
            last_exc = exc
            print(f"  Engine '{engine}' failed: {exc}")
    raise RuntimeError(f"Could not read {path} with any available engine. Last error: {last_exc}")


def load_master(path: str) -> pd.DataFrame:
    """
    Load master database. Supports:
    - .csv (with optional metadata rows before the real header)
    - .xlsx / .xls
    Searches for the row where 'Company Name' or 'company' appears.
    """
    print(f"Loading master database: {path}")
    if path.lower().endswith(".csv"):
        # Scan for the real header row (look for a cell containing 'company')
        raw = pd.read_csv(path, header=None, encoding="latin-1", low_memory=False)
        header_row = 0
        for i, row in raw.iterrows():
            row_str = " ".join(str(v).lower() for v in row if pd.notna(v))
            if "company" in row_str or "ragione" in row_str:
                header_row = i
                break
        df = pd.read_csv(path, skiprows=header_row, encoding="latin-1", low_memory=False)
    else:
        # Excel: try engines, also scan for header row
        for engine in ("calamine", "openpyxl", "xlrd"):
            try:
                df = pd.read_excel(path, engine=engine)
                break
            except Exception:
                continue
        else:
            raise RuntimeError(f"Could not read master database: {path}")

        # If columns are unnamed, the real header may be buried
        if all(str(c).startswith("Unnamed") for c in df.columns[:3]):
            for i, row in df.iterrows():
                row_str = " ".join(str(v).lower() for v in row if pd.notna(v))
                if "company" in row_str or "ragione" in row_str:
                    df = pd.read_excel(path, skiprows=i, engine=engine)
                    break

    print(f"  Loaded master database: {len(df)} rows.")
    return df


# ── Column detection ─────────────────────────────────────────────────────────

def detect_orbis_columns(df: pd.DataFrame) -> dict:
    """
    Return a dict mapping logical field → actual column name.
    Searches for partial keyword matches; handles multi-year Orbis columns
    (e.g. 'EBITDA\nth EUR\n2023', 'Operating revenue\nth EUR\n2022').
    For multi-year financial columns, returns a list sorted newest-first.
    """
    cols = {}

    # Single-value columns
    cols["name"] = find_column(df, "company name", "name", "ragione")
    cols["bvd_id"] = find_column(df, "bvd id", "bvdid", "bvd number")
    cols["vat"] = find_column(df, "vat number", "vat", "partita iva", "tax id", "fiscal")
    cols["country"] = find_column(df, "country", "paese", "nation")
    cols["nace"] = find_column(df, "nace", "ateco", "sic", "industry code")
    cols["employees"] = find_column(df, "employees", "dipendenti", "staff", "headcount")

    # Multi-year financial columns — collect all matching columns, sort newest first
    def find_year_cols(df, *keywords, exclude=None):
        exclude_lower = [e.lower() for e in (exclude or [])]
        matches = [
            c for c in df.columns
            if any(kw.lower() in str(c).lower() for kw in keywords)
            and not any(ex in str(c).lower() for ex in exclude_lower)
        ]
        # Sort by embedded year (descending) so index 0 = most recent
        def year_key(c):
            m = re.search(r"(20\d{2})", str(c))
            return int(m.group(1)) if m else 0
        return sorted(matches, key=year_key, reverse=True)

    cols["revenue_cols"] = find_year_cols(df, "operating revenue", "revenue", "turnover", "ricavi", "fatturato",
                                          exclude=["ebitda", "ebit", "margin", "profit"])
    cols["ebitda_cols"] = find_year_cols(df, "ebitda", exclude=["margin"])
    cols["ebit_cols"]   = find_year_cols(df, "ebit",   exclude=["margin", "ebitda"])
    cols["margin_cols"] = find_year_cols(df, "ebitda margin", "margin")

    # Ownership columns — supports both old CSH/ISH schema and new SH/GUO schema
    cols["entity_type"]       = find_column(df, "entity type")
    cols["n_group"]           = find_column(df, "companies in corporate group", "corporate group size", "group size")
    cols["n_shareholders"]    = find_column(df, "no of shareholders", "number of shareholders")
    cols["shareholder_names"] = find_column(df, "sh - name", "csh - name", "csh name", "current shareholder", "shareholder name")
    cols["bvd_indicator"]     = find_column(df, "bvd independence indicator", "independence indicator")
    cols["ish_first"]         = find_column(df, "sh - first name", "ish - first name", "ish first name", "individual shareholder first")
    cols["ish_last"]          = find_column(df, "sh - last name",  "ish - last name",  "ish last name",  "individual shareholder last")
    cols["sh_type"]           = find_column(df, "sh - type")
    cols["guo_name"]          = find_column(df, "guo - name", "guo name")
    cols["guo_type"]          = find_column(df, "guo - type")
    cols["sh_also_manager"]   = find_column(df, "sh - also a manager", "also a manager", "also manager")

    return cols


def detect_master_columns(df: pd.DataFrame) -> dict:
    cols = {}
    cols["name"] = find_column(df, "company name", "company", "name", "ragione", "società")
    cols["vat"] = find_column(df, "vat", "partita iva", "tax id", "fiscal", "p.iva")
    return cols


# ── Financial logic ──────────────────────────────────────────────────────────

def is_declining(values: list) -> bool:
    """Return True if values decline for DECLINING_YEARS or more consecutive years."""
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


def _is_numeric(val) -> bool:
    """Return True if val can be cast to a non-zero float."""
    try:
        return float(val or 0) != 0
    except (TypeError, ValueError):
        return False


def extract_international_signals(row: pd.Series, col_index: list) -> dict:
    """
    Extract international exposure signals from an Orbis export row.
    Returns a dict of bool flags that feed Step 2b international_fit scoring.
    Called during Step 1 processing; result stored as international_signals_orbis.
    """
    signals = {}

    # Foreign shareholder: check SH/ISH country columns
    sh_country_cols = [
        c for c in col_index
        if "country" in str(c).lower() and (
            "sh" in str(c).lower() or "shareholder" in str(c).lower()
        )
    ]
    sh_countries = [
        str(row[c]).strip().upper()
        for c in sh_country_cols
        if pd.notna(row[c]) and str(row[c]).strip()
    ]
    signals["foreign_shareholder"] = any(
        c not in ("IT", "ITA", "ITALY", "", "NAN", "NONE")
        for c in sh_countries
    )

    # GUO country — Global Ultimate Owner not domiciled in Italy
    guo_country = str(row.get("GUO - Country ISO code", "") or "").strip().upper()
    if not guo_country:
        guo_country_cols = [
            c for c in col_index
            if "guo" in str(c).lower() and "country" in str(c).lower()
        ]
        guo_country = str(row[guo_country_cols[0]]).strip().upper() if guo_country_cols else ""
    signals["foreign_guo"] = guo_country not in ("IT", "ITA", "ITALY", "", "NAN", "NONE")

    # Export revenue flag — Orbis sometimes carries an "Export revenue" column
    export_cols = [c for c in col_index if "export" in str(c).lower()]
    signals["export_flag"] = any(
        _is_numeric(row[c])
        for c in export_cols
        if pd.notna(row[c])
    )

    # Foreign subsidiaries
    foreign_sub_col = next(
        (c for c in col_index
         if "foreign" in str(c).lower() and "subsidiar" in str(c).lower()),
        None,
    )
    if foreign_sub_col:
        try:
            signals["international_operations"] = int(float(row[foreign_sub_col] or 0)) > 0
        except (TypeError, ValueError):
            signals["international_operations"] = False
    else:
        signals["international_operations"] = False

    return signals


def classify(row_data: dict) -> tuple[str, str]:
    """
    Return (preliminary_status, status_reason).

    row_data keys: ebitda, revenue, margin, ebitda_declining, revenue_declining
    """
    ebitda = row_data.get("ebitda")
    revenue = row_data.get("revenue")
    margin = row_data.get("margin")
    ebitda_decl = row_data.get("ebitda_declining", False)
    rev_decl = row_data.get("revenue_declining", False)

    # Missing financials — cannot classify
    if pd.isna(ebitda) and pd.isna(revenue):
        return "review", "Missing financials — manual check required"

    # Negative EBITDA
    if pd.notna(ebitda) and ebitda < 0:
        return "reject", f"Negative EBITDA ({ebitda:.2f}M EUR)"

    # Hard reject: revenue way outside range
    if pd.notna(revenue) and (revenue < REVENUE_MIN * 0.5 or revenue > REVENUE_MAX * 2):
        return "reject", f"Revenue {revenue:.1f}M EUR outside range ({REVENUE_MIN}–{REVENUE_MAX}M EUR)"

    # Declining multi-year trend — override any pass
    if ebitda_decl or rev_decl:
        what = []
        if ebitda_decl:
            what.append("EBITDA")
        if rev_decl:
            what.append("revenue")
        return "declining", f"Declining {' and '.join(what)} trend ({DECLINING_YEARS}+ consecutive years)"

    # Build reasons list
    concerns = []

    # Revenue check
    if pd.notna(revenue):
        if revenue < REVENUE_MIN or revenue > REVENUE_MAX:
            concerns.append(f"Revenue {revenue:.1f}M EUR outside {REVENUE_MIN}–{REVENUE_MAX}M EUR")
    else:
        concerns.append("Missing revenue")

    # EBITDA check
    if pd.notna(ebitda):
        if ebitda < EBITDA_MIN or ebitda > EBITDA_MAX:
            concerns.append(f"EBITDA {ebitda:.2f}M EUR outside {EBITDA_MIN}–{EBITDA_MAX}M EUR")
    else:
        concerns.append("Missing EBITDA")

    # Margin check
    if pd.notna(margin):
        if margin < MARGIN_FLOOR:
            concerns.append(f"Margin {margin:.1f}% below floor ({MARGIN_FLOOR}%)")
        elif margin < MARGIN_GOOD:
            concerns.append(f"Margin {margin:.1f}% below preferred ({MARGIN_GOOD}%)")
    else:
        concerns.append("Missing margin")

    if concerns:
        return "review", "; ".join(concerns)

    # All checks passed
    return "send", (
        f"EBITDA {ebitda:.2f}M EUR, Revenue {revenue:.1f}M EUR, "
        f"Margin {margin:.1f}% — all filters pass"
    )


# ── Main ─────────────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(description="Step 1: Import Orbis export and check duplicates.")
    parser.add_argument("orbis_file", nargs="?", default="orbis_export.xlsx",
                        help="Path to Orbis/AIDA export (.xlsx)")
    parser.add_argument("master_file", nargs="?", default="master_database.xlsx",
                        help="Path to master database (.xlsx or .csv)")
    parser.add_argument("output_file", nargs="?", default="step1_processed.xlsx",
                        help="Output file path (.xlsx)")
    args = parser.parse_args()

    # ── 1. Load files ────────────────────────────────────────────────────────
    orbis = load_orbis(args.orbis_file)
    master = load_master(args.master_file)

    orbis_cols = detect_orbis_columns(orbis)
    master_cols = detect_master_columns(master)

    print(f"\nOrbis columns detected:")
    for k, v in orbis_cols.items():
        print(f"  {k}: {v}")
    print(f"\nMaster DB columns detected:")
    for k, v in master_cols.items():
        print(f"  {k}: {v}")

    # ── 2. Normalize names ───────────────────────────────────────────────────
    name_col = orbis_cols["name"]
    if name_col is None:
        raise RuntimeError("Could not detect company name column in Orbis file. "
                           "Check that the file has a column containing 'name' or 'company'.")

    orbis["normalized_name"] = orbis[name_col].apply(normalize_name)

    master_name_col = master_cols["name"]
    if master_name_col is None:
        print("Warning: could not detect company name column in master DB. Skipping name dedup.")
        master_names = []
    else:
        master["_norm_name"] = master[master_name_col].apply(normalize_name)
        master_names = master["_norm_name"].dropna().tolist()

    # Build master VAT set for fast exact matching
    master_vat_col = master_cols.get("vat")
    orbis_vat_col = orbis_cols.get("vat")
    master_vat_set: set[str] = set()
    if master_vat_col and master_vat_col in master.columns:
        master_vat_set = set(
            str(v).strip().upper()
            for v in master[master_vat_col].dropna()
            if str(v).strip()
        )

    # ── 3. Duplicate detection ───────────────────────────────────────────────
    print("\nRunning duplicate detection...")
    duplicate_flags = []
    for _, row in orbis.iterrows():
        norm = row["normalized_name"]
        is_dup = False

        # Exact name match
        if norm and norm in master_names:
            is_dup = True

        # VAT / tax ID match (exact)
        if not is_dup and orbis_vat_col and orbis_vat_col in orbis.columns:
            vat_val = str(row.get(orbis_vat_col, "")).strip().upper()
            if vat_val and vat_val in master_vat_set:
                is_dup = True

        # Fuzzy name match
        if not is_dup and norm and master_names:
            result = process.extractOne(
                norm,
                master_names,
                scorer=fuzz.token_sort_ratio,
                score_cutoff=FUZZY_THRESHOLD,
            )
            if result is not None:
                is_dup = True

        duplicate_flags.append(is_dup)

    orbis["duplicate_flag"] = duplicate_flags
    print(f"  Duplicates found: {sum(duplicate_flags)}")

    # ── 4. Extract financial values ──────────────────────────────────────────
    print("Extracting financials...")

    def get_latest(df, col_list):
        """Return a Series with the most recent non-null value per row (row-wise coalesce)."""
        result = pd.Series(np.nan, index=df.index, dtype=float)
        for col in reversed(col_list):   # oldest first; newer values overwrite
            s = to_numeric_millions(df[col], col)
            mask = s.notna()
            result[mask] = s[mask]
        return result

    def get_history(df, col_list, n=4):
        """Return a list of n Series (newest-first) for trend analysis."""
        series_list = []
        for col in col_list[:n]:
            series_list.append(to_numeric_millions(df[col], col))
        return series_list

    rev_cols = orbis_cols["revenue_cols"]
    ebitda_cols = orbis_cols["ebitda_cols"]
    margin_cols = orbis_cols["margin_cols"]

    orbis["_ebitda"] = get_latest(orbis, ebitda_cols) if ebitda_cols else np.nan
    orbis["_revenue"] = get_latest(orbis, rev_cols) if rev_cols else np.nan
    orbis["_margin"] = get_latest(orbis, margin_cols) if margin_cols else np.nan

    # Derive margin from EBITDA/revenue if not directly available
    missing_margin = orbis["_margin"].isna()
    have_both = orbis["_ebitda"].notna() & orbis["_revenue"].notna() & (orbis["_revenue"] != 0)
    orbis.loc[missing_margin & have_both, "_margin"] = (
        orbis.loc[missing_margin & have_both, "_ebitda"]
        / orbis.loc[missing_margin & have_both, "_revenue"]
        * 100
    )

    # Margin column from Orbis is often already a percentage (e.g. 18.5) or a ratio (0.185)
    # If median is < 1, it's in ratio form — rescale
    if orbis["_margin"].notna().any() and orbis["_margin"].dropna().abs().median() < 2:
        orbis["_margin"] = orbis["_margin"] * 100

    # ── 4b. Ownership extraction ─────────────────────────────────────────────
    print("Extracting ownership fields...")
    entity_col    = orbis_cols.get("entity_type")
    n_group_col   = orbis_cols.get("n_group")
    n_sh_col      = orbis_cols.get("n_shareholders")
    sh_name_col   = orbis_cols.get("shareholder_names")
    bvd_col       = orbis_cols.get("bvd_indicator")
    ish_first_col = orbis_cols.get("ish_first")
    ish_last_col  = orbis_cols.get("ish_last")
    sh_type_col   = orbis_cols.get("sh_type")
    guo_name_col  = orbis_cols.get("guo_name")
    guo_type_col  = orbis_cols.get("guo_type")
    sh_manager_col = orbis_cols.get("sh_also_manager")

    orbis["shareholder_type"] = [
        classify_shareholder_type(
            row.get(sh_name_col)   if sh_name_col   else None,
            row.get(ish_first_col) if ish_first_col else None,
            row.get(ish_last_col)  if ish_last_col  else None,
            row.get(sh_type_col)   if sh_type_col   else None,
        )
        for _, row in orbis.iterrows()
    ]

    orbis["ownership_profile"] = [
        build_ownership_profile(
            row.get(entity_col)      if entity_col      else None,
            row.get(n_group_col)     if n_group_col     else None,
            row.get(n_sh_col)        if n_sh_col        else None,
            row["shareholder_type"],
            row.get(bvd_col)         if bvd_col         else None,
            row.get(guo_name_col)    if guo_name_col    else None,
            row.get(guo_type_col)    if guo_type_col    else None,
            manager_status=row.get(sh_manager_col) if sh_manager_col else None,
        )
        for _, row in orbis.iterrows()
    ]

    # ── 4c. International signals ────────────────────────────────────────────
    print("Extracting international signals...")
    col_index_list = list(orbis.columns)
    int_signals_list = []
    for _, row in orbis.iterrows():
        sigs = extract_international_signals(row, col_index_list)
        int_signals_list.append(sigs)

    import json as _json
    orbis["international_signals_orbis"] = [_json.dumps(s) for s in int_signals_list]

    n_foreign_sh  = sum(1 for s in int_signals_list if s.get("foreign_shareholder"))
    n_export      = sum(1 for s in int_signals_list if s.get("export_flag"))
    n_foreign_guo = sum(1 for s in int_signals_list if s.get("foreign_guo"))
    print(f"  Foreign shareholder: {n_foreign_sh}  |  Export flag: {n_export}  "
          f"|  Foreign GUO: {n_foreign_guo}")

    # ── 5. Declining trend detection ─────────────────────────────────────────
    print("Checking revenue and EBITDA trends...")
    rev_history    = get_history(orbis, rev_cols)    if rev_cols    else []
    ebitda_history = get_history(orbis, ebitda_cols) if ebitda_cols else []

    # Standardised 3-year history columns so Step 2 can score growth even when
    # Orbis exports don't embed years in column headers (require_year=True would
    # miss them).  Values are in EUR millions (to_numeric_millions already applied).
    for _i, _s in enumerate(rev_history[:3]):
        orbis[f"revenue_y{_i}"] = _s.values
    for _i, _s in enumerate(ebitda_history[:3]):
        orbis[f"ebitda_y{_i}"] = _s.values

    rev_declining = [False] * len(orbis)
    ebitda_declining = [False] * len(orbis)

    if len(rev_history) >= DECLINING_YEARS:
        rev_matrix = pd.concat(rev_history, axis=1).values  # shape: (n_rows, n_years)
        for i, row_vals in enumerate(rev_matrix):
            # rev_history is newest-first; reverse so is_declining sees oldest→newest
            rev_declining[i] = is_declining(list(row_vals)[::-1])

    if len(ebitda_history) >= DECLINING_YEARS:
        ebitda_matrix = pd.concat(ebitda_history, axis=1).values
        for i, row_vals in enumerate(ebitda_matrix):
            ebitda_declining[i] = is_declining(list(row_vals)[::-1])

    orbis["_rev_declining"] = rev_declining
    orbis["_ebitda_declining"] = ebitda_declining

    # ── 6. Classify each company ─────────────────────────────────────────────
    print("Classifying companies...")
    statuses = []
    reasons = []

    for _, row in orbis.iterrows():
        if row["duplicate_flag"]:
            statuses.append("duplicate")
            reasons.append("Already in master database")
            continue

        # Hard reject: subsidiary of a large corporate group is not acquirable
        # Path A: legacy schema with entity_type + n_group columns
        if entity_col and n_group_col:
            entity_val = str(row.get(entity_col, "")).lower()
            try:
                grp_size = int(float(row.get(n_group_col) or 0))
            except (TypeError, ValueError):
                grp_size = 0
            if ("controlled" in entity_val or "sub" in entity_val) and grp_size > HARD_REJECT_GROUP_SIZE:
                statuses.append("not_acquirable")
                reasons.append(
                    f"Subsidiary of corporate group ({grp_size} entities) — "
                    f"proprietary acquisition unlikely"
                )
                continue

        # Path B: new SH/GUO schema — use BvD D + non-individual GUO type
        if bvd_col and guo_type_col:
            bvd_val = str(row.get(bvd_col, "")).strip().upper()
            guo_t   = str(row.get(guo_type_col, "")).lower().strip()
            guo_is_individual = any(kw in guo_t for kw in ("individual", "named", "famil"))
            guo_is_known      = guo_t and guo_t not in ("nan", "none", "")
            if bvd_val.startswith("D") and guo_is_known and not guo_is_individual:
                guo_n = str(row.get(guo_name_col, "")) if guo_name_col else ""
                guo_n = "" if guo_n.lower() in ("nan", "none", "") else guo_n
                statuses.append("not_acquirable")
                reasons.append(
                    f"Corporate group subsidiary (BvD: D"
                    + (f", GUO: {guo_n}" if guo_n else "")
                    + ") — proprietary acquisition unlikely"
                )
                continue

        status, reason = classify({
            "ebitda": row["_ebitda"],
            "revenue": row["_revenue"],
            "margin": row["_margin"],
            "ebitda_declining": row["_ebitda_declining"],
            "revenue_declining": row["_rev_declining"],
        })
        statuses.append(status)
        reasons.append(reason)

    orbis["preliminary_status"] = statuses
    orbis["status_reason"] = reasons

    # ── 7. Drop internal working columns ─────────────────────────────────────
    # Expose coalesced revenue/EBITDA for display (most recent non-null year per row)
    orbis.rename(columns={"_revenue": "revenue_latest", "_ebitda": "ebitda_latest",
                           "_margin": "margin_latest"}, inplace=True)
    orbis.drop(columns=["_rev_declining", "_ebitda_declining"], inplace=True)

    # ── 8. Save output ───────────────────────────────────────────────────────
    print(f"\nSaving output to: {args.output_file}")
    orbis.to_excel(args.output_file, index=False, engine="openpyxl")

    # ── 9. Summary ───────────────────────────────────────────────────────────
    total = len(orbis)
    counts = orbis["preliminary_status"].value_counts()

    print("\n" + "=" * 55)
    print("STEP 1 SUMMARY")
    print("=" * 55)
    print(f"  Total companies imported : {total:>6,}")
    print(f"  Duplicates (skipped)     : {counts.get('duplicate', 0):>6,}")
    print(f"  Not acquirable (large sub): {counts.get('not_acquirable', 0):>6,}")
    print(f"  Status: send             : {counts.get('send', 0):>6,}")
    print(f"  Status: review           : {counts.get('review', 0):>6,}")
    print(f"  Status: declining        : {counts.get('declining', 0):>6,}")
    print(f"  Status: reject           : {counts.get('reject', 0):>6,}")
    print("=" * 55)
    print(f"Output written to: {args.output_file}\n")


if __name__ == "__main__":
    main()
