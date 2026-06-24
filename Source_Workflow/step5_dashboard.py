"""
step5_dashboard.py — Dashboard sheet builder for the sourcing pipeline.

Adds a Dashboard sheet as the first tab in step5_final_output.xlsx.
Run standalone after the pipeline to refresh the dashboard:
    python step5_dashboard.py
    python step5_dashboard.py --input step5_final_output.xlsx --batch "Batch 1 · Italy"

Or import and call from step5_final_output.py before wb.save():
    from step5_dashboard import build_dashboard
    build_dashboard(wb, df_all_scored, batch_label="Batch 1 · Italy")
"""

import argparse
from datetime import date
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.series import DataPoint
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

INPUT_FILE = "step5_final_output.xlsx"

# IESE 2024 International Search Fund Study — international medians
IESE_BENCHMARKS = [
    ("Revenue (€M)",     7.8,  "rev",   "our_rev"),
    ("EBITDA margin %",  24.0, "pct",   "our_marg"),
    ("Employees",        50.0, "int",   "our_emp"),
]

DEAL_LOW_MULT  = 5.0
DEAL_HIGH_MULT = 7.0
RECURRING_GATE = 60.0  # % threshold cited in "On the Nature of Revenue"

# ── Palette ───────────────────────────────────────────────────────────────────

P = {
    "t1":       "1D9E75",  "t1_lt": "E1F5EE",
    "t2":       "185FA5",  "t2_lt": "E6F1FB",
    "t3":       "888780",  "t3_lt": "F1EFE8",
    "ex":       "A32D2D",  "ex_lt": "FCEBEB",
    "dark":     "2C2C2A",
    "section":  "F4F3EF",
    "border":   "D3D1C7",
    "muted":    "5F5E5A",
    "white":    "FFFFFF",
    "warn":     "BA7517",
    "green":    "1D9E75",
    "contr":    "1D9E75",
    "noncontr": "378ADD",
    "repeat_c": "888780",
    "trans":    "E24B4A",
    "unk":      "B4B2A9",
    "ok":       "1D9E75",
    "bad":      "A32D2D",
}

TIER_META = {
    "tier1":    ("t1", "t1_lt", "T1", "Tier 1 — outreach"),
    "tier2":    ("t2", "t2_lt", "T2", "Tier 2 — monitor"),
    "tier3":    ("t3", "t3_lt", "T3", "Tier 3 — held"),
    "excluded": ("ex", "ex_lt", "EX", "Excluded"),
}

RM_DISPLAY = {
    "contractual_recurring":    "Contractual",
    "noncontractual_recurring": "Non-contractual",
    "repeat":                   "Repeat",
    "transactional":            "Transactional",
    "unknown":                  "Unknown",
}


# ── Style helpers ─────────────────────────────────────────────────────────────

def _fill(hex_c: str) -> PatternFill:
    return PatternFill("solid", fgColor=hex_c)


def _font(size=10, bold=False, color="2C2C2A") -> Font:
    return Font(size=size, bold=bold, color=color, name="Calibri")


def _align(h="left", v="center", wrap=False, indent=0) -> Alignment:
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap, indent=indent)


def _side(hex_c="D3D1C7") -> Side:
    return Side(style="thin", color=hex_c)


def _border(bottom=True, top=False, left=False, right=False) -> Border:
    s, n = _side(), Side(style=None)
    return Border(
        bottom=s if bottom else n,
        top=s    if top    else n,
        left=s   if left   else n,
        right=s  if right  else n,
    )


def _mw(ws, cell_range: str, value="", fill_hex=None, fnt=None, aln=None):
    """Merge a range, write value, apply styles to the anchor cell."""
    ws.merge_cells(cell_range)
    cell = ws[cell_range.split(":")[0]]
    cell.value = value
    if fill_hex:
        cell.fill = _fill(fill_hex)
    if fnt:
        cell.font = fnt
    if aln:
        cell.alignment = aln


def _safe(val, fmt="—"):
    """Return formatted string or fallback for NaN / None."""
    try:
        if val is None or pd.isna(val):
            return fmt
    except (TypeError, ValueError):
        pass
    return val


# ── Column finder ─────────────────────────────────────────────────────────────

def _find(df, *keywords):
    """Return first column name matching any keyword (case-insensitive)."""
    for col in df.columns:
        col_l = str(col).lower()
        if any(k.lower() in col_l for k in keywords):
            return col
    return None


# ── Statistics ────────────────────────────────────────────────────────────────

def _stats(df: pd.DataFrame, step1_df=None) -> dict:
    tier_c = df["tier"].value_counts() if "tier" in df.columns else {}

    score_col = next((c for c in ["step5_score", "total_score"] if c in df.columns), None)

    # Column detection — prefer pre-processed columns from step1/step2
    rev_col    = _find(df, "revenue_latest") or _find(df, "revenue eur m", "operating revenue", "turnover")
    ebitda_col = _find(df, "ebitda_latest")  or _find(df, "ebitda eur m",  "ebitda th")
    marg_col   = _find(df, "margin_latest")  or _find(df, "margin %",      "ebitda margin")
    emp_col    = _find(df, "number of employees", "employees", "dipendenti")
    rm_col     = "revenue_model" if "revenue_model" in df.columns else None
    lev_col    = "leverage_flag" if "leverage_flag" in df.columns else None
    sc_col     = "scrape_status" if "scrape_status" in df.columns else None

    rm_c      = df[rm_col].value_counts(dropna=True) if rm_col else {}
    n_null_rm = int(df[rm_col].isna().sum())         if rm_col else 0
    n_tot     = len(df)

    def _cnt(col, val):
        if col and col in df.columns:
            return int((df[col] == val).sum())
        return 0

    n_contr    = int(rm_c.get("contractual_recurring",    0))
    n_noncontr = int(rm_c.get("noncontractual_recurring", 0))
    n_repeat   = int(rm_c.get("repeat",                   0))
    n_trans    = int(rm_c.get("transactional",             0))
    n_unk      = int(rm_c.get("unknown", 0)) + n_null_rm
    n_recurring    = n_contr + n_noncontr
    recurring_pct  = n_recurring / n_tot * 100 if n_tot else 0

    # Revenue and EBITDA — revenue_latest / ebitda_latest are already in EUR M from step1
    def _series_m(col):
        if not col or col not in df.columns:
            return pd.Series(dtype=float)
        s = pd.to_numeric(df[col], errors="coerce")
        # Convert th EUR → EUR M only if column name says "th"
        if "th" in str(col).lower() and "latest" not in str(col).lower():
            s = s / 1_000
        return s

    rev_s    = _series_m(rev_col)
    ebitda_s = _series_m(ebitda_col)

    marg_s = pd.to_numeric(df[marg_col], errors="coerce") if marg_col else pd.Series(dtype=float)
    if marg_s.notna().any() and marg_s.dropna().abs().median() < 2:
        marg_s = marg_s * 100

    emp_s = pd.to_numeric(df[emp_col], errors="coerce") if emp_col else pd.Series(dtype=float)

    # EBITDA margin quality buckets (10–30% sweet spot from "On Economic Characteristics")
    if marg_s.notna().any():
        n_marg_lo = int((marg_s < 10).sum())
        n_marg_ok = int(((marg_s >= 10) & (marg_s <= 30)).sum())
        n_marg_hi = int((marg_s > 30).sum())
    else:
        n_marg_lo = n_marg_ok = n_marg_hi = 0

    # IESE benchmark comparison values (our batch medians)
    our_medians = {
        "our_rev":  rev_s.median()  if rev_s.notna().any()  else None,
        "our_marg": marg_s.median() if marg_s.notna().any() else None,
        "our_emp":  emp_s.median()  if emp_s.notna().any()  else None,
    }

    # T1 deal range (5×–7× EBITDA)
    t1_df = df[df["tier"] == "tier1"].copy() if "tier" in df.columns else df.iloc[0:0]
    name_c = _find(df, "company name", "ragione") or "Company name Latin alphabet"
    t1_deal_rows = []
    for _, r in t1_df.iterrows():
        name = str(r.get(name_c, ""))[:28]
        eb   = ebitda_s.loc[r.name] if r.name in ebitda_s.index else None
        sc   = r.get(score_col)
        try:
            eb_f = float(eb)
            if pd.notna(eb_f) and eb_f > 0:
                t1_deal_rows.append({
                    "name": name, "ebitda_m": eb_f,
                    "ev_low": eb_f * DEAL_LOW_MULT, "ev_high": eb_f * DEAL_HIGH_MULT,
                    "score": sc,
                })
                continue
        except (TypeError, ValueError):
            pass
        t1_deal_rows.append({"name": name, "ebitda_m": None, "ev_low": None, "ev_high": None, "score": sc})

    # Duplicates + step 1 funnel (from step1_processed.xlsx)
    n_dupes        = 0
    n_step1_rejects = 0   # "declining" — failed initial screen before step 2
    n_step1_total  = 0
    if step1_df is not None:
        ps_col = next((c for c in step1_df.columns if "preliminary_status" in str(c).lower()), None)
        n_step1_total = len(step1_df)
        if ps_col:
            n_dupes         = int((step1_df[ps_col] == "duplicate").sum())
            n_step1_rejects = int((step1_df[ps_col] == "declining").sum())

    return {
        "n_t1":       int(tier_c.get("tier1",    0)),
        "n_t2":       int(tier_c.get("tier2",    0)),
        "n_t3":       int(tier_c.get("tier3",    0)),
        "n_ex":       int(tier_c.get("excluded", 0)),
        "n_tot":      n_tot,
        "avg_rev":    rev_s.mean()    if rev_s.notna().any()    else None,
        "avg_marg":   marg_s.mean()   if marg_s.notna().any()   else None,
        "med_score":  df[score_col].median() if score_col        else None,
        "n_contr":    n_contr,
        "n_noncontr": n_noncontr,
        "n_repeat":   n_repeat,
        "n_trans":    n_trans,
        "n_unk":      n_unk,
        "contr_pct":  n_contr / n_tot * 100 if n_tot else 0,
        "n_recurring":   n_recurring,
        "recurring_pct": recurring_pct,
        "n_hi_lev":   _cnt(lev_col, "high_leverage"),
        "n_overlev":  _cnt(lev_col, "overleveraged"),
        "n_scrape":   _cnt(sc_col,  "scrape_failed"),
        "n_marg_lo":  n_marg_lo,
        "n_marg_ok":  n_marg_ok,
        "n_marg_hi":  n_marg_hi,
        "our_medians": our_medians,
        "t1_deal_rows": t1_deal_rows,
        "n_dupes":         n_dupes,
        "n_step1_rejects": n_step1_rejects,
        "n_step1_total":   n_step1_total,
        "score_col": score_col,
        "rev_col":   rev_col,
        "marg_col":  marg_col,
        "rm_col":    rm_col,
    }


# ── Dashboard builder ─────────────────────────────────────────────────────────

def build_dashboard(wb, df: pd.DataFrame, batch_label: str = "",
                    step1_df=None) -> None:
    """
    Insert (or replace) a Dashboard sheet at position 0 in wb.
    df must be the All_Scored dataframe produced by step5_final_output.py.
    step1_df is the step1_processed.xlsx dataframe (optional; used for duplicate count).
    """
    if "Dashboard" in wb.sheetnames:
        del wb["Dashboard"]

    ws = wb.create_sheet("Dashboard", 0)
    ws.sheet_view.showGridLines = False

    st    = _stats(df, step1_df=step1_df)
    today = date.today().strftime("%d %b %Y").lstrip("0")
    title = (f"Sourcing pipeline  ·  {batch_label}  ·  {today}"
             if batch_label else f"Sourcing pipeline  ·  {today}")

    # Column widths  A  B   C   D   E   F   G   H   I(gap)  J   K    L    M
    for col, w in zip("ABCDEFGHIJKLM", [4, 27, 9, 8, 16, 7, 11, 6, 2, 20, 9, 11, 11]):
        ws.column_dimensions[col].width = w

    # ── Row 1: Title bar ──────────────────────────────────────────────────────
    ws.row_dimensions[1].height = 28
    _mw(ws, "A1:M1", title,
        fill_hex=P["dark"],
        fnt=_font(12, True, P["white"]),
        aln=_align("left", "center", indent=1))

    ws.row_dimensions[2].height = 6  # spacer

    # ── Rows 3-4: Tier strip (+ Dupes removed) ───────────────────────────────
    ws.row_dimensions[3].height = 16
    ws.row_dimensions[4].height = 28

    dupes_val = str(st["n_dupes"]) if st["n_step1_total"] > 0 else "—"

    tier_strip = [
        ("A3:B3", "A4:B4", "Tier 1 — outreach", st["n_t1"],  "t1",   "t1_lt"),
        ("C3:D3", "C4:D4", "Tier 2 — monitor",  st["n_t2"],  "t2",   "t2_lt"),
        ("E3:F3", "E4:F4", "Tier 3 — held",      st["n_t3"],  "t3",   "t3_lt"),
        ("G3:H3", "G4:H4", "Excluded",           st["n_ex"],  "ex",   "ex_lt"),
        ("J3:K3", "J4:K4", "Total",             st["n_tot"],  "dark", "section"),
        ("L3:M3", "L4:M4", "Dupes removed",     dupes_val,    "muted","section"),
    ]
    for lbl_rng, num_rng, label, count, dk, lt in tier_strip:
        dark_hex = P[dk]
        lt_hex   = P[lt]
        _mw(ws, lbl_rng, label,
            fill_hex=dark_hex,
            fnt=_font(8, False, P["white"]),
            aln=_align("center", "center"))
        _mw(ws, num_rng, str(count),
            fill_hex=lt_hex,
            fnt=_font(20, True, dark_hex),
            aln=_align("center", "center"))

    # ── Row 5: Pipeline funnel bar ────────────────────────────────────────────
    ws.row_dimensions[5].height = 20
    if st["n_step1_total"] > 0:
        n_scored = st["n_step1_total"] - st["n_dupes"] - st["n_step1_rejects"]
        funnel_txt = (
            f"  {st['n_step1_total']:,} in original download"
            f"  →  {st['n_dupes']:,} duplicates removed"
            f"  →  {st['n_step1_rejects']:,} didn't pass step 1"
            f"  →  {n_scored:,} scored in step 2"
            f"  →  {st['n_tot']:,} in pipeline"
        )
    else:
        funnel_txt = f"  {st['n_tot']:,} companies in pipeline  (load step1_processed.xlsx for full funnel)"
    _mw(ws, "A5:M5", funnel_txt,
        fill_hex=P["dark"],
        fnt=_font(9, False, P["white"]),
        aln=_align("center", "center"))

    # ── Rows 6-7: KPI tiles ───────────────────────────────────────────────────
    ws.row_dimensions[6].height = 13
    ws.row_dimensions[7].height = 24

    def _kpi_fmt(val, kind):
        v = _safe(val)
        if v == "—":
            return "—"
        try:
            if kind == "rev":   return f"€{float(v):.1f}M"
            if kind == "pct":   return f"{float(v):.1f}%"
            if kind == "score": return f"{float(v):.1f}"
        except (ValueError, TypeError):
            return "—"
        return str(v)

    kpis = [
        ("A6:B6", "A7:B7", "Avg revenue",        _kpi_fmt(st["avg_rev"],   "rev")),
        ("C6:D6", "C7:D7", "Avg EBITDA margin",   _kpi_fmt(st["avg_marg"],  "pct")),
        ("E6:F6", "E7:F7", "Contractual recur.",  _kpi_fmt(st["contr_pct"], "pct")),
        ("G6:H6", "G7:H7", "Median score",        _kpi_fmt(st["med_score"], "score")),
    ]
    for lbl_rng, val_rng, label, value in kpis:
        _mw(ws, lbl_rng, label,
            fill_hex=P["section"],
            fnt=_font(8, False, P["muted"]),
            aln=_align("center", "center"))
        _mw(ws, val_rng, value,
            fill_hex=P["section"],
            fnt=_font(15, True, P["dark"]),
            aln=_align("center", "center"))

    ws.row_dimensions[8].height = 10  # spacer

    # ── Row 9: Section label + right panel header ─────────────────────────────
    ws.row_dimensions[9].height = 16
    _mw(ws, "A9:H9", "  Top companies by score",
        fill_hex=P["section"],
        fnt=_font(8, True, P["muted"]),
        aln=_align("left", "center"))
    _mw(ws, "J9:M9", "  Financial profile",
        fill_hex=P["section"],
        fnt=_font(8, True, P["muted"]),
        aln=_align("left", "center"))

    # ── Row 10: Table header ──────────────────────────────────────────────────
    ws.row_dimensions[10].height = 16
    table_headers = [
        ("A", "#",             "center"),
        ("B", "Company",       "left"),
        ("C", "Rev €M",        "center"),
        ("D", "Margin",        "center"),
        ("E", "Revenue model", "left"),
        ("F", "Score",         "center"),
        ("G", "Flag",          "left"),
        ("H", "Tier",          "center"),
    ]
    for col, label, h in table_headers:
        c = ws[f"{col}10"]
        c.value = label
        c.fill  = _fill(P["dark"])
        c.font  = _font(8, True, P["white"])
        c.alignment = _align(h, "center")

    ws[f"J10"].value = "Avg revenue"
    ws[f"J10"].font  = _font(9, False, P["muted"])
    ws[f"J10"].alignment = _align("left", "center")
    ws[f"J10"].border = _border()
    ws[f"K10"].value = _kpi_fmt(st["avg_rev"], "rev")
    ws[f"K10"].font  = _font(9, True, P["dark"])
    ws[f"K10"].alignment = _align("right", "center")
    ws[f"K10"].border = _border()

    # ── Rows 11-20: Top 10 companies ─────────────────────────────────────────
    score_col = st["score_col"]
    rev_col   = st["rev_col"]
    marg_col  = st["marg_col"]
    rm_col    = st["rm_col"]

    top10 = (
        df.nlargest(10, score_col).reset_index(drop=True)
        if score_col
        else df.head(10).reset_index(drop=True)
    )

    right_rows = [
        ("Avg margin",     _kpi_fmt(st["avg_marg"],  "pct"),  P["dark"],  False),
        ("Median score",   _kpi_fmt(st["med_score"], "score"), P["dark"], False),
        None,  # section header
        ("Unknown model",  str(st["n_unk"]),    P["warn"],  True),
        ("High leverage",  str(st["n_hi_lev"]), P["warn"],  True),
        ("Overleveraged",  str(st["n_overlev"]), P["ex"],   True),
        ("Scrape failed",  str(st["n_scrape"]),  P["ex"],   True),
    ]

    name_col_key = _find(df, "company name", "ragione") or "Company name Latin alphabet"

    for i in range(10):
        er = 11 + i
        ws.row_dimensions[er].height = 15

        if i < len(top10):
            row      = top10.iloc[i]
            alt      = i % 2 == 1
            tier_val = str(row.get("tier", "tier3")).lower()
            meta     = TIER_META.get(tier_val, TIER_META["tier3"])
            dark_hex = P[meta[0]]
            lt_hex   = P[meta[1]]
            tier_abbr = meta[2]
            row_bg   = lt_hex if alt else P["white"]

            rm       = str(row.get(rm_col, "") or "") if rm_col else ""
            lev      = str(row.get("leverage_flag", "") or "")
            flag_txt = ""
            flag_col = P["dark"]
            if lev == "overleveraged":
                flag_txt, flag_col = "Overleveraged", P["ex"]
            elif lev == "high_leverage":
                flag_txt, flag_col = "High leverage", P["warn"]
            elif rm == "unknown":
                flag_txt, flag_col = "Unknown model", P["warn"]

            rev_v  = row.get(rev_col)  if rev_col  else None
            marg_v = row.get(marg_col) if marg_col else None
            sc_v   = row.get(score_col) if score_col else None
            name   = str(row.get(name_col_key, ""))[:36]
            rm_d   = RM_DISPLAY.get(rm, rm or "—")

            cells = [
                ("A", i + 1,                      "center", P["dark"], False),
                ("B", name,                        "left",   P["dark"], False),
                ("C", _kpi_fmt(rev_v,  "rev"),     "center", P["dark"], False),
                ("D", _kpi_fmt(marg_v, "pct"),     "center", P["dark"], False),
                ("E", rm_d,                        "left",   P["dark"], False),
                ("F", _kpi_fmt(sc_v,   "score"),   "center", P["dark"], True),
                ("G", flag_txt,                    "left",   flag_col,  False),
                ("H", tier_abbr,                   "center", dark_hex,  True),
            ]
            for col, val, h, color, bold in cells:
                c = ws[f"{col}{er}"]
                c.value = val
                c.fill  = _fill(row_bg)
                c.font  = _font(9, bold, color)
                c.alignment = _align(h, "center")
                c.border = _border()

        right_idx = i - 1
        if 0 <= right_idx < len(right_rows):
            entry = right_rows[right_idx]
            if entry is None:
                _mw(ws, f"J{er}:M{er}", "  Data quality",
                    fill_hex=P["section"],
                    fnt=_font(8, True, P["muted"]),
                    aln=_align("left", "center"))
            else:
                lbl, val, color, warn = entry
                j = ws[f"J{er}"]
                k = ws[f"K{er}"]
                j.value = lbl
                j.font  = _font(9, False, P["muted"])
                j.alignment = _align("left", "center")
                j.border = _border()
                k.value = val
                k.font  = _font(9, True, color)
                k.alignment = _align("right", "center")
                k.border = _border()

    ws.row_dimensions[21].height = 8  # spacer

    # ── Row 22: Revenue model label (A:H) + EBITDA margin quality label (J:M) ─
    ws.row_dimensions[22].height = 16
    _mw(ws, "A22:H22", "  Revenue model distribution",
        fill_hex=P["section"],
        fnt=_font(8, True, P["muted"]),
        aln=_align("left", "center"))
    _mw(ws, "J22:M22", "  EBITDA margin quality  (sweet spot 10–30%)",
        fill_hex=P["section"],
        fnt=_font(8, True, P["muted"]),
        aln=_align("left", "center"))

    # ── Rows 23-27: RM chart data (A:B) + margin buckets + recurring gate (J:M) ─
    rm_data = [
        ("Contractual",     st["n_contr"],    P["contr"]),
        ("Non-contractual", st["n_noncontr"], P["noncontr"]),
        ("Repeat",          st["n_repeat"],   P["repeat_c"]),
        ("Transactional",   st["n_trans"],    P["trans"]),
        ("Unknown",         st["n_unk"],      P["unk"]),
    ]
    for i, (lbl, val, clr) in enumerate(rm_data):
        r = 23 + i
        ws.row_dimensions[r].height = 14
        j = ws[f"A{r}"]
        k = ws[f"B{r}"]
        j.value = lbl
        j.font  = _font(9, False, P["muted"])
        j.alignment = _align("left", "center")
        j.border = _border()
        k.value = val
        k.font  = _font(9, True, clr)
        k.alignment = _align("center", "center")
        k.border = _border()

    # Margin bucket header (row 23, J:M)
    marg_header = [("J", "Bucket"), ("K", "Co."), ("L", "% batch"), ("M", "Note")]
    for col, lbl in marg_header:
        c = ws[f"{col}23"]
        c.value = lbl
        c.fill  = _fill(P["dark"])
        c.font  = _font(8, True, P["white"])
        c.alignment = _align("center", "center")

    # 3 margin bucket rows (rows 24-26)
    n_tot_nm = st["n_marg_lo"] + st["n_marg_ok"] + st["n_marg_hi"]
    def _mpct(n): return f"{n / n_tot_nm * 100:.0f}%" if n_tot_nm else "—"

    margin_buckets = [
        (24, "<10%",    st["n_marg_lo"], _mpct(st["n_marg_lo"]), "risky",      P["ex"]),
        (25, "10–30%",  st["n_marg_ok"], _mpct(st["n_marg_ok"]), "sweet spot", P["ok"]),
        (26, ">30%",    st["n_marg_hi"], _mpct(st["n_marg_hi"]), "suspect",    P["warn"]),
    ]
    for row_n, bucket, count, pct, note, color in margin_buckets:
        ws.row_dimensions[row_n].height = 14
        alt_bg = P["section"] if row_n % 2 == 0 else P["white"]
        for col, val, h, clr, bold in [
            ("J", bucket, "left",   color,      True),
            ("K", count,  "center", P["dark"],  False),
            ("L", pct,    "center", P["muted"], False),
            ("M", note,   "left",   color,      False),
        ]:
            c = ws[f"{col}{row_n}"]
            c.value = val
            c.fill  = _fill(alt_bg)
            c.font  = _font(9, bold, clr)
            c.alignment = _align(h, "center")
            c.border = _border()

    # Recurring revenue gate (row 27, J:M)
    ws.row_dimensions[27].height = 14
    rec_pct  = st["recurring_pct"]
    rec_color = P["ok"] if rec_pct >= RECURRING_GATE else P["warn"]
    rec_label = (f"{st['n_recurring']} co. ({rec_pct:.0f}%)  "
                 f"{'✓ above' if rec_pct >= RECURRING_GATE else '✗ below'} ≥{RECURRING_GATE:.0f}% gate")
    _mw(ws, "J27:M27", f"  Recurring gate:  {rec_label}",
        fill_hex=P["section"],
        fnt=_font(9, True, rec_color),
        aln=_align("left", "center"))

    # ── Horizontal bar chart ──────────────────────────────────────────────────
    chart = BarChart()
    chart.type     = "bar"
    chart.barDir   = "bar"
    chart.grouping = "clustered"
    chart.title    = None
    chart.legend   = None
    chart.width    = 11
    chart.height   = 7.5

    data_ref = Reference(ws, min_col=2, min_row=23, max_row=27)
    cats_ref = Reference(ws, min_col=1, min_row=23, max_row=27)
    chart.add_data(data_ref)
    chart.set_categories(cats_ref)

    bar_colors = [P["contr"], P["noncontr"], P["repeat_c"], P["trans"], P["unk"]]
    for idx, hex_c in enumerate(bar_colors):
        pt = DataPoint(idx=idx)
        pt.graphicalProperties.solidFill = hex_c
        chart.series[0].dPt.append(pt)

    ws.add_chart(chart, "C22")

    # ── Spacer rows before bottom sections ───────────────────────────────────
    for r in range(28, 33):
        ws.row_dimensions[r].height = 10

    # ── Rows 33-38: IESE 2024 benchmarks (A:H) + T1 deal range (J:M) ────────
    ws.row_dimensions[33].height = 16
    _mw(ws, "A33:H33", "  IESE 2024 benchmarks  (international medians)",
        fill_hex=P["section"],
        fnt=_font(8, True, P["muted"]),
        aln=_align("left", "center"))
    _mw(ws, "J33:M33", "  Tier 1 implied deal range  (5–7× EBITDA)",
        fill_hex=P["section"],
        fnt=_font(8, True, P["muted"]),
        aln=_align("left", "center"))

    # IESE header (row 34)
    ws.row_dimensions[34].height = 14
    iese_headers = [
        ("A", "Metric"), ("C", "This batch"), ("E", "IESE int'l"), ("G", "vs. benchmark"),
    ]
    for col, lbl in iese_headers:
        c = ws[f"{col}34"]
        c.value = lbl
        c.fill  = _fill(P["dark"])
        c.font  = _font(8, True, P["white"])
        c.alignment = _align("left", "center")

    # T1 deal range header (row 34, J:M)
    deal_headers = [("J", "Company"), ("K", "EBITDA €M"), ("L", f"@ {DEAL_LOW_MULT:.0f}×"), ("M", f"@ {DEAL_HIGH_MULT:.0f}×")]
    for col, lbl in deal_headers:
        c = ws[f"{col}34"]
        c.value = lbl
        c.fill  = _fill(P["dark"])
        c.font  = _font(8, True, P["white"])
        c.alignment = _align("center" if col != "J" else "left", "center")

    # IESE data rows (35-37, one per benchmark metric)
    def _fmt_iese(val, kind):
        if val is None or (isinstance(val, float) and pd.isna(val)):
            return "—"
        try:
            if kind == "rev":  return f"€{float(val):.1f}M"
            if kind == "pct":  return f"{float(val):.1f}%"
            if kind == "int":  return f"{int(round(float(val)))}"
        except (TypeError, ValueError):
            pass
        return "—"

    our = st["our_medians"]
    for i, (metric, iese_val, kind, our_key) in enumerate(IESE_BENCHMARKS):
        r = 35 + i
        ws.row_dimensions[r].height = 14
        our_val = our.get(our_key)
        our_str  = _fmt_iese(our_val, kind)
        iese_str = _fmt_iese(iese_val, kind)
        alt_bg   = P["section"] if i % 2 == 0 else P["white"]

        # Delta calculation and coloring
        try:
            delta    = float(our_val) - float(iese_val)
            sign     = "+" if delta > 0 else ""
            if kind == "rev":  delta_str = f"{sign}€{abs(delta):.1f}M"
            elif kind == "pct": delta_str = f"{sign}{delta:.1f}pp"
            else:               delta_str = f"{sign}{delta:.0f}"
            # For revenue + margin, higher is better; for employees, neutral
            delta_color = P["ok"] if delta >= 0 else (P["warn"] if kind != "int" else P["muted"])
        except (TypeError, ValueError):
            delta_str  = "—"
            delta_color = P["muted"]

        row_data = [
            ("A", metric,   "left",   P["dark"],  False),
            ("C", our_str,  "center", P["dark"],  True),
            ("E", iese_str, "center", P["muted"], False),
            ("G", delta_str,"center", delta_color, True),
        ]
        for col, val, h, clr, bold in row_data:
            c = ws[f"{col}{r}"]
            c.value = val
            c.fill  = _fill(alt_bg)
            c.font  = _font(9, bold, clr)
            c.alignment = _align(h, "center")
            c.border = _border()

        # T1 deal range data (same rows 35+, up to 3 companies alongside IESE rows)
        deal_row_data = st["t1_deal_rows"]
        if i < len(deal_row_data):
            d = deal_row_data[i]
            ev_low_str  = f"€{d['ev_low']:.1f}M"  if d["ev_low"]  is not None else "—"
            ev_high_str = f"€{d['ev_high']:.1f}M" if d["ev_high"] is not None else "—"
            eb_str      = f"€{d['ebitda_m']:.2f}M" if d["ebitda_m"] is not None else "—"
            for col, val, h in [
                ("J", d["name"], "left"),
                ("K", eb_str,    "center"),
                ("L", ev_low_str,  "center"),
                ("M", ev_high_str, "center"),
            ]:
                c = ws[f"{col}{r}"]
                c.value = val
                c.fill  = _fill(alt_bg)
                c.font  = _font(9, col == "J", P["dark"] if col == "J" else P["t1"])
                c.alignment = _align(h, "center")
                c.border = _border()

    # If T1 has more companies than IESE rows (3), continue deal rows below
    iese_end = 35 + len(IESE_BENCHMARKS)
    for j in range(len(IESE_BENCHMARKS), len(st["t1_deal_rows"])):
        r = 35 + j
        ws.row_dimensions[r].height = 14
        d   = st["t1_deal_rows"][j]
        alt_bg = P["section"] if j % 2 == 0 else P["white"]
        ev_low_str  = f"€{d['ev_low']:.1f}M"  if d["ev_low"]  is not None else "—"
        ev_high_str = f"€{d['ev_high']:.1f}M" if d["ev_high"] is not None else "—"
        eb_str      = f"€{d['ebitda_m']:.2f}M" if d["ebitda_m"] is not None else "—"
        for col, val, h in [
            ("J", d["name"], "left"),
            ("K", eb_str,    "center"),
            ("L", ev_low_str,  "center"),
            ("M", ev_high_str, "center"),
        ]:
            c = ws[f"{col}{r}"]
            c.value = val
            c.fill  = _fill(alt_bg)
            c.font  = _font(9, col == "J", P["dark"] if col == "J" else P["t1"])
            c.alignment = _align(h, "center")
            c.border = _border()


# ── Standalone runner ─────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(description="Add Dashboard sheet to step5_final_output.xlsx")
    parser.add_argument("--input",  default=INPUT_FILE, help="Path to step5_final_output.xlsx")
    parser.add_argument("--batch",  default="", help='Batch label e.g. "Batch 1 · Italy"')
    parser.add_argument("--step1",  default=None,
                        help="Path to step1_processed.xlsx (auto-detected if in same directory)")
    args = parser.parse_args()

    print(f"Loading {args.input} ...")
    try:
        wb = load_workbook(args.input)
    except FileNotFoundError:
        print(f"ERROR: File not found: {args.input}")
        return

    if "All_Scored" not in wb.sheetnames:
        print("ERROR: 'All_Scored' sheet not found. Run the full pipeline first.")
        return

    df = pd.read_excel(args.input, sheet_name="All_Scored", engine="openpyxl")
    print(f"  {len(df)} companies · {df['tier'].value_counts().to_dict() if 'tier' in df.columns else 'no tier column'}")

    # Load step1_processed.xlsx for duplicate count
    step1_df = None
    step1_path = Path(args.step1) if args.step1 else Path(args.input).parent / "step1_processed.xlsx"
    if step1_path.exists():
        try:
            step1_df = pd.read_excel(step1_path, engine="openpyxl", usecols=["preliminary_status"])
            dupes = int((step1_df["preliminary_status"] == "duplicate").sum())
            print(f"  step1: {len(step1_df)} total rows · {dupes} duplicates removed")
        except Exception as e:
            print(f"  Warning: could not load step1_processed.xlsx: {e}")
    else:
        print(f"  step1_processed.xlsx not found at {step1_path} — duplicate count will show '—'")

    build_dashboard(wb, df, batch_label=args.batch, step1_df=step1_df)
    wb.save(args.input)
    print(f"Done → {args.input}  (Dashboard added as sheet 1)")


if __name__ == "__main__":
    main()
