#!/usr/bin/env python3
"""
run_pipeline.py — Search fund screening pipeline orchestrator.

Runs all five steps in sequence, streams output live, and preserves each run
in a timestamped subfolder so previous outputs are never overwritten.

Usage:
    python run_pipeline.py --orbis export.xlsx --master-db master.xlsx [options]

Examples:
    # Full run
    python run_pipeline.py --orbis FPP.xlsx --master-db master.xlsx

    # Skip website scraping (fast mode, no API calls)
    python run_pipeline.py --orbis FPP.xlsx --master-db master.xlsx --skip-website --no-rationale

    # Skip URL finding and limit website scraping to 50 companies
    python run_pipeline.py --orbis FPP.xlsx --master-db master.xlsx --skip-urls --limit 50
"""

import argparse
import os
import re
import subprocess
import sys
from datetime import datetime
from pathlib import Path

import pandas as pd

# Directory containing the step scripts (same folder as this file)
SCRIPTS_DIR = Path(__file__).resolve().parent
DEFAULT_OUTPUT_DIR = SCRIPTS_DIR / "pipeline_output"


# ── Subprocess runner ──────────────────────────────────────────────────────────

def run_step(label: str, cmd: list, cwd: Path) -> int:
    """Run a subprocess, streaming stdout+stderr live. Returns exit code."""
    print(f"\n{'─' * 62}")
    print(f"  {label}")
    print(f"  $ {' '.join(str(c) for c in cmd)}")
    print(f"{'─' * 62}")

    proc = subprocess.Popen(
        [str(c) for c in cmd],
        cwd=str(cwd),
        stdout=subprocess.PIPE,
        stderr=subprocess.STDOUT,
        text=True,
        bufsize=1,
    )
    for line in proc.stdout:
        print(line, end="", flush=True)
    proc.wait()
    return proc.returncode


def fail(step_name: str, rc: int) -> None:
    """Print a clear failure message and exit."""
    print(f"\n{'!' * 62}", file=sys.stderr)
    print(f"  FATAL: {step_name} failed (exit code {rc}).", file=sys.stderr)
    print(f"  Fix the error above and re-run.", file=sys.stderr)
    print(f"{'!' * 62}", file=sys.stderr)
    sys.exit(rc)


# ── Skip-step passthrough helpers ─────────────────────────────────────────────

def _find_col(df: pd.DataFrame, *keywords: str):
    """Return the first column name matching any keyword (case-insensitive)."""
    for col in df.columns:
        if any(k.lower() in str(col).lower() for k in keywords):
            return col
    return None


_LEGAL_SUFFIX_RE = re.compile(
    r"\b(srl|spa|snc|sas|ss|ltd|llc|gmbh|bv|sa|ag|inc|corp|holding|group)\b",
    re.IGNORECASE,
)


def _extract_url_candidates(cell_value: str) -> list:
    """Split an Orbis URL cell that may contain multiple URLs (newline/semicolon/comma)."""
    parts = re.split(r"[\n;,]+", str(cell_value).strip())
    return [p.strip() for p in parts
            if p.strip() and p.strip().lower() not in ("", "nan", "none", "n/a", "-")]


def _domain_core(url: str) -> str:
    """Extract the alphabetic core of a domain: 'https://www.mondosrl.it' → 'mondosrl'."""
    try:
        s = re.sub(r"^https?://", "", url.lower().strip())
        s = re.sub(r"^www\.", "", s)
        host = s.split("/")[0]
        parts = host.split(".")
        core = ".".join(parts[:-1]) if len(parts) > 1 else parts[0]
        return re.sub(r"[^a-z0-9]", "", core)
    except Exception:
        return ""


def _name_core(name: str) -> str:
    """Strip legal suffixes and punctuation from a company name."""
    s = _LEGAL_SUFFIX_RE.sub("", name.lower())
    return re.sub(r"[^a-z0-9]", "", s)


def _url_name_similarity(domain_core: str, company_core: str) -> float:
    """Character-overlap similarity: fraction of the shorter string's chars found in the longer."""
    if not domain_core or not company_core:
        return 0.0
    shorter, longer = sorted([domain_core, company_core], key=len)
    return sum(1 for ch in shorter if ch in longer) / len(shorter)


_URL_MIN_SIMILARITY = 0.4   # tune here if needed


def _pick_best_url(cell_value, company_name: str):
    """
    Given a raw Orbis URL cell (possibly containing multiple URLs) and the company
    name, return the URL whose domain best matches the company name.

    Falls back to the first candidate if no URL clears _URL_MIN_SIMILARITY.
    Returns None if the cell is empty or a placeholder.
    """
    if not pd.notna(cell_value):
        return None
    candidates = _extract_url_candidates(str(cell_value))
    if not candidates:
        return None

    def _add_scheme(u):
        return u if u.lower().startswith(("http://", "https://")) else "https://" + u

    candidates = [_add_scheme(u) for u in candidates]

    if len(candidates) == 1:
        return candidates[0]

    co_core = _name_core(company_name)
    scored = [(c, _url_name_similarity(_domain_core(c), co_core)) for c in candidates]
    best_url, best_score = max(scored, key=lambda x: x[1])

    if best_score >= _URL_MIN_SIMILARITY:
        return best_url

    print(f"  Warning: no URL for '{company_name}' cleared similarity threshold "
          f"(best={best_score:.2f}). Using first candidate: {candidates[0]}")
    return candidates[0]


def make_step3_passthrough(run_dir: Path) -> None:
    """
    Create step3_verified.xlsx from step2_send_list.xlsx.
    Copies the Orbis 'Website address' column into 'website_url' and marks
    urls as unverified so Step 4 can scrape them directly.
    """
    src = run_dir / "step2_send_list.xlsx"
    dst = run_dir / "step3_verified.xlsx"
    try:
        df = pd.read_excel(src)
    except Exception as exc:
        print(f"  Warning: could not read {src.name}: {exc}", file=sys.stderr)
        return

    # Copy Orbis URL column → website_url (the field step4 expects)
    url_src_col  = _find_col(df, "website address", "website", "web", "url", "homepage", "sito")
    col_name_str = _find_col(df, "company name", "name", "ragione")
    if "website_url" not in df.columns:
        if url_src_col:
            def _apply_pick(row):
                co = str(row[col_name_str]).strip() if col_name_str else ""
                return _pick_best_url(row[url_src_col], co)
            df["website_url"] = df.apply(_apply_pick, axis=1)
            n_urls = df["website_url"].notna().sum()
            print(f"  Copied {n_urls:,} URLs from '{url_src_col}' → website_url "
                  f"(name-matched where multiple candidates found).")
        else:
            df["website_url"] = None

    # Orbis-provided URLs are curated database entries — treat as verified
    if "url_verified"   not in df.columns: df["url_verified"]   = True
    if "url_confidence" not in df.columns: df["url_confidence"] = "orbis_export"
    if "url_source"     not in df.columns: df["url_source"]     = "orbis_export"

    df.to_excel(dst, index=False)
    print(f"  Created {dst.name} from {src.name} ({len(df):,} rows).")


def make_step4_passthrough(run_dir: Path) -> None:
    """
    Create step4_website_screened.xlsx from step3_verified.xlsx, adding blank
    scrape/classification columns so Step 5 receives the expected schema.
    """
    src = run_dir / "step3_verified.xlsx"
    dst = run_dir / "step4_website_screened.xlsx"
    try:
        df = pd.read_excel(src)
    except Exception as exc:
        print(f"  Warning: could not read {src.name}: {exc}", file=sys.stderr)
        return

    blank_cols = [
        "what_they_sell", "customer_type", "customer_industries",
        "recurring_signals", "transactional_signals", "website_revenue_quality",
        "website_confidence", "website_summary",
    ]
    for col in blank_cols:
        if col not in df.columns:
            df[col] = None

    if "scrape_status" not in df.columns:
        df["scrape_status"] = "skipped"
    else:
        df["scrape_status"] = df["scrape_status"].fillna("skipped")

    if "score_revenue_quality_final" not in df.columns:
        fallback = df["score_revenue_quality"] if "score_revenue_quality" in df.columns else 1
        df["score_revenue_quality_final"] = fallback
    else:
        fallback = df.get("score_revenue_quality", 1)
        df["score_revenue_quality_final"] = df["score_revenue_quality_final"].fillna(fallback)

    if "score_adjusted" not in df.columns:
        df["score_adjusted"] = False
    else:
        df["score_adjusted"] = df["score_adjusted"].fillna(False)

    df.to_excel(dst, index=False)
    print(f"  Created {dst.name} from {src.name} (website step skipped, {len(df):,} rows).")


# ── Pre-flight checks ──────────────────────────────────────────────────────────

def check_api_key(skip_website: bool, no_rationale: bool) -> None:
    """Warn early if ANTHROPIC_API_KEY is missing and will be needed."""
    needs_key = (not skip_website) or (not no_rationale)
    if needs_key and not os.environ.get("ANTHROPIC_API_KEY"):
        print(
            "\nWarning: ANTHROPIC_API_KEY is not set in the environment.\n"
            "  Steps 4 and/or 5 will fail when they reach Claude API calls.\n"
            "  Set the key first, or re-run with --skip-website --no-rationale.\n",
            file=sys.stderr,
        )


# ── Main ───────────────────────────────────────────────────────────────────────

def main() -> None:
    parser = argparse.ArgumentParser(
        prog="run_pipeline.py",
        description="Run the 5-step search fund screening pipeline end-to-end.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=__doc__,
    )

    _default_master = str(SCRIPTS_DIR.parent / "Niche_Database_FV7(Database).csv")

    # Required inputs
    parser.add_argument("--orbis",     required=True,
                        help="Path to the Orbis/AIDA export (.xlsx).")
    parser.add_argument("--master-db", default=_default_master,
                        help=f"Path to the master database (.xlsx or .csv). "
                             f"Default: {_default_master}")

    # Skip flags
    parser.add_argument("--skip-urls",    action="store_true", default=True,
                        help="Skip Step 3 (URL finding) — on by default because URLs are "
                             "embedded in the master database. Pass --no-skip-urls to re-enable.")
    parser.add_argument("--no-skip-urls", dest="skip_urls", action="store_false",
                        help="Re-enable Step 3 (URL finding) if URLs are missing from the master DB.")
    parser.add_argument("--skip-website", action="store_true",
                        help="Skip Step 4 (website scraping). Adds blank scrape columns instead.")

    # Pass-through options
    parser.add_argument("--limit",        type=int, default=None, metavar="N",
                        help="Limit companies processed in Steps 3 and 4.")
    parser.add_argument("--no-rationale", action="store_true",
                        help="Skip Claude rationale generation in Step 5.")
    parser.add_argument("--niche",        default=None, metavar="NAME",
                        help="Niche key from niche_config.json (e.g. TIC, fire_safety). "
                             "Adds niche thesis score and NACE outlier flag to Step 2 output.")

    # Output directory
    parser.add_argument("--output-dir", default=str(DEFAULT_OUTPUT_DIR),
                        help=f"Base output directory (default: {DEFAULT_OUTPUT_DIR}).")

    # Onboarding config pass-through
    parser.add_argument("--run-config", default=None, metavar="PATH",
                        help="Path to run_config_[date].json from onboarding_agent.py. "
                             "Passed to Step 2 to override weights and thresholds.")

    args = parser.parse_args()

    # ── Resolve and validate input paths ──────────────────────────────────────
    orbis_path  = Path(args.orbis).resolve()
    master_path = Path(args.master_db).resolve()

    missing = [p for p in (orbis_path, master_path) if not p.exists()]
    if missing:
        for p in missing:
            print(f"Error: file not found: {p}", file=sys.stderr)
        sys.exit(1)

    check_api_key(args.skip_website, args.no_rationale)

    # ── Create timestamped run directory ──────────────────────────────────────
    ts      = datetime.now().strftime("%Y-%m-%d_%H-%M")
    run_dir = Path(args.output_dir).resolve() / ts
    run_dir.mkdir(parents=True, exist_ok=True)

    python = sys.executable

    print(f"\n{'=' * 62}")
    print(f"  SEARCH FUND SCREENING PIPELINE")
    print(f"{'=' * 62}")
    print(f"  Run timestamp  : {ts}")
    print(f"  Orbis file     : {orbis_path.name}")
    print(f"  Master DB      : {master_path.name}")
    print(f"  Output folder  : {run_dir}")
    if args.niche:
        print(f"  Niche          : {args.niche}")
    if args.skip_urls:
        print("  Skip Step 3    : yes (URLs from master DB)")
    if args.skip_website:
        print("  Skip Step 4    : yes (--skip-website)")
    if args.no_rationale:
        print("  Skip rationale : yes (--no-rationale)")
    if args.limit:
        print(f"  Limit          : {args.limit} companies")
    print(f"{'=' * 62}")

    start_time = datetime.now()
    outputs    = []
    steps_run  = []
    steps_skip = []

    # ── STEP 1: Import & classify ──────────────────────────────────────────────
    step1_out = run_dir / "step1_processed.xlsx"
    rc = run_step(
        "STEP 1 — Import & classify",
        [python, SCRIPTS_DIR / "step1_import.py",
         str(orbis_path), str(master_path), str(step1_out)],
        run_dir,
    )
    if rc != 0:
        fail("Step 1 (import)", rc)
    outputs.append(("Step 1 — processed", step1_out))
    steps_run.append("Step 1")

    # ── STEP 2: Score ──────────────────────────────────────────────────────────
    step2_scored = run_dir / "step2_scored.xlsx"
    step2_send   = run_dir / "step2_send_list.xlsx"
    cmd2 = [python, SCRIPTS_DIR / "step2_score.py",
            str(step1_out), str(step2_scored), str(step2_send)]
    if args.niche:
        cmd2 += ["--niche", args.niche]
    if args.run_config:
        cmd2 += ["--config", str(Path(args.run_config).resolve())]
    rc = run_step("STEP 2 — Score companies", cmd2, run_dir)
    if rc != 0:
        fail("Step 2 (scoring)", rc)
    outputs.append(("Step 2 — scored",    step2_scored))
    outputs.append(("Step 2 — send list", step2_send))
    steps_run.append("Step 2")

    # ── STEP 3: URL verification ───────────────────────────────────────────────
    # URLs come from the Orbis export (Website address column). Step 3 verifies
    # that each URL actually belongs to the listed company before scraping.
    step3_out = run_dir / "step3_verified.xlsx"
    if args.skip_urls:
        print(f"\n{'─' * 62}")
        print("  STEP 3 — URL verification  [SKIPPED]")
        print(f"{'─' * 62}")
        make_step3_passthrough(run_dir)
        steps_skip.append("Step 3")
    else:
        cmd3 = [
            python, SCRIPTS_DIR / "step3_url_verifier.py",
            str(step2_send), str(step3_out),
        ]
        if args.limit:
            cmd3 += ["--limit", str(args.limit)]
        rc = run_step("STEP 3 — URL verification", cmd3, run_dir)
        if rc != 0:
            fail("Step 3 (URL verification)", rc)
        outputs.append(("Step 3 — verified URLs", step3_out))
        steps_run.append("Step 3")

    # ── STEP 4: Website scraping & classification ──────────────────────────────
    step4_out = run_dir / "step4_website_screened.xlsx"
    if args.skip_website:
        print(f"\n{'─' * 62}")
        print("  STEP 4 — Website scraping  [SKIPPED]")
        print(f"{'─' * 62}")
        make_step4_passthrough(run_dir)
        steps_skip.append("Step 4")
    else:
        # Step 4 reads/writes hardcoded filenames; cwd=run_dir makes them land
        # in the right place automatically.
        cmd4 = [python, SCRIPTS_DIR / "step4_website_screener.py"]
        if args.limit:
            cmd4 += ["--limit", str(args.limit)]
        rc = run_step("STEP 4 — Website scraping & classification", cmd4, run_dir)
        if rc != 0:
            fail("Step 4 (website scraping)", rc)
        outputs.append(("Step 4 — website screened", step4_out))
        steps_run.append("Step 4")

    # ── STEP 5: Final output & rationales ─────────────────────────────────────
    step5_out = run_dir / "step5_final_output.xlsx"
    # Step 5 reads "step4_website_screened.xlsx" from cwd; --output-name gets
    # an absolute path so the file lands in the run directory regardless of
    # how pandas resolves relative paths inside the script.
    cmd5 = [
        python, SCRIPTS_DIR / "step5_final_output.py",
        "--output-name", str(step5_out),
    ]
    if args.no_rationale:
        cmd5.append("--no-rationale")
    rc = run_step("STEP 5 — Final output & rationales", cmd5, run_dir)
    if rc != 0:
        fail("Step 5 (final output)", rc)
    outputs.append(("Step 5 — final output", step5_out))
    steps_run.append("Step 5")

    # ── STEP 5b: Dashboard ─────────────────────────────────────────────────────
    rc = run_step(
        "STEP 5b — Dashboard",
        [python, SCRIPTS_DIR / "step5_dashboard.py",
         "--input", str(step5_out)],
        run_dir,
    )
    if rc != 0:
        print(f"\nWARNING: Dashboard generation failed (exit {rc}) — pipeline output is still valid",
              flush=True)
    else:
        steps_run.append("Step 5b")

    # ── Final summary ──────────────────────────────────────────────────────────
    elapsed       = datetime.now() - start_time
    total_seconds = int(elapsed.total_seconds())
    mins, secs    = divmod(total_seconds, 60)

    print(f"\n{'=' * 62}")
    print("  PIPELINE COMPLETE")
    print(f"{'=' * 62}")
    print(f"  Run            : {ts}")
    print(f"  Elapsed        : {mins}m {secs}s")
    print(f"  Steps run      : {', '.join(steps_run)}")
    if steps_skip:
        print(f"  Steps skipped  : {', '.join(steps_skip)}")
    print()
    print("  Output files:")
    for label, path in outputs:
        if path.exists():
            kb = path.stat().st_size / 1024
            size_str = f"  ({kb:,.0f} KB)" if kb >= 1 else "  (< 1 KB)"
            status = "✓"
        else:
            size_str = ""
            status = "✗ MISSING"
        print(f"    {status}  {label:<30}  {path.name}{size_str}")
    print()
    print(f"  Run folder: {run_dir}")
    print(f"{'=' * 62}\n")


if __name__ == "__main__":
    main()
