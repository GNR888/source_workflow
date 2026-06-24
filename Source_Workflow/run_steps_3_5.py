#!/usr/bin/env python3
"""
run_steps_3_5.py
One-shot runner for steps 3, 4, and 5 of the pipeline.
Reads from an existing run directory that already contains step2_send_list.xlsx.

Usage:
    python run_steps_3_5.py <run_dir>
"""
import os
import subprocess
import sys
from pathlib import Path

SCRIPTS_DIR = Path(__file__).resolve().parent


def run(label, cmd, cwd):
    print(f"\n{'─' * 62}")
    print(f"  {label}")
    print(f"{'─' * 62}", flush=True)
    proc = subprocess.Popen(
        [str(c) for c in cmd],
        cwd=str(cwd),
        stdout=sys.stdout,
        stderr=sys.stdout,
    )
    proc.wait()
    return proc.returncode


def main():
    if len(sys.argv) < 2:
        print("Usage: python run_steps_3_5.py <run_dir>")
        sys.exit(1)

    run_dir = Path(sys.argv[1]).resolve()
    if not run_dir.exists():
        print(f"Error: run_dir does not exist: {run_dir}")
        sys.exit(1)

    python = sys.executable

    # ── Step 3: URL finding ────────────────────────────────────────────────────
    rc = run(
        "STEP 3 — URL finding",
        [python, SCRIPTS_DIR / "step3_url_finder.py",
         run_dir / "step2_send_list.xlsx",
         run_dir / "step3_with_urls.xlsx",
         run_dir / "step3_url_failures.txt"],
        run_dir,
    )
    if rc != 0:
        print(f"\nFATAL: Step 3 failed (exit {rc})", flush=True)
        sys.exit(rc)

    # ── Step 4: Website scraping ───────────────────────────────────────────────
    rc = run(
        "STEP 4 — Website scraping & classification",
        [python, SCRIPTS_DIR / "step4_website_screener.py"],
        run_dir,
    )
    if rc != 0:
        print(f"\nFATAL: Step 4 failed (exit {rc})", flush=True)
        sys.exit(rc)

    # ── Step 5: Final output ───────────────────────────────────────────────────
    rc = run(
        "STEP 5 — Final output & rationales",
        [python, SCRIPTS_DIR / "step5_final_output.py",
         "--output-name", run_dir / "step5_final_output.xlsx"],
        run_dir,
    )
    if rc != 0:
        print(f"\nFATAL: Step 5 failed (exit {rc})", flush=True)
        sys.exit(rc)

    # ── Step 5b: Dashboard ─────────────────────────────────────────────────────
    rc = run(
        "STEP 5b — Dashboard",
        [python, SCRIPTS_DIR / "step5_dashboard.py",
         "--input", run_dir / "step5_final_output.xlsx"],
        run_dir,
    )
    if rc != 0:
        print(f"\nWARNING: Dashboard generation failed (exit {rc}) — pipeline output is still valid", flush=True)

    print(f"\n{'=' * 62}")
    print("  PIPELINE COMPLETE")
    print(f"  Run dir: {run_dir}")
    print(f"{'=' * 62}", flush=True)


if __name__ == "__main__":
    main()
