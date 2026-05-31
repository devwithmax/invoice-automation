"""
AI Invoice Automation — entry point.

Usage:
    python main.py --input ./sample_invoices --output ./output
    python main.py --input ./invoices --output ./results
"""

import argparse
import logging
import os
import sys
from datetime import datetime
from pathlib import Path

import anthropic

from extractor import process_file
from exporter import export_to_excel

SUPPORTED = {".txt", ".pdf"}


# ── Logging setup ─────────────────────────────────────────────────────────────

def setup_logger(output_dir: Path) -> logging.Logger:
    output_dir.mkdir(parents=True, exist_ok=True)
    log_path = output_dir / "log.txt"

    logger = logging.getLogger("invoice")
    logger.setLevel(logging.DEBUG)

    fmt = logging.Formatter("%(asctime)s [%(levelname)s] %(message)s", "%Y-%m-%d %H:%M:%S")

    # File handler
    fh = logging.FileHandler(log_path, encoding="utf-8")
    fh.setFormatter(fmt)
    logger.addHandler(fh)

    # Console handler
    ch = logging.StreamHandler(sys.stdout)
    ch.setFormatter(fmt)
    logger.addHandler(ch)

    return logger


# ── Core pipeline ─────────────────────────────────────────────────────────────

def run(input_dir: Path, output_dir: Path, api_key: str) -> None:
    logger = setup_logger(output_dir)
    logger.info("=" * 60)
    logger.info("Invoice Automation — powered by Claude AI")
    logger.info(f"Input : {input_dir.resolve()}")
    logger.info(f"Output: {output_dir.resolve()}")
    logger.info("=" * 60)

    # Collect files
    files = [
        f for f in sorted(input_dir.iterdir())
        if f.is_file() and f.suffix.lower() in SUPPORTED
    ]

    if not files:
        logger.warning(f"No supported files found in {input_dir} (supported: {SUPPORTED})")
        return

    logger.info(f"Found {len(files)} invoice file(s) to process.")

    client  = anthropic.Anthropic(api_key=api_key)
    results = []
    ok_count   = 0
    warn_count = 0
    fail_count = 0

    for path in files:
        logger.info(f"Processing: {path.name}")
        try:
            result = process_file(path, client)
            results.append(result)

            if result["status"] == "OK":
                ok_count += 1
                logger.info(f"  OK — invoice #{result['extracted'].get('invoice_number', '?')} "
                             f"total {result['extracted'].get('currency', '')} "
                             f"{result['extracted'].get('total_amount', '?')}")
            else:
                warn_count += 1
                logger.warning(f"  WARNING — {' | '.join(result['warnings'])}")

        except Exception as e:
            fail_count += 1
            logger.error(f"  FAILED — {e}")
            results.append({
                "file":    path.name,
                "status":  "ERROR",
                "warnings": [str(e)],
                "extracted": {},
            })

    # Export to Excel
    if results:
        try:
            xlsx_path = export_to_excel(results, output_dir)
            logger.info(f"Excel report saved: {xlsx_path}")
        except Exception as e:
            logger.error(f"Excel export failed: {e}")

    # Summary
    logger.info("=" * 60)
    logger.info(f"Done. OK: {ok_count}  Warnings: {warn_count}  Errors: {fail_count}")
    logger.info("=" * 60)


# ── CLI ───────────────────────────────────────────────────────────────────────

def main() -> None:
    parser = argparse.ArgumentParser(
        description="AI-powered invoice processor — extracts data and exports to Excel",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=__doc__,
    )
    parser.add_argument("--input",  default="./sample_invoices", help="Folder with invoice files")
    parser.add_argument("--output", default="./output",          help="Folder for Excel + log output")
    args = parser.parse_args()

    api_key = os.environ.get("ANTHROPIC_API_KEY", "")
    if not api_key:
        print("ERROR: ANTHROPIC_API_KEY environment variable not set.")
        print("  PowerShell: $env:ANTHROPIC_API_KEY = 'sk-ant-...'")
        print("  Linux/macOS: export ANTHROPIC_API_KEY=sk-ant-...")
        sys.exit(1)

    run(
        input_dir  = Path(args.input),
        output_dir = Path(args.output),
        api_key    = api_key,
    )


if __name__ == "__main__":
    main()
