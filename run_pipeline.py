"""Single-command CLI entry point for LeadHarvest .

Examples:
    python run_pipeline.py
    python run_pipeline.py --city Pune
    python run_pipeline.py --city Bengaluru --use-cache
    python run_pipeline.py --city Bengaluru --skip-enrich --no-dns
"""

from __future__ import annotations

import argparse
from collections import Counter
from datetime import datetime

from leadharvest.config import DATA_DIR, DEFAULT_CITY, DOCS_DIR, ensure_dirs
from leadharvest.discover import discover_institutions
from leadharvest.enrich import enrich_records
from leadharvest.export import export_csv, export_dashboard_html, export_excel
from leadharvest.normalize import (
    build_normalized_record,
    compute_completeness,
    deduplicate_records,
)
from leadharvest.score import score_lead
from leadharvest.validate import EmailValidator
from leadharvest.verify import build_verification_log


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="LeadHarvest: Compliant B2B Vending Machine Lead Generation Pipeline (Scenario B)"
    )
    parser.add_argument(
        "--city",
        default=DEFAULT_CITY,
        help=f"Target Indian city (default: {DEFAULT_CITY}). Works with presets or any city via Nominatim.",
    )
    parser.add_argument(
        "--use-cache",
        action="store_true",
        default=True,
        help="Reuse cached OSM seed and fetched HTML pages (default: True).",
    )
    parser.add_argument(
        "--fresh",
        action="store_true",
        help="Ignore local HTTP and OSM caches and re-fetch fresh public data.",
    )
    parser.add_argument(
        "--skip-enrich",
        action="store_true",
        help="Skip live website crawling (uses cached enriched JSON if available).",
    )
    parser.add_argument(
        "--no-dns",
        action="store_true",
        help="Skip DNS MX email validation checks.",
    )
    parser.add_argument(
        "--verify-limit",
        type=int,
        default=25,
        help="Maximum cross-source verification log entries (minimum requirement: 10).",
    )
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    ensure_dirs()
    use_cache = not args.fresh
    date_collected = datetime.now().strftime("%Y-%m-%d")

    print("=" * 68)
    print(f"LeadHarvest | Scenario B (Vending Machines) | City: {args.city}")
    print("=" * 68)

    # 1. Discover public institutions from OpenStreetMap Overpass API
    seed_records = discover_institutions(city=args.city, use_cache=use_cache)

    # 2. Enrich from official institution websites (robots.txt + rate limited)
    enriched_records = enrich_records(
        seed_records,
        city=args.city,
        use_cache=use_cache,
        skip_enrich=args.skip_enrich,
    )

    # 3. Normalize schema & +91 phones, validate email MX, deduplicate, and score
    normalized = [build_normalized_record(raw, date_collected) for raw in enriched_records]
    unique_leads, duplicates_removed = deduplicate_records(normalized)

    validator = EmailValidator(check_dns=not args.no_dns)
    for rec in unique_leads:
        rec["Email Validation"] = validator.validate(rec["Official Email"])
        score_lead(rec)
        pct, flag = compute_completeness(rec)
        rec["Completeness (%)"] = pct
        rec["Data Quality Flag"] = flag

    # Sort highest priority first, then completeness
    unique_leads.sort(
        key=lambda r: (r["Priority Score"], r["Completeness (%)"], r["Institution Name"]),
        reverse=True,
    )

    # 4. Cross-source verification log
    verification_rows = build_verification_log(
        unique_leads,
        output_path=DATA_DIR / "verification_log.csv",
        max_checks=args.verify_limit,
    )

    # 5. Export deliverables: CSV, Excel workbook, interactive HTML dashboard
    export_csv(unique_leads, path=DATA_DIR / "leads.csv")
    export_excel(
        unique_leads,
        verification_rows=verification_rows,
        city=args.city,
        duplicates_removed=duplicates_removed,
        path=DATA_DIR / "leads.xlsx",
    )
    export_dashboard_html(
        unique_leads,
        verification_rows=verification_rows,
        city=args.city,
        duplicates_removed=duplicates_removed,
        output_path=DOCS_DIR / "index.html",
    )

    # 6. Summary report
    seg_counts = Counter(r["Segment"] for r in unique_leads)
    pri_counts = Counter(r["Priority"] for r in unique_leads)
    mx_count = sum(1 for r in unique_leads if "MX Verified" in r["Email Validation"])
    print("\n" + "-" * 68)
    print(f"DONE: {len(unique_leads)} unique leads | {duplicates_removed} duplicates removed")
    print(f"Segments: {dict(seg_counts)}")
    print(f"Priorities: {dict(pri_counts)}")
    print(f"MX-verified emails: {mx_count} | Verification log rows: {len(verification_rows)}")
    print(f"Outputs: data/leads.csv, data/leads.xlsx, data/verification_log.csv, docs/index.html")
    print("-" * 68)


if __name__ == "__main__":
    main()
