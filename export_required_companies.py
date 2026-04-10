from __future__ import annotations

import argparse
import re
from pathlib import Path

from placement_pipeline import export_job_from_bytes, write_export_files


def parse_excluded_companies(args: argparse.Namespace) -> list[str]:
    raw_values: list[str] = []

    raw_values.extend(args.exclude_company or [])
    if args.exclude_companies:
        raw_values.append(args.exclude_companies)

    tokens: list[str] = []
    for value in raw_values:
        tokens.extend(re.split(r"[\n,;]+", value))

    deduped: list[str] = []
    seen: set[str] = set()
    for token in tokens:
        cleaned = token.strip()
        if not cleaned:
            continue
        key = cleaned.lower()
        if key in seen:
            continue
        seen.add(key)
        deduped.append(cleaned)

    return deduped


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Export requested company CSV files with detailed validation logs."
    )
    parser.add_argument("input_xlsx", type=Path, help="Path to the original Excel source file")
    parser.add_argument("manifest", type=Path, help="Path to company/count manifest (TSV or text)")
    parser.add_argument("output_dir", type=Path, help="Output directory for exported CSV files")
    parser.add_argument(
        "--exclude-company",
        action="append",
        help="Exclude a company by name; can be used multiple times",
    )
    parser.add_argument(
        "--exclude-companies",
        help="Comma-separated company names to exclude",
    )
    parser.add_argument(
        "--allow-shortage",
        action="store_true",
        help="Allow export even when source has fewer rows than requested",
    )
    parser.add_argument(
        "--no-trim",
        action="store_true",
        help="Do not trim extra source rows to requested count",
    )
    parser.add_argument(
        "--no-clean-stale",
        action="store_true",
        help="Do not remove stale CSV files already present in output directory",
    )
    return parser.parse_args()


def remove_stale_csv_files(output_dir: Path, expected_names: set[str]) -> int:
    if not output_dir.exists():
        return 0

    removed = 0
    for path in output_dir.glob("*.csv"):
        if path.name not in expected_names:
            path.unlink(missing_ok=True)
            removed += 1
    return removed


def main() -> None:
    args = parse_args()
    excluded_companies = parse_excluded_companies(args)

    if not args.input_xlsx.exists():
        print(f"Error: input file not found: {args.input_xlsx}")
        raise SystemExit(1)
    if not args.manifest.exists():
        print(f"Error: manifest file not found: {args.manifest}")
        raise SystemExit(1)

    result = export_job_from_bytes(
        source_excel_bytes=args.input_xlsx.read_bytes(),
        manifest_text=args.manifest.read_text(encoding="utf-8"),
        excluded_companies=excluded_companies,
        strict_shortage=not args.allow_shortage,
        trim_excess=not args.no_trim,
    )

    print("Export Summary")
    print(f"Created at (UTC): {result.created_at_utc}")
    print(f"Companies processed: {len(result.company_logs)}")
    print(f"Files prepared: {len(result.files)}")
    print(f"Warnings: {len(result.warnings)}")
    print(f"Errors: {len(result.errors)}")

    print("\nPer-company status")
    for item in result.company_logs:
        print(
            f"- {item.company}: status={item.status}, requested={item.requested_count}, "
            f"source={item.source_count}, exported={item.exported_count}, reason={item.reason}"
        )

    if result.warnings:
        print("\nWarnings")
        for warning in result.warnings:
            print(f"- {warning}")

    if result.errors:
        print("\nErrors")
        for error in result.errors:
            print(f"- {error}")
        print("\nNo files were written because validation errors were found.")
        raise SystemExit(1)

    stale_removed = 0
    if not args.no_clean_stale:
        stale_removed = remove_stale_csv_files(args.output_dir, set(result.files.keys()))

    written = write_export_files(result, args.output_dir)
    if stale_removed:
        print(f"Removed {stale_removed} stale CSV file(s) from {args.output_dir}")
    print(f"\nSuccessfully wrote {written} CSV file(s) to {args.output_dir}")


if __name__ == "__main__":
    main()
