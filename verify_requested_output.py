from __future__ import annotations

import argparse
import re
from pathlib import Path

from placement_pipeline import verify_job_from_bytes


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
        description="Verify exported company CSV files against source workbook and manifest."
    )
    parser.add_argument("input_xlsx", type=Path, help="Path to original source Excel file")
    parser.add_argument("manifest", type=Path, help="Path to company/count manifest")
    parser.add_argument("output_dir", type=Path, help="Directory containing exported company CSV files")
    parser.add_argument(
        "--exclude-company",
        action="append",
        help="Exclude a company by name; can be used multiple times",
    )
    parser.add_argument(
        "--exclude-companies",
        help="Comma-separated company names to exclude",
    )
    return parser.parse_args()


def load_output_files(output_dir: Path) -> dict[str, bytes]:
    files: dict[str, bytes] = {}
    for path in output_dir.glob("*.csv"):
        files[path.name] = path.read_bytes()
    return files


def main() -> None:
    args = parse_args()
    excluded_companies = parse_excluded_companies(args)

    if not args.input_xlsx.exists():
        print(f"Error: source file not found: {args.input_xlsx}")
        raise SystemExit(1)
    if not args.manifest.exists():
        print(f"Error: manifest file not found: {args.manifest}")
        raise SystemExit(1)
    if not args.output_dir.exists():
        print(f"Error: output folder not found: {args.output_dir}")
        raise SystemExit(1)

    exported_files = load_output_files(args.output_dir)
    if not exported_files:
        print(f"Error: no CSV files found in {args.output_dir}")
        raise SystemExit(1)

    verification = verify_job_from_bytes(
        source_excel_bytes=args.input_xlsx.read_bytes(),
        manifest_text=args.manifest.read_text(encoding="utf-8"),
        exported_files=exported_files,
        excluded_companies=excluded_companies,
    )

    success_count = sum(1 for item in verification.company_logs if item.status == "success")
    warning_count = sum(1 for item in verification.company_logs if item.status == "warning")
    error_count = sum(1 for item in verification.company_logs if item.status == "error")

    print("Verification Summary")
    print(f"Created at (UTC): {verification.created_at_utc}")
    print(f"Companies checked: {verification.total_companies}")
    print(f"Files checked: {verification.checked_files}")
    print(f"Success: {success_count}")
    print(f"Warnings: {warning_count}")
    print(f"Errors: {error_count}")

    print("\nPer-company status")
    for item in verification.company_logs:
        print(
            f"- {item.company}: status={item.status}, requested={item.requested_count}, "
            f"source={item.source_count}, exported={item.exported_count}, reason={item.reason}"
        )

    if verification.warnings:
        print("\nWarnings")
        for warning in verification.warnings:
            print(f"- {warning}")

    if verification.errors:
        print("\nErrors")
        for error in verification.errors:
            print(f"- {error}")
        raise SystemExit(1)

    print("\nAll files verified successfully against source data.")


if __name__ == "__main__":
    main()
