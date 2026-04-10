from __future__ import annotations

import csv
import difflib
import io
import re
import zipfile
from collections import Counter, defaultdict
from dataclasses import asdict, dataclass
from datetime import datetime, timezone
from pathlib import Path
from typing import DefaultDict, Dict, Iterable, List, Mapping, Sequence

from openpyxl import load_workbook

COMPANY_HEADER_ALIASES = [
    "Company 1",
    "Company Name",
    "Company",
    "Employer",
]

REGISTRATION_HEADER_ALIASES = [
    "Registration No",
    "Registration No.",
    "Registration Number",
    "Reg No",
    "Reg No.",
]


@dataclass
class CompanyLog:
    company: str
    requested_count: int
    source_count: int
    exported_count: int
    status: str
    reason: str
    file_name: str


@dataclass
class ExportResult:
    created_at_utc: str
    headers: List[str]
    files: Dict[str, bytes]
    company_logs: List[CompanyLog]
    errors: List[str]
    warnings: List[str]


@dataclass
class VerificationResult:
    created_at_utc: str
    total_companies: int
    checked_files: int
    errors: List[str]
    warnings: List[str]
    company_logs: List[CompanyLog]


def utc_now_iso() -> str:
    return datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")


def normalize_key(value: str) -> str:
    return re.sub(r"[^a-z0-9]+", "", value.lower())


def merge_excluded_companies(
    excluded_companies: Iterable[str] | None,
    exclude_dell: bool | None,
) -> List[str]:
    merged: List[str] = []
    seen: set[str] = set()

    for name in excluded_companies or []:
        cleaned = name.strip()
        if not cleaned:
            continue
        key = normalize_key(cleaned)
        if key and key not in seen:
            seen.add(key)
            merged.append(cleaned)

    if exclude_dell:
        dell_key = normalize_key("Dell")
        if dell_key not in seen:
            merged.append("Dell")

    return merged


def safe_filename(name: str) -> str:
    cleaned = re.sub(r'[\\/:*?"<>|]+', "_", name).strip()
    cleaned = re.sub(r"\s+", " ", cleaned)
    return cleaned or "Unknown_Company"


def stringify_cell(value: object) -> str:
    if value is None:
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, int):
        return str(value)
    if isinstance(value, float):
        if value.is_integer():
            return str(int(value))
        return format(value, "f").rstrip("0").rstrip(".")
    return str(value).strip()


def parse_manifest_text(
    manifest_text: str,
    excluded_companies: Iterable[str] | None = None,
    exclude_dell: bool | None = None,
) -> Dict[str, int]:
    expected: Dict[str, int] = {}
    merged_exclusions = merge_excluded_companies(excluded_companies, exclude_dell)
    excluded_keys = {normalize_key(name) for name in merged_exclusions if name.strip()}

    for line_no, raw in enumerate(manifest_text.splitlines(), start=1):
        line = raw.strip()
        if not line:
            continue

        parts = line.rsplit("\t", 1)
        if len(parts) != 2:
            # Fallback for whitespace-separated company count lines.
            match = re.match(r"^(.*\S)\s+(\d+)$", line)
            if match is None:
                raise ValueError(f"Invalid manifest format on line {line_no}: {raw}")
            company = match.group(1).strip()
            count_text = match.group(2)
        else:
            company = parts[0].strip()
            count_text = parts[1].strip()

        if not company:
            raise ValueError(f"Missing company name on line {line_no}")
        if not count_text.isdigit():
            raise ValueError(f"Invalid count on line {line_no}: {count_text}")

        if normalize_key(company) in excluded_keys:
            continue

        expected[company] = int(count_text)

    if not expected:
        raise ValueError("Manifest is empty after filtering")

    return expected


def find_column_index(headers: Sequence[str], aliases: Sequence[str], label: str) -> int:
    lookup = {header.strip().lower(): idx for idx, header in enumerate(headers)}
    for alias in aliases:
        key = alias.strip().lower()
        if key in lookup:
            return lookup[key]
    expected = ", ".join(aliases)
    raise KeyError(f"Could not find {label} column. Expected one of: {expected}")


def find_registration_columns(headers: Sequence[str]) -> List[int]:
    alias_set = {alias.strip().lower() for alias in REGISTRATION_HEADER_ALIASES}
    return [
        idx
        for idx, header in enumerate(headers)
        if header.strip().lower() in alias_set
    ]


def normalize_registration(value: str) -> str:
    text = value.strip()
    if not text:
        return ""

    formula = re.fullmatch(r'="(.*)"', text)
    if formula:
        text = formula.group(1).replace('""', '"').strip()

    if re.fullmatch(r"\d+\.0+", text):
        return text.split(".", 1)[0]

    if re.search(r"[eE]", text):
        try:
            as_float = float(text)
            if as_float.is_integer():
                return str(int(as_float))
        except ValueError:
            return text

    return text


def excel_safe_text(value: str) -> str:
    text = value.strip()
    if not text:
        return ""
    escaped = text.replace('"', '""')
    return f'="{escaped}"'


def normalize_row_values(
    row_values: Sequence[str],
    width: int,
    registration_indices: Sequence[int],
    for_export: bool,
) -> List[str]:
    expanded = list(row_values[:width]) + [""] * max(0, width - len(row_values))
    expanded = [cell.strip() for cell in expanded]

    for index in registration_indices:
        normalized = normalize_registration(expanded[index])
        expanded[index] = excel_safe_text(normalized) if for_export else normalized

    return expanded


def load_excel_from_bytes(file_bytes: bytes) -> tuple[List[str], List[List[str]]]:
    wb = load_workbook(filename=io.BytesIO(file_bytes), read_only=True, data_only=True)
    ws = wb.worksheets[0]

    rows_iter = ws.iter_rows(values_only=True)
    try:
        header_raw = next(rows_iter)
    except StopIteration as exc:
        wb.close()
        raise ValueError("Input workbook is empty") from exc

    headers = [stringify_cell(cell) for cell in header_raw]
    rows: List[List[str]] = []
    for row in rows_iter:
        rows.append([stringify_cell(cell) for cell in row])

    wb.close()
    return headers, rows


def load_excel_from_path(input_xlsx: Path) -> tuple[List[str], List[List[str]]]:
    return load_excel_from_bytes(input_xlsx.read_bytes())


def build_source_groups(
    headers: Sequence[str],
    rows: Sequence[Sequence[str]],
) -> tuple[int, List[int], Dict[str, List[List[str]]], Dict[str, str], Dict[str, Counter[tuple[str, ...]]]]:
    company_index = find_column_index(headers, COMPANY_HEADER_ALIASES, "company")
    registration_indices = find_registration_columns(headers)

    grouped_for_export: DefaultDict[str, List[List[str]]] = defaultdict(list)
    canonical_name_to_original: Dict[str, str] = {}
    grouped_for_compare: DefaultDict[str, Counter[tuple[str, ...]]] = defaultdict(Counter)

    for raw_row in rows:
        compare_row = normalize_row_values(raw_row, len(headers), registration_indices, for_export=False)
        company_name = compare_row[company_index]
        if not company_name:
            continue

        company_key = normalize_key(company_name)
        canonical_name_to_original.setdefault(company_key, company_name)

        export_row = compare_row.copy()
        for reg_index in registration_indices:
            export_row[reg_index] = excel_safe_text(compare_row[reg_index])

        grouped_for_export[company_key].append(export_row)
        grouped_for_compare[company_key][tuple(compare_row)] += 1

    return (
        company_index,
        registration_indices,
        dict(grouped_for_export),
        canonical_name_to_original,
        dict(grouped_for_compare),
    )


def find_similar_companies(target: str, available_keys: Iterable[str], key_to_name: Mapping[str, str]) -> str:
    matches = difflib.get_close_matches(normalize_key(target), list(available_keys), n=3, cutoff=0.55)
    if not matches:
        return ""
    resolved = [key_to_name.get(match, match) for match in matches]
    return ", ".join(resolved)


def csv_bytes_from_rows(headers: Sequence[str], rows: Sequence[Sequence[str]]) -> bytes:
    stream = io.StringIO(newline="")
    writer = csv.writer(stream)
    writer.writerow(headers)
    writer.writerows(rows)
    return stream.getvalue().encode("utf-8")


def export_companies(
    headers: Sequence[str],
    grouped_rows: Mapping[str, List[List[str]]],
    key_to_source_name: Mapping[str, str],
    manifest_counts: Mapping[str, int],
    strict_shortage: bool = True,
    trim_excess: bool = True,
) -> ExportResult:
    files: Dict[str, bytes] = {}
    logs: List[CompanyLog] = []
    errors: List[str] = []
    warnings: List[str] = []

    for company, requested_count in manifest_counts.items():
        key = normalize_key(company)
        source_rows = grouped_rows.get(key, [])
        source_count = len(source_rows)
        file_name = f"{safe_filename(company)}.csv"

        if source_count == 0:
            similar = find_similar_companies(company, grouped_rows.keys(), key_to_source_name)
            reason = "Company not found in source"
            if similar:
                reason = f"{reason}. Closest matches: {similar}"
            errors.append(f"{company}: {reason}")
            logs.append(
                CompanyLog(
                    company=company,
                    requested_count=requested_count,
                    source_count=source_count,
                    exported_count=0,
                    status="error",
                    reason=reason,
                    file_name=file_name,
                )
            )
            continue

        if source_count < requested_count:
            reason = f"Source has fewer rows than requested ({source_count} < {requested_count})"
            if strict_shortage:
                errors.append(f"{company}: {reason}")
                logs.append(
                    CompanyLog(
                        company=company,
                        requested_count=requested_count,
                        source_count=source_count,
                        exported_count=0,
                        status="error",
                        reason=reason,
                        file_name=file_name,
                    )
                )
                continue

            selected_rows = source_rows
            warnings.append(f"{company}: exported available rows only ({source_count})")
            logs.append(
                CompanyLog(
                    company=company,
                    requested_count=requested_count,
                    source_count=source_count,
                    exported_count=source_count,
                    status="warning",
                    reason=reason,
                    file_name=file_name,
                )
            )
            files[file_name] = csv_bytes_from_rows(headers, selected_rows)
            continue

        selected_rows = source_rows
        reason = "Exact match"
        status = "success"

        if source_count > requested_count:
            if trim_excess:
                selected_rows = source_rows[:requested_count]
                trimmed = source_count - requested_count
                reason = f"Source has {trimmed} extra row(s); exported first {requested_count} rows"
                status = "warning"
                warnings.append(f"{company}: trimmed {trimmed} extra row(s)")
            else:
                reason = f"Source has extra rows ({source_count} > {requested_count}); exported all"
                status = "warning"
                warnings.append(f"{company}: exported all {source_count} rows")

        files[file_name] = csv_bytes_from_rows(headers, selected_rows)
        logs.append(
            CompanyLog(
                company=company,
                requested_count=requested_count,
                source_count=source_count,
                exported_count=len(selected_rows),
                status=status,
                reason=reason,
                file_name=file_name,
            )
        )

    return ExportResult(
        created_at_utc=utc_now_iso(),
        headers=list(headers),
        files=files,
        company_logs=logs,
        errors=errors,
        warnings=warnings,
    )


def write_export_files(result: ExportResult, output_dir: Path) -> int:
    output_dir.mkdir(parents=True, exist_ok=True)
    written = 0
    for file_name, content in result.files.items():
        (output_dir / file_name).write_bytes(content)
        written += 1
    return written


def read_csv_bytes(file_bytes: bytes) -> tuple[List[str], List[List[str]]]:
    text = file_bytes.decode("utf-8-sig")
    stream = io.StringIO(text)
    reader = csv.reader(stream)
    rows = list(reader)
    if not rows:
        raise ValueError("CSV file is empty")
    headers = [cell.strip() for cell in rows[0]]
    body = [list(row) for row in rows[1:]]
    return headers, body


def extract_csv_files_from_zip(zip_bytes: bytes) -> Dict[str, bytes]:
    files: Dict[str, bytes] = {}
    with zipfile.ZipFile(io.BytesIO(zip_bytes)) as archive:
        for info in archive.infolist():
            if info.is_dir():
                continue
            name = Path(info.filename).name
            if not name.lower().endswith(".csv"):
                continue
            files[name] = archive.read(info)
    return files


def zip_export_files(files: Mapping[str, bytes]) -> bytes:
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, mode="w", compression=zipfile.ZIP_DEFLATED) as archive:
        for name, content in files.items():
            archive.writestr(name, content)
    return buffer.getvalue()


def verify_exported_files(
    source_headers: Sequence[str],
    source_company_index: int,
    registration_indices: Sequence[int],
    source_grouped_compare: Mapping[str, Counter[tuple[str, ...]]],
    manifest_counts: Mapping[str, int],
    exported_files: Mapping[str, bytes],
) -> VerificationResult:
    errors: List[str] = []
    warnings: List[str] = []
    logs: List[CompanyLog] = []

    expected_names = {f"{safe_filename(company)}.csv" for company in manifest_counts}
    actual_names = set(exported_files.keys())

    for missing_name in sorted(expected_names - actual_names):
        errors.append(f"Missing output file: {missing_name}")

    for extra_name in sorted(actual_names - expected_names):
        errors.append(f"Unexpected output file: {extra_name}")

    checked_files = 0

    for company, requested_count in manifest_counts.items():
        file_name = f"{safe_filename(company)}.csv"
        if file_name not in exported_files:
            logs.append(
                CompanyLog(
                    company=company,
                    requested_count=requested_count,
                    source_count=0,
                    exported_count=0,
                    status="error",
                    reason="Output file is missing",
                    file_name=file_name,
                )
            )
            continue

        checked_files += 1
        output_headers, output_rows = read_csv_bytes(exported_files[file_name])

        if [header.strip() for header in output_headers] != [header.strip() for header in source_headers]:
            reason = "Header mismatch with source"
            errors.append(f"{company}: {reason}")
            logs.append(
                CompanyLog(
                    company=company,
                    requested_count=requested_count,
                    source_count=0,
                    exported_count=len(output_rows),
                    status="error",
                    reason=reason,
                    file_name=file_name,
                )
            )
            continue

        normalized_output_rows = [
            normalize_row_values(row, len(source_headers), registration_indices, for_export=False)
            for row in output_rows
        ]

        output_counter: Counter[tuple[str, ...]] = Counter(tuple(row) for row in normalized_output_rows)
        output_count = sum(output_counter.values())

        source_key = normalize_key(company)
        source_counter = source_grouped_compare.get(source_key, Counter())
        source_count = sum(source_counter.values())

        company_reason = "Verified"
        company_status = "success"

        if output_count != requested_count:
            company_status = "error"
            company_reason = f"Count mismatch ({output_count} != {requested_count})"
            errors.append(f"{company}: {company_reason}")

        # Validate rows exist in source with sufficient multiplicity.
        for row_tuple, seen in output_counter.items():
            available = source_counter.get(row_tuple, 0)
            if seen > available:
                registration_preview = row_tuple[0] if row_tuple else ""
                detail = (
                    "Row not matched in source with required multiplicity "
                    f"(registration preview: {registration_preview})"
                )
                errors.append(f"{company}: {detail}")
                company_status = "error"
                company_reason = detail
                break

        # Validate company column within each row.
        for row_tuple in output_counter:
            row_company = row_tuple[source_company_index] if source_company_index < len(row_tuple) else ""
            if normalize_key(row_company) != source_key:
                detail = f"Row company mismatch: found '{row_company}'"
                errors.append(f"{company}: {detail}")
                company_status = "error"
                company_reason = detail
                break

        if company_status == "success" and source_count > requested_count:
            company_status = "warning"
            company_reason = f"Source has extra rows ({source_count}); output limited to requested count ({requested_count})"
            warnings.append(f"{company}: {company_reason}")

        logs.append(
            CompanyLog(
                company=company,
                requested_count=requested_count,
                source_count=source_count,
                exported_count=output_count,
                status=company_status,
                reason=company_reason,
                file_name=file_name,
            )
        )

    return VerificationResult(
        created_at_utc=utc_now_iso(),
        total_companies=len(manifest_counts),
        checked_files=checked_files,
        errors=errors,
        warnings=warnings,
        company_logs=logs,
    )


def export_job_from_bytes(
    source_excel_bytes: bytes,
    manifest_text: str,
    excluded_companies: Iterable[str] | None = None,
    exclude_dell: bool | None = None,
    strict_shortage: bool = True,
    trim_excess: bool = True,
) -> ExportResult:
    merged_exclusions = merge_excluded_companies(excluded_companies, exclude_dell)
    manifest_counts = parse_manifest_text(
        manifest_text,
        excluded_companies=merged_exclusions,
    )
    headers, rows = load_excel_from_bytes(source_excel_bytes)
    _, _, grouped_export_rows, key_to_name, _ = build_source_groups(headers, rows)
    return export_companies(
        headers=headers,
        grouped_rows=grouped_export_rows,
        key_to_source_name=key_to_name,
        manifest_counts=manifest_counts,
        strict_shortage=strict_shortage,
        trim_excess=trim_excess,
    )


def verify_job_from_bytes(
    source_excel_bytes: bytes,
    manifest_text: str,
    exported_files: Mapping[str, bytes],
    excluded_companies: Iterable[str] | None = None,
    exclude_dell: bool | None = None,
) -> VerificationResult:
    merged_exclusions = merge_excluded_companies(excluded_companies, exclude_dell)
    manifest_counts = parse_manifest_text(
        manifest_text,
        excluded_companies=merged_exclusions,
    )
    headers, rows = load_excel_from_bytes(source_excel_bytes)
    company_index, registration_indices, _, _, grouped_compare = build_source_groups(headers, rows)
    return verify_exported_files(
        source_headers=headers,
        source_company_index=company_index,
        registration_indices=registration_indices,
        source_grouped_compare=grouped_compare,
        manifest_counts=manifest_counts,
        exported_files=exported_files,
    )


def logs_as_dicts(logs: Sequence[CompanyLog]) -> List[dict]:
    return [asdict(log) for log in logs]
