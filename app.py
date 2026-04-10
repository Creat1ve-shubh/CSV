from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path

import pandas as pd
import streamlit as st

from placement_pipeline import (
    export_job_from_bytes,
    extract_csv_files_from_zip,
    logs_as_dicts,
    verify_job_from_bytes,
    zip_export_files,
)


st.set_page_config(
    page_title="Placement Export & Validation",
    page_icon="📊",
    layout="wide",
)

st.markdown(
    """
<style>
@import url('https://fonts.googleapis.com/css2?family=Manrope:wght@400;500;600;700;800&display=swap');

html, body, [class*="css"] {
    font-family: 'Manrope', sans-serif;
}

.block-container {
    padding-top: 1.4rem;
    padding-bottom: 2rem;
}

.main-title {
    background: linear-gradient(120deg, #0f4c5c, #2f6f4e);
    color: #f8fffb;
    border-radius: 16px;
    padding: 1rem 1.25rem;
    margin-bottom: 1rem;
}

.metric-card {
    border: 1px solid #d2e5d8;
    border-radius: 12px;
    padding: 0.6rem 0.9rem;
    background: #f8fcf9;
}

.log-success {
    color: #1f7a3d;
    font-weight: 700;
}

.log-warning {
    color: #9a5c00;
    font-weight: 700;
}

.log-error {
    color: #a61b2b;
    font-weight: 700;
}
</style>
""",
    unsafe_allow_html=True,
)

st.markdown(
    """
<div class="main-title">
    <h2 style="margin:0;">Placement Company Export Console</h2>
    <p style="margin:0.35rem 0 0 0;">Generate company-wise CSVs and verify every exported row against the original source with precise mismatch diagnostics.</p>
</div>
""",
    unsafe_allow_html=True,
)


def parse_excluded_companies_input(raw_value: str) -> list[str]:
    if not raw_value.strip():
        return []

    tokens = re.split(r"[\n,;]+", raw_value)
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


def render_company_log_table(logs: list[dict]) -> None:
    if not logs:
        st.info("No company logs available yet.")
        return

    frame = pd.DataFrame(logs)
    frame = frame[[
        "company",
        "status",
        "requested_count",
        "source_count",
        "exported_count",
        "reason",
        "file_name",
    ]]

    status_map = {
        "success": "SUCCESS",
        "warning": "WARNING",
        "error": "ERROR",
    }
    frame["status"] = frame["status"].map(status_map).fillna(frame["status"])

    st.dataframe(frame, width="stretch", hide_index=True)


export_tab, verify_tab = st.tabs(["Generate CSV Pack", "Verify Existing CSV Pack"])

with export_tab:
    st.subheader("Generate Requested Company Files")

    left, right = st.columns([1, 1])
    with left:
        source_upload = st.file_uploader(
            "Original source Excel (.xlsx)",
            type=["xlsx"],
            key="source_xlsx_export",
            help="Upload the original placement workbook.",
        )
        manifest_upload = st.file_uploader(
            "Requested company/count manifest (.tsv or .txt)",
            type=["tsv", "txt"],
            key="manifest_export",
            help="Each line should contain company name and requested count.",
        )

    with right:
        exclude_companies_text = st.text_input(
            "Exclude companies (comma-separated)",
            value="",
            help="Example: Dell, Deloitte USI",
        )
        strict_shortage = st.checkbox(
            "Fail when source count is below requested",
            value=True,
            help="If enabled, missing source rows are treated as errors and those files are not exported.",
        )
        trim_excess = st.checkbox(
            "Trim source rows to requested count",
            value=True,
            help="If enabled, extra source rows are trimmed to exactly the requested count.",
        )

    run_export = st.button("Run Export", type="primary", width="stretch")

    if run_export:
        if source_upload is None or manifest_upload is None:
            st.error("Upload both the source Excel and manifest file before running export.")
        else:
            excluded_companies = parse_excluded_companies_input(exclude_companies_text)
            with st.spinner("Processing export and building logs..."):
                result = export_job_from_bytes(
                    source_excel_bytes=source_upload.getvalue(),
                    manifest_text=manifest_upload.getvalue().decode("utf-8", errors="replace"),
                    excluded_companies=excluded_companies,
                    strict_shortage=strict_shortage,
                    trim_excess=trim_excess,
                )

            total_logs = len(result.company_logs)
            success_count = sum(1 for item in result.company_logs if item.status == "success")
            warning_count = sum(1 for item in result.company_logs if item.status == "warning")
            error_count = sum(1 for item in result.company_logs if item.status == "error")
            exported_files = len(result.files)

            c1, c2, c3, c4, c5 = st.columns(5)
            c1.metric("Companies", total_logs)
            c2.metric("Exported files", exported_files)
            c3.metric("Success", success_count)
            c4.metric("Warnings", warning_count)
            c5.metric("Errors", error_count)

            if result.errors:
                st.error("Validation errors were found. Review details below before publishing files.")
                st.code("\n".join(result.errors), language="text")

            if result.warnings:
                st.warning("Export completed with warnings.")
                st.code("\n".join(result.warnings), language="text")

            if result.files:
                archive_bytes = zip_export_files(result.files)
                st.download_button(
                    label="Download Generated CSV Pack (ZIP)",
                    data=archive_bytes,
                    file_name="requested_company_exports.zip",
                    mime="application/zip",
                    width="stretch",
                )

            st.markdown("### Company-Level Logs")
            render_company_log_table(logs_as_dicts(result.company_logs))

with verify_tab:
    st.subheader("Verify Existing Company CSV Pack")

    v_left, v_right = st.columns([1, 1])
    with v_left:
        source_upload_verify = st.file_uploader(
            "Original source Excel (.xlsx)",
            type=["xlsx"],
            key="source_xlsx_verify",
        )
        manifest_upload_verify = st.file_uploader(
            "Requested company/count manifest (.tsv or .txt)",
            type=["tsv", "txt"],
            key="manifest_verify",
        )

    with v_right:
        package_upload = st.file_uploader(
            "Exported CSV package (.zip)",
            type=["zip"],
            key="package_verify",
            help="Upload a ZIP containing all exported company CSV files.",
        )
        exclude_companies_verify_text = st.text_input(
            "Exclude companies (comma-separated)",
            value="",
            key="exclude_companies_verify",
            help="Use the same exclusions that were applied during export.",
        )

    run_verify = st.button("Run Verification", type="primary", width="stretch", key="run_verify")

    if run_verify:
        if source_upload_verify is None or manifest_upload_verify is None or package_upload is None:
            st.error("Upload source Excel, manifest, and exported ZIP before verification.")
        else:
            try:
                exported_csv_files = extract_csv_files_from_zip(package_upload.getvalue())
            except zipfile.BadZipFile:
                st.error("Uploaded file is not a valid ZIP archive.")
                exported_csv_files = {}

            if not exported_csv_files:
                st.error("No CSV files were found in the uploaded ZIP package.")
            else:
                excluded_companies_verify = parse_excluded_companies_input(exclude_companies_verify_text)
                with st.spinner("Verifying exported package against source..."):
                    verification = verify_job_from_bytes(
                        source_excel_bytes=source_upload_verify.getvalue(),
                        manifest_text=manifest_upload_verify.getvalue().decode("utf-8", errors="replace"),
                        exported_files=exported_csv_files,
                        excluded_companies=excluded_companies_verify,
                    )

                success_count = sum(1 for item in verification.company_logs if item.status == "success")
                warning_count = sum(1 for item in verification.company_logs if item.status == "warning")
                error_count = sum(1 for item in verification.company_logs if item.status == "error")

                c1, c2, c3, c4, c5 = st.columns(5)
                c1.metric("Companies", verification.total_companies)
                c2.metric("Checked files", verification.checked_files)
                c3.metric("Success", success_count)
                c4.metric("Warnings", warning_count)
                c5.metric("Errors", error_count)

                if verification.errors:
                    st.error("Verification failed. Precise mismatch reasons are listed below.")
                    st.code("\n".join(verification.errors), language="text")
                else:
                    st.success("Verification passed: exported files match source rows and requested counts.")

                if verification.warnings:
                    st.warning("Verification produced warnings.")
                    st.code("\n".join(verification.warnings), language="text")

                st.markdown("### Company-Level Logs")
                render_company_log_table(logs_as_dicts(verification.company_logs))

st.markdown("---")
st.markdown(
    """
<div style="text-align: center; font-size: 0.95rem; color: #35515a; padding-bottom: 0.5rem;">
    Built &amp; maintained by
    <a href="https://github.com/Creat1ve-shubh" target="_blank" style="color: #0f4c5c; font-weight: 700; text-decoration: none;">
        Shubh Shrivastava
    </a>
    · CSE IoT 2023-27
</div>
""",
    unsafe_allow_html=True,
)
