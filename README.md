# Placement Export And Validation Suite

This workspace now includes a production-grade pipeline for:

1. Exporting only requested company-wise CSV files from the original workbook.
2. Enforcing requested counts with deterministic behavior.
3. Verifying every exported row against the original source data.
4. Showing precise mismatch reasons in both CLI and Streamlit frontend.

## Core files

1. `placement_pipeline.py`: shared backend engine used by both CLI and Streamlit.
2. `export_required_companies.py`: terminal export runner with detailed logs.
3. `verify_requested_output.py`: terminal verification runner with detailed logs.
4. `app.py`: Streamlit frontend for export, verification, and downloadable ZIP outputs.

## Install

```bash
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
```

## Run in terminal

### Export requested company files

```bash
python export_required_companies.py "Placement 2026 Final for Portal.xlsx" "requested_companies_non_dell.tsv" "requested_companies_non_dell_output"
```

Exclude one or more companies when needed:

```bash
python export_required_companies.py "Placement 2026 Final for Portal.xlsx" "requested_companies_non_dell.tsv" "requested_companies_non_dell_output" --exclude-company "Dell" --exclude-companies "Deloitte USI,Amazon"
```

By default, stale CSV files from previous runs are removed from the output folder to keep verification clean. Use `--no-clean-stale` to disable this behavior.

### Verify exported files against original source

```bash
python verify_requested_output.py "Placement 2026 Final for Portal.xlsx" "requested_companies_non_dell.tsv" "requested_companies_non_dell_output"
```

Both commands print an auditable per-company log to terminal including:

1. Requested count.
2. Source count.
3. Exported count.
4. Status (`success`, `warning`, `error`).
5. Exact mismatch reason when validation fails.

## Run Streamlit frontend

```bash
streamlit run app.py
```

The app provides two workflows:

1. Generate CSV Pack:
   Export company files from source + manifest and download a ZIP.
2. Verify Existing CSV Pack:
   Upload source workbook, manifest, and exported ZIP to get detailed verification diagnostics.

In both workflows, you can provide a comma-separated `Exclude companies` input to skip specific companies.

## Streamlit Cloud deployment

1. Push this folder to a GitHub repository.
2. Open Streamlit Community Cloud.
3. Create a new app and set main file path to `app.py`.
4. Keep dependency install from `requirements.txt`.
5. Deploy.

## Validation behavior

1. Any company can be excluded from manifest processing using the exclusion input/flags.
2. Registration numbers are normalized and exported as Excel-safe text.
3. Verification checks both count-level and row-level integrity against source.
4. Mismatch messages include concrete reasons such as:
   missing file, unexpected file, header mismatch, count mismatch, row multiplicity mismatch, or wrong company rows.
