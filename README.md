# Crispy Chicken - Data & Dashboard Automation

Repository contains:
- `generate_report.py` : Python script (Polars/pandas) to read cleaned_data.xlsx or a folder of CSV/XLSX and generate consolidated CSV/Excel summaries.
- `extended_reports.py` : creates per-branch CSV/XLSX and consolidated JSON.
- `apps_script/build_dashboard.gs` : Google Apps Script to convert Excel on Drive to a Google Sheets dashboard (paste EXCEL_FILE_ID).
- `github-actions/run-report.yml` : Example GitHub Actions workflow to run `generate_report.py` on schedule.
- `samples/cleaned_data.xlsx` : sample input file (your uploaded file).

## Quick start

1. Clone repo.
2. Put `cleaned_data.xlsx` in `samples/` or provide a path.
3. Create a Python virtual env and install requirements:
   ```bash
   python -m venv venv
   source venv/bin/activate
   pip install polars pandas openpyxl xlsxwriter
   ```
4. Run:
   ```bash
   python generate_report.py samples/cleaned_data.xlsx
   ```
5. Outputs are placed in `./auto_reports/`.

## Google Apps Script
- Open Apps Script in a Google Sheet, paste the content of `apps_script/build_dashboard.gs`.
- Replace `EXCEL_FILE_ID` with the Drive file ID of the uploaded `.xlsx`.
- Enable "Drive API" in Advanced Google Services and Cloud Console as described in comments.
