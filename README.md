# Workshop Service & Revenue Dashboard

A Streamlit dashboard for workshop invoice analysis. It provides date and category filters, performance metrics, interactive charts, a print-ready PDF report, and CSV export.

## Run locally

```bash
python -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
streamlit run app.py
```

Upload a workshop `.xls` or `.xlsx` file from the sidebar. The workbook must include an `Inv Date` column. The source workbook is intentionally excluded from Git because it may contain client and invoice data.

## Reports

Choose **Generate print-ready PDF**, then **Download print-ready PDF**. The report contains the filtered analysis and a paginated appendix with all filtered source fields. Use **Download all filtered data as CSV** for spreadsheet analysis.

Estimated invoice value is calculated as `Total-I + Total-II` when both columns exist. Confirm this definition against the workshop's accounting policy before using the estimate for official reporting.
