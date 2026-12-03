# Vehicle & Workshop Inventory Dashboard

A Streamlit dashboard with separate pages for sales vehicle stock, workshop parts stock, and workshop service invoices. The two stock pages load the supplied workbooks by default and can be replaced with new `.xls` or `.xlsx` uploads.

## Run locally

```bash
python -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
streamlit run app.py
```

Use **Choose a dashboard** in the sidebar to switch between the three views. Each stock page has its own uploader and filters. The service and revenue page keeps its existing invoice-date analysis and accepts its own workbook upload.

## Stock reports

Each stock page shows inventory metrics, charts, searchable and filterable records, and a CSV download. Select **Generate print-ready PDF** to create a PDF with a dashboard summary and a paginated appendix containing every filtered row and source field. The appendix is split across pages for wide workbooks.

Vehicle stock analysis uses the workbook's `DAYS` value for the stock-age profile and 90+ day count. Workshop stock estimates value as `TOTALSTOCK × MRP_RATE`; negative quantities remain in that estimate and are counted separately. Review these source definitions before using estimates for official financial reporting.

The service dashboard estimates invoice value as `Total-I + Total-II` when both columns exist. Confirm that calculation against the workshop's accounting policy before using it for official reporting.
