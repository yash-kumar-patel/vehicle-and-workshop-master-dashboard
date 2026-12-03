<<<<<<< HEAD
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
=======
# Vehicle and Workshop Master Dashboard

A Streamlit dashboard for analyzing vehicle sales/stock and workshop spare-parts stock with switchable pages.

## Features
- Switch between **Vehicle Sales / Stock** and **Workshop Stock** from the sidebar.
- Upload replacement Excel workbooks (`.xlsx` or `.xls`) for either page.
- KPIs, interactive Plotly charts, filters, and searchable data tables.
- Download filtered records as CSV or Excel.
- Generate a printable PDF containing all rows that match the current filters.

## Run locally

Python 3.10–3.12 is recommended.

```bash
python -m venv .venv
source .venv/bin/activate     # macOS/Linux
# .venv\Scripts\activate    # Windows

python -m pip install -r requirements.txt
streamlit run app.py
```

Open the local URL printed by Streamlit (usually http://localhost:8501).

## Deploy with Streamlit Community Cloud
1. Visit https://share.streamlit.io/
2. Connect your GitHub account.
3. Select this repository and the `main` branch.
4. Set the main file path to `app.py`.
5. Deploy.

## Excel files and privacy
The app can load workbook files included in its `data/` folder by default, and the sidebar uploader lets you provide updated workbooks. Do not commit confidential customer or business data to a public repository. The app supports `.xls` through `xlrd`; saving workbooks as `.xlsx` is recommended.
>>>>>>> f01a83d7044eb9dec21efeac27a1d7d14be1134e
