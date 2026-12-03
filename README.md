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
