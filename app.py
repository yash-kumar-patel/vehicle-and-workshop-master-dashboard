from pathlib import Path
from datetime import date
from io import BytesIO
import html
import hashlib

import pandas as pd
import plotly.express as px
import streamlit as st
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.utils import simpleSplit
from reportlab.pdfgen import canvas

st.set_page_config(page_title="Workshop | Client Report", page_icon="🔧", layout="wide")
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=DM+Sans:wght@400;500;600;700&family=Manrope:wght@400;500;600;700;800&display=swap');
:root { --ink:#172a3a; --muted:#6b7f8e; --teal:#087e8b; }
html, body, [class*="css"] { font-family:'DM Sans',sans-serif; }
.stApp { background:radial-gradient(ellipse at 15% 0%,#e8f5f1 0,transparent 34%),#f5f8f7; color:var(--ink); }
header[data-testid="stHeader"] { background:transparent; }
section[data-testid="stSidebar"] { background:#102b3a; }
section[data-testid="stSidebar"] * { color:#edf6f5 !important; }
.block-container { padding-top:2rem; padding-bottom:3rem; max-width:1500px; }
h1,h2,h3 { font-family:'Manrope',sans-serif !important; color:var(--ink); letter-spacing:-.035em; }
.hero { padding:28px 32px; border-radius:24px; color:white; background:linear-gradient(118deg,#12394b,#087e8b 58%,#55b69a); box-shadow:0 16px 40px #163c4b22; margin-bottom:22px; animation:rise .65s ease both; }
.hero h1 { color:white; margin:5px 0 4px; font-size:2.15rem; }
.hero p { color:#def4ef; margin:0; }
.eyebrow { text-transform:uppercase; font-size:.72rem; letter-spacing:.16em; font-weight:700; opacity:.8; }
.report-tag { float:right; border:1px solid #ffffff55; border-radius:99px; padding:7px 12px; font-size:.78rem; }
[data-testid="stMetric"] { background:white; padding:17px 20px; border:1px solid #e4ece9; border-radius:18px; box-shadow:0 7px 22px #183b4b0b; animation:rise .55s ease both; }
[data-testid="stMetricLabel"] { color:#667c89; }
[data-testid="stMetricValue"] { font-family:'Manrope',sans-serif; color:#133f4a; font-size:1.35rem !important; white-space:nowrap; }
div[data-testid="stPlotlyChart"] { background:white; border:1px solid #e4ece9; border-radius:18px; padding:10px; box-shadow:0 7px 22px #183b4b0b; }
.section-note { color:var(--muted); margin-top:-8px; margin-bottom:14px; }
.insight { background:#e5f4ef; border-left:4px solid #13a388; padding:13px 17px; border-radius:0 12px 12px 0; color:#244e50; margin:.5rem 0 1rem; }
.print-hint { background:#fff; border:1px solid #e2ece8; border-radius:14px; padding:12px 16px; color:#526b76; }
main [data-testid="stTextInput"] input, main [data-baseweb="input"] input { background:#fff !important; color:#172a3a !important; border-color:#cbd9d5 !important; }
main [data-testid="stTextInput"] input::placeholder { color:#70838e !important; opacity:1; }
main [data-testid="stDownloadButton"] button { background:#087e8b !important; color:#fff !important; border:0 !important; }
main [data-testid="stDataFrame"] { background:#fff !important; color:#172a3a !important; }
section[data-testid="stSidebar"] [data-testid="stFileUploader"] * { color:#172a3a !important; }
section[data-testid="stSidebar"] [data-testid="stFileUploader"] section { background:#fff !important; }
section[data-testid="stSidebar"] [data-testid="stDateInput"] * { color:#172a3a !important; }
section[data-testid="stSidebar"] [data-testid="stDateInput"] label,section[data-testid="stSidebar"] [data-testid="stDateInput"] label * { color:#edf6f5 !important; }
section[data-testid="stSidebar"] [data-testid="stDateInput"] input,section[data-testid="stSidebar"] [data-testid="stDateInput"] [role="group"] { background:#fff !important; color:#172a3a !important; border-color:#cbd9d5 !important; }
section[data-testid="stSidebar"] [data-baseweb="select"] > div { background:#fff !important; }
section[data-testid="stSidebar"] [data-baseweb="select"] * { color:#172a3a !important; }
@keyframes rise { from { opacity:0; transform:translateY(12px); } to { opacity:1; transform:translateY(0); } }
@media print {
 @page { size:landscape; margin:12mm; }
 html,body,.stApp,[data-testid="stAppViewContainer"] { background:#fff !important; color:#172a3a !important; }
 section[data-testid="stSidebar"],header[data-testid="stHeader"],footer,[data-testid="stToolbar"],[data-testid="stStatusWidget"],.no-print,button,input,select,[data-testid="stFileUploader"],[data-testid="stDownloadButton"],[data-testid="stExpander"] { display:none !important; }
 .block-container { max-width:none !important; padding:0 !important; }
 .hero { box-shadow:none; -webkit-print-color-adjust:exact; print-color-adjust:exact; }
 [data-testid="stMetric"],div[data-testid="stPlotlyChart"] { box-shadow:none; break-inside:avoid; }
 [data-testid="stDataFrame"] { display:none !important; }
 .print-table-wrap { display:block !important; }
 .print-table { width:100%; border-collapse:collapse; font-size:7px; }
 .print-table th { background:#e5f2ef !important; -webkit-print-color-adjust:exact; print-color-adjust:exact; }
 .print-table th,.print-table td { border:1px solid #cbd8d5; padding:3px 4px; text-align:left; }
 .print-table tr { break-inside:avoid; }
 .report-section { break-before:page; }
 .plotly .modebar { display:none !important; }
}
@media screen { .print-table-wrap { display:none; } }
</style>
""", unsafe_allow_html=True)

@st.cache_data
def load_excel(file):
    return pd.read_excel(file)

uploaded_file = st.sidebar.file_uploader("Upload workshop Excel file (.xls / .xlsx)", type=["xls", "xlsx"])
default_path = Path(__file__).parent / "WROKSHOP DATA.xls"
try:
    if uploaded_file is not None:
        raw = load_excel(uploaded_file)
        source_name = uploaded_file.name
    elif default_path.exists():
        raw = load_excel(default_path)
        source_name = default_path.name
    else:
        st.info("Upload your workshop Excel file from the sidebar to start.")
        st.stop()
except Exception as e:
    st.error(f"Could not read the Excel file: {e}")
    st.stop()

df = raw.copy()
df.columns = df.columns.astype(str).str.strip()
if "Inv Date" not in df.columns:
    st.error("The dataset needs an 'Inv Date' column.")
    st.stop()
df["Inv Date"] = pd.to_datetime(df["Inv Date"], errors="coerce")
df = df.dropna(subset=["Inv Date"])
numeric_cols = ["Total-I", "Total-II", "Cash", "Credit", "Accessories", "Spares", "Oil", "Lubricant", "Labour", "CGST", "SGST", "IGST"]
for col in numeric_cols:
    if col in df.columns:
        df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0)
if "Total-I" in df.columns and "Total-II" in df.columns:
    df["Dashboard Invoice Value"] = df["Total-I"] + df["Total-II"]
elif "Total-I" in df.columns:
    df["Dashboard Invoice Value"] = df["Total-I"]
else:
    df["Dashboard Invoice Value"] = 0

def clean_text(series):
    return series.fillna("Unknown").astype(str).str.strip().replace("", "Unknown")

def pdf_text(value):
    if pd.isna(value):
        return "—"
    if isinstance(value, (pd.Timestamp,)):
        return value.strftime("%d %b %Y")
    if isinstance(value, float):
        return f"{value:,.2f}".rstrip("0").rstrip(".")
    # ReportLab's built-in Helvetica uses WinAnsi; keep unexpected symbols from breaking the whole export.
    return str(value).encode("cp1252", "replace").decode("cp1252")

def build_report_pdf(records, source_name, period_label):
    """Create a compact client report plus a paginated appendix of every filtered row and column."""
    buffer = BytesIO()
    page_w, page_h = landscape(A4)
    pdf = canvas.Canvas(buffer, pagesize=(page_w, page_h), pageCompression=1)
    ink = colors.HexColor("#173747")
    teal = colors.HexColor("#087e8b")
    pale = colors.HexColor("#e8f4f0")
    line = colors.HexColor("#cfddd8")
    left, right = 32, page_w - 32
    usable_w = right - left

    def header(title, subtitle=""):
        pdf.setFillColor(ink)
        pdf.rect(0, page_h - 58, page_w, 58, fill=1, stroke=0)
        pdf.setFillColor(colors.white)
        pdf.setFont("Helvetica-Bold", 16)
        pdf.drawString(left, page_h - 27, title)
        pdf.setFont("Helvetica", 8)
        pdf.drawString(left, page_h - 43, subtitle or f"{period_label}  |  Source: {source_name}")
        pdf.setFillColor(ink)
        return page_h - 75

    def draw_table(title, headers, rows, x, top, width, weights=None, font_size=7, max_rows=None):
        pdf.setFillColor(ink)
        pdf.setFont("Helvetica-Bold", 10)
        pdf.drawString(x, top, title)
        top -= 15
        count = len(headers)
        weights = weights or [1] * count
        widths = [width * w / sum(weights) for w in weights]
        pdf.setFillColor(pale)
        pdf.rect(x, top - 15, width, 16, fill=1, stroke=0)
        pdf.setFillColor(ink)
        pdf.setFont("Helvetica-Bold", font_size)
        cx = x
        for label, cell_w in zip(headers, widths):
            pdf.drawString(cx + 3, top - 10, pdf_text(label)[:32])
            cx += cell_w
        y = top - 17
        shown = rows if max_rows is None else rows[:max_rows]
        pdf.setFont("Helvetica", font_size)
        for row in shown:
            vals = [pdf_text(v) for v in row]
            wrapped = [simpleSplit(v, "Helvetica", font_size, cell_w - 6) or [""] for v, cell_w in zip(vals, widths)]
            row_h = max(13, max(map(len, wrapped)) * (font_size + 2) + 3)
            if y - row_h < 34:
                break
            cx = x
            for lines, cell_w in zip(wrapped, widths):
                for i, text in enumerate(lines):
                    pdf.drawString(cx + 3, y - 9 - i * (font_size + 2), text)
                cx += cell_w
            pdf.setStrokeColor(line)
            pdf.setLineWidth(.35)
            pdf.line(x, y - row_h, x + width, y - row_h)
            y -= row_h
        return y

    value_col = "Dashboard Invoice Value"
    monthly_rows = records.assign(Month=records["Inv Date"].dt.to_period("M").astype(str)).groupby("Month").agg(Invoices=(value_col, "size"), Value=(value_col, "sum")).reset_index()
    services = records["SERVICE"].value_counts().head(12) if "SERVICE" in records else pd.Series(dtype=int)
    branches = records.groupby("Series Name")[value_col].sum().sort_values(ascending=False).head(12) if "Series Name" in records else pd.Series(dtype=float)
    payments = records["PYMT_MODE"].value_counts().head(10) if "PYMT_MODE" in records else pd.Series(dtype=int)
    components = [(name, records[name].sum()) for name in ["Accessories", "Spares", "Oil", "Lubricant", "Labour"] if name in records]
    supervisors = records.groupby("Supervisor").agg(Invoices=(value_col, "size"), Value=(value_col, "sum")).sort_values("Value", ascending=False).head(12) if "Supervisor" in records else pd.DataFrame()

    # Executive summary and monthly/service mix.
    y = header("Workshop Service & Revenue Report")
    pdf.setFillColor(colors.HexColor("#56717c"))
    pdf.setFont("Helvetica", 8)
    pdf.drawString(left, y, f"{len(records):,} invoices  |  {period_label}  |  Source: {source_name}")
    card_y, card_h, gap = y - 72, 48, 10
    card_w = (usable_w - 3 * gap) / 4
    metrics = [
        ("Invoices / records", f"{len(records):,}"),
        ("Estimated invoice value", f"INR {records[value_col].sum():,.0f}"),
        ("Average invoice value", f"INR {records[value_col].mean():,.0f}"),
        ("Unique vehicles", f"{records['Reg No'].nunique():,}" if "Reg No" in records else "0"),
    ]
    for i, (label, val) in enumerate(metrics):
        x = left + i * (card_w + gap)
        pdf.setFillColor(pale)
        pdf.roundRect(x, card_y, card_w, card_h, 8, fill=1, stroke=0)
        pdf.setFillColor(ink)
        pdf.setFont("Helvetica", 8)
        pdf.drawString(x + 10, card_y + 30, label)
        pdf.setFont("Helvetica-Bold", 14)
        pdf.drawString(x + 10, card_y + 11, val)
    half = (usable_w - 18) / 2
    top = card_y - 25
    month_rows = [[r["Month"], int(r["Invoices"]), f"INR {r['Value']:,.0f}"] for _, r in monthly_rows.iterrows()]
    service_rows = [[name, int(count)] for name, count in services.items()]
    draw_table("Invoice value by month", ["Month", "Invoices", "Estimated value"], month_rows, left, top, half, [1, 1, 2])
    draw_table("Records by service type", ["Service", "Invoices"], service_rows, left + half + 18, top, half, [3, 1])
    branch_rows = [[name, f"INR {amount:,.0f}"] for name, amount in branches.items()]
    draw_table("Revenue by branch / series", ["Branch / series", "Estimated value"], branch_rows, left, top - 215, half, [2, 1])
    payment_rows = [[name, int(count)] for name, count in payments.items()]
    draw_table("Invoice count by payment mode", ["Payment mode", "Invoices"], payment_rows, left + half + 18, top - 215, half, [2, 1])
    pdf.setFillColor(colors.HexColor("#56717c"))
    pdf.setFont("Helvetica", 7)
    pdf.drawString(left, 22, "Invoice value is estimated as Total-I + Total-II. Confirm this definition before official financial reporting.")
    pdf.showPage()

    # Component and supervisor analysis.
    y = header("Workshop Analysis | Components & Supervisor Performance")
    comp_rows = [[name, f"INR {amount:,.2f}"] for name, amount in components]
    draw_table("Parts and labour composition", ["Component", "Total amount"], comp_rows, left, y, half, [2, 1])
    supervisor_rows = [[name, int(row["Invoices"]), f"INR {row['Value']:,.0f}"] for name, row in supervisors.iterrows()]
    draw_table("Supervisor performance", ["Supervisor", "Invoices", "Estimated value"], supervisor_rows, left + half + 18, y, half, [2, 1, 2])
    pdf.setFillColor(colors.HexColor("#56717c"))
    pdf.setFont("Helvetica", 8)
    pdf.drawString(left, y - 235, "The appendix contains every filtered source field, split into readable column groups.")
    pdf.showPage()

    # Full data appendix: split wide source data into manageable, repeated groups of 11 columns.
    all_cols = list(records.columns)
    group_size = 11
    body_font, leading = 6.2, 7.2
    for start in range(0, len(all_cols), group_size):
        columns = all_cols[start:start + group_size]
        widths = [usable_w / len(columns)] * len(columns)
        group_end = start + len(columns)
        page_title = f"Complete Data Appendix | Fields {start + 1}-{group_end} of {len(all_cols)}"

        def appendix_page(first_page=False):
            pdf.setFillColor(ink)
            pdf.rect(0, page_h - 45, page_w, 45, fill=1, stroke=0)
            pdf.setFillColor(colors.white)
            pdf.setFont("Helvetica-Bold", 11)
            pdf.drawString(left, page_h - 21, page_title)
            pdf.setFont("Helvetica", 7)
            pdf.drawString(left, page_h - 35, f"{period_label}  |  {len(records):,} filtered rows  |  {source_name}")
            pdf.setFillColor(ink)
            y0 = page_h - 55
            pdf.setFillColor(pale)
            pdf.rect(left, y0 - 28, usable_w, 29, fill=1, stroke=0)
            pdf.setFillColor(ink)
            pdf.setFont("Helvetica-Bold", body_font)
            xx = left
            for col, cell_w in zip(columns, widths):
                lines = simpleSplit(pdf_text(col), "Helvetica-Bold", body_font, cell_w - 5) or [pdf_text(col)]
                for i, text in enumerate(lines[:3]):
                    pdf.drawString(xx + 2, y0 - 9 - i * leading, text)
                xx += cell_w
            pdf.setStrokeColor(line)
            pdf.line(left, y0 - 29, right, y0 - 29)
            return y0 - 32

        y = appendix_page(first_page=True)
        for _, record in records[columns].iterrows():
            cell_lines = [simpleSplit(pdf_text(v), "Helvetica", body_font, w - 5) or [""] for v, w in zip(record.tolist(), widths)]
            row_h = max(9, max(len(lines) for lines in cell_lines) * leading + 2)
            if y - row_h < 26:
                pdf.showPage()
                y = appendix_page()
            xx = left
            pdf.setFont("Helvetica", body_font)
            for lines, cell_w in zip(cell_lines, widths):
                for i, text in enumerate(lines):
                    pdf.drawString(xx + 2, y - 7 - i * leading, text)
                xx += cell_w
            pdf.setStrokeColor(line)
            pdf.setLineWidth(.25)
            pdf.line(left, y - row_h, right, y - row_h)
            y -= row_h
        pdf.showPage()

    pdf.save()
    return buffer.getvalue()

for col in ["SERVICE", "Series Name", "Supervisor", "Mechanic", "PYMT_MODE", "Type"]:
    if col in df.columns:
        df[col] = clean_text(df[col])

st.sidebar.markdown("### Report filters")
min_date, max_date = df["Inv Date"].min().date(), df["Inv Date"].max().date()
date_range = st.sidebar.date_input("Invoice date range", value=(min_date,max_date), min_value=min_date, max_value=max_date)
if isinstance(date_range,(tuple,list)) and len(date_range)==2:
    start_date,end_date = date_range
else:
    start_date,end_date = min_date,max_date
filtered = df[(df["Inv Date"].dt.date>=start_date)&(df["Inv Date"].dt.date<=end_date)]

def add_filter(column,label):
    if column in filtered.columns:
        options = sorted(filtered[column].dropna().astype(str).unique().tolist())
        return st.sidebar.multiselect(label,options,default=[])
    return []

for col,label in [("Series Name","Branch / series"),("SERVICE","Service type"),("Supervisor","Supervisor"),("Mechanic","Mechanic"),("PYMT_MODE","Payment mode")]:
    selected = add_filter(col,label)
    if selected:
        filtered = filtered[filtered[col].isin(selected)]
if filtered.empty:
    st.warning("No records match these filters. Change or clear a filter.")
    st.stop()

filtered = filtered.sort_values("Inv Date")
total_invoices = len(filtered)
invoice_value = filtered["Dashboard Invoice Value"].sum()
avg_invoice = filtered["Dashboard Invoice Value"].mean()
unique_vehicles = filtered["Reg No"].nunique() if "Reg No" in filtered.columns else 0
range_label = f"{start_date:%d %b %Y} – {end_date:%d %b %Y}"
st.markdown(f"<div class='hero'><span class='report-tag'>CLIENT REPORT · {len(filtered):,} RECORDS</span><div class='eyebrow'>Workshop performance</div><h1>Service &amp; Revenue Overview</h1><p>{html.escape(range_label)} &nbsp;·&nbsp; Source: {html.escape(source_name)}</p></div>",unsafe_allow_html=True)

report_signature = hashlib.sha256(pd.util.hash_pandas_object(filtered, index=True).values.tobytes()).hexdigest()
if st.session_state.get("report_signature") != report_signature:
    st.session_state.pop("client_report_pdf", None)
    st.session_state["report_signature"] = report_signature
if st.button("🖨️ Generate print-ready PDF",type="primary",key="generate_client_pdf"):
    with st.spinner("Building the report and paginating the full dataset…"):
        st.session_state["client_report_pdf"] = build_report_pdf(filtered,source_name,range_label)
if st.session_state.get("client_report_pdf"):
    st.success("Your report is ready. It includes the analysis and all filtered records across every source column.")
    st.download_button("Download print-ready PDF",data=st.session_state["client_report_pdf"],file_name="workshop_client_report.pdf",mime="application/pdf",key="download_client_pdf")
else:
    st.caption("Generate the complete report, then download the PDF and print it from your device.")

st.markdown("### Performance at a glance")
st.markdown('<div class="section-note">Summary for the selected date range and filters.</div>',unsafe_allow_html=True)
c1,c2,c3,c4 = st.columns(4)
c1.metric("Invoices / records",f"{total_invoices:,}")
c2.metric("Estimated invoice value",f"₹{invoice_value:,.0f}")
c3.metric("Average invoice value",f"₹{avg_invoice:,.0f}")
c4.metric("Unique vehicles",f"{unique_vehicles:,}")

monthly = filtered.assign(Month=filtered["Inv Date"].dt.to_period("M").astype(str)).groupby("Month",as_index=False)["Dashboard Invoice Value"].sum()
service_counts = filtered["SERVICE"].value_counts().head(12).rename_axis("Service").reset_index(name="Invoices") if "SERVICE" in filtered else pd.DataFrame()
branch = filtered.groupby("Series Name",as_index=False)["Dashboard Invoice Value"].sum().sort_values("Dashboard Invoice Value",ascending=False).head(12) if "Series Name" in filtered else pd.DataFrame()
payment = filtered["PYMT_MODE"].value_counts().rename_axis("Payment mode").reset_index(name="Invoices") if "PYMT_MODE" in filtered else pd.DataFrame()
component_cols = [c for c in ["Accessories","Spares","Oil","Lubricant","Labour"] if c in filtered.columns]
components_data = pd.DataFrame({"Component":component_cols,"Amount":[filtered[c].sum() for c in component_cols]})
supervisors = filtered.groupby("Supervisor",as_index=False).agg(Invoices=("Dashboard Invoice Value","size"),Estimated_Value=("Dashboard Invoice Value","sum")).sort_values("Estimated_Value",ascending=False).head(12) if "Supervisor" in filtered else pd.DataFrame()
if len(monthly):
    top_month = monthly.loc[monthly["Dashboard Invoice Value"].idxmax()]
    highlight = f"{top_month['Month']} led the selected period with an estimated ₹{top_month['Dashboard Invoice Value']:,.0f} in invoice value."
else:
    highlight = "No monthly trend is available for this selection."
st.markdown(f'<div class="insight"><b>Period highlight</b> &nbsp; {html.escape(highlight)}</div>',unsafe_allow_html=True)
st.markdown('<div class="report-section"></div>',unsafe_allow_html=True)
st.markdown("### Analysis")

def plot(fig):
    fig.update_layout(template="plotly_white",paper_bgcolor="#ffffff",plot_bgcolor="#ffffff",font=dict(color="#172a3a",family="DM Sans"),title_font_color="#172a3a",legend=dict(font=dict(color="#172a3a")),transition_duration=500,margin=dict(l=20,r=20,t=55,b=20))
    fig.update_xaxes(tickfont_color="#314654",title_font_color="#314654",gridcolor="#e7efec",zerolinecolor="#d7e2de")
    fig.update_yaxes(tickfont_color="#314654",title_font_color="#314654",gridcolor="#e7efec",zerolinecolor="#d7e2de")
    fig.update_annotations(font_color="#172a3a")
    st.plotly_chart(fig,use_container_width=True,config={"displayModeBar":False})

left,right = st.columns(2)
with left:
    st.subheader("Invoice value by month")
    fig=px.line(monthly,x="Month",y="Dashboard Invoice Value",markers=True,title="Monthly estimated invoice value")
    fig.update_traces(line_color="#087e8b",line_width=3,marker_size=8)
    fig.update_layout(xaxis_title="Month",yaxis_title="Value (₹)")
    plot(fig)
with right:
    st.subheader("Records by service type")
    if len(service_counts):
        fig=px.bar(service_counts,x="Invoices",y="Service",orientation="h",title="Top service types by invoice count",color_discrete_sequence=["#26a68c"])
        fig.update_layout(yaxis={"categoryorder":"total ascending"})
        plot(fig)
    else: st.info("No SERVICE column found.")

left,right=st.columns(2)
with left:
    st.subheader("Revenue by branch / series")
    if len(branch):
        fig=px.bar(branch,x="Dashboard Invoice Value",y="Series Name",orientation="h",title="Top branches by estimated value",color_discrete_sequence=["#2584a0"])
        fig.update_layout(xaxis_title="Value (₹)",yaxis_title="Branch / series",yaxis={"categoryorder":"total ascending"})
        plot(fig)
    else: st.info("No Series Name column found.")
with right:
    st.subheader("Payment mode")
    if len(payment):
        fig=px.pie(payment,names="Payment mode",values="Invoices",hole=.52,title="Invoice count by payment mode",color_discrete_sequence=px.colors.sequential.Tealgrn)
        plot(fig)
    else: st.info("No PYMT_MODE column found.")

left,right=st.columns(2)
with left:
    st.subheader("Parts and labour composition")
    if len(components_data):
        fig=px.bar(components_data,x="Component",y="Amount",title="Total amount by component",color_discrete_sequence=["#d99347"])
        fig.update_layout(yaxis_title="Value (₹)")
        plot(fig)
    else: st.info("No component amount columns found.")
with right:
    st.subheader("Supervisor performance")
    if len(supervisors):
        fig=px.bar(supervisors,x="Estimated_Value",y="Supervisor",orientation="h",hover_data=["Invoices"],title="Top supervisors by estimated value",color_discrete_sequence=["#8a78bd"])
        fig.update_layout(xaxis_title="Value (₹)",yaxis={"categoryorder":"total ascending"})
        plot(fig)
    else: st.info("No Supervisor column found.")

st.markdown("### Filtered invoice records")
st.markdown('<div class="section-note">The print report includes every filtered row. CSV export preserves every source column.</div>',unsafe_allow_html=True)
search=st.text_input("Search invoice, customer, vehicle registration, service, or mechanic",key="record_search")
table=filtered.copy()
if search.strip():
    search_cols=[c for c in ["Inv No","Account Name","Reg No","SERVICE","Mechanic","Series Name"] if c in table.columns]
    mask=table[search_cols].astype(str).apply(lambda col:col.str.contains(search.strip(),case=False,na=False)).any(axis=1)
    table=table[mask]
preferred_cols=[c for c in ["Inv Date","Inv No","Series Name","SERVICE","Supervisor","Mechanic","Reg No","Account Name","Dashboard Invoice Value","Cash","Credit","PYMT_MODE"] if c in table.columns]
st.dataframe(table[preferred_cols],use_container_width=True,hide_index=True)

csv=filtered.to_csv(index=False).encode("utf-8")
st.download_button("Download all filtered data as CSV",data=csv,file_name="filtered_workshop_data.csv",mime="text/csv")
with st.expander("Reporting notes"):
    st.write("Estimated invoice value is calculated as Total-I + Total-II where both fields are available. Confirm this definition against your accounting policy before official financial reporting. Records with unusually large or inconsistent source values should be reviewed.")
    st.caption(f"Report generated {date.today():%d %b %Y}. Source workbook: {source_name}. Downloaded report details reflect the selected date range and sidebar filters.")
