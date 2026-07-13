import io
import re
from datetime import date

import pandas as pd
import streamlit as st

st.set_page_config(page_title="Penalty Summary Tool", layout="wide")

st.markdown("""
<style>
    .stApp {
        background: linear-gradient(180deg, #f4f8ff 0%, #eef7f1 100%);
    }
    .main-title {
        font-size: 52px;
        font-weight: 800;
        color: #1f2a44;
        margin-bottom: 6px;
    }
    .sub-title {
        color: #5b6b85;
        font-size: 18px;
        margin-bottom: 20px;
    }
    .block-container {
        padding-top: 2rem;
        padding-bottom: 2rem;
    }
    section[data-testid="stSidebar"] {
        background: linear-gradient(180deg, #e9f1ff 0%, #eef8f1 100%);
    }
    .metric-card {
        background: linear-gradient(135deg, #ffffff 0%, #eef4ff 100%);
        border: 1px solid #d3e1ff;
        border-radius: 18px;
        padding: 18px 20px;
        box-shadow: 0 10px 24px rgba(52, 95, 180, 0.08);
        min-height: 132px;
    }
    .metric-label {
        color: #49617d;
        font-size: 17px;
        font-weight: 700;
        margin-bottom: 12px;
        line-height: 1.3;
    }
    .metric-value {
        color: #1f2a44;
        font-size: 34px;
        font-weight: 800;
        line-height: 1.2;
        word-break: break-word;
    }
    .section-card {
        background: rgba(255,255,255,0.82);
        border: 1px solid #d7e5ef;
        border-radius: 20px;
        padding: 18px 18px 8px 18px;
        box-shadow: 0 8px 20px rgba(46, 82, 150, 0.06);
        margin-bottom: 20px;
    }
    .status-box {
        background: linear-gradient(135deg, #e8f4ff 0%, #e8fff2 100%);
        border: 1px solid #bfdcff;
        border-radius: 16px;
        padding: 14px 16px;
        color: #224c74;
        font-size: 18px;
        font-weight: 700;
        margin: 8px 0 18px 0;
    }
</style>
""", unsafe_allow_html=True)

st.markdown('<div class="main-title">Penalty Summary Tool</div>', unsafe_allow_html=True)
st.markdown('<div class="sub-title">Existing penalty logic + invoice upload. Sundays are excluded from invoice day calculation.</div>', unsafe_allow_html=True)

def normalize_col(col):
    col = str(col).strip().lower()
    col = re.sub(r"[_\-]+", " ", col)
    col = re.sub(r"\s+", " ", col)
    return col

def find_col(df, candidates):
    norm_map = {normalize_col(c): c for c in df.columns}
    for cand in candidates:
        cand = normalize_col(cand)
        if cand in norm_map:
            return norm_map[cand]
    for cand in candidates:
        cand = normalize_col(cand)
        for ncol, orig in norm_map.items():
            if cand == ncol or cand in ncol:
                return orig
    return None

def to_amount(series):
    cleaned = (
        series.astype(str)
        .str.replace(",", "", regex=False)
        .str.replace("rs.", "", case=False, regex=False)
        .str.replace("pkr", "", case=False, regex=False)
        .str.strip()
        .replace({"": "0", "nan": "0", "None": "0", "-": "0"})
    )
    return pd.to_numeric(cleaned, errors="coerce").fillna(0.0)

def business_days_excluding_sunday(start_date, end_date):
    if start_date > end_date:
        return 0
    days = pd.date_range(start=start_date, end=end_date, freq="D")
    return int(sum(1 for d in days if d.weekday() != 6))

def total_days_inclusive(start_date, end_date):
    if start_date > end_date:
        return 0
    return int((pd.Timestamp(end_date) - pd.Timestamp(start_date)).days + 1)

def extract_tehsil(office_value):
    text = "" if pd.isna(office_value) else str(office_value).strip()
    if not text:
        return ""
    parts = [p.strip() for p in text.split(",") if p.strip()]
    if len(parts) >= 2:
        return parts[-1]
    return text

def clean_imposed(series):
    s = series.fillna("-").astype(str).str.strip()
    s = s.replace({
        "y": "Y", "Y": "Y", "yes": "Y", "YES": "Y", "Yes": "Y", "true": "Y", "1": "Y",
        "n": "No", "N": "No", "no": "No", "NO": "No", "false": "No", "0": "No",
        "pending": "-", "null": "-", "nan": "-", "none": "-", "": "-"
    })
    return s

with st.sidebar:
    st.header("Report Settings")
    invoice_start = st.date_input("Invoice Period Start", value=date(date.today().year, date.today().month, 1))
    invoice_end = st.date_input("Invoice Period End", value=date.today())
    st.markdown("---")
    st.write("**Penalty Imposed rules**")
    st.write("- Y = imposed")
    st.write("- No = waived off")
    st.write("- - = pending")

st.markdown('<div class="section-card">', unsafe_allow_html=True)
st.subheader("Upload Penalty Sheet")
penalty_file = st.file_uploader("Penalty Sheet", type=["xlsx", "xls", "csv"], key="penalty")
st.subheader("Upload RFP Invoice File (Optional)")
invoice_file = st.file_uploader("RFP Invoice File", type=["xlsx", "xls", "csv"], key="invoice")
st.markdown('</div>', unsafe_allow_html=True)

working_days = business_days_excluding_sunday(invoice_start, invoice_end)
total_days = total_days_inclusive(invoice_start, invoice_end)
st.markdown(
    f'<div class="status-box">Working Days / Total Days: {working_days} / {total_days}</div>',
    unsafe_allow_html=True
)

if penalty_file:
    if penalty_file.name.lower().endswith(".csv"):
        df = pd.read_csv(penalty_file)
    elif penalty_file.name.lower().endswith(".xlsx"):
        df = pd.read_excel(penalty_file, engine="openpyxl")
    else:
        df = pd.read_excel(penalty_file, engine="xlrd")

    district_col = find_col(df, ["district"])
    office_col = find_col(df, ["office"])
    type_col = find_col(df, ["penalty type"])
    amount_col = find_col(df, ["penalty amount (rs.)", "penalty amount", "amount"])
    imposed_col = find_col(df, ["penalty imposed", "imposed"])

    missing = []
    for label, col in [
        ("District", district_col),
        ("Office", office_col),
        ("Penalty Type", type_col),
        ("Penalty Amount", amount_col),
        ("Penalty Imposed", imposed_col),
    ]:
        if not col:
            missing.append(label)

    if missing:
        st.error("Missing required columns in penalty sheet: " + ", ".join(missing))
        st.write("Detected penalty sheet columns:", list(df.columns))
        st.stop()

    work = df.copy()
    work["Penalty Amount"] = to_amount(work[amount_col])
    work["Penalty Imposed"] = clean_imposed(work[imposed_col])
    work["District"] = work[district_col].fillna("").astype(str).str.strip()
    work["Tehsil"] = work[office_col].apply(extract_tehsil)
    work["Penalty Type Clean"] = work[type_col].fillna("").astype(str).str.strip()

    invoice_title = f"RFP Invoice Amount In (Rs.) From {invoice_start.strftime('%d %b %Y')} to {invoice_end.strftime('%d %b %Y')} [{working_days} working days]"
    base_invoice_title = "RFP Base Amount (Rs.)"

    invoice_summary = None
    if invoice_file:
        if invoice_file.name.lower().endswith(".csv"):
            inv_df = pd.read_csv(invoice_file)
        elif invoice_file.name.lower().endswith(".xlsx"):
            inv_df = pd.read_excel(invoice_file, engine="openpyxl")
        else:
            inv_df = pd.read_excel(invoice_file, engine="xlrd")

        inv_district_col = find_col(inv_df, ["district"])
        inv_tehsil_col = find_col(inv_df, ["tehsil", "office"])
        inv_amount_col = find_col(inv_df, ["rfp invoice amount", "invoice amount", "rfp amount", "amount"])

        inv_missing = []
        for label, col in [
            ("District", inv_district_col),
            ("Tehsil/Office", inv_tehsil_col),
            ("RFP Invoice Amount", inv_amount_col),
        ]:
            if not col:
                inv_missing.append(label)

        if inv_missing:
            st.error("Missing required columns in invoice sheet: " + ", ".join(inv_missing))
            st.write("Detected invoice sheet columns:", list(inv_df.columns))
            st.stop()

        invoice_summary = inv_df.copy()
        invoice_summary["District"] = invoice_summary[inv_district_col].fillna("").astype(str).str.strip()
        if normalize_col(inv_tehsil_col) == "office":
            invoice_summary["Tehsil"] = invoice_summary[inv_tehsil_col].apply(extract_tehsil)
        else:
            invoice_summary["Tehsil"] = invoice_summary[inv_tehsil_col].fillna("").astype(str).str.strip()

        invoice_summary[base_invoice_title] = to_amount(invoice_summary[inv_amount_col])
        invoice_summary[invoice_title] = invoice_summary[base_invoice_title] * working_days
        invoice_summary = invoice_summary.groupby(["District", "Tehsil"], as_index=False)[[base_invoice_title, invoice_title]].max()

    st.success("Files uploaded successfully")

    report1 = work.groupby(["District", "Tehsil"]).apply(
        lambda g: pd.Series({
            "Waived Off (Amount Rs.)": g[g["Penalty Imposed"] == "No"]["Penalty Amount"].sum(),
            "Imposed Yes (Amount Rs.)": g[g["Penalty Imposed"] == "Y"]["Penalty Amount"].sum(),
            "Pending penalties For Imposition (Amount Rs.)": g[g["Penalty Imposed"] == "-"]["Penalty Amount"].sum(),
            "Total Penalties (Amount Rs.)": g["Penalty Amount"].sum()
        })
    ).reset_index()

    if invoice_summary is not None:
        report1 = report1.merge(invoice_summary, on=["District", "Tehsil"], how="left")
        report1[base_invoice_title] = report1[base_invoice_title].fillna(0.0)
        report1[invoice_title] = report1[invoice_title].fillna(0.0)
    else:
        report1[base_invoice_title] = 0.0
        report1[invoice_title] = 0.0

    report1 = report1[[
        "District", "Tehsil", base_invoice_title, invoice_title,
        "Waived Off (Amount Rs.)", "Imposed Yes (Amount Rs.)",
        "Pending penalties For Imposition (Amount Rs.)",
        "Total Penalties (Amount Rs.)"
    ]]
    report1.insert(0, "Sr. No.", range(1, len(report1) + 1))

    report2 = pd.pivot_table(
        work,
        index=["District", "Tehsil"],
        columns="Penalty Type Clean",
        values="Penalty Amount",
        aggfunc="sum",
        fill_value=0
    ).reset_index()

    if invoice_summary is not None:
        report2 = report2.merge(invoice_summary[["District", "Tehsil", invoice_title]], on=["District", "Tehsil"], how="left")
        report2[invoice_title] = report2[invoice_title].fillna(0.0)

    numeric_cols = [c for c in report2.columns if c not in ["District", "Tehsil", invoice_title]]
    report2["Grand Total"] = report2[numeric_cols].sum(axis=1)
    report2.insert(0, "Sr. No.", range(1, len(report2) + 1))

    total_penalty_amount = work["Penalty Amount"].sum()
    imposed_amount = work.loc[work["Penalty Imposed"] == "Y", "Penalty Amount"].sum()
    waived_amount = work.loc[work["Penalty Imposed"] == "No", "Penalty Amount"].sum()
    pending_amount = work.loc[work["Penalty Imposed"] == "-", "Penalty Amount"].sum()

    c1, c2, c3, c4 = st.columns(4)
    metrics = [
        ("Total Penalty", f"{total_penalty_amount:,.0f}"),
        ("Imposed", f"{imposed_amount:,.0f}"),
        ("Waived Off", f"{waived_amount:,.0f}"),
        ("Working Days / Total Days", f"{working_days} / {total_days}")
    ]
    for col, (label, value) in zip([c1, c2, c3, c4], metrics):
        with col:
            st.markdown(
                f'<div class="metric-card"><div class="metric-label">{label}</div><div class="metric-value">{value}</div></div>',
                unsafe_allow_html=True
            )

    st.markdown('<div class="section-card">', unsafe_allow_html=True)
    st.write("### Tehsil Wise Report")
    st.dataframe(report1, use_container_width=True)
    st.markdown('</div>', unsafe_allow_html=True)

    st.markdown('<div class="section-card">', unsafe_allow_html=True)
    st.write("### Category Wise Report")
    st.dataframe(report2, use_container_width=True)
    st.markdown('</div>', unsafe_allow_html=True)

    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        report1.to_excel(writer, index=False, sheet_name="Tehsil Wise Report")
        report2.to_excel(writer, index=False, sheet_name="Category Wise Penalties")
    output.seek(0)

    st.download_button(
        "Download Result",
        output.getvalue(),
        file_name="penalty_summary_with_invoice_ui.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
