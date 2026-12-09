import os
import tempfile
import streamlit as st
import pandas as pd
from reconcile import run_reconciliation, load_and_standardize_file, REPORT_TEXTS

# Page configuration
st.set_page_config(
    page_title="ERP vs. myDATA Reconciliation",
    page_icon="📊",
    layout="wide"
)

# Header
st.title("📊 Automated ERP vs. myDATA Tax Reconciliation")
st.markdown(
    "Upload your **ERP accounting export** and **myDATA / e-invoicing summary** (CSV or Excel) "
    "to automatically detect VAT variances, withholding tax discrepancies, cut-off risks, and missing submissions."
)
st.divider()

# Sidebar for Language, File Uploads & Demo Option
with st.sidebar:
    st.header("🌐 Report Language")
    lang_choice = st.radio(
        "Choose Excel Report Language:",
        options=["English (EN)", "Ελληνικά (EL)"],
        index=0,
        horizontal=True
    )
    selected_lang = "el" if "Ελληνικά" in lang_choice else "en"

    st.divider()
    st.header("1. Upload Data Files")
    erp_uploaded = st.file_uploader("Upload ERP Invoices (.csv or .xlsx)", type=["csv", "xlsx", "xls"])
    mydata_uploaded = st.file_uploader("Upload myDATA Records (.csv or .xlsx)", type=["csv", "xlsx", "xls"])

    st.divider()
    st.header("2. Or Test with Sample Data")
    use_sample = st.checkbox("Use built-in sample CSV files", value=True)
    st.caption("Supports Greek & English headers, fuzzy typo correction, localized decimals (1.240,50), and DD/MM/YYYY dates.")

# Helper function to read raw columns if auto-detection fails
def read_raw_df(filepath: str) -> pd.DataFrame:
    ext = os.path.splitext(filepath)[1].lower()
    if ext in [".xlsx", ".xls"]:
        return pd.read_excel(filepath, dtype=str)
    for enc in ["utf-8-sig", "windows-1253", "latin1"]:
        try:
            return pd.read_csv(filepath, dtype=str, encoding=enc, sep=None, engine="python")
        except UnicodeDecodeError:
            continue
    return pd.read_csv(filepath, dtype=str)

# Interactive Column Mapper UI fallback
def render_manual_mapper(filepath: str, label: str) -> str:
    st.warning(f"⚠️ Some required columns in **{label}** were not recognized automatically. Please map them below:")
    raw_df = read_raw_df(filepath)
    cols = ["-- Select Column --"] + list(raw_df.columns)

    c1, c2, c3, c4 = st.columns(4)
    inv_col = c1.selectbox(f"{label}: Invoice ID", cols, key=f"{label}_inv")
    vat_col = c2.selectbox(f"{label}: Vendor VAT (ΑΦΜ)", cols, key=f"{label}_vat")
    net_col = c3.selectbox(f"{label}: Net Amount", cols, key=f"{label}_net")
    tax_col = c4.selectbox(f"{label}: VAT Amount (ΦΠΑ)", cols, key=f"{label}_tax")

    if "-- Select Column --" not in [inv_col, vat_col, net_col, tax_col]:
        mapped_df = raw_df.rename(columns={
            inv_col: "invoice_id",
            vat_col: "vendor_vat",
            net_col: "net_amount",
            tax_col: "vat_amount"
        })
        with tempfile.NamedTemporaryFile(delete=False, suffix=".csv") as tmp_mapped:
            mapped_df.to_csv(tmp_mapped.name, index=False, encoding="utf-8-sig")
            return tmp_mapped.name
    return None

# Determine input sources
base_dir = os.path.dirname(os.path.abspath(__file__))
run_ready = False
erp_path = None
mydata_path = None

if erp_uploaded and mydata_uploaded:
    erp_ext = os.path.splitext(erp_uploaded.name)[1]
    my_ext = os.path.splitext(mydata_uploaded.name)[1]
    with tempfile.NamedTemporaryFile(delete=False, suffix=erp_ext) as tmp_erp:
        tmp_erp.write(erp_uploaded.getvalue())
        erp_path = tmp_erp.name
    with tempfile.NamedTemporaryFile(delete=False, suffix=my_ext) as tmp_my:
        tmp_my.write(mydata_uploaded.getvalue())
        mydata_path = tmp_my.name
    run_ready = True
elif use_sample:
    default_erp = os.path.join(base_dir, "erp_invoices.csv")
    default_my = os.path.join(base_dir, "mydata_records.csv")
    if os.path.exists(default_erp) and os.path.exists(default_my):
        erp_path = default_erp
        mydata_path = default_my
        run_ready = True
    else:
        st.warning("Sample files (`erp_invoices.csv` / `mydata_records.csv`) were not found in the app directory. Please upload your files from the sidebar.")

# Validate column detection & trigger manual mapper only if needed
if run_ready:
    try:
        load_and_standardize_file(erp_path)
    except ValueError:
        erp_path = render_manual_mapper(erp_path, "ERP File")

    try:
        if mydata_path:
            load_and_standardize_file(mydata_path)
    except ValueError:
        mydata_path = render_manual_mapper(mydata_path, "myDATA File")

# Execute Reconciliation & Render Dashboard
if run_ready and erp_path and mydata_path:
    with tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx") as tmp_out:
        output_excel_path = tmp_out.name

    run_reconciliation(erp_path, mydata_path, output_excel_path, lang=selected_lang)

    t = REPORT_TEXTS[selected_lang]
    audit_df = pd.read_excel(output_excel_path, sheet_name=t["sheet_detail"])

    status_col = t["columns"]["status"]
    vat_diff_col = t["columns"]["vat_diff"]
    matched_labels = [t["status_labels"]["MATCHED"], t["status_labels"]["MATCHED_FALLBACK"]]

    # KPI Metrics Row
    total_inv = len(audit_df)
    matched_inv = len(audit_df[audit_df[status_col].isin(matched_labels)])
    match_rate = round((matched_inv / total_inv) * 100, 1) if total_inv > 0 else 0.0
    vat_exposure = round(audit_df[vat_diff_col].abs().sum(), 2)
    exceptions_count = total_inv - matched_inv

    col1, col2, col3, col4 = st.columns(4)
    col1.metric("Total Invoices Reviewed", total_inv)
    col2.metric("Match Rate", f"{match_rate}%")
    col3.metric("Actionable Exceptions", exceptions_count)
    col4.metric("Total VAT Exposure", f"€{vat_exposure:,.2f}")

    st.divider()

    # Interactive Filter & Audit Table
    st.subheader("🔍 Detailed Audit Trail")
    status_options = ["ALL"] + sorted(audit_df[status_col].unique().tolist())
    selected_status = st.selectbox("Filter by Audit Status:", status_options)

    filtered_df = audit_df if selected_status == "ALL" else audit_df[audit_df[status_col] == selected_status]

    def highlight_status(row):
        val = row[status_col]
        if val == t["status_labels"]["MATCHED"]:
            return ["background-color: #e2efda"] * len(row)
        elif val == t["status_labels"]["MATCHED_FALLBACK"]:
            return ["background-color: #ddebf7"] * len(row)
        elif val == t["status_labels"]["DISCREPANCY"]:
            return ["background-color: #fff2cc"] * len(row)
        elif val == t["status_labels"]["CUTOFF_WARNING"]:
            return ["background-color: #fce4d6"] * len(row)
        elif val in [t["status_labels"]["MISSING_IN_MYDATA"], t["status_labels"]["MISSING_IN_ERP"]]:
            return ["background-color: #f8cbad"] * len(row)
        return [""] * len(row)

    st.dataframe(
        filtered_df.style.apply(highlight_status, axis=1),
        use_container_width=True,
        hide_index=True
    )

    # Download Button for Formatted Excel
    st.divider()
    file_suffix = "EL" if selected_lang == "el" else "EN"
    with open(output_excel_path, "rb") as f:
        excel_bytes = f.read()

    st.download_button(
        label=f"📥 Download Formatted Executive Audit Report ({file_suffix}) (.xlsx)",
        data=excel_bytes,
        file_name=f"reconciliation_audit_report_{file_suffix}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary"
    )