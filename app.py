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

# Sidebar for Language, File Uploads & Demo Option
with st.sidebar:
    st.header("🌐 Report Language / Γλώσσα")
    lang_choice = st.radio(
        "Choose Report Language:",
        options=["Ελληνικά (EL)", "English (EN)"],
        index=0,
        horizontal=True
    )
    selected_lang = "el" if "Ελληνικά" in lang_choice else "en"

    st.divider()
    st.header("1. Ανέβασμα Αρχείων" if selected_lang == "el" else "1. Upload Data Files")
    erp_uploaded = st.file_uploader(
        "Αρχείο ERP (.csv ή .xlsx)" if selected_lang == "el" else "Upload ERP Invoices (.csv or .xlsx)",
        type=["csv", "xlsx", "xls"]
    )
    mydata_uploaded = st.file_uploader(
        "Αρχείο myDATA (.csv ή .xlsx)" if selected_lang == "el" else "Upload myDATA Records (.csv or .xlsx)",
        type=["csv", "xlsx", "xls"]
    )

    st.divider()
    st.header("2. Δοκιμή / Ρυθμίσεις" if selected_lang == "el" else "2. Sample Data & Tolerance")
    use_sample = st.checkbox(
        "Χρήση ενσωματωμένων αρχείων δοκιμής" if selected_lang == "el" else "Use built-in sample CSV files",
        value=True
    )
    tolerance = st.number_input(
        "Ανοχή στρογγυλοποίησης (€)" if selected_lang == "el" else "Rounding tolerance (€)",
        min_value=0.00,
        max_value=1.00,
        value=0.05,
        step=0.01
    )
    st.caption(
        "Υποστηρίζει ελληνικές & αγγλικές στήλες, αυτόματη διόρθωση τυπογραφικών, δεκαδικά (1.240,50) και ημερομηνίες ΗΗ/ΜΜ/ΕΕΕΕ."
        if selected_lang == "el"
        else "Supports Greek & English headers, fuzzy typo correction, localized decimals (1.240,50), and DD/MM/YYYY dates."
    )

# Header & GDPR / Security Banner
if selected_lang == "el":
    st.title("📊 Αυτοματοποιημένος Έλεγχος Συμφωνίας ERP vs. myDATA")
    st.markdown(
        "Ανεβάστε την **εξαγωγή λογιστικής (ERP)** και τη **σύνοψη λήψεων/εξόδων myDATA** (CSV ή Excel) "
        "για αυτόματο εντοπισμό αποκλίσεων ΦΠΑ, παρακρατήσεων, κινδύνων cut-off και αδιαβίβαστων παραστατικών."
    )
    st.info(
        "🔒 **Ασφάλεια & Απόρρητο Δεδομένων (GDPR):** Τα αρχεία σας επεξεργάζονται **αποκλειστικά στη μνήμη (RAM)** "
        "της δικής σας απομονωμένης συνεδρίας, **δεν αποθηκεύονται σε καμία βάση δεδομένων** και διαγράφονται αυτόματα "
        "αμέσως μόλις ολοκληρωθεί η δημιουργία της έκθεσης ή κλείσει η σελίδα."
    )
else:
    st.title("📊 Automated ERP vs. myDATA Tax Reconciliation")
    st.markdown(
        "Upload your **ERP accounting export** and **myDATA / e-invoicing summary** (CSV or Excel) "
        "to automatically detect VAT variances, withholding tax discrepancies, cut-off risks, and missing submissions."
    )
    st.info(
        "🔒 **Data Security & Privacy (GDPR):** Your uploaded files are processed **strictly in-memory (RAM)** "
        "within your isolated session, are **never stored in any database**, and are permanently purged "
        "immediately after generating your report or closing the browser tab."
    )

st.divider()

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
def render_manual_mapper(filepath: str, label: str, temp_files_list: list) -> str:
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
            temp_files_list.append(tmp_mapped.name)
            return tmp_mapped.name
    return None

# Track temporary files to purge them immediately after execution
temp_files_to_cleanup = []

try:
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
            temp_files_to_cleanup.append(erp_path)
        with tempfile.NamedTemporaryFile(delete=False, suffix=my_ext) as tmp_my:
            tmp_my.write(mydata_uploaded.getvalue())
            mydata_path = tmp_my.name
            temp_files_to_cleanup.append(mydata_path)
        run_ready = True
    elif use_sample:
        default_erp = os.path.join(base_dir, "erp_invoices.csv")
        default_my = os.path.join(base_dir, "mydata_records.csv")
        if os.path.exists(default_erp) and os.path.exists(default_my):
            erp_path = default_erp
            mydata_path = default_my
            run_ready = True
        else:
            st.info(
                "👈 Ανεβάστε τα δύο αρχεία σας (**ERP** και **myDATA**) από το μενού αριστερά για να ξεκινήσει αυτόματα ο έλεγχος."
                if selected_lang == "el"
                else "👈 Upload your **ERP** and **myDATA** files from the left sidebar to run the automated reconciliation."
            )

    # Validate column detection & trigger manual mapper only if needed
    if run_ready:
        try:
            load_and_standardize_file(erp_path)
        except ValueError:
            erp_path = render_manual_mapper(erp_path, "ERP File", temp_files_to_cleanup)

        try:
            if mydata_path:
                load_and_standardize_file(mydata_path)
        except ValueError:
            mydata_path = render_manual_mapper(mydata_path, "myDATA File", temp_files_to_cleanup)

    # Execute Reconciliation & Render Dashboard
    if run_ready and erp_path and mydata_path:
        with tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx") as tmp_out:
            output_excel_path = tmp_out.name
            temp_files_to_cleanup.append(output_excel_path)

        dq_warnings = run_reconciliation(
            erp_path,
            mydata_path,
            output_excel_path,
            lang=selected_lang,
            amount_tolerance=tolerance
        )

        t = REPORT_TEXTS[selected_lang]
        audit_df = pd.read_excel(output_excel_path, sheet_name=t["sheet_detail"])
        kpi_summary_df = pd.read_excel(output_excel_path, sheet_name=t["sheet_summary"], skiprows=2, nrows=6)

        with open(output_excel_path, "rb") as f:
            excel_bytes = f.read()

        status_col = t["columns"]["status"]
        resolved_labels = [
            t["status_labels"]["MATCHED"],
            t["status_labels"]["MATCHED_MARK"],
            t["status_labels"]["MATCHED_FALLBACK"],
            t["status_labels"]["ROUNDING_MATCH"],
            t["status_labels"]["NON_DEDUCTIBLE_VAT"],
            t["status_labels"]["REVERSE_CHARGE_VAT"],
            t["status_labels"]["RETAIL_EXPENSE"],
            t["status_labels"]["UTILITY_TOTAL_DIFF"],
            t["status_labels"]["VENDOR_SUM_MATCH"],
        ]

        # KPI Metrics Row (synchronized with Executive Summary)
        total_inv = int(kpi_summary_df.iloc[0, 1])
        match_rate_str = str(kpi_summary_df.iloc[1, 1])
        vat_exposure = float(kpi_summary_df.iloc[2, 1])
        exceptions_count = len(audit_df[~audit_df[status_col].isin(resolved_labels)])

        col1, col2, col3, col4 = st.columns(4)
        col1.metric("Ενεργά Παραστατικά" if selected_lang == "el" else "Total Invoices Reviewed", total_inv)
        col2.metric("Ποσοστό Συμφωνίας" if selected_lang == "el" else "Match Rate", match_rate_str)
        col3.metric("Εκκρεμότητες προς Έλεγχο" if selected_lang == "el" else "Actionable Exceptions", exceptions_count)
        col4.metric("Καθαρή Έκθεση ΦΠΑ" if selected_lang == "el" else "Net VAT Exposure", f"€{vat_exposure:,.2f}")

        if dq_warnings:
            with st.expander(
                f"⚠️ Προειδοποιήσεις Ποιότητας & Εξαιρέσεων ({len(dq_warnings)})"
                if selected_lang == "el"
                else f"⚠️ Data Quality & Exclusion Warnings ({len(dq_warnings)})"
            ):
                for w in dq_warnings:
                    st.write(f"• {w}")

        st.divider()

        # Interactive Filter & Audit Table
        st.subheader("🔍 Αναλυτικός Πίνακας Ελέγχου" if selected_lang == "el" else "🔍 Detailed Audit Trail")
        all_label = "ΟΛΑ (ALL)" if selected_lang == "el" else "ALL"
        status_options = [all_label] + sorted(audit_df[status_col].unique().tolist())
        selected_status = st.selectbox(
            "Φιλτράρισμα ανά Κατάσταση Ελέγχου:" if selected_lang == "el" else "Filter by Audit Status:",
            status_options
        )

        filtered_df = audit_df if selected_status == all_label else audit_df[audit_df[status_col] == selected_status]

        def highlight_status(row):
            val = row[status_col]
            if val in [t["status_labels"]["MATCHED"], t["status_labels"]["MATCHED_MARK"]]:
                return ["background-color: #e2efda"] * len(row)
            elif val in [t["status_labels"]["MATCHED_FALLBACK"], t["status_labels"]["ROUNDING_MATCH"], t["status_labels"]["VENDOR_SUM_MATCH"]]:
                return ["background-color: #ddebf7"] * len(row)
            elif val == t["status_labels"]["NON_DEDUCTIBLE_VAT"]:
                return ["background-color: #ededfc"] * len(row)
            elif val in [t["status_labels"]["REVERSE_CHARGE_VAT"], t["status_labels"]["UTILITY_TOTAL_DIFF"], t["status_labels"]["FX_DIFFERENCE"]]:
                return ["background-color: #e6f4ea"] * len(row)
            elif val == t["status_labels"]["RETAIL_EXPENSE"]:
                return ["background-color: #f2f2f2"] * len(row)
            elif val in [t["status_labels"]["DISCREPANCY"], t["status_labels"]["ADVANCE_OFFSET_DIFF"]]:
                return ["background-color: #fff2cc"] * len(row)
            elif val in [t["status_labels"]["CUTOFF_WARNING"], t["status_labels"]["PRIOR_PERIOD_CUTOFF"], t["status_labels"]["VAT_MISMATCH_WARNING"]]:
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
        st.download_button(
            label=(
                f"📥 Λήψη Μορφοποιημένης Έκθεσης Ελέγχου ({file_suffix}) (.xlsx)"
                if selected_lang == "el"
                else f"📥 Download Formatted Executive Audit Report ({file_suffix}) (.xlsx)"
            ),
            data=excel_bytes,
            file_name=f"reconciliation_audit_report_{file_suffix}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary"
        )

finally:
    # Immediately purge all temporary files from disk
    for tmp_path in temp_files_to_cleanup:
        if tmp_path and os.path.exists(tmp_path):
            try:
                os.remove(tmp_path)
            except OSError:
                pass
