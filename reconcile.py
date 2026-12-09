import os
import re
import difflib
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# Dictionary mapping common Greek & English ERP / myDATA headers to standard internal names
COLUMN_ALIASES = {
    "invoice_id": "invoice_id",
    "αριθμος παραστατικου": "invoice_id",
    "α/α παραστατικου": "invoice_id",
    "παραστατικο": "invoice_id",
    "σειρα/αριθμος": "invoice_id",
    "αριθμος": "invoice_id",
    "series": "series",
    "σειρα": "series",
    "σειρα παραστατικου": "series",
    "seira": "series",
    "mark_id": "mark_id",
    "μαρκ": "mark_id",
    "μ.αρ.κ.": "mark_id",
    "μ.αρ.κ": "mark_id",
    "mark": "mark_id",
    "branch_id": "branch_id",
    "εγκατασταση": "branch_id",
    "εγκατασταση εκδοτη": "branch_id",
    "υποκαταστημα": "branch_id",
    "branch": "branch_id",
    "currency": "currency",
    "νομισμα": "currency",
    "κωδικος νομισματος": "currency",
    "invoice_type": "invoice_type",
    "τυπος παραστατικου": "invoice_type",
    "ειδος παραστατικου": "invoice_type",
    "τυπος": "invoice_type",
    "status_raw": "status_raw",
    "κατασταση": "status_raw",
    "κατασταση παραστατικου": "status_raw",
    "status": "status_raw",
    "vendor_vat": "vendor_vat",
    "αφμ": "vendor_vat",
    "αφμ εκδοτη": "vendor_vat",
    "αφμ αντισυμβαλλομενου": "vendor_vat",
    "αφμ προμηθευτη": "vendor_vat",
    "vendor_name": "vendor_name",
    "επωνυμια": "vendor_name",
    "επωνυμια εκδοτη": "vendor_name",
    "προμηθευτης": "vendor_name",
    "date": "date",
    "ημερομηνια": "date",
    "ημερομηνια εκδοσης": "date",
    "ημ/νια": "date",
    "net_amount": "net_amount",
    "καθαρη αξια": "net_amount",
    "καθαρο ποσο": "net_amount",
    "αξια προ φπα": "net_amount",
    "vat_amount": "vat_amount",
    "αξια φπα": "vat_amount",
    "ποσο φπα": "vat_amount",
    "φπα": "vat_amount",
    "withholding_tax": "withholding_tax",
    "παρακρατηση": "withholding_tax",
    "παρακρατηση φορου": "withholding_tax",
    "παρακρατουμενοι φοροι": "withholding_tax",
    "φμυ": "withholding_tax",
    "total_amount": "total_amount",
    "συνολικη αξια": "total_amount",
    "συνολο": "total_amount",
    "τελικο ποσο": "total_amount",
}

UTILITY_VATS = {
    "090000045",  # ΔΕΗ
    "094493766",  # COSMOTE
    "094019245",  # ΟΤΕ
    "094349850",  # VODAFONE
    "099936189",  # NOVA
    "094079101",  # ΕΥΔΑΠ
    "094079124",  # ΕΥΑΘ
    "094048506",  # METLEN / PROTERGIA
    "099362221",  # ΗΡΩΝ
    "099554790",  # ELPEDISON
    "094513031",  # ΦΥΣΙΚΟ ΑΕΡΙΟ ΕΛΛΗΝΙΚΗΣ ΕΤΑΙΡΕΙΑΣ
}

UTILITY_NAME_PATTERN = r"(δεη|ευδαπ|ευαθ|δευα|cosmote|οτε|vodafone|nova|ηρων|protergia|elpedison|φυσικο αεριο|ενεργει|τηλεπικοιν|υδρευσ)"

# Bilingual translations for the exported Excel report
REPORT_TEXTS = {
    "en": {
        "sheet_summary": "Executive_Summary",
        "sheet_detail": "Detailed_Audit_Trail",
        "title": "ERP vs. myDATA AUTOMATED AUDIT SUMMARY",
        "metric_col": "Audit Metric",
        "value_col": "Value",
        "dq_col": "Data Quality, Cancelled, Internal & Duplicate Warnings",
        "metrics": [
            "Total Active Invoices Reviewed",
            "Reconciliation Match Rate (%)",
            "Total Absolute VAT Discrepancy (EUR)",
            "Unsubmitted ERP Net Amount (Missing in myDATA)",
            "Unrecorded myDATA Net Amount (Missing in ERP)",
            "Data Quality & System Warnings",
        ],
        "status_labels": {
            "MATCHED": "MATCHED",
            "MATCHED_MARK": "MATCHED_BY_MARK",
            "MATCHED_FALLBACK": "MATCHED_FALLBACK",
            "ROUNDING_MATCH": "ROUNDING_DIFF_MATCH",
            "NON_DEDUCTIBLE_VAT": "TOTAL_MATCH_VAT_DIFF",
            "REVERSE_CHARGE_VAT": "REVERSE_CHARGE_VAT",
            "RETAIL_EXPENSE": "RETAIL_EXPENSE_NO_VAT_ID",
            "UTILITY_TOTAL_DIFF": "UTILITY_CARRY_FORWARD_DIFF",
            "ADVANCE_OFFSET_DIFF": "ADVANCE_SETTLEMENT_DIFF",
            "FX_DIFFERENCE": "FX_EXCHANGE_DIFF",
            "VENDOR_SUM_MATCH": "VENDOR_BATCH_SUM_MATCH",
            "VAT_MISMATCH_WARNING": "WRONG_VENDOR_VAT_CARD",
            "PRIOR_PERIOD_CUTOFF": "PRIOR_PERIOD_CUTOFF",
            "DISCREPANCY": "DISCREPANCY",
            "CUTOFF_WARNING": "CUTOFF_WARNING",
            "MISSING_IN_MYDATA": "MISSING_IN_MYDATA",
            "MISSING_IN_ERP": "MISSING_IN_ERP",
        },
        "columns": {
            "status": "Status",
            "vendor_vat": "Vendor VAT",
            "vendor_name": "Vendor Name",
            "invoice_id_erp": "Invoice ID (ERP)",
            "invoice_id_mydata": "Invoice ID (myDATA)",
            "date_erp": "Date (ERP)",
            "date_mydata": "Date (myDATA)",
            "net_amount_erp": "Net Amount (ERP)",
            "net_amount_mydata": "Net Amount (myDATA)",
            "net_diff": "Net Diff",
            "vat_amount_erp": "VAT (ERP)",
            "vat_amount_mydata": "VAT (myDATA)",
            "vat_diff": "VAT Diff",
            "withholding_tax_erp": "Withholding Tax (ERP)",
            "withholding_tax_mydata": "Withholding Tax (myDATA)",
            "wht_diff": "WHT Diff",
            "audit_notes": "Audit Notes",
        },
    },
    "el": {
        "sheet_summary": "Συνοπτικη_Εκθεση",
        "sheet_detail": "Αναλυτικος_Ελεγχος",
        "title": "ΑΥΤΟΜΑΤΟΠΟΙΗΜΕΝΗ ΕΚΘΕΣΗ ΕΛΕΓΧΟΥ ERP vs. myDATA",
        "metric_col": "Δείκτης Ελέγχου (KPI)",
        "value_col": "Τιμή",
        "dq_col": "Προειδοποιήσεις Ποιότητας, Ακυρωμένων, Εσωτερικών Άρθρων & Διπλοεγγραφών",
        "metrics": [
            "Σύνολο Ενεργών Παραστατικών",
            "Ποσοστό Συμφωνίας (%)",
            "Συνολική Απόκλιση ΦΠΑ (€)",
            "Αδιαβίβαστη Καθαρή Αξία ERP (Λείπουν από myDATA)",
            "Ακαταχώρητη Καθαρή Αξία myDATA (Λείπουν από ERP)",
            "Εντοπισμένες Προειδοποιήσεις Συστήματος",
        ],
        "status_labels": {
            "MATCHED": "ΣΥΜΦΩΝΕΙ",
            "MATCHED_MARK": "ΣΥΜΦΩΝΕΙ (ΜΕΣΩ Μ.ΑΡ.Κ.)",
            "MATCHED_FALLBACK": "ΣΥΜΦΩΝΕΙ (ΜΕΣΩ ΑΦΜ/ΠΟΣΟΥ)",
            "ROUNDING_MATCH": "ΣΥΜΦΩΝΕΙ (ΣΤΡΟΓΓΥΛΟΠΟΙΗΣΗ)",
            "NON_DEDUCTIBLE_VAT": "ΣΥΜΦΩΝΙΑ ΣΥΝΟΛΟΥ (ΜΗ ΕΚΠΙΠΤ. ΦΠΑ)",
            "REVERSE_CHARGE_VAT": "ΑΝΤΙΣΤΡΟΦΗ ΕΠΙΒΑΡΥΝΣΗ ΦΠΑ (ΧΡΕΩΠΙΣΤ.)",
            "RETAIL_EXPENSE": "ΕΞΟΔΟ ΛΙΑΝΙΚΗΣ (ΧΩΡΙΣ ΑΦΜ ΕΚΔΟΤΗ)",
            "UTILITY_TOTAL_DIFF": "ΔΙΑΦΟΡΑ ΠΛΗΡΩΤΕΟΥ ΔΕΚΟ (ΥΠΟΛΟΙΠΟ/ΔΤ)",
            "ADVANCE_OFFSET_DIFF": "ΔΙΑΦΟΡΑ ΕΚΚΑΘΑΡΙΣΗΣ ΠΡΟΚΑΤΑΒΟΛΗΣ",
            "FX_DIFFERENCE": "ΣΥΝΑΛΛΑΓΜΑΤΙΚΗ ΔΙΑΦΟΡΑ (FX)",
            "VENDOR_SUM_MATCH": "ΣΥΜΦΩΝΙΑ ΥΠΟΛΟΙΠΟΥ ΠΡΟΜΗΘΕΥΤΗ (ΣΥΓΚΕΝΤΡ.)",
            "VAT_MISMATCH_WARNING": "ΛΑΘΟΣ ΚΑΡΤΕΛΑ / ΑΦΜ ΠΡΟΜΗΘΕΥΤΗ",
            "PRIOR_PERIOD_CUTOFF": "ΠΙΘΑΝΗ ΜΕΤΑΦΟΡΑ ΠΡΟΗΓ. ΠΕΡΙΟΔΟΥ",
            "DISCREPANCY": "ΑΠΟΚΛΙΣΗ ΠΟΣΩΝ",
            "CUTOFF_WARNING": "ΠΡΟΕΙΔΟΠΟΙΗΣΗ ΗΜ/ΝΙΑΣ (CUT-OFF)",
            "MISSING_IN_MYDATA": "ΛΕΙΠΕΙ ΑΠΟ myDATA",
            "MISSING_IN_ERP": "ΛΕΙΠΕΙ ΑΠΟ ERP",
        },
        "columns": {
            "status": "Κατάσταση Ελέγχου",
            "vendor_vat": "ΑΦΜ Προμηθευτή",
            "vendor_name": "Επωνυμία Προμηθευτή",
            "invoice_id_erp": "Αρ. Παραστατικού (ERP)",
            "invoice_id_mydata": "Αρ. Παραστατικού (myDATA)",
            "date_erp": "Ημερομηνία (ERP)",
            "date_mydata": "Ημερομηνία (myDATA)",
            "net_amount_erp": "Καθαρή Αξία (ERP)",
            "net_amount_mydata": "Καθαρή Αξία (myDATA)",
            "net_diff": "Διαφορά Καθαρής",
            "vat_amount_erp": "ΦΠΑ (ERP)",
            "vat_amount_mydata": "ΦΠΑ (myDATA)",
            "vat_diff": "Διαφορά ΦΠΑ",
            "withholding_tax_erp": "Παρακράτηση (ERP)",
            "withholding_tax_mydata": "Παρακράτηση (myDATA)",
            "wht_diff": "Διαφορά Παρακράτησης",
            "audit_notes": "Σημειώσεις Ελέγχου",
        },
    },
}


def strip_greek_accents(text: str) -> str:
    accents = str.maketrans("άέήίόύώΆΈΉΊΌΎΏϊϋΐΰ", "αεηιουωΑΕΗΙΟΥΩιυιυ")
    return re.sub(r"\s+", " ", str(text).strip().translate(accents)).lower()


def parse_localized_number(val) -> float:
    if pd.isna(val) or str(val).strip() == "":
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)
    s = re.sub(r"[€$\s]", "", str(val).strip())
    if "." in s and "," in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        s = s.replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return 0.0


def normalize_invoice_id(inv_id: str) -> str:
    """
    Cleans spaces/dashes/slashes and unifies Greek/Latin lookalike letters (homoglyphs),
    while strictly preserving all zeros defined by the supplier (e.g., 'TPY-00023' -> 'ΤΠΥ00023').
    """
    if pd.isna(inv_id):
        return ""
    cleaned = re.sub(r"[^A-Za-zΑ-Ωα-ω0-9]", "", str(inv_id)).upper()
    homoglyphs = str.maketrans("ABEHIKMNOPTXYZ", "ΑΒΕΗΙΚΜΝΟΠΤΧΥΖ")
    return cleaned.translate(homoglyphs)


def sniff_unmapped_columns(df: pd.DataFrame, used_targets: set) -> dict:
    """
    Inspects column values (content sniffing) to detect 'series' and 'invoice_id'
    when column headers have completely unrecognized names.
    """
    inferred_map = {}
    for col in df.columns:
        if col in used_targets:
            continue
        sample = df[col].dropna().astype(str).str.strip()
        sample = sample[sample != ""]
        if sample.empty:
            continue

        if "series" not in used_targets:
            is_series_val = sample.str.match(r"^[A-Za-zΑ-Ωα-ω]{1,5}$")
            if is_series_val.mean() >= 0.80:
                inferred_map[col] = "series"
                used_targets.add("series")
                continue

        if "invoice_id" not in used_targets:
            is_seq_num = sample.str.match(r"^\d{1,8}$")
            is_alphanum_id = sample.str.match(r"^[A-Za-zΑ-Ωα-ω]{1,6}[-/\s]?\d{1,10}$")
            if (is_seq_num | is_alphanum_id).mean() >= 0.80:
                inferred_map[col] = "invoice_id"
                used_targets.add("invoice_id")
                continue

    return inferred_map


def load_and_standardize_file(filepath: str) -> pd.DataFrame:
    ext = os.path.splitext(filepath)[1].lower()
    if ext in [".xlsx", ".xls"]:
        df = pd.read_excel(filepath, dtype=str)
    else:
        for enc in ["utf-8-sig", "windows-1253", "latin1"]:
            try:
                df = pd.read_csv(filepath, dtype=str, encoding=enc, sep=None, engine="python")
                break
            except UnicodeDecodeError:
                continue
        else:
            raise ValueError(f"Could not decode file encoding for {filepath}")

    rename_map = {}
    known_aliases = list(COLUMN_ALIASES.keys())
    used_targets = set()

    for col in df.columns:
        clean_col = strip_greek_accents(col)
        if clean_col in COLUMN_ALIASES:
            target = COLUMN_ALIASES[clean_col]
            if target not in used_targets:
                rename_map[col] = target
                used_targets.add(target)
        else:
            close_matches = difflib.get_close_matches(clean_col, known_aliases, n=1, cutoff=0.80)
            if close_matches:
                target = COLUMN_ALIASES[close_matches[0]]
                if target not in used_targets:
                    rename_map[col] = target
                    used_targets.add(target)

    df = df.rename(columns=rename_map)

    if "invoice_id" not in df.columns or "series" not in df.columns:
        sniffed_map = sniff_unmapped_columns(df, set(df.columns))
        if sniffed_map:
            df = df.rename(columns=sniffed_map)

    required = ["invoice_id", "vendor_vat", "net_amount", "vat_amount"]
    missing_cols = [c for c in required if c not in df.columns]
    if missing_cols:
        raise ValueError(
            f"Missing required columns in '{os.path.basename(filepath)}': {missing_cols}. "
            f"Detected columns: {list(df.columns)}"
        )

    # Merge separate 'series' and 'invoice_id' columns if both exist
    if "series" in df.columns:
        def merge_series_and_id(row):
            s = str(row["series"]).strip() if pd.notna(row["series"]) else ""
            inv = str(row["invoice_id"]).strip() if pd.notna(row["invoice_id"]) else ""
            if not s or s.lower() in ["nan", "none", "-", "ανευ", "άνευ"]:
                return inv
            clean_s = normalize_invoice_id(s)
            clean_inv = normalize_invoice_id(inv)
            if clean_s and clean_inv.startswith(clean_s):
                return inv
            return f"{s}-{inv}"

        df["invoice_id"] = df.apply(merge_series_and_id, axis=1)

    for opt_col in ["vendor_name", "date", "invoice_type", "status_raw", "mark_id", "branch_id", "currency"]:
        if opt_col not in df.columns:
            df[opt_col] = ""
        else:
            df[opt_col] = df[opt_col].fillna("").str.strip()

    df["mark_id"] = df["mark_id"].str.replace(r"\.0$", "", regex=True)
    df["branch_id"] = df["branch_id"].str.replace(r"\.0$", "", regex=True)
    df["currency"] = df["currency"].str.upper()

    if "withholding_tax" not in df.columns:
        df["withholding_tax"] = 0.0

    df["vendor_vat"] = df["vendor_vat"].fillna("").str.strip().str.upper().str.replace(r"\.0$", "", regex=True)

    for num_col in ["net_amount", "vat_amount", "withholding_tax"]:
        df[num_col] = df[num_col].apply(parse_localized_number)

    if "total_amount" in df.columns:
        df["total_amount"] = df["total_amount"].apply(parse_localized_number)
    else:
        df["total_amount"] = (df["net_amount"] + df["vat_amount"] - df["withholding_tax"]).round(2)

    parsed_dates = pd.to_datetime(df["date"], dayfirst=True, errors="coerce")
    df["date"] = parsed_dates.dt.strftime("%Y-%m-%d").fillna(df["date"].astype(str).str.strip())

    return df


def is_retail_receipt(row) -> bool:
    clean_type = strip_greek_accents(row.get("invoice_type", ""))
    norm_id = str(row.get("norm_inv_id", ""))
    vat = str(row.get("vendor_vat", "")).strip()
    total = abs(float(row.get("total_amount", 0.0)))

    retail_type_pattern = r"(^11\.1$|^11\.2$|αλπ|απυ|λιανικ|receipt)"
    retail_id_pattern = r"^(ΑΛΠ|ΑΠΥ)"

    if re.search(retail_type_pattern, clean_type) or re.search(retail_id_pattern, norm_id):
        return True
    if vat in ["", "000000000", "999999999"] and total <= 100.0:
        return True
    return False


def is_utility_or_telecom(vat: str, name: str) -> bool:
    if str(vat).strip() in UTILITY_VATS:
        return True
    clean_name = strip_greek_accents(name)
    return bool(re.search(UTILITY_NAME_PATTERN, clean_name))


def preprocess_business_rules(df: pd.DataFrame, source_name: str, lang: str = "en") -> tuple:
    warnings = []
    working_df = df.copy()

    # 1. Exclude Cancelled / Rejected records
    clean_status = working_df["status_raw"].apply(strip_greek_accents)
    cancel_pattern = r"(ακυρ|απορριφ|διαγρ|αντιλογ|μη εγκυρ|cancel|reject|void|akyr)"
    is_cancelled = clean_status.str.contains(cancel_pattern, regex=True, na=False)

    if is_cancelled.any():
        for _, row in working_df[is_cancelled].iterrows():
            msg = (
                f"[{source_name}] Εξαιρέθηκε ακυρωμένο/απορριφθέν παραστατικό: {row['invoice_id']} (ΑΦΜ {row['vendor_vat']})"
                if lang == "el"
                else f"[{source_name}] Excluded cancelled/rejected invoice: {row['invoice_id']} (VAT {row['vendor_vat']})"
            )
            warnings.append(msg)
        working_df = working_df[~is_cancelled].copy()

    # 2. Exclude Internal Journal Entries (Payroll, EFKA, Depreciation, Bank Fees)
    clean_type = working_df["invoice_type"].apply(strip_greek_accents)
    clean_vendor = working_df["vendor_name"].apply(strip_greek_accents)
    internal_pattern = r"(^17\.[3-6]$|μισθοδοσ|εφκα|ικα|αποσβεσ|τοκοι|προμηθειες τραπ|λογιστικο αρθρο|payroll|depreciation)"
    is_internal = clean_type.str.contains(internal_pattern, regex=True, na=False) | clean_vendor.str.contains(
        internal_pattern, regex=True, na=False
    )

    if is_internal.any():
        for _, row in working_df[is_internal].iterrows():
            msg = (
                f"[{source_name}] Εξαιρέθηκε εσωτερικό λογιστικό άρθρο (Μισθοδοσία/ΕΦΚΑ/Τράπεζα): {row['invoice_id']} ({row['vendor_name']})"
                if lang == "el"
                else f"[{source_name}] Excluded internal accounting journal entry: {row['invoice_id']} ({row['vendor_name']})"
            )
            warnings.append(msg)
        working_df = working_df[~is_internal].copy()

    # 3. Harmonize Credit Notes to negative amounts (-abs)
    clean_type_rem = working_df["invoice_type"].apply(strip_greek_accents)
    credit_type_pattern = r"(^5\.1$|^5\.2$|πιστ|πτ|credit)"
    credit_id_pattern = r"^(ΠΤ|ΠΙΣΤ|CR)"

    is_credit = clean_type_rem.str.contains(credit_type_pattern, regex=True, na=False) | working_df[
        "norm_inv_id"
    ].str.contains(credit_id_pattern, regex=True, na=False)

    if is_credit.any():
        for col in ["net_amount", "vat_amount", "withholding_tax", "total_amount"]:
            working_df.loc[is_credit, col] = -working_df.loc[is_credit, col].abs()

    # 4. Flag Retail Receipts & prevent blank/000000000 VAT collisions
    working_df["is_retail"] = working_df.apply(is_retail_receipt, axis=1)
    mask_retail_no_vat = working_df["is_retail"] & working_df["vendor_vat"].isin(["", "000000000", "999999999"])
    working_df.loc[mask_retail_no_vat, "vendor_vat"] = (
        "RETAIL_" + working_df.loc[mask_retail_no_vat].index.astype(str)
    )

    return working_df, warnings


def validate_and_consolidate_records(df: pd.DataFrame, source_name: str, lang: str = "en") -> tuple:
    """
    1. Checks Greek (9-digit) & EU VIES VAT format.
    2. Drops exact duplicates.
    3. Groups by (norm_inv_id + vendor_vat + branch_id + date) so multi-branch or different-date
       invoices from the same vendor NEVER merge together, while mixed-VAT lines on the same invoice sum properly.
    """
    warnings = []

    vat_regex = r"^(\d{9}|[A-Z]{2}[A-Z0-9]{8,12})$"
    non_retail_df = df[~df["is_retail"]]
    invalid_vats = non_retail_df[~non_retail_df["vendor_vat"].str.match(vat_regex, na=False)]
    for _, row in invalid_vats.iterrows():
        msg = (
            f"[{source_name}] Μη έγκυρο Ελληνικό/ΕΕ ΑΦΜ ({row['vendor_vat']}) στο παραστατικό {row['invoice_id']}"
            if lang == "el"
            else f"[{source_name}] Invalid Greek/EU VAT format ({row['vendor_vat']}) on invoice {row['invoice_id']}"
        )
        warnings.append(msg)

    dup_subset = ["norm_inv_id", "vendor_vat", "branch_id", "date", "net_amount", "vat_amount"]
    true_dups = df[df.duplicated(subset=dup_subset, keep=False)]
    for _, row in true_dups.iterrows():
        msg = (
            f"[{source_name}] Διπλοεγγραφή παραστατικού ({row['invoice_id']}) για ΑΦΜ {row['vendor_vat']} (ποσό {row['net_amount']:.2f} €)"
            if lang == "el"
            else f"[{source_name}] Duplicate invoice entry ({row['invoice_id']}) for VAT {row['vendor_vat']} (net {row['net_amount']:.2f} EUR)"
        )
        warnings.append(msg)

    deduped_df = df.drop_duplicates(subset=dup_subset, keep="first").copy()

    group_cols = ["norm_inv_id", "vendor_vat", "branch_id", "date"]
    multi_line_counts = deduped_df.groupby(group_cols).size()
    multi_invoices = multi_line_counts[multi_line_counts > 1]
    for (inv_key, vat_key, br_key, dt_key), count in multi_invoices.items():
        orig_id = deduped_df.loc[
            (deduped_df["norm_inv_id"] == inv_key) & (deduped_df["vendor_vat"] == vat_key), "invoice_id"
        ].iloc[0]
        msg = (
            f"[{source_name}] Αθροίστηκαν {count} γραμμές συντελεστών ΦΠΑ για το παραστατικό {orig_id} (ΑΦΜ {vat_key})"
            if lang == "el"
            else f"[{source_name}] Consolidated {count} mixed-VAT lines for invoice {orig_id} (VAT {vat_key})"
        )
        warnings.append(msg)

    consolidated_df = (
        deduped_df.groupby(group_cols, as_index=False)
        .agg({
            "invoice_id": "first",
            "invoice_type": "first",
            "vendor_name": "first",
            "mark_id": "first",
            "currency": "first",
            "is_retail": "max",
            "net_amount": "sum",
            "vat_amount": "sum",
            "withholding_tax": "sum",
            "total_amount": "sum",
        })
    )

    for col in ["net_amount", "vat_amount", "withholding_tax", "total_amount"]:
        consolidated_df[col] = consolidated_df[col].round(2)

    return consolidated_df, list(dict.fromkeys(warnings))


def format_excel_report(excel_path: str, lang: str = "en"):
    t = REPORT_TEXTS[lang]
    wb = load_workbook(excel_path)

    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True, size=11)
    title_font = Font(color="1F4E78", bold=True, size=14)

    green_fill = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
    blue_fill = PatternFill(start_color="DDEBF7", end_color="DDEBF7", fill_type="solid")
    purple_fill = PatternFill(start_color="EDEDFC", end_color="EDEDFC", fill_type="solid")
    teal_fill = PatternFill(start_color="E6F4EA", end_color="E6F4EA", fill_type="solid")
    gray_fill = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
    yellow_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
    orange_fill = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")
    red_fill = PatternFill(start_color="F8CBAD", end_color="F8CBAD", fill_type="solid")

    status_fills = {
        t["status_labels"]["MATCHED"]: green_fill,
        t["status_labels"]["MATCHED_MARK"]: green_fill,
        t["status_labels"]["MATCHED_FALLBACK"]: blue_fill,
        t["status_labels"]["ROUNDING_MATCH"]: blue_fill,
        t["status_labels"]["NON_DEDUCTIBLE_VAT"]: purple_fill,
        t["status_labels"]["REVERSE_CHARGE_VAT"]: teal_fill,
        t["status_labels"]["UTILITY_TOTAL_DIFF"]: teal_fill,
        t["status_labels"]["FX_DIFFERENCE"]: teal_fill,
        t["status_labels"]["VENDOR_SUM_MATCH"]: blue_fill,
        t["status_labels"]["RETAIL_EXPENSE"]: gray_fill,
        t["status_labels"]["ADVANCE_OFFSET_DIFF"]: yellow_fill,
        t["status_labels"]["DISCREPANCY"]: yellow_fill,
        t["status_labels"]["VAT_MISMATCH_WARNING"]: orange_fill,
        t["status_labels"]["PRIOR_PERIOD_CUTOFF"]: orange_fill,
        t["status_labels"]["CUTOFF_WARNING"]: orange_fill,
        t["status_labels"]["MISSING_IN_MYDATA"]: red_fill,
        t["status_labels"]["MISSING_IN_ERP"]: red_fill,
    }

    thin_border = Border(
        left=Side(style="thin", color="D9D9D9"),
        right=Side(style="thin", color="D9D9D9"),
        top=Side(style="thin", color="D9D9D9"),
        bottom=Side(style="thin", color="D9D9D9"),
    )

    ws_sum = wb[t["sheet_summary"]]
    ws_sum["A1"].font = title_font
    for row in ws_sum.iter_rows(min_row=3, max_row=ws_sum.max_row):
        first_val = str(row[0].value or "")
        is_header = (row[0].row == 3) or (first_val in [t["dq_col"], t["columns"]["status"]])
        for cell in row:
            cell.border = thin_border
            if is_header:
                cell.fill = header_fill
                cell.font = header_font

    ws_det = wb[t["sheet_detail"]]
    status_header = t["columns"]["status"]
    status_col_idx = None
    for idx, cell in enumerate(ws_det[1], 1):
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        if cell.value == status_header:
            status_col_idx = idx

    for row in ws_det.iter_rows(min_row=2, max_row=ws_det.max_row):
        status_val = row[status_col_idx - 1].value if status_col_idx else None
        fill = status_fills.get(status_val)
        for cell in row:
            cell.border = thin_border
            if fill:
                cell.fill = fill

    for ws in [ws_sum, ws_det]:
        for col in ws.columns:
            max_len = 0
            col_letter = get_column_letter(col[0].column)
            for cell in col:
                val = str(cell.value or "")
                if len(val) > max_len and cell.row != 1:
                    max_len = len(val)
            ws.column_dimensions[col_letter].width = min(max(max_len + 4, 14), 55)

    wb.save(excel_path)


def run_reconciliation(
    erp_file: str,
    mydata_file: str,
    output_excel: str,
    lang: str = "en",
    amount_tolerance: float = 0.05,
) -> list:
    """
    Runs multi-stage reconciliation with configurable rounding tolerance (default 0.05 EUR).
    """
    t = REPORT_TEXTS[lang]

    erp_df = load_and_standardize_file(erp_file)
    mydata_df = load_and_standardize_file(mydata_file)

    erp_df["norm_inv_id"] = erp_df["invoice_id"].apply(normalize_invoice_id)
    mydata_df["norm_inv_id"] = mydata_df["invoice_id"].apply(normalize_invoice_id)

    erp_df, erp_rule_warnings = preprocess_business_rules(erp_df, "ERP", lang)
    mydata_df, mydata_rule_warnings = preprocess_business_rules(mydata_df, "myDATA", lang)

    erp_clean, erp_dq_warnings = validate_and_consolidate_records(erp_df, "ERP", lang)
    mydata_clean, mydata_dq_warnings = validate_and_consolidate_records(mydata_df, "myDATA", lang)

    dq_warnings = list(dict.fromkeys(erp_rule_warnings + mydata_rule_warnings + erp_dq_warnings + mydata_dq_warnings))

    # Collect Advance Payment / Settlement invoice net amounts per vendor (#10)
    advance_pattern = r"(^1\.5$|^2\.4$|προκαταβολ|εκκαθαρισ|advance|deposit)"
    advances_by_vat = {}
    for df_src in [erp_clean, mydata_clean]:
        clean_t = df_src["invoice_type"].apply(strip_greek_accents)
        is_adv = clean_t.str.contains(advance_pattern, regex=True, na=False)
        for _, r in df_src[is_adv].iterrows():
            vat = str(r["vendor_vat"])
            advances_by_vat.setdefault(vat, set()).add(round(abs(float(r["net_amount"])), 2))

    # Stage 0: Exact Match by AADE M.AR.K. ID if available on both sides (#2)
    erp_unmatched = erp_clean.copy()
    mydata_unmatched = mydata_clean.copy()
    matched_records = []

    has_marks = (erp_unmatched["mark_id"] != "").any() and (mydata_unmatched["mark_id"] != "").any()
    if has_marks:
        erp_with_mark = erp_unmatched[erp_unmatched["mark_id"] != ""]
        my_with_mark = mydata_unmatched[mydata_unmatched["mark_id"] != ""]
        mark_merged = pd.merge(
            erp_with_mark,
            my_with_mark,
            on="mark_id",
            how="inner",
            suffixes=("_erp", "_mydata"),
        )
        if not mark_merged.empty:
            matched_marks = set(mark_merged["mark_id"])
            mark_merged["vendor_vat"] = mark_merged["vendor_vat_erp"]
            mark_merged["norm_inv_id"] = mark_merged["norm_inv_id_erp"]
            mark_merged["_merge"] = "mark_both"
            matched_records.append(mark_merged)
            erp_unmatched = erp_unmatched[~erp_unmatched["mark_id"].isin(matched_marks)].copy()
            mydata_unmatched = mydata_unmatched[~mydata_unmatched["mark_id"].isin(matched_marks)].copy()

    # Stage 1: Primary Outer Join on normalized Invoice ID + Vendor VAT
# Stage 1: Primary Join on normalized Invoice ID + Vendor VAT + Branch ID (1a) with fallback without Branch ID (1b)
    erp_unmatched["_row_id"] = erp_unmatched.index
    mydata_unmatched["_row_id"] = mydata_unmatched.index

    # 1α. Ακριβής ταύτιση με branch_id (αποτρέπει 2x2 μίξη υποκαταστημάτων με ίδιο αριθμό παραστατικού)
    s1_exact = pd.merge(
        erp_unmatched,
        mydata_unmatched,
        on=["norm_inv_id", "vendor_vat", "branch_id"],
        how="inner",
        suffixes=("_erp", "_mydata"),
    )
    if not s1_exact.empty:
        s1_exact["_merge"] = "both"

    erp_s1_rem = erp_unmatched[~erp_unmatched["_row_id"].isin(set(s1_exact["_row_id_erp"]))].drop(columns=["_row_id"])
    my_s1_rem = mydata_unmatched[~mydata_unmatched["_row_id"].isin(set(s1_exact["_row_id_mydata"]))].drop(columns=["_row_id"])
    s1_exact = s1_exact.drop(columns=["_row_id_erp", "_row_id_mydata"])

    # 1β. Δευτερεύον outer join (norm_inv_id + vendor_vat) για όσα είχαν κενό/διαφορετικό branch_id
    s1_rest = pd.merge(
        erp_s1_rem,
        my_s1_rem,
        on=["norm_inv_id", "vendor_vat"],
        how="outer",
        suffixes=("_erp", "_mydata"),
        indicator=True,
    )

    merged_s1 = pd.concat([s1_exact, s1_rest], ignore_index=True)

    if matched_records:
        merged = pd.concat(matched_records + [merged_s1], ignore_index=True)
    else:
        merged = merged_s1

    # Stage 2: Fallback Matching on (Vendor VAT + Date + Total Amount)
    left_only = merged[merged["_merge"] == "left_only"].copy()
    right_only = merged[merged["_merge"] == "right_only"].copy()

    fallback_matches = []
    matched_left_idx = set()
    matched_right_idx = set()

    for l_idx, l_row in left_only.iterrows():
        candidates = right_only[
            (~right_only.index.isin(matched_right_idx))
            & (right_only["vendor_vat"] == l_row["vendor_vat"])
            & (right_only["date_mydata"] == l_row["date_erp"])
            & ((right_only["total_amount_mydata"] - l_row["total_amount_erp"]).abs() <= amount_tolerance)
        ]
        if not candidates.empty:
            r_idx = candidates.index[0]
            r_row = candidates.loc[r_idx]
            matched_left_idx.add(l_idx)
            matched_right_idx.add(r_idx)

            combined = l_row.copy()
            for col in mydata_clean.columns:
                if col not in ["norm_inv_id", "vendor_vat"]:
                    target_col = f"{col}_mydata" if f"{col}_mydata" in combined else col
                    combined[target_col] = r_row[target_col]
            combined["_merge"] = "fallback_both"
            fallback_matches.append(combined)

    # Stage 3: Fallback Matching on (Normalized Invoice ID + Date + Total Amount) with DIFFERENT VAT (#9)
    rem_left = left_only[~left_only.index.isin(matched_left_idx)]
    rem_right = right_only[~right_only.index.isin(matched_right_idx)]

    for l_idx, l_row in rem_left.iterrows():
        if not l_row["norm_inv_id"] or str(l_row.get("vendor_vat", "")).startswith("RETAIL_"):
            continue
        candidates = rem_right[
            (~rem_right.index.isin(matched_right_idx))
            & (rem_right["norm_inv_id"] == l_row["norm_inv_id"])
            & (rem_right["date_mydata"] == l_row["date_erp"])
            & ((rem_right["total_amount_mydata"] - l_row["total_amount_erp"]).abs() <= amount_tolerance)
        ]
        if not candidates.empty:
            r_idx = candidates.index[0]
            r_row = candidates.loc[r_idx]
            matched_left_idx.add(l_idx)
            matched_right_idx.add(r_idx)

            combined = l_row.copy()
            for col in mydata_clean.columns:
                if col not in ["norm_inv_id"]:
                    target_col = f"{col}_mydata" if f"{col}_mydata" in combined else col
                    combined[target_col] = r_row[target_col]
            combined["vendor_vat_mydata_diff"] = r_row["vendor_vat"]
            combined["_merge"] = "vat_mismatch_both"
            fallback_matches.append(combined)

    if fallback_matches:
        remaining = merged.drop(index=list(matched_left_idx | matched_right_idx))
        merged = pd.concat([remaining, pd.DataFrame(fallback_matches)], ignore_index=True)

    # Stage 4: Vendor-Level Batch Sum Reconciliation for remaining unmatched rows (#3)
    unmatched_l = merged[merged["_merge"] == "left_only"]
    unmatched_r = merged[merged["_merge"] == "right_only"]
    batch_matched_vats = set()

    if not unmatched_l.empty and not unmatched_r.empty:
        l_sums = unmatched_l.groupby("vendor_vat")["total_amount_erp"].sum()
        r_sums = unmatched_r.groupby("vendor_vat")["total_amount_mydata"].sum()
        common_vats = l_sums.index.intersection(r_sums.index)
        for v in common_vats:
            if not str(v).startswith("RETAIL_") and abs(l_sums[v] - r_sums[v]) <= amount_tolerance:
                batch_matched_vats.add(v)

    # Restore clean display for retail placeholder VAT IDs
    merged["vendor_vat"] = merged["vendor_vat"].str.replace(r"^RETAIL_\d+$", "000000000", regex=True)

    merged["vendor_name"] = merged["vendor_name_erp"].replace("", pd.NA).fillna(merged["vendor_name_mydata"]).fillna("")
    merged["net_diff"] = (merged["net_amount_erp"].fillna(0) - merged["net_amount_mydata"].fillna(0)).round(2)
    merged["vat_diff"] = (merged["vat_amount_erp"].fillna(0) - merged["vat_amount_mydata"].fillna(0)).round(2)
    merged["wht_diff"] = (merged["withholding_tax_erp"].fillna(0) - merged["withholding_tax_mydata"].fillna(0)).round(2)
    merged["total_diff"] = (merged["total_amount_erp"].fillna(0) - merged["total_amount_mydata"].fillna(0)).round(2)

    def classify_row(row):
        raw_vat = str(row.get("vendor_vat", ""))

        if row["_merge"] == "left_only":
            if bool(row.get("is_retail_erp", False)):
                note = (
                    "Απόδειξη λιανικής/μικροέξοδο χωρίς ΑΦΜ εκδότη (δεν αναμένεται στις λήψεις εκδοτών myDATA - έλεγχος 14.30)."
                    if lang == "el"
                    else "Retail receipt / petty expense without buyer-linked VAT (expected absent from myDATA issuer feed)."
                )
                return "RETAIL_EXPENSE", note

            if raw_vat in batch_matched_vats:
                note = (
                    "Το συνολικό ποσό των αταίριαστων παραστατικών αυτού του ΑΦΜ συμφωνεί μεταξύ ERP & myDATA (πιθανό συγκεντρωτικό τιμολόγιο vs. επιμέρους)."
                    if lang == "el"
                    else "Total unmatched balance for this vendor VAT matches between ERP & myDATA (likely batch vs. individual invoices)."
                )
                return "VENDOR_SUM_MATCH", note

            # Check Prior-Period Cut-Off (first 15 days of January or quarter start) (#4)
            d_str = str(row.get("date_erp", ""))
            if re.match(r"^\d{4}-(01|04|07|10)-(0[1-9]|1[0-5])$", d_str):
                note = (
                    f"Καταχωρημένο στο ERP στις αρχές περιόδου ({d_str}) και λείπει από το τρέχον myDATA — ελέγξτε αν εκδόθηκε την προηγούμενη περίοδο/χρήση."
                    if lang == "el"
                    else f"Recorded in ERP at period start ({d_str}) and absent from current myDATA feed — check prior period/year issuance."
                )
                return "PRIOR_PERIOD_CUTOFF", note

            note = "Καταχωρημένο στο ERP αλλά δεν βρέθηκε στο myDATA." if lang == "el" else "Recorded in ERP but not submitted/found in myDATA."
            return "MISSING_IN_MYDATA", note

        elif row["_merge"] == "right_only":
            if raw_vat in batch_matched_vats:
                note = (
                    "Το συνολικό ποσό των αταίριαστων παραστατικών αυτού του ΑΦΜ συμφωνεί μεταξύ ERP & myDATA (πιθανό συγκεντρωτικό τιμολόγιο vs. επιμέρους)."
                    if lang == "el"
                    else "Total unmatched balance for this vendor VAT matches between ERP & myDATA (likely batch vs. individual invoices)."
                )
                return "VENDOR_SUM_MATCH", note

            note = "Βρέθηκε στο myDATA αλλά λείπει από τις εγγραφές του ERP." if lang == "el" else "Found in myDATA but missing from ERP accounting entries."
            return "MISSING_IN_ERP", note

        if row["_merge"] == "vat_mismatch_both":
            my_vat = row.get("vendor_vat_mydata_diff", "")
            note = (
                f"Ταυτίζονται Αριθμός, Ημερομηνία & Ποσό, αλλά διαφέρει το ΑΦΜ (ERP: {raw_vat} vs myDATA: {my_vat}) — έλεγχος καρτέλας προμηθευτή."
                if lang == "el"
                else f"Invoice ID, Date & Amount match, but Vendor VAT differs (ERP: {raw_vat} vs myDATA: {my_vat}) — verify vendor master record."
            )
            return "VAT_MISMATCH_WARNING", note

        # Check EU Reverse Charge / Article 39a
        is_eu_vat = bool(re.match(r"^[A-Z]{2}[A-Z0-9]{8,12}$", raw_vat))
        combined_types = f"{row.get('invoice_type_erp', '')} {row.get('invoice_type_mydata', '')}"
        is_rc_type = bool(re.search(r"(^14\.[1-4]$|39α|39a|ενδοκοιν|reverse)", strip_greek_accents(combined_types)))

        if (
            abs(row["net_diff"]) <= amount_tolerance
            and abs(row["vat_amount_mydata"]) <= 0.01
            and row["vat_amount_erp"] > 0.01
            and (is_eu_vat or is_rc_type)
        ):
            note = (
                f"Ταυτίζεται η καθαρή αξία ({row['net_amount_erp']:.2f} €). Ο ΦΠΑ ({row['vat_amount_erp']:.2f} €) στο ERP αφορά χρεωπίστωση ενδοκοινοτικής/άρθρου 39α."
                if lang == "el"
                else f"Net amount ({row['net_amount_erp']:.2f} EUR) matches. ERP VAT ({row['vat_amount_erp']:.2f} EUR) reflects EU/Article 39a reverse charge."
            )
            return "REVERSE_CHARGE_VAT", note

        # Check Utility / Telecom Carry-Forward Balance (#5)
        if (
            abs(row["net_diff"]) <= amount_tolerance
            and abs(row["vat_diff"]) <= amount_tolerance
            and abs(row["wht_diff"]) <= amount_tolerance
            and abs(row["total_diff"]) > amount_tolerance
        ):
            if is_utility_or_telecom(raw_vat, row.get("vendor_name", "")):
                note = (
                    f"Καθαρή & ΦΠΑ συμφωνούν απόλυτα. Η διαφορά στο πληρωτέο ({row['total_diff']:.2f} €) αφορά πιθανώς προηγούμενο ανεξόφλητο υπόλοιπο ή ΔΤ/ΕΡΤ λογαριασμού ΔΕΚΟ/Τηλεπικοινωνιών."
                    if lang == "el"
                    else f"Net & VAT match. Total payable variance ({row['total_diff']:.2f} EUR) likely reflects carry-forward balance or municipal fees on a utility/telecom bill."
                )
            else:
                note = (
                    f"Καθαρή & ΦΠΑ συμφωνούν, αλλά διαφέρει το τελικό πληρωτέο ({row['total_diff']:.2f} €) — έλεγχος λοιπών χρεώσεων εκτός ΦΠΑ."
                    if lang == "el"
                    else f"Net & VAT match, but total payable differs ({row['total_diff']:.2f} EUR) — check non-VAT charges."
                )
            return "UTILITY_TOTAL_DIFF", note

        # Check Non-Deductible VAT / Stamp Duty case
        if (
            (abs(row["net_diff"]) > amount_tolerance or abs(row["vat_diff"]) > amount_tolerance)
            and abs(row["total_diff"]) <= amount_tolerance
            and abs(row["wht_diff"]) <= amount_tolerance
        ):
            note = (
                f"Το συνολικό πληρωτέο ποσό ({row['total_amount_erp']:.2f} €) ταυτίζεται. Η διαφορά Καθαρής/ΦΠΑ οφείλεται πιθανώς σε μη εκπιπτόμενο ΦΠΑ ή χαρτόσημο."
                if lang == "el"
                else f"Total payable ({row['total_amount_erp']:.2f} EUR) matches. Net/VAT split variance likely due to non-deductible VAT or stamp duty."
            )
            return "NON_DEDUCTIBLE_VAT", note

        # Check Advance Payment Settlement Offset (#10)
        vendor_advances = advances_by_vat.get(raw_vat, set())
        abs_net_diff = round(abs(row["net_diff"]), 2)
        if abs_net_diff > amount_tolerance and any(abs(abs_net_diff - adv) <= amount_tolerance for adv in vendor_advances):
            note = (
                f"Η διαφορά καθαρής αξίας ({abs_net_diff:.2f} €) ταυτίζεται με τιμολόγιο προκαταβολής του ίδιου προμηθευτή — έλεγχος συμψηφισμού."
                if lang == "el"
                else f"Net variance ({abs_net_diff:.2f} EUR) matches a recorded advance/deposit invoice for this vendor — verify settlement offset."
            )
            return "ADVANCE_OFFSET_DIFF", note

        # Check Foreign Currency Exchange Difference (#11)
        curr_erp = str(row.get("currency_erp", "")).upper()
        curr_my = str(row.get("currency_mydata", "")).upper()
        is_fx = (curr_erp not in ["", "EUR", "€"] or curr_my not in ["", "EUR", "€"])
        if is_fx and abs(row["net_diff"]) > amount_tolerance and abs(row["vat_diff"]) <= amount_tolerance:
            note = (
                f"Πιθανή συναλλαγματική διαφορά ({row['net_diff']:.2f} €) λόγω μετατροπής ξένου νομίσματος ({curr_erp or curr_my}) σε διαφορετική ημερομηνία ισοτιμίας."
                if lang == "el"
                else f"Likely foreign exchange difference ({row['net_diff']:.2f} EUR) from converting foreign currency ({curr_erp or curr_my}) at different rates."
            )
            return "FX_DIFFERENCE", note

        issues = []
        if abs(row["net_diff"]) > amount_tolerance:
            issues.append(f"Διαφορά καθαρής αξίας ({row['net_diff']} €)" if lang == "el" else f"Net variance ({row['net_diff']} EUR)")
        if abs(row["vat_diff"]) > amount_tolerance:
            issues.append(f"Διαφορά ΦΠΑ ({row['vat_diff']} € - έλεγχος συντελεστή)" if lang == "el" else f"VAT variance ({row['vat_diff']} EUR - verify VAT rate)")
        if abs(row["wht_diff"]) > amount_tolerance:
            issues.append(f"Διαφορά παρακράτησης ({row['wht_diff']} €)" if lang == "el" else f"Withholding tax variance ({row['wht_diff']} EUR)")

        date_erp = str(row.get("date_erp", ""))
        date_my = str(row.get("date_mydata", ""))
        date_mismatch = (date_erp != date_my) and (date_erp not in ["", "nan", "NaT"]) and (date_my not in ["", "nan", "NaT"])

        if issues:
            if date_mismatch:
                issues.append(f"Διαφορά ημερομηνίας ({date_erp} vs {date_my})" if lang == "el" else f"Date mismatch ({date_erp} vs {date_my})")
            return "DISCREPANCY", " | ".join(issues)

        if date_mismatch:
            note = f"Τα ποσά συμφωνούν, αλλά διαφέρουν οι ημερομηνίες ({date_erp} vs {date_my}) - έλεγχος τριμήνου ΦΠΑ." if lang == "el" else f"Amounts match, but dates differ ({date_erp} vs {date_my}) - verify VAT cut-off period."
            return "CUTOFF_WARNING", note

        # Check Rounding Tolerance Match (#6)
        has_minor_rounding = (0.00 < abs(row["net_diff"]) <= amount_tolerance) or (0.00 < abs(row["vat_diff"]) <= amount_tolerance)
        if has_minor_rounding:
            note = (
                f"Συμφωνεί εντός ορίου στρογγυλοποίησης <= {amount_tolerance:.2f} € (Διαφορά καθαρής: {row['net_diff']} €, ΦΠΑ: {row['vat_diff']} €)."
                if lang == "el"
                else f"Matched within rounding tolerance <= {amount_tolerance:.2f} EUR (Net diff: {row['net_diff']}, VAT diff: {row['vat_diff']})."
            )
            return "ROUNDING_MATCH", note

        if row["_merge"] == "mark_both":
            note = (
                f"Ταυτοποίηση μέσω μοναδικού Μ.ΑΡ.Κ. ΑΑΔΕ ({row['mark_id']})."
                if lang == "el"
                else f"Exact match verified via AADE unique M.AR.K. ID ({row['mark_id']})."
            )
            return "MATCHED_MARK", note

        if row["_merge"] == "fallback_both":
            note = f"Ταυτοποίηση μέσω ΑΦΜ+Ημ/νίας+Ποσού (διαφορά μορφής αριθμού: ERP '{row['invoice_id_erp']}' vs myDATA '{row['invoice_id_mydata']}')." if lang == "el" else f"Matched via VAT+Date+Amount (ID format mismatch: ERP '{row['invoice_id_erp']}' vs myDATA '{row['invoice_id_mydata']}')."
            return "MATCHED_FALLBACK", note

        note = "Πλήρης συμφωνία σε αριθμό, ημερομηνία, καθαρή αξία, ΦΠΑ και παρακράτηση." if lang == "el" else "Exact match across ID, dates, net amount, VAT, and withholding tax."
        return "MATCHED", note

    results = merged.apply(classify_row, axis=1)
    merged["status_code"] = [r[0] for r in results]
    merged["status"] = [t["status_labels"][r[0]] for r in results]
    merged["audit_notes"] = [r[1] for r in results]

    total_records = len(merged)
    resolved_codes = [
        "MATCHED",
        "MATCHED_MARK",
        "MATCHED_FALLBACK",
        "ROUNDING_MATCH",
        "NON_DEDUCTIBLE_VAT",
        "REVERSE_CHARGE_VAT",
        "RETAIL_EXPENSE",
        "UTILITY_TOTAL_DIFF",
        "VENDOR_SUM_MATCH",
    ]
    matched_count = len(merged[merged["status_code"].isin(resolved_codes)])
    match_rate = round((matched_count / total_records) * 100, 1) if total_records > 0 else 0
    total_vat_exposure = round(
        merged[~merged["status_code"].isin(["NON_DEDUCTIBLE_VAT", "REVERSE_CHARGE_VAT", "ROUNDING_MATCH"])]["vat_diff"].abs().sum(), 2
    )
    unsubmitted_net = round(merged[merged["status_code"] == "MISSING_IN_MYDATA"]["net_amount_erp"].sum(), 2)
    unrecorded_net = round(merged[merged["status_code"] == "MISSING_IN_ERP"]["net_amount_mydata"].sum(), 2)

    kpi_df = pd.DataFrame({
        t["metric_col"]: t["metrics"],
        t["value_col"]: [
            total_records,
            f"{match_rate}%",
            total_vat_exposure,
            unsubmitted_net,
            unrecorded_net,
            len(dq_warnings),
        ],
    })

    display_cols = [
        "status", "vendor_vat", "vendor_name", "invoice_id_erp", "invoice_id_mydata",
        "date_erp", "date_mydata", "net_amount_erp", "net_amount_mydata", "net_diff",
        "vat_amount_erp", "vat_amount_mydata", "vat_diff",
        "withholding_tax_erp", "withholding_tax_mydata", "wht_diff", "audit_notes",
    ]
    available_cols = [c for c in display_cols if c in merged.columns]
    final_df = merged[available_cols].rename(columns=t["columns"])

    matched_label = t["status_labels"]["MATCHED"]
    status_col_name = t["columns"]["status"]
    exceptions_df = final_df[final_df[status_col_name] != matched_label]

    with pd.ExcelWriter(output_excel, engine="openpyxl") as writer:
        kpi_df.to_excel(writer, sheet_name=t["sheet_summary"], index=False, startrow=2)
        ws_sum = writer.sheets[t["sheet_summary"]]
        ws_sum["A1"] = t["title"]

        start_exc_row = 11
        if dq_warnings:
            dq_df = pd.DataFrame({t["dq_col"]: dq_warnings})
            dq_df.to_excel(writer, sheet_name=t["sheet_summary"], index=False, startrow=10)
            start_exc_row = 12 + len(dq_warnings)

        exceptions_df.to_excel(writer, sheet_name=t["sheet_summary"], index=False, startrow=start_exc_row)
        final_df.to_excel(writer, sheet_name=t["sheet_detail"], index=False)

    format_excel_report(output_excel, lang=lang)
    return dq_warnings


if __name__ == "__main__":
    base_dir = os.path.dirname(os.path.abspath(__file__))
    run_reconciliation(
        erp_file=os.path.join(base_dir, "erp_invoices.csv"),
        mydata_file=os.path.join(base_dir, "mydata_records.csv"),
        output_excel=os.path.join(base_dir, "reconciliation_audit_report.xlsx"),
        lang="el",
        amount_tolerance=0.05,
    )