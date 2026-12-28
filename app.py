"""
OneProd - Streamlit Automation
==============================
Pages:
- Ingest & Process: upload DRR file, map to ONEPROD_COLUMNS, see anomaly
    warnings, download batches.
- References: browse/edit reference tables by tab.

Run with:
    streamlit run app.py
"""

import io
import re

import pandas as pd
import streamlit as st
import msoffcrypto

import references as refs
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

st.set_page_config(page_title="OneProd", layout="wide")

# ---------------------------------------------------------------------------
# SCHEMAS
# ---------------------------------------------------------------------------
DRR_COLUMNS = [
    'S no', 'Date', 'Time', 'Debtor', 'Account No.', 'Card No.', 'Service No.',
    'DPD', 'Call Status', 'Status', 'Remark', 'Remark By', 'Remark Type',
    'Field Visit Date', 'Collector', 'Client', 'Product Description',
    'Product Type', 'Batch No', 'Account Type', 'Relation', 'PTP Amount',
    'Next Call', 'PTP Date', 'Claim Paid Amount', 'Claim Paid Date', 'Dialed Number'
]

ONEPROD_COLUMNS = [
    'Financier_Id', 'Application_Id', 'Customer_Id', 'User_Id', 'Action_Date',
    'Action_Time', 'Action_Code', 'Contact_Mode', 'Person_Contacted',
    'Place_Contacted', 'Currency', 'Action_Amount', 'Next_Action_Date',
    'Next_Action_Time', 'Reminder_Mode', 'Contacted_By', 'Remarks',
    'REASON CODE', 'DESCRIPTION'
]

BATCH_SIZE             = 49_999
UNDO_LIMIT             = 20
TEXT_COLUMNS           = ["Application_Id", "Customer_Id"]   # prevent Excel scientific notation
UNCONFIRMED_FIELDS     = ['Reminder_Mode']
FILENAME_PREFIX        = "CC"
FILENAME_SUFFIX        = "X_Madrid_Batch"
HEADER_FONT            = Font(bold=True, color="000000")
COLUMN_WIDTH_OVERRIDES = {
    "Remarks": 100,
}

# ---------------------------------------------------------------------------
# SESSION STATE DEFAULTS
# ---------------------------------------------------------------------------
st.session_state.setdefault("nav", "Ingest & Process")
st.session_state.setdefault("ref_active_tab", "ACTION_CODE")
st.session_state.setdefault("ref_prefill_code", "")
st.session_state.setdefault("ref_prefill_desc", "")
st.session_state.setdefault("loaded_file_id", None)
st.session_state.setdefault("working_df", None)
st.session_state.setdefault("original_row_count", 0)
st.session_state.setdefault("report_date", "")
st.session_state.setdefault("filename_prefix", "CC")
st.session_state.setdefault("undo_stack", [])
st.session_state.setdefault("undo_toast", None)
st.session_state.setdefault("export_password", "")
st.session_state.setdefault("show_full_download_warning", False)

# ---------------------------------------------------------------------------
# REFERENCE CACHE  (avoids re-reading the workbook on every rerun)
# ---------------------------------------------------------------------------
@st.cache_data(ttl=300, show_spinner=False)
def _cached_reference_dict(name: str) -> dict:
    return refs.load_reference_dict(name)


def _ref(name: str) -> dict:
    return _cached_reference_dict(name)

# ---------------------------------------------------------------------------
# UNDO HELPERS
# ---------------------------------------------------------------------------
def push_undo(label: str, df: pd.DataFrame) -> None:
    stack: list = st.session_state["undo_stack"]
    stack.append((label, df.copy()))
    if len(stack) > UNDO_LIMIT:
        stack.pop(0)


def pop_undo() -> tuple | None:
    stack: list = st.session_state["undo_stack"]
    if stack:
        return stack.pop()
    return None


def mutate_working_df(label: str, new_df: pd.DataFrame) -> None:
    push_undo(label, st.session_state["working_df"])
    st.session_state["working_df"] = new_df
    st.session_state["undo_toast"] = f"✅ {label}"
    st.rerun()


# ---------------------------------------------------------------------------
# 1. INGESTION
# ---------------------------------------------------------------------------
def ingest_file(uploaded_file) -> pd.DataFrame:
    name = uploaded_file.name.lower()
    if name.endswith(".csv"):
        return pd.read_csv(uploaded_file, dtype=str)
    return pd.read_excel(uploaded_file, dtype=str)


def get_file_id(uploaded_file) -> str:
    return f"{uploaded_file.name}:{uploaded_file.size}"


# ---------------------------------------------------------------------------
# 2. DRR -> ONEPROD MAPPING
# ---------------------------------------------------------------------------
def _get_col(df: pd.DataFrame, name: str) -> pd.Series:
    return df[name] if name in df.columns else pd.Series([""] * len(df), index=df.index)


def _zero_like_mask(series: pd.Series) -> pd.Series:
    s = series.fillna("").astype(str).str.strip()
    numeric = pd.to_numeric(s, errors="coerce")
    return s.eq("") | (numeric == 0)


def _compute_action_amount(df: pd.DataFrame) -> pd.Series:
    ptp         = _get_col(df, 'PTP Amount')
    fallback    = _get_col(df, 'Claim Paid Amount')
    ptp_is_zero = _zero_like_mask(ptp)
    x           = fallback.where(ptp_is_zero, ptp)
    x_is_zero   = _zero_like_mask(x)
    return x.where(~x_is_zero, "")


def _compute_action_time(df: pd.DataFrame) -> pd.Series:
    parsed = pd.to_datetime(_get_col(df, 'Time'), errors="coerce")
    return parsed.dt.strftime("%H:%M:%S").fillna("")


def _compute_action_code(df: pd.DataFrame) -> pd.Series:
    status_text = _get_col(df, 'Status')
    return status_text.map(_ref("STATUS_TO_ACTION_CODE")).fillna("")


def _compute_reason_code(df: pd.DataFrame) -> pd.Series:
    remarks   = _get_col(df, 'Remark').astype(str)
    extracted = remarks.str.extract(r"RFD\s*:\s*(.*?)\s*\|", expand=False)
    return extracted.str.replace("*", "", regex=False).str.strip().fillna("")


def _compute_user_id(df: pd.DataFrame) -> pd.Series:
    """Copy Product Type directly into User_Id."""
    return _get_col(df, 'Product Type')


def map_drr_to_oneprod(df: pd.DataFrame, progress_cb=None) -> pd.DataFrame:
    out = pd.DataFrame(index=df.index)
    total_steps = 10

    def tick(step, message):
        if progress_cb:
            progress_cb(step, total_steps, message)

    out['Financier_Id']     = "BPI CARDS"
    out['Contact_Mode']     = "NA"
    out['Person_Contacted'] = "NA"
    out['Place_Contacted']  = "NA"
    tick(1, "Setting constant fields...")

    out['Currency']         = "PHP"
    out['Next_Action_Time'] = "00:00"
    tick(2, "Setting constant fields...")

    out['Next_Action_Date'] = _get_col(df, 'Date')
    out['Application_Id']   = "000" + _get_col(df, 'Account No.').astype(str)
    out['Customer_Id']      = _get_col(df, 'Account No.')
    tick(3, "Mapping identifiers...")

    out['Action_Date']      = _get_col(df, 'Date')
    out['Remarks']          = _get_col(df, 'Remark')
    tick(4, "Mapping dates and remarks...")

    out['Action_Time']      = _compute_action_time(df)
    tick(5, "Parsing action time...")

    out['Action_Amount']    = _compute_action_amount(df)
    tick(6, "Computing action amount...")

    out['Action_Code']      = _compute_action_code(df)
    out['User_Id']          = _compute_user_id(df)
    out['Contacted_By']     = _get_col(df, 'Product Type')
    tick(7, "Mapping action codes, User_Id and Contacted_By from Product Type...")

    out['REASON CODE']      = _compute_reason_code(df)
    tick(8, "Extracting reason codes...")

    for col in UNCONFIRMED_FIELDS:
        out[col] = ""
    tick(9, "Setting unconfirmed fields...")

    out['DESCRIPTION']      = out['REASON CODE'].map(_ref("REASON_CODE")).fillna("")
    out['_status_source']   = _get_col(df, 'Status')
    tick(10, "Finalizing descriptions...")

    return out[ONEPROD_COLUMNS + ['_status_source']]


# ---------------------------------------------------------------------------
# 2b. ANOMALY RESOLUTION
# ---------------------------------------------------------------------------
def _redo_action_code(rows: pd.DataFrame) -> pd.Series:
    return rows['_status_source'].map(_ref("STATUS_TO_ACTION_CODE")).fillna("")


def _redo_description(rows: pd.DataFrame) -> pd.Series:
    return rows['REASON CODE'].map(_ref("REASON_CODE")).fillna("")


ANOMALY_GROUPS = {
    "Action_Code": ("_status_source", "Action_Code", _redo_action_code),
    "REASON CODE": ("REASON CODE",    "DESCRIPTION", _redo_description),
}


def edit_anomaly_value(df, anomaly_col, old_value, new_value):
    group_col, dependent_col, redo_fn = ANOMALY_GROUPS[anomaly_col]
    df = df.copy()
    mask = df[group_col].astype(str) == str(old_value)
    df.loc[mask, group_col]     = new_value
    df.loc[mask, dependent_col] = redo_fn(df.loc[mask])
    return df


def clear_anomaly_value(df, anomaly_col, value, row_indices=None):
    group_col, dependent_col, redo_fn = ANOMALY_GROUPS[anomaly_col]
    df = df.copy()
    mask = df[group_col].astype(str) == str(value)
    if row_indices is not None:
        mask &= df.index.isin(row_indices)
    df.loc[mask, group_col]     = ""
    df.loc[mask, dependent_col] = redo_fn(df.loc[mask])
    return df


def delete_anomaly_rows(df, anomaly_col, value, row_indices=None):
    group_col, _, _ = ANOMALY_GROUPS[anomaly_col]
    mask = df[group_col].astype(str) == str(value)
    if row_indices is not None:
        mask &= df.index.isin(row_indices)
    return df[~mask].copy()


def filter_to_single_date(df: pd.DataFrame, keep_date: str) -> pd.DataFrame:
    return df[df['Action_Date'].astype(str) == str(keep_date)].copy()


# ---------------------------------------------------------------------------
# 3. BATCHING & EXPORT
# ---------------------------------------------------------------------------
def split_into_batches(df: pd.DataFrame, batch_size: int = BATCH_SIZE) -> list[pd.DataFrame]:
    df = df[ONEPROD_COLUMNS]
    return [df.iloc[i:i + batch_size] for i in range(0, len(df), batch_size)]


def _sanitize_date_for_filename(date_str: str) -> str:
    """Parse whatever date format comes from Action_Date and return YYYYMMDD."""
    for fmt in ("%m/%d/%Y", "%Y-%m-%d", "%d/%m/%Y", "%m-%d-%Y", "%Y%m%d"):
        try:
            return pd.to_datetime(date_str, format=fmt).strftime("%Y%m%d")
        except Exception:
            continue
    try:
        return pd.to_datetime(date_str).strftime("%Y%m%d")
    except Exception:
        return re.sub(r"\D", "", str(date_str))


def build_batch_filename(date_str: str, batch_num: int) -> str:
    safe_date = _sanitize_date_for_filename(date_str)
    return f"{FILENAME_PREFIX}_{safe_date}_{FILENAME_SUFFIX}_{batch_num}.xlsx"


@st.cache_data(show_spinner="Preparing file for download...")
def batch_to_xlsx(batch: pd.DataFrame) -> bytes:
    """Write a batch DataFrame to xlsx bytes, forcing TEXT_COLUMNS to text
    format so Excel never converts them to scientific notation."""
    batch = batch.copy()
    for col in TEXT_COLUMNS:
        if col in batch.columns:
            batch[col] = batch[col].astype(str)

    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        batch.to_excel(writer, index=False, sheet_name="Sheet1")
        ws = writer.sheets["Sheet1"]

        # Re-assert each cell in TEXT_COLUMNS as a string value with @ format
        header = {cell.value: cell.column for cell in ws[1]}
        for col_name in TEXT_COLUMNS:
            if col_name not in header:
                continue
            col_idx = header[col_name]
            for row in ws.iter_rows(min_row=2, min_col=col_idx, max_col=col_idx):
                for cell in row:
                    cell.value         = str(cell.value) if cell.value is not None else ""
                    cell.number_format = "@"

        # ── Column widths: fixed overrides, auto-size the rest ──────────
        for col_idx, col_name in enumerate(batch.columns, start=1):
            if col_name in COLUMN_WIDTH_OVERRIDES:
                width = COLUMN_WIDTH_OVERRIDES[col_name]
            else:
                max_len = max(
                    [len(str(col_name))] + [len(str(v)) for v in batch.iloc[:, col_idx - 1].head(200)]
                )
                width = min(max(max_len + 2, 10), 40)
            ws.column_dimensions[get_column_letter(col_idx)].width = width

        # ── Header styling ────────────────────────────────────────────────
        for cell in ws[1]:
            cell.font = HEADER_FONT

        # ── Auto-filter on header row ─────────────────────────────────────
        ws.auto_filter.ref = ws.dimensions

    buf.seek(0)
    return buf.read()


def encrypt_xlsx(xlsx_bytes: bytes, password: str) -> bytes:
    """Wrap already-built xlsx bytes with Excel's native password-to-open
    protection, using the same password across every batch."""
    buf_in  = io.BytesIO(xlsx_bytes)
    buf_out = io.BytesIO()
    office_file = msoffcrypto.OfficeFile(buf_in)
    office_file.encrypt(password, buf_out)
    buf_out.seek(0)
    return buf_out.read()


# ---------------------------------------------------------------------------
# 4. ANOMALY DETECTION
# ---------------------------------------------------------------------------
_BLANK_LIKE = {"", "n/a", "na", "unknown"}

def _is_anomalous(val) -> bool:
    return str(val).strip().lower() in _BLANK_LIKE


def find_anomalies(df: pd.DataFrame) -> dict:
    """
    Returns a dict keyed by anomaly_col name.
    Each value is a dict: { source_value_str -> list_of_row_indices }
    """
    results = {}
    for anomaly_col, (group_col, _, _) in ANOMALY_GROUPS.items():
        bad_rows = {}
        check_col = anomaly_col
        if check_col not in df.columns:
            continue
        for idx, row in df.iterrows():
            output_val = row.get(check_col, "")
            if _is_anomalous(output_val):
                src = str(row.get(group_col, "")).strip()
                bad_rows.setdefault(src, []).append(idx)
        if bad_rows:
            results[anomaly_col] = bad_rows
    return results


def has_blocking_anomalies(df: pd.DataFrame) -> bool:
    return bool(find_anomalies(df))


# ---------------------------------------------------------------------------
# 5. UI HELPERS
# ---------------------------------------------------------------------------
def _anomaly_header_color(count: int) -> str:
    if count == 0:
        return "🟢"
    if count < 10:
        return "🟡"
    return "🔴"


def render_anomaly_section(df: pd.DataFrame) -> None:
    anomalies = find_anomalies(df)

    if not anomalies:
        st.success("✅ No anomalies detected — all codes resolved.")
        return

    total_bad_rows = sum(
        len(idxs) for group in anomalies.values() for idxs in group.values()
    )
    st.error(
        f"⚠️ **{total_bad_rows} row(s) have unresolved codes** across "
        f"{len(anomalies)} field(s). Resolve all before downloading."
    )

    for anomaly_col, bad_groups in anomalies.items():
        group_col, dependent_col, _ = ANOMALY_GROUPS[anomaly_col]

        src_label = "Status (source)" if anomaly_col == "Action_Code" else group_col

        with st.expander(
            f"{_anomaly_header_color(len(bad_groups))} **{anomaly_col}** "
            f"— {len(bad_groups)} distinct unresolved value(s), "
            f"{sum(len(v) for v in bad_groups.values())} row(s)",
            expanded=True,
        ):
            for src_val, row_idxs in bad_groups.items():
                st.markdown(
                    f"**{src_label}:** `{src_val or '(blank)'}` "
                    f"→ `{anomaly_col}` unresolved &nbsp;|&nbsp; "
                    f"**{len(row_idxs)} row(s)**"
                )

                preview_df = df.loc[
                    row_idxs[:50],
                    [group_col, anomaly_col, dependent_col]
                    + (["_status_source"] if "_status_source" in df.columns and anomaly_col == "Action_Code" else [])
                ]
                st.dataframe(preview_df, use_container_width=True)

                action_key = f"action_{anomaly_col}_{src_val}"
                action = st.radio(
                    "Choose action:",
                    ["Add to reference", "Edit value", "Clear cell(s)", "Delete row(s)"],
                    key=action_key,
                    horizontal=True,
                )

                if action == "Add to reference":
                    if st.button(
                        f"Go to References → add `{src_val}`",
                        key=f"goto_ref_{anomaly_col}_{src_val}",
                    ):
                        st.session_state["nav"] = "References"
                        if anomaly_col == "Action_Code":
                            st.session_state["ref_active_tab"] = "ACTION_CODE"
                        elif anomaly_col == "REASON CODE":
                            st.session_state["ref_active_tab"] = "REASON_CODE"
                        st.session_state["ref_prefill_code"] = src_val
                        st.session_state["ref_prefill_desc"] = ""
                        st.rerun()

                elif action == "Edit value":
                    new_val = st.text_input(
                        f"Replace `{src_val}` with:",
                        key=f"edit_val_{anomaly_col}_{src_val}",
                    )
                    if st.button(
                        "Apply edit",
                        key=f"apply_edit_{anomaly_col}_{src_val}",
                        disabled=not new_val.strip(),
                    ):
                        new_df = edit_anomaly_value(df, anomaly_col, src_val, new_val.strip())
                        mutate_working_df(f"Edit {anomaly_col}: '{src_val}' → '{new_val.strip()}'", new_df)

                elif action == "Clear cell(s)":
                    scope = st.radio(
                        "Clear scope:",
                        ["All matching rows", "Pick specific rows"],
                        key=f"clear_scope_{anomaly_col}_{src_val}",
                        horizontal=True,
                    )
                    chosen_idxs = None
                    if scope == "Pick specific rows":
                        pick_options = row_idxs[:300]
                        chosen_idxs = st.multiselect(
                            "Select rows to clear:",
                            options=pick_options,
                            default=pick_options,
                            key=f"clear_pick_{anomaly_col}_{src_val}",
                        )
                    if st.button(
                        "Apply clear",
                        key=f"apply_clear_{anomaly_col}_{src_val}",
                    ):
                        new_df = clear_anomaly_value(df, anomaly_col, src_val, chosen_idxs)
                        mutate_working_df(f"Clear {anomaly_col}: '{src_val}'", new_df)

                elif action == "Delete row(s)":
                    scope = st.radio(
                        "Delete scope:",
                        ["All matching rows", "Pick specific rows"],
                        key=f"del_scope_{anomaly_col}_{src_val}",
                        horizontal=True,
                    )
                    chosen_idxs = None
                    if scope == "Pick specific rows":
                        pick_options = row_idxs[:300]
                        chosen_idxs = st.multiselect(
                            "Select rows to delete:",
                            options=pick_options,
                            default=pick_options,
                            key=f"del_pick_{anomaly_col}_{src_val}",
                        )
                    if st.button(
                        "Apply delete",
                        key=f"apply_del_{anomaly_col}_{src_val}",
                    ):
                        new_df = delete_anomaly_rows(df, anomaly_col, src_val, chosen_idxs)
                        mutate_working_df(f"Delete rows where {anomaly_col}: '{src_val}'", new_df)

                st.divider()


# ---------------------------------------------------------------------------
# 6. PAGES
# ---------------------------------------------------------------------------
def page_ingest() -> None:
    if st.session_state["undo_toast"]:
        st.toast(st.session_state["undo_toast"])
        st.session_state["undo_toast"] = None

    st.title("📥 Ingest & Process")

    uploaded = st.file_uploader(
        "Upload DRR file (.xlsx or .csv)",
        type=["xlsx", "csv"],
        key="drr_upload",
    )

    if uploaded is None:
        st.info("Upload a DRR file to get started.")
        return

    file_id = get_file_id(uploaded)

    if file_id != st.session_state["loaded_file_id"]:
        progress_bar = st.progress(0)
        status_text  = st.empty()

        def progress_cb(step, total, message):
            progress_bar.progress(step / total)
            status_text.text(message)

        raw_df = ingest_file(uploaded)
        mapped = map_drr_to_oneprod(raw_df, progress_cb=progress_cb)

        progress_bar.empty()
        status_text.empty()

        st.session_state["working_df"]         = mapped
        st.session_state["loaded_file_id"]     = file_id
        st.session_state["original_row_count"] = len(mapped)
        st.session_state["undo_stack"]         = []

        if "Action_Date" in mapped.columns and len(mapped) > 0:
            st.session_state["report_date"] = str(mapped["Action_Date"].iloc[0])
        else:
            st.session_state["report_date"] = ""

    df = st.session_state["working_df"]

    # ── Stats bar ─────────────────────────────────────────────────────────
    orig  = st.session_state["original_row_count"]
    curr  = len(df)
    dates = sorted(df["Action_Date"].dropna().unique().tolist()) if "Action_Date" in df.columns else []

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Total rows",   curr)
    c2.metric("Rows removed", orig - curr)
    c3.metric("Batches",      -(-curr // BATCH_SIZE))
    c4.metric("Unique dates", len(dates))

    # ── Date filter ───────────────────────────────────────────────────────
    if len(dates) > 1:
        st.warning(
            f"⚠️ Multiple dates found: {', '.join(dates)}. "
            "Filter to a single date before downloading."
        )
        chosen_date = st.selectbox("Filter to date:", dates, key="date_filter")
        if st.button("Apply date filter", key="apply_date_filter"):
            new_df = filter_to_single_date(df, chosen_date)
            mutate_working_df(f"Filter to date: {chosen_date}", new_df)

    # ── Undo bar ──────────────────────────────────────────────────────────
    undo_stack = st.session_state["undo_stack"]
    if undo_stack:
        last_label = undo_stack[-1][0]
        if st.button(f"↩ Undo: {last_label}", key="undo_btn"):
            result = pop_undo()
            if result:
                label, prev_df = result
                st.session_state["working_df"] = prev_df
                st.session_state["undo_toast"] = f"↩ Undone: {label}"
                st.rerun()

    # ── Anomaly section ───────────────────────────────────────────────────
    st.subheader("🔍 Anomaly Check")
    render_anomaly_section(df)

    # ── Export password ───────────────────────────────────────────────────
    st.subheader("🔒 Export Settings")
    pwd = st.text_input(
        "Export password (applied to all batch files):",
        type="password",
        key="export_password_input",
    )
    if pwd:
        st.session_state["export_password"] = pwd

    # ── Download section ──────────────────────────────────────────────────
    st.subheader("📤 Download Batches")

    blocking  = has_blocking_anomalies(df)
    no_pwd    = not st.session_state["export_password"].strip()

    if blocking:
        st.error("Resolve all anomalies before downloading.")
    if no_pwd:
        st.info("Enter an export password above to enable downloads.")

    if not blocking and not no_pwd:
        password    = st.session_state["export_password"].strip()
        report_date = st.session_state.get("report_date", "")
        if not report_date and "Action_Date" in df.columns and len(df) > 0:
            report_date = str(df["Action_Date"].iloc[0])

        batches = split_into_batches(df)

        st.info(f"**{len(batches)} batch file(s)** ready for download.")

        for i, batch in enumerate(batches, start=1):
            fname       = build_batch_filename(report_date, i)
            xlsx_bytes  = batch_to_xlsx(batch)
            final_bytes = encrypt_xlsx(xlsx_bytes, password)

            st.download_button(
                label     = f"⬇️ Download {fname}",
                data      = final_bytes,
                file_name = fname,
                mime      = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key       = f"dl_{i}",
            )

        # ── Full unfiltered download (if single date already) ─────────────
        if len(dates) <= 1:
            st.divider()
            if not st.session_state["show_full_download_warning"]:
                if st.button("⬇️ Download full file (all rows, no date filter)", key="full_dl_warn"):
                    st.session_state["show_full_download_warning"] = True
                    st.rerun()
            else:
                st.warning(
                    "This will download ALL rows without date filtering. "
                    "Are you sure?"
                )
                output_df  = df[ONEPROD_COLUMNS]
                col1, col2 = st.columns(2)
                with col1:
                    st.download_button(
                        label     = "Confirm: Download Full File",
                        data      = encrypt_xlsx(batch_to_xlsx(output_df), password),
                        file_name = build_batch_filename(report_date, 0),
                        mime      = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        key       = "full_dl_confirm",
                    )
                with col2:
                    if st.button("Cancel", key="full_dl_cancel"):
                        st.session_state["show_full_download_warning"] = False
                        st.rerun()


def page_references() -> None:
    st.title("📚 References")

    ref_pwd  = st.text_input("References password:", type="password", key="ref_pwd_input")
    unlocked = refs.check_password(ref_pwd)

    tab_names = list(refs.TABLE_CONFIG.keys())
    tabs      = st.tabs(tab_names)

    for tab, name in zip(tabs, tab_names):
        with tab:
            try:
                ref_dict = _ref(name)
            except Exception as e:
                st.error(f"Could not load reference '{name}': {e}")
                continue

            ref_df = pd.DataFrame(
                list(ref_dict.items()),
                columns=["Code", "Description"],
            ).sort_values("Code").reset_index(drop=True)

            st.dataframe(ref_df, use_container_width=True, height=300)
            st.caption(f"{len(ref_df)} entries")

            if not unlocked:
                st.info("🔒 Enter the references password above to edit.")
                continue

            # ── Quick add / update ────────────────────────────────────────
            st.subheader("Add / Update entry")
            prefill_code = (
                st.session_state.get("ref_prefill_code", "")
                if st.session_state.get("ref_active_tab") == name
                else ""
            )
            prefill_desc = (
                st.session_state.get("ref_prefill_desc", "")
                if st.session_state.get("ref_active_tab") == name
                else ""
            )

            new_code = st.text_input("Code",        value=prefill_code, key=f"new_code_{name}")
            new_desc = st.text_input("Description", value=prefill_desc, key=f"new_desc_{name}")

            if st.button("Save entry", key=f"save_{name}"):
                if new_code.strip():
                    try:
                        refs.upsert_entry(name, new_code.strip(), new_desc.strip())
                        _cached_reference_dict.clear()
                        st.success(f"Saved `{new_code}` → `{new_desc}` in **{name}**.")
                        st.session_state["ref_prefill_code"] = ""
                        st.session_state["ref_prefill_desc"] = ""
                        st.rerun()
                    except Exception as e:
                        st.error(f"Failed to save: {e}")
                else:
                    st.warning("Code cannot be blank.")

            # ── Bulk editor ───────────────────────────────────────────────
            st.subheader("Bulk edit")
            edited = st.data_editor(
                ref_df,
                use_container_width=True,
                num_rows="dynamic",
                key=f"bulk_edit_{name}",
            )
            if st.button("Save bulk changes", key=f"bulk_save_{name}"):
                try:
                    refs.replace_table(name, dict(zip(edited["Code"], edited["Description"])))
                    _cached_reference_dict.clear()
                    st.success(f"Bulk update saved for **{name}**.")
                    st.rerun()
                except Exception as e:
                    st.error(f"Bulk save failed: {e}")


# ---------------------------------------------------------------------------
# NAVIGATION
# ---------------------------------------------------------------------------
with st.sidebar:
    st.title("OneProd")
    st.divider()
    for page in ["Ingest & Process", "References"]:
        if st.button(page, use_container_width=True, key=f"nav_{page}"):
            st.session_state["nav"] = page
            st.rerun()
    st.divider()
    st.caption("v1.0 · BPI Madrid")

if st.session_state["nav"] == "Ingest & Process":
    page_ingest()
else:
    page_references()