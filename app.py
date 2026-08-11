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

BATCH_SIZE      = 49_998
UNDO_LIMIT      = 20
TEXT_COLUMNS    = ["Application_Id", "Customer_Id"]   # prevent Excel scientific notation
UNCONFIRMED_FIELDS = ['Reminder_Mode', 'Contacted_By']
FILENAME_PREFIX = "CC"
FILENAME_SUFFIX = "X_Madrid_Batch"
HEADER_FONT = Font(bold=True, color="000000")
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
    fallback    = _get_col(df, 'Claim Paid Amount')   # CONFIRM: may need to be Claim Paid Amount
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


def map_drr_to_oneprod(df: pd.DataFrame, progress_cb=None) -> pd.DataFrame:
    out = pd.DataFrame(index=df.index)
    total_steps = 10

    def tick(step, message):
        if progress_cb:
            progress_cb(step, total_steps, message)

    out['Financier_Id']     = "BPI CARDS"
    out['User_Id']          = "NDF"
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

    out['Action_Time']   = _compute_action_time(df)
    tick(5, "Parsing action time...")

    out['Action_Amount'] = _compute_action_amount(df)
    tick(6, "Computing action amount...")

    out['Action_Code']   = _compute_action_code(df)
    tick(7, "Looking up action codes...")

    out['REASON CODE']   = _compute_reason_code(df)
    tick(8, "Extracting reason codes...")

    for col in UNCONFIRMED_FIELDS:
        out[col] = ""
    tick(9, "Setting unconfirmed fields...")

    out['DESCRIPTION']    = out['REASON CODE'].map(_ref("REASON_CODE")).fillna("")
    out['_status_source'] = _get_col(df, 'Status')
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
    # Try common formats explicitly
    for fmt in ("%m/%d/%Y", "%Y-%m-%d", "%d/%m/%Y", "%m-%d-%Y", "%Y%m%d"):
        try:
            return pd.to_datetime(date_str, format=fmt).strftime("%Y%m%d")
        except Exception:
            continue
    # Last resort: let pandas guess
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
    format so Excel never converts them to scientific notation.
    Values are stored as plain strings -- no formulas."""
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

        # ── Auto-filter on header row (same as Ctrl+Shift+L) ─────────────
        ws.auto_filter.ref = ws.dimensions

    buf.seek(0)
    return buf.read()

def encrypt_xlsx(xlsx_bytes: bytes, password: str) -> bytes:
    """Wrap already-built xlsx bytes with Excel's native password-to-open
    protection, using the same password across every batch (unison)."""
    office_file = msoffcrypto.OfficeFile(io.BytesIO(xlsx_bytes))
    encrypted = io.BytesIO()
    office_file.encrypt(password, encrypted)
    encrypted.seek(0)
    return encrypted.read()


# ---------------------------------------------------------------------------
# 4. ANOMALY -> "add to reference" redirect
# ---------------------------------------------------------------------------
def go_to_reference_tab(reference_name, code, description=""):
    st.session_state["nav"]              = "References"
    st.session_state["ref_active_tab"]   = reference_name
    st.session_state["ref_prefill_code"] = code
    st.session_state["ref_prefill_desc"] = description
    st.rerun()


def render_anomaly_section(working_df: pd.DataFrame) -> bool:
    unmapped_status  = refs.find_unresolved_codes(working_df['_status_source'], "STATUS_TO_ACTION_CODE")
    reason_anomalies = refs.find_unresolved_codes(working_df["REASON CODE"],    "REASON_CODE")

    if not unmapped_status and not reason_anomalies:
        st.success("All Action_Code / REASON CODE values resolved against the reference tables.")
        return True

    st.warning(f"{len(unmapped_status) + len(reason_anomalies)} unresolved code(s) found.")

    for status_text in unmapped_status:
        _render_anomaly_row(working_df, "Action_Code", status_text, "STATUS_TO_ACTION_CODE",
                            label=f'No Action_Code mapping for Status "{status_text}".')
    for code in reason_anomalies:
        _render_anomaly_row(working_df, "REASON CODE", code, "REASON_CODE",
                            label=f'No REASON_CODE reference for "{code}".')
    return False


def _render_anomaly_row(working_df, anomaly_col, value, reference_name, label):
    group_col, _, _ = ANOMALY_GROUPS[anomaly_col]
    matching  = working_df[working_df[group_col].astype(str) == str(value)]
    count     = len(matching)
    safe_key  = f"{anomaly_col}_{value}".replace(" ", "_").replace('"', '')

    with st.expander(f"{label}  ({count} row{'s' if count != 1 else ''})"):
        st.dataframe(matching[ONEPROD_COLUMNS].head(50), use_container_width=True)
        if count > 50:
            st.caption(f"Showing first 50 of {count} affected rows.")

        c1, c2, c3, c4 = st.columns(4)

        # ── Add to reference ───────────────────────────────────────────────
        if c1.button("Add to reference", key=f"add_{safe_key}"):
            go_to_reference_tab(reference_name, value)

        # ── Edit value ─────────────────────────────────────────────────────
        with c2.popover("Edit value"):
            new_value = st.text_input("Correct value", value=value, key=f"editval_{safe_key}")
            if st.button("Apply to all matching rows", key=f"editapply_{safe_key}"):
                mutate_working_df(
                    f'Edited "{value}" -> "{new_value.strip()}" in {anomaly_col}',
                    edit_anomaly_value(working_df, anomaly_col, value, new_value.strip()),
                )

        # ── Clear ──────────────────────────────────────────────────────────
        if c3.button(f"Clear cell(s) ({count})", key=f"clear_{safe_key}"):
            mutate_working_df(
                f'Cleared {count} cell(s) for "{value}" in {anomaly_col}',
                clear_anomaly_value(working_df, anomaly_col, value),
            )

        # ── Delete rows ────────────────────────────────────────────────────
        with c4.popover("Delete row(s)"):
            st.write(f"{count} row(s) currently match this anomaly.")
            delete_scope = st.radio(
                "Scope", ["All matching rows", "Choose specific rows"],
                key=f"delscope_{safe_key}", horizontal=True,
            )
            row_indices = None
            if delete_scope == "Choose specific rows":
                if count > 300:
                    st.caption("Too many rows to list individually — use 'All matching rows', or narrow it down first.")
                else:
                    row_indices = st.multiselect(
                        "Row indices to delete", options=list(matching.index),
                        default=list(matching.index), key=f"delrows_{safe_key}",
                    )
            if st.button("Confirm delete", key=f"delconfirm_{safe_key}"):
                n = len(row_indices) if row_indices is not None else count
                mutate_working_df(
                    f'Deleted {n} row(s) for "{value}" in {anomaly_col}',
                    delete_anomaly_rows(working_df, anomaly_col, value, row_indices),
                )


# ---------------------------------------------------------------------------
# PAGE: Ingest & Process
# ---------------------------------------------------------------------------
def page_ingest():
    st.title("OneProd")
    st.caption("Ingest DRR file -> map to OneProd schema -> flag anomalies -> download batches")

    # ── Undo bar ────────────────────────────────────────────────────────────
    if st.session_state["undo_stack"]:
        last_label = st.session_state["undo_stack"][-1][0]
        undo_col, _ = st.columns([1, 4])
        if undo_col.button("Undo", key="undo_btn", type="secondary",
                        help=f"Undo: {last_label}"):
            result = pop_undo()
            if result:
                _, prev_df = result
                st.session_state["working_df"] = prev_df
                st.session_state["undo_toast"] = f"Undone: {last_label}"
                st.rerun()

    # ── Toast ────────────────────────────────────────────────────────────────
    if st.session_state["undo_toast"]:
        st.toast(st.session_state["undo_toast"])
        st.session_state["undo_toast"] = None

    # ── File uploader ────────────────────────────────────────────────────────
    uploaded_file = st.file_uploader("Upload DRR file (CSV or Excel)", type=["csv", "xlsx", "xls"])

    if uploaded_file:
            file_id = get_file_id(uploaded_file)
            if st.session_state["loaded_file_id"] != file_id:
                progress = st.progress(0, text="Ingesting file...")
                raw_df = ingest_file(uploaded_file)
                progress.progress(10, text=f"Ingested {len(raw_df):,} rows. Mapping to OneProd schema...")

                def _on_map_progress(step, total, message):
                    progress.progress(10 + int(step / total * 90), text=message)

                st.session_state["working_df"]         = map_drr_to_oneprod(raw_df, progress_cb=_on_map_progress)
                st.session_state["loaded_file_id"]     = file_id
                st.session_state["original_row_count"] = len(raw_df)
                st.session_state["report_date"]        = ""
                st.session_state["undo_stack"]         = []
                progress.empty()

    if st.session_state["working_df"] is None:
        st.info("Upload a DRR file to get started.")
        return

    working_df = st.session_state["working_df"]

    # ── Status bar ───────────────────────────────────────────────────────────
    col1, col2 = st.columns([4, 1])
    col1.success(
        f"Working with **{len(working_df):,}** rows "
        f"(originally ingested {st.session_state['original_row_count']:,})."
    )
    if col2.button("Reset edits"):
        if uploaded_file:
            raw_df = ingest_file(uploaded_file)
            st.session_state["working_df"]  = map_drr_to_oneprod(raw_df)
            st.session_state["report_date"] = ""
            st.session_state["undo_stack"]  = []
            st.rerun()
        else:
            st.warning("Re-upload the file to reset — the original is no longer in the uploader.")

    st.subheader("Mapped OneProd Output (preview)")
    st.dataframe(working_df[ONEPROD_COLUMNS].head(20), use_container_width=True)

    # ── Report date filter ───────────────────────────────────────────────────
    st.subheader("Report date")
    dates = sorted(working_df['Action_Date'].dropna().astype(str).unique())
    dates = [d for d in dates if d]

    if len(dates) > 1:
        st.warning(f"{len(dates)} distinct dates found, but the report should only cover one.")
        keep_date = st.selectbox("Keep only this date (deletes all other rows)", dates)
        if st.button("Apply date filter"):
            st.session_state["report_date"] = keep_date
            mutate_working_df(
                f"Filtered to date {keep_date}",
                filter_to_single_date(working_df, keep_date),
            )
    elif len(dates) == 1:
        st.write(f"Single date in this data: **{dates[0]}**. No filtering needed.")
        if not st.session_state["report_date"]:
            st.session_state["report_date"] = dates[0]
    else:
        st.caption("No Action_Date values found yet.")

    date_finalized = len(dates) == 1

    # ── Anomalies ────────────────────────────────────────────────────────────
    st.subheader("Anomalies")
    all_resolved = render_anomaly_section(working_df)

    # ── Batches & download ───────────────────────────────────────────────────
    st.subheader("Batches")

    if not date_finalized:
        st.info("Select and apply a single report date above before batching.")
    else:
        output_df   = st.session_state["working_df"][ONEPROD_COLUMNS]
        batches     = split_into_batches(st.session_state["working_df"], BATCH_SIZE)
        report_date = st.session_state["report_date"]

        st.write(f"{len(output_df):,} rows -> **{len(batches)} batch(es)** of up to {BATCH_SIZE:,} rows each.")
        st.caption(
            f"Preview: **{build_batch_filename(report_date, 1)}**"
            + (f", **{build_batch_filename(report_date, 2)}**" if len(batches) > 1 else "")
        )
# ── Full (unbatched) file download — no password required ───────
        def _full_filename():
            return (
                f"{FILENAME_PREFIX}_{_sanitize_date_for_filename(report_date)}_{FILENAME_SUFFIX}_FULL"
                + ("" if all_resolved else "_WITH_ANOMALIES") + ".xlsx"
            )

        if all_resolved:
            with st.spinner(f"Preparing full file ({len(output_df):,} rows) — this can take a minute..."):
                full_bytes = batch_to_xlsx(output_df)
            st.download_button(
                label="Download File (Full)",
                data=full_bytes,
                file_name=_full_filename(),
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key="dl_full_resolved",
            )
        else:
            if st.button("Download Unresolved File (Full)", key="full_download_btn"):
                st.session_state["show_full_download_warning"] = True

            if st.session_state["show_full_download_warning"]:
                st.warning(
                    "This is not yet a batched version — it is the full file, "
                    "and it still has unresolved anomalies. Do you wish to proceed?"
                )
                proceed = st.checkbox(
                    "Yes, proceed with the full file despite unresolved anomalies.",
                    key="confirm_full_with_anomalies",
                )
                if proceed:
                    with st.spinner(f"Preparing full file ({len(output_df):,} rows) — this can take a minute..."):
                        full_bytes = batch_to_xlsx(output_df)
                    st.download_button(
                        label="Confirm: Download Full File",
                        data=batch_to_xlsx(output_df),
                        file_name=_full_filename(),
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        key="dl_full_confirm",
                    )

        st.divider()
        st.session_state["export_password"] = st.text_input(
            "Set a password for the downloaded files (applied to every batch)",
            value=st.session_state["export_password"],
            type="password",
            key="export_password_input",
            )
        password_set = bool(st.session_state["export_password"].strip())
        if not password_set:
            st.caption("Enter a password above to enable downloads.")

        if not all_resolved:
            st.info("Resolve all anomalies above before downloading.")
        elif not password_set:
            pass
        else:
            cols = st.columns(min(len(batches), 5))
            batch_progress = st.progress(0, text="Preparing batches...")
            for i, batch in enumerate(batches, start=1):
                filename   = build_batch_filename(report_date, i)
                xlsx_bytes = encrypt_xlsx(batch_to_xlsx(batch), st.session_state["export_password"])
                col        = cols[(i - 1) % len(cols)]


                col.download_button(
                    label     = f"Batch {i}",
                    data      = xlsx_bytes,
                    file_name = filename,
                    mime      = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key       = f"dl_batch_{i}",
                )
                col.caption(filename)
                batch_progress.progress(i / len(batches), text=f"Prepared batch {i} of {len(batches)}")
            batch_progress.empty()

        password_set = bool(st.session_state["export_password"].strip())

# ---------------------------------------------------------------------------
# PAGE: References (always editable)
# ---------------------------------------------------------------------------
def page_references():
    st.title("Reference Tables")

    if st.button("Back to Ingest & Process"):
        st.session_state["nav"] = "Ingest & Process"
        st.rerun()

    tab_names     = list(refs.REFERENCE_REGISTRY.keys())
    default_index = tab_names.index(st.session_state["ref_active_tab"]) \
                    if st.session_state["ref_active_tab"] in tab_names else 0
    active_tab    = st.radio("Reference table", tab_names, index=default_index,
                            horizontal=True, key="ref_radio")

    # Guard: if active_tab changed mid-render, stop and rerun cleanly
    if active_tab != st.session_state["ref_active_tab"]:
        st.session_state["ref_active_tab"] = active_tab
        st.rerun()

    df = refs.load_reference(active_tab)
    st.write(f"{len(df)} entries")

    st.markdown("**Add / update an entry**")
    with st.form(key=f"add_form_{active_tab}"):
        code        = st.text_input("Code",        value=st.session_state["ref_prefill_code"])
        description = st.text_input("Description", value=st.session_state["ref_prefill_desc"])
        submitted   = st.form_submit_button("Save entry")
        if submitted and code.strip():
            refs.add_entry(active_tab, code.strip(), description.strip())
            _cached_reference_dict.clear()
            st.session_state["ref_prefill_code"] = ""
            st.session_state["ref_prefill_desc"] = ""
            st.success(f"Saved **{code.strip()}** to {active_tab}.")
            st.rerun()

    st.markdown("**Full table (editable)**")
    editor_key = f"editor_{st.session_state['ref_active_tab']}"
    edited = st.data_editor(df, num_rows="dynamic", use_container_width=True,
                            key=editor_key, height=400)
    if st.button("Save all changes", key=f"save_all_{active_tab}"):
        refs.save_reference(active_tab, edited)
        _cached_reference_dict.clear()
        st.success("Reference table saved.")
        st.rerun()

# ---------------------------------------------------------------------------
# NAV
# ---------------------------------------------------------------------------
with st.sidebar:
    selected_nav = st.radio(
        "Navigate", ["Ingest & Process", "References"],
        index=["Ingest & Process", "References"].index(st.session_state["nav"]),
    )
    if selected_nav != st.session_state["nav"]:
        st.session_state["nav"] = selected_nav
        st.rerun()

if st.session_state["nav"] == "Ingest & Process":
    page_ingest()
else:
    page_references()