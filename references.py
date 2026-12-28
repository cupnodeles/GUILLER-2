"""
references.py
=============
Data-access layer for OneProd's reference/lookup tables. Reads and writes
directly against `oneprod_reference.xlsx` -- the single workbook you
maintain -- rather than duplicating its data into separate files.

That workbook holds three tables side by side on one sheet:
- Status -> ONEPROD STATUS   (columns A, H)   -> used to derive Action_Code
- REASON CODE -> DESCRIPTION (columns J, K)   -> used to derive DESCRIPTION
- Action Code -> Action Code Value (columns O, P) -> validation catalog

Each table is defined by its column letters and the row its data starts
on (since REASON CODE has an extra merged title row above its own header).
Add a new table by adding an entry to TABLE_CONFIG -- no other code needs
to change.
"""

from pathlib import Path

import openpyxl
import pandas as pd
from openpyxl.utils import column_index_from_string

WORKBOOK_PATH = Path(__file__).parent / "references.xlsx"
SHEET_NAME = "Sheet1"

# name -> (code_column_letter, description_column_letter, first_data_row)
TABLE_CONFIG = {
    "STATUS_TO_ACTION_CODE": ("A", "H", 2),
    "REASON_CODE": ("J", "K", 3),
}

REFERENCE_REGISTRY = TABLE_CONFIG  # kept for compatibility with app.py's naming

ANOMALY_SENTINELS = {"", "N/A", "NA", "NONE", "UNKNOWN", "UNAVAILABLE"}


# --- Load -------------------------------------------------------------------
def load_reference(name: str) -> pd.DataFrame:
    """Read one table's CODE/DESCRIPTION columns out of the shared workbook."""
    code_letter, desc_letter, first_row = TABLE_CONFIG[name]
    wb = openpyxl.load_workbook(WORKBOOK_PATH, data_only=True)
    ws = wb[SHEET_NAME]

    code_idx = column_index_from_string(code_letter)
    desc_idx = column_index_from_string(desc_letter)

    rows = []
    for r in range(first_row, ws.max_row + 1):
        code = ws.cell(row=r, column=code_idx).value
        if code in (None, ""):
            continue
        desc = ws.cell(row=r, column=desc_idx).value
        rows.append({"CODE": str(code).strip(), "DESCRIPTION": str(desc).strip() if desc else ""})

    return pd.DataFrame(rows, columns=["CODE", "DESCRIPTION"])


def load_reference_dict(name: str) -> dict:
    df = load_reference(name)
    return dict(zip(df["CODE"], df["DESCRIPTION"]))


# --- Save --------------------------------------------------------------------
def save_reference(name: str, df: pd.DataFrame) -> None:
    """Write an edited table back into its column range in the shared
    workbook, without touching the other tables that live on the same sheet.
    """
    code_letter, desc_letter, first_row = TABLE_CONFIG[name]
    wb = openpyxl.load_workbook(WORKBOOK_PATH)
    ws = wb[SHEET_NAME]

    code_idx = column_index_from_string(code_letter)
    desc_idx = column_index_from_string(desc_letter)

    # Clear the old range for this table only (in case the new table is shorter)
    old_last_row = max(ws.max_row, first_row + len(df))
    for r in range(first_row, old_last_row + 1):
        ws.cell(row=r, column=code_idx).value = None
        ws.cell(row=r, column=desc_idx).value = None

    for i, row in df.reset_index(drop=True).iterrows():
        r = first_row + i
        ws.cell(row=r, column=code_idx).value = row["CODE"]
        ws.cell(row=r, column=desc_idx).value = row["DESCRIPTION"]

    wb.save(WORKBOOK_PATH)


def add_entry(name: str, code: str, description: str) -> None:
    """Append (or update) a single CODE/DESCRIPTION row and save."""
    df = load_reference(name)
    code = str(code).strip()
    if code in df["CODE"].values:
        df.loc[df["CODE"] == code, "DESCRIPTION"] = description
    else:
        df = pd.concat(
            [df, pd.DataFrame([{"CODE": code, "DESCRIPTION": description}])],
            ignore_index=True,
        )
    save_reference(name, df)


# --- Anomaly checking --------------------------------------------------------
def find_unresolved_codes(values: pd.Series, reference_name: str) -> list[str]:
    """Return distinct values in `values` that don't resolve against the
    named reference table (missing entirely, or a sentinel like N/A/blank).
    """
    reference = load_reference_dict(reference_name)
    cleaned = values.dropna().astype(str).str.strip()
    cleaned = cleaned[cleaned != ""]

    unresolved = set()
    for value in cleaned.unique():
        if value.upper() in ANOMALY_SENTINELS or value not in reference:
            unresolved.add(value)
    return sorted(unresolved)