#!/usr/bin/env python
# coding: utf-8

# # Rough Draft Load Plan (v2)
# Pulls `sep_load_schedule_trans` with the Rough Draft LP query columns, changes blank SCACs to **Refer to TMS**, and exports an Excel rough draft for supplier review.
# 
# The BigQuery table is only read, never changed.

# ## Step 0: Install packages (run once, then restart the kernel)

# In[1]:




# ## Config
# Set `OUTPUT_DIR` to the event folder. Each supplier gets its own new Excel file. Set `SAVE_COMBINED_FILE = False` to skip the internal all-suppliers file.

# In[2]:


import os
import re
from datetime import datetime

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# =============================================================================
# CONFIG - edit here
# =============================================================================
BQ_PROJECT = "analytics-supplychain-trans"
TBL_SOURCE = "analytics-supplychain-trans.LAB_TRANS_ANALYTICS.sep_load_schedule_trans"

OUTPUT_DIR = os.path.join(
    os.environ.get("OUTPUT_ROOT", os.path.join(os.path.dirname(os.path.abspath(__file__)), "outputs")),
    "rough_draft"
)                  # e.g. r"\\AT2A5\#at2a5\vol4\DEPTS\...\Events Load Planning\2026 App"
FILE_PREFIX = "Rough Draft LP"

BLANK_SCAC_TEXT = "Refer to TMS"
PER_VENDOR_FILES = True              # one separate Excel file per supplier (vendor)
SAVE_COMBINED_FILE = True            # also save one internal file with every supplier's loads
TABS_PER_VENDOR = False              # add vendor tabs to the combined file

# Same columns as the current Rough Draft LP query
ROUGH_DRAFT_SQL = f"""
SELECT
  event,
  event_wave,     
  ship_date,
  load_id,
  tc_ship_id      AS Shipment_ID,
  vendor,
  TMS_SHIP_ID     AS Orig_ID,
  org_city,
  org_state,
  loc_NBR         AS DC_Nbr,
  dest_city,
  dest_state,
  DC_Type,
  mode,
  Backhaul,
  SCAC,
  delivery_date,
  PO,
  EXPCTD_ARVL_DT
FROM `{TBL_SOURCE}`
"""

DATE_COLS = ["ship_date", "delivery_date", "EXPCTD_ARVL_DT"]


# ## Functions

# In[3]:


# =============================================================================
# FUNCTIONS
# =============================================================================
def pull_rough_draft(bq, event=None):
    """Run the rough draft query. Optional filter on event_wave."""
    from google.cloud import bigquery
    sql, params = ROUGH_DRAFT_SQL, []
    if event:
        sql += "WHERE event = @event\n"
        params.append(bigquery.ScalarQueryParameter("event", "STRING", event))
    cfg = bigquery.QueryJobConfig(query_parameters=params)
    return bq.query(sql, job_config=cfg).to_dataframe()


def format_rough_draft(df):
    """Fill blank SCACs, fix dates, sort."""
    df = df.copy()
    scac = df["SCAC"].astype("string").str.strip()
    df["SCAC"] = scac.mask(scac.isna() | (scac == ""), BLANK_SCAC_TEXT)
    for c in DATE_COLS:
        if c in df.columns:
            df[c] = pd.to_datetime(df[c], errors="coerce")
    sort_cols = [c for c in ("event", "vendor", "ship_date", "load_id") if c in df.columns]
    return df.sort_values(sort_cols, kind="stable").reset_index(drop=True)


def _safe_name(text, limit):
    text = re.sub(r'[\\/*?:\[\]"<>|]', "", str(text)).strip() or "Blank"
    return text[:limit]


def _style_sheet(ws):
    font = Font(name="Arial", size=10)
    head_font = Font(name="Arial", size=10, bold=True, color="FFFFFF")
    head_fill = PatternFill("solid", start_color="F96302")      # orange header
    flag_fill = PatternFill("solid", start_color="FFF2CC")      # highlight "Refer to TMS"
    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    headers = [c.value for c in ws[1]]
    date_idx = {i + 1 for i, h in enumerate(headers) if h in DATE_COLS}
    scac_idx = headers.index("SCAC") + 1 if "SCAC" in headers else None

    for cell in ws[1]:
        cell.font, cell.fill, cell.border = head_font, head_fill, border
        cell.alignment = Alignment(horizontal="center", vertical="center")
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.font, cell.border = font, border
            if cell.column in date_idx:
                cell.number_format = "mm/dd/yyyy"
            if cell.column == scac_idx and cell.value == BLANK_SCAC_TEXT:
                cell.fill = flag_fill

    for i, h in enumerate(headers, start=1):
        width = max([len(str(h))] + [len(str(c.value)) for c in ws[get_column_letter(i)][1:] if c.value is not None])
        ws.column_dimensions[get_column_letter(i)].width = min(max(width + 2, 10), 40)
        if i in date_idx:
            ws.column_dimensions[get_column_letter(i)].width = 13
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


def write_workbook(df, path, vendor_tabs=False, sheet_name="All Loads"):
    with pd.ExcelWriter(path, engine="openpyxl") as xw:
        df.to_excel(xw, sheet_name=sheet_name, index=False)
        if vendor_tabs:
            used = set()
            for vendor, g in df.groupby(df["vendor"].fillna("Blank"), sort=True):
                name = _safe_name(vendor, 31)
                n = 2
                while name.lower() in used:                       # Excel tab names must be unique
                    name = f"{_safe_name(vendor, 28)}_{n}"; n += 1
                used.add(name.lower())
                g.to_excel(xw, sheet_name=name, index=False)
    wb = load_workbook(path)
    for ws in wb.worksheets:
        _style_sheet(ws)
    wb.save(path)
    return path


def export_rough_draft(df, event=None, out_dir=OUTPUT_DIR, vendor_tabs=TABS_PER_VENDOR,
                       vendor_files=PER_VENDOR_FILES, combined=SAVE_COMBINED_FILE):
    """Each supplier gets its own new workbook with only its loads."""
    os.makedirs(out_dir, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d")
    label = _safe_name(event, 60) + " " if event else ""
    files = []
    if combined:
        files.append(write_workbook(df, os.path.join(out_dir, f"{FILE_PREFIX} {label}ALL SUPPLIERS {stamp}.xlsx"),
                                    vendor_tabs))
    if vendor_files:
        for vendor, g in df.groupby(df["vendor"].fillna("Blank"), sort=True):
            path = os.path.join(out_dir, f"{FILE_PREFIX} {label}{_safe_name(vendor, 60)} {stamp}.xlsx")
            files.append(write_workbook(g.reset_index(drop=True), path, sheet_name=_safe_name(vendor, 31)))
    return files


def summary(df):
    print(f"{len(df)} loads | {df['vendor'].nunique()} vendors | "
          f"{(df['SCAC'] == BLANK_SCAC_TEXT).sum()} set to '{BLANK_SCAC_TEXT}'")
    print(f"Ship dates {df['ship_date'].min():%m/%d/%Y} - {df['ship_date'].max():%m/%d/%Y}")


# ## Run settings
# Set `EVENT` to an event wave (e.g. `"2026 Appliance Load In DFC"`) or leave `None` for everything in the table.

def run_rough_draft(
    event=None,
    save_combined_file=True
):
    """
    Generate the Rough Draft Load Plan.

    Parameters
    ----------
    event : str, optional
        Event wave to pull from sep_load_schedule_trans.

    save_combined_file : bool
        Whether to create the ALL SUPPLIERS workbook.

    Returns
    -------
    dict
        JSON-friendly result for FastAPI / Copilot Studio.
    """

    from google.cloud import bigquery

    try:

        # Connect to BigQuery
        bq = bigquery.Client(
            project=BQ_PROJECT
        )

        # Pull planned loads
        raw = pull_rough_draft(
            bq=bq,
            event=event
        )

        # Format supplier-facing version
        rough = format_rough_draft(raw)

        # Nothing found for the requested event
        if rough.empty:

            return {
                "status": "FAILED",
                "event": event,
                "message": (
                    f"No planned loads found for '{event}'."
                    if event
                    else "No planned loads found."
                ),
                "load_count": 0,
                "supplier_count": 0,
                "refer_to_tms_count": 0,
                "file_count": 0,
                "files": []
            }

        # Create an event-specific output folder
        event_folder = _safe_name(
            event or "ALL_EVENTS",
            60
        )

        output_dir = os.path.join(
            OUTPUT_DIR,
            event_folder
        )

        # Create supplier + combined Excel files
        files = export_rough_draft(
            df=rough,
            event=event,
            out_dir=output_dir,
            vendor_tabs=False,
            vendor_files=True,
            combined=save_combined_file
        )

        supplier_count = int(
            rough["vendor"]
            .dropna()
            .nunique()
        )

        refer_to_tms_count = int(
            (
                rough["SCAC"]
                == BLANK_SCAC_TEXT
            ).sum()
        )

        # Return only JSON-safe data
        return {
            "status": "SUCCESS",
            "event": event,
            "message": (
                "Rough draft created successfully."
            ),
            "load_count": int(len(rough)),
            "supplier_count": supplier_count,
            "refer_to_tms_count": (
                refer_to_tms_count
            ),
            "file_count": int(len(files)),
            "files": [
                {
                    "file_name": (
                        os.path.basename(path)
                    ),
                    "file_path": (
                        os.path.abspath(path)
                    )
                }
                for path in files
            ]
        }

    except Exception as error:

        return {
            "status": "FAILED",
            "event": event,
            "message": str(error),
            "load_count": 0,
            "supplier_count": 0,
            "refer_to_tms_count": 0,
            "file_count": 0,
            "files": []
        }

