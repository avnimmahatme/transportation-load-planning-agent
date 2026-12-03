#!/usr/bin/env python
# coding: utf-8

# # Final Load Plan (v1.2)
# Adds shipment IDs from `Sid_Events_Agent`, applies the rows in `Modifications_event_agent` to the plan in `sep_load_schedule_trans`, writes `LP_FINAL_LOAD_PLAN`, optionally publishes to `LP_FINAL_LP_REPOSITORY`, and exports Final LP Excel files (one per supplier).
# 
# `sep_load_schedule_trans` is only read, never changed.
# 
# **Publishing requires a SID on every load.**

# ## Step 0: Install packages (run once, then restart the kernel)

# In[1]:


#%pip install --upgrade pandas openpyxl google-cloud-bigquery db-dtypes pyarrow


# ## Config and functions
# Table names, column mapping and Excel settings are at the top of this cell.

# In[2]:


import getpass
import os
import re
import uuid
from datetime import date, datetime, timedelta, timezone

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# =============================================================================
# CONFIG - edit here
# =============================================================================
BQ_PROJECT = "analytics-supplychain-trans"
BQ_DATASET = "LAB_TRANS_ANALYTICS"

TBL_PLAN       = f"{BQ_PROJECT}.{BQ_DATASET}.sep_load_schedule_trans"      # read only
TBL_MODS       = f"{BQ_PROJECT}.{BQ_DATASET}.Modifications_event_agent"    # user input: changes
TBL_SID        = f"{BQ_PROJECT}.{BQ_DATASET}.Sid_Events_Agent"             # user input: Load_ID -> SID
TBL_FINAL      = f"{BQ_PROJECT}.{BQ_DATASET}.LP_FINAL_LOAD_PLAN"           # replaced every run
TBL_REPOSITORY = f"{BQ_PROJECT}.{BQ_DATASET}.LP_FINAL_LP_REPOSITORY"       # one final plan per event
TBL_RUN_LOG    = f"{BQ_PROJECT}.{BQ_DATASET}.LP_RUN_LOG"                   # shared with the planner

OUTPUT_DIR = os.path.join(
    os.environ.get("OUTPUT_ROOT", os.path.join(os.path.dirname(os.path.abspath(__file__)), "outputs")),
    "final_draft"
)           # folder for the Final LP Excel files
FILE_PREFIX = "Final LP"
BLANK_SCAC_TEXT = "Refer to TMS"
SAVE_COMBINED_FILE = True   # also save an ALL SUPPLIERS file

UPLOADED_BY = None          # None = computer login
ROLL_WEEKEND_DELIVERY = True
EXTRA_BLOCKED_DATES = []    # extra non-ship dates for the weekend/holiday warning

# Modifications column -> sep_load_schedule_trans column(s)
# Blank in the modifications table = keep the planned value.
MOD_MAP = {
    "DC_Type":     ["dc_type"],
    "Mode":        ["mode"],
    "Scac":        ["scac", "carrier_nm"],     # carrier name = SCAC
    "Ship_date":   ["ship_date"],
    "Orign_City":  ["org_city"],
    "Orign_state": ["org_state"],
    "Orign_ID":    ["tms_ship_id"],            # origin ID lives in tms_ship_id
    "Transit":     ["transit"],
    "Comment":     ["comment"],
}
# Shipment IDs come from Sid_Events_Agent: SID -> tc_ship_id
REQUIRED_MOD_COLS = ["Load_ID", "DC_Type", "Mode"]

AUDIT_SCHEMA = [("RUN_ID", "STRING"), ("EVENT_ID", "STRING"),
                ("UPLOADED_BY", "STRING"), ("UPLOAD_TIMESTAMP", "TIMESTAMP")]
SWFO_SCHEMA = [
    ("event", "STRING"), ("event_wave", "STRING"), ("expctd_arvl_dt", "DATE"), ("load_id", "STRING"),
    ("leading_po", "STRING"), ("po_count", "INTEGER"), ("dc_type", "STRING"), ("mode", "STRING"),
    ("ship_date", "DATE"), ("delivery_date", "DATE"), ("transit", "FLOAT"), ("vendor", "STRING"),
    ("mvndr_nbr", "INTEGER"), ("org_city", "STRING"), ("org_state", "STRING"), ("dest_city", "STRING"),
    ("dest_state", "STRING"), ("loc_nbr", "STRING"), ("backhaul", "STRING"), ("tms_ship_id", "STRING"),
    ("scac", "STRING"), ("carrier_nm", "STRING"), ("po", "STRING"), ("po_type", "STRING"),
    ("tc_ship_id", "STRING"), ("comment", "STRING"), ("scac_2", "STRING"),
]
FINAL_SCHEMA = SWFO_SCHEMA + [("modified", "BOOLEAN")]
REPOSITORY_SCHEMA = FINAL_SCHEMA + AUDIT_SCHEMA
RUN_LOG_SCHEMA = AUDIT_SCHEMA + [
    ("STATUS", "STRING"), ("MESSAGE", "STRING"), ("LOAD_COUNT", "INTEGER"),
    ("ERROR_COUNT", "INTEGER"), ("WARNING_COUNT", "INTEGER"), ("SOLVER_STATUS", "STRING"),
]

# Final LP Excel layout (same as the Rough Draft LP)
EXCEL_COLUMNS = {
    "event_wave": "event", "ship_date": "ship_date", "load_id": "load_id", "tc_ship_id": "Shipment_ID",
    "vendor": "vendor", "tms_ship_id": "Orig_ID", "org_city": "org_city", "org_state": "org_state",
    "loc_nbr": "DC_Nbr", "dest_city": "dest_city", "dest_state": "dest_state", "dc_type": "DC_Type",
    "mode": "mode", "backhaul": "Backhaul", "scac": "SCAC", "delivery_date": "delivery_date",
    "po": "PO", "expctd_arvl_dt": "EXPCTD_ARVL_DT", "comment": "Comment",
}
DATE_COLS = ["ship_date", "delivery_date", "expctd_arvl_dt"]

# =============================================================================
# CALENDAR
# =============================================================================
def _nth_weekday(y, m, wd, n):
    d = date(y, m, 1)
    d += timedelta(days=(wd - d.weekday()) % 7)
    return d + timedelta(weeks=n - 1)


def _last_weekday(y, m, wd):
    d = date(y, m + 1, 1) - timedelta(days=1) if m < 12 else date(y, 12, 31)
    return d - timedelta(days=(d.weekday() - wd) % 7)


def _observed(d):
    return d - timedelta(days=1) if d.weekday() == 5 else d + timedelta(days=1) if d.weekday() == 6 else d


def us_major_holidays(years):
    out = set()
    for y in years:
        for d in (date(y, 1, 1), date(y, 7, 4), date(y, 12, 25)):
            out |= {d, _observed(d)}
        out.add(_last_weekday(y, 5, 0))
        out.add(_nth_weekday(y, 9, 0, 1))
        out.add(_nth_weekday(y, 11, 3, 4))
    return out | set(EXTRA_BLOCKED_DATES)


def delivery_date(ship, transit_days):
    d = ship + timedelta(days=int(transit_days))
    if ROLL_WEEKEND_DELIVERY and d.weekday() >= 5:
        d += timedelta(days=7 - d.weekday())
    return d

# =============================================================================
# LOAD
# =============================================================================
def _clean_str(s):
    s = s.astype("string").str.strip().str.replace(r"\.0$", "", regex=True)
    return s.replace({"": pd.NA, "nan": pd.NA, "None": pd.NA, "<NA>": pd.NA})


def read_plan(bq=None, event=None, local_path=None):
    if bq is not None:
        from google.cloud import bigquery
        sql, params = f"SELECT * FROM `{TBL_PLAN}`", []
        if event:
            sql += " WHERE event = @event"
            params.append(bigquery.ScalarQueryParameter("event", "STRING", event))
        plan = bq.query(sql, job_config=bigquery.QueryJobConfig(query_parameters=params)).to_dataframe()
    else:
        plan = pd.read_csv(local_path, dtype=str)
        if event:
            plan = plan[plan["event"] == event]
    plan.columns = [c.lower() for c in plan.columns]
    for n, t in SWFO_SCHEMA:
        if n not in plan.columns:
            plan[n] = pd.NA
        if t == "STRING":
            plan[n] = _clean_str(plan[n])
        elif t == "DATE":
            plan[n] = pd.to_datetime(plan[n], errors="coerce").dt.date
        elif t == "INTEGER":
            plan[n] = pd.to_numeric(plan[n], errors="coerce").astype("Int64")
        elif t == "FLOAT":
            plan[n] = pd.to_numeric(plan[n], errors="coerce").astype(float)
    return plan[[n for n, _ in SWFO_SCHEMA]].reset_index(drop=True)


def read_mods(bq=None, local_path=None):
    if bq is not None:
        mods = bq.query(f"SELECT * FROM `{TBL_MODS}`").to_dataframe()
    elif local_path and os.path.exists(local_path):
        mods = pd.read_csv(local_path, dtype=str)
    else:
        mods = pd.DataFrame(columns=REQUIRED_MOD_COLS)
    # Accept any case and both spellings (Origin_City / Orign_City, Ship_Date / Ship_date)
    key = lambda c: re.sub(r"[^a-z0-9]", "", str(c).lower())
    lookup = {key(c): c for c in REQUIRED_MOD_COLS + list(MOD_MAP)}
    lookup.update({"origincity": "Orign_City", "originstate": "Orign_state", "originid": "Orign_ID"})
    mods = mods.rename(columns={c: lookup[key(c)] for c in mods.columns if key(c) in lookup})
    for c in mods.columns:
        if c == "Ship_date":
            mods[c] = pd.to_datetime(mods[c], errors="coerce").dt.date
        elif c == "Transit":
            mods[c] = pd.to_numeric(mods[c], errors="coerce")
        else:
            mods[c] = _clean_str(mods[c])
    for c in REQUIRED_MOD_COLS:
        if c not in mods.columns:
            mods[c] = pd.NA
    return mods.reset_index(drop=True)

def read_sids(bq=None, local_path=None):
    if bq is not None:
        sids = bq.query(f"SELECT * FROM `{TBL_SID}`").to_dataframe()
    elif local_path and os.path.exists(local_path):
        sids = pd.read_csv(local_path, dtype=str)
    else:
        sids = pd.DataFrame(columns=["Load_ID", "SID"])
    key = lambda c: re.sub(r"[^a-z0-9]", "", str(c).lower())
    sids = sids.rename(columns={c: {"loadid": "Load_ID", "sid": "SID"}[key(c)]
                                for c in sids.columns if key(c) in ("loadid", "sid")})
    sids["Load_ID"] = _clean_str(sids["Load_ID"])
    sids["SID"] = _clean_str(sids["SID"])        # INTEGER in BQ, kept as text (no ".0", no commas)
    return sids[["Load_ID", "SID"]].reset_index(drop=True)

# =============================================================================
# VALIDATE
# =============================================================================
def validate_sids(sids, plan, all_plan_ids):
    issues = []

    def add(load_id, check, severity):
        issues.append({"Load_ID": load_id, "check": check, "severity": severity})

    for i in sids.index[sids["Load_ID"].isna()]:
        add(None, f"SID {sids.at[i, 'SID']} has no Load_ID", "ERROR")
    known = sids["Load_ID"].notna()
    for i in sids.index[known & sids["SID"].isna()]:
        add(sids.at[i, "Load_ID"], "SID row with blank SID (ignored)", "WARN")
    for i in sids.index[known & ~sids["Load_ID"].isin(all_plan_ids)]:
        add(sids.at[i, "Load_ID"], "SID Load_ID not in sep_load_schedule_trans", "ERROR")

    good = sids[known & sids["SID"].notna()]
    for lid, g in good.groupby("Load_ID"):
        if g["SID"].nunique() > 1:
            add(lid, f"Load_ID has multiple SIDs: {sorted(g['SID'].unique())}", "ERROR")
    for sid, g in good.groupby("SID"):
        if g["Load_ID"].nunique() > 1:
            add(", ".join(sorted(g["Load_ID"].unique())), f"SID {sid} is on more than one load", "ERROR")

    in_event = set(good["Load_ID"]) & set(plan["load_id"])
    missing = sorted(set(plan["load_id"]) - in_event)
    if missing:
        add(None, f"{len(missing)} loads have no SID yet (e.g. {', '.join(missing[:5])})", "WARN")
    return pd.DataFrame(issues, columns=["Load_ID", "check", "severity"])


def validate_mods(mods, plan, all_plan_ids):
    """all_plan_ids: every load_id in sep_load_schedule_trans (so other events' mods aren't flagged)."""
    issues = []

    def add(load_id, check, severity):
        issues.append({"Load_ID": load_id, "check": check, "severity": severity})

    for c in REQUIRED_MOD_COLS:
        for i in mods.index[mods[c].isna()]:
            add(mods.at[i, "Load_ID"], f"Missing {c}", "ERROR")

    known = mods["Load_ID"].notna()
    for i in mods.index[known & ~mods["Load_ID"].isin(all_plan_ids)]:
        add(mods.at[i, "Load_ID"], "Load_ID not in sep_load_schedule_trans", "ERROR")

    if "Transit" in mods.columns:
        for i in mods.index[mods["Transit"].notna() & (mods["Transit"] <= 0)]:
            add(mods.at[i, "Load_ID"], "Transit must be > 0", "ERROR")

    # Same Load_ID on more than one row: OK if values agree, ERROR if they conflict
    mod_cols = [c for c in MOD_MAP if c in mods.columns]
    for lid, g in mods[known].groupby("Load_ID"):
        if len(g) > 1:
            for c in mod_cols:
                vals = g[c].dropna().unique()
                if len(vals) > 1:
                    add(lid, f"Conflicting {c} values on multiple rows: {list(map(str, vals))}", "ERROR")

    # Warnings for this event's loads
    in_event = mods[known & mods["Load_ID"].isin(plan["load_id"])]
    base = plan.set_index("load_id")
    if "Ship_date" in in_event.columns:
        dates = in_event["Ship_date"].dropna()
        hol = us_major_holidays({d.year for d in dates}) if len(dates) else set()
        for i in dates.index:
            d = dates[i]
            if d.weekday() >= 5 or d in hol:
                add(in_event.at[i, "Load_ID"], f"Ship date {d} is a weekend/holiday", "WARN")
    for c, col in (("DC_Type", "dc_type"), ("Mode", "mode")):
        for i in in_event.index:
            new, old = in_event.at[i, c], base.at[in_event.at[i, "Load_ID"], col]
            if pd.notna(new) and pd.notna(old) and str(new).upper() != str(old).upper():
                add(in_event.at[i, "Load_ID"], f"{c} changed: {old} -> {new}", "WARN")

    return pd.DataFrame(issues, columns=["Load_ID", "check", "severity"])

# =============================================================================
# APPLY
# =============================================================================
def apply_sids(plan, sids):
    """Write SID into tc_ship_id. Returns (plan, change rows)."""
    final = plan.copy()
    final["modified"] = False
    m = sids.dropna().drop_duplicates("Load_ID").set_index("Load_ID")["SID"]
    changes = []
    for i in final.index[final["load_id"].isin(m.index)]:
        lid, new, old = final.at[i, "load_id"], m[final.at[i, "load_id"]], final.at[i, "tc_ship_id"]
        if pd.isna(old) or str(old) != str(new):
            changes.append({"load_id": lid, "field": "tc_ship_id", "old": old, "new": new})
            final.at[i, "tc_ship_id"] = new
            final.at[i, "modified"] = True
    return final, changes


def apply_mods(plan, mods):
    final = plan.copy()
    if "modified" not in final.columns:
        final["modified"] = False
    mods = mods[mods["Load_ID"].isin(final["load_id"])]
    if mods.empty:
        return final, pd.DataFrame(columns=["load_id", "field", "old", "new"])

    # Collapse to one row per Load_ID (validated: no conflicts) - first non-blank value wins
    mod_cols = [c for c in MOD_MAP if c in mods.columns]
    merged = mods.groupby("Load_ID")[mod_cols].first()

    changes = []
    idx = final.set_index("load_id").index
    for lid, row in merged.iterrows():
        i = final.index[idx == lid][0]
        recalc = False
        for c in mod_cols:
            new = row[c]
            if pd.isna(new):
                continue
            for col in MOD_MAP[c]:
                old = final.at[i, col]
                val = float(new) if col == "transit" else new
                if pd.isna(old) or str(old) != str(val):
                    changes.append({"load_id": lid, "field": col, "old": old, "new": val})
                    final.at[i, col] = val
                    final.at[i, "modified"] = True
                    recalc |= col in ("ship_date", "transit")
        if recalc and pd.notna(final.at[i, "ship_date"]) and pd.notna(final.at[i, "transit"]):
            new_del = delivery_date(final.at[i, "ship_date"], final.at[i, "transit"])
            if new_del != final.at[i, "delivery_date"]:
                changes.append({"load_id": lid, "field": "delivery_date",
                                "old": final.at[i, "delivery_date"], "new": new_del})
            final.at[i, "delivery_date"] = new_del
            final.at[i, "expctd_arvl_dt"] = new_del
    return final, pd.DataFrame(changes, columns=["load_id", "field", "old", "new"])

# =============================================================================
# WRITE
# =============================================================================
def _current_user():
    """Login name, or 'service' when running in a container without one."""
    try:
        return getpass.getuser()
    except Exception:
        return "service"


def new_run():
    ts = datetime.now(timezone.utc).replace(microsecond=0)
    return {"RUN_ID": ts.strftime("%Y%m%d_%H%M%S") + "_" + uuid.uuid4().hex[:6].upper(),
            "UPLOADED_BY": UPLOADED_BY or _current_user(),
            "UPLOAD_TIMESTAMP": pd.Timestamp(ts)}


def stamp(df, run, event_col="event"):
    out = df.copy()
    out["RUN_ID"] = run["RUN_ID"]
    out["EVENT_ID"] = out[event_col]
    out["UPLOADED_BY"] = run["UPLOADED_BY"]
    out["UPLOAD_TIMESTAMP"] = run["UPLOAD_TIMESTAMP"]
    return out


def _prep(df, schema):
    df = df.copy()
    for n, t in schema:
        if t == "STRING":
            df[n] = df[n].astype("string")
        elif t == "BOOLEAN":
            df[n] = df[n].astype("boolean")
    return df[[n for n, _ in schema]]


def write_table(df, table, schema, bq=None, local_name=None, append=False):
    df = _prep(df, schema)
    if bq is not None:
        from google.cloud import bigquery
        cfg = bigquery.LoadJobConfig(write_disposition="WRITE_APPEND" if append else "WRITE_TRUNCATE",
                                     schema=[bigquery.SchemaField(n, t, mode="NULLABLE") for n, t in schema])
        bq.load_table_from_dataframe(df, table, job_config=cfg).result()
        print(f"  {'appended' if append else 'wrote'} {len(df)} rows -> {table}")
    else:
        exists = append and os.path.exists(local_name)
        df.to_csv(local_name, index=False, mode="a" if exists else "w", header=not exists)
        print(f"  {'appended' if append else 'wrote'} {len(df)} rows -> {local_name}")


def publish_to_repository(final, event, run, bq=None, local_name="final_lp_repository.csv"):
    """Replace this event's rows in the repository (other events untouched)."""
    rows = stamp(final, run)
    if bq is not None:
        from google.cloud import bigquery
        from google.api_core.exceptions import NotFound
        try:
            job = bq.query(f"DELETE FROM `{TBL_REPOSITORY}` WHERE EVENT_ID = @event",
                           job_config=bigquery.QueryJobConfig(query_parameters=[
                               bigquery.ScalarQueryParameter("event", "STRING", event)]))
            job.result()
            print(f"  removed {job.num_dml_affected_rows or 0} old rows for '{event}'")
        except NotFound:
            print("  repository table not found - it will be created")
    elif os.path.exists(local_name):
        old = pd.read_csv(local_name, dtype=str)
        old[old["EVENT_ID"] != event].to_csv(local_name, index=False)
    write_table(rows, TBL_REPOSITORY, REPOSITORY_SCHEMA, bq, local_name, append=True)


def log_run(run, bq, status, message, event, load_count=None, errors=None, warnings=None,
            local_name="run_log.csv"):
    row = pd.DataFrame([{**run, "EVENT_ID": event, "STATUS": status, "MESSAGE": message,
                         "LOAD_COUNT": load_count, "ERROR_COUNT": errors, "WARNING_COUNT": warnings,
                         "SOLVER_STATUS": None}])
    for c in ("LOAD_COUNT", "ERROR_COUNT", "WARNING_COUNT"):
        row[c] = row[c].astype("Int64")
    write_table(row, TBL_RUN_LOG, RUN_LOG_SCHEMA, bq, local_name, append=True)

# =============================================================================
# EXCEL
# =============================================================================

def _safe_name(text, limit):
    return (
        re.sub(
            r'[\\/*?:\[\]"<>|]',
            "",
            str(text)
        ).strip()
        or "Blank"
    )[:limit]


def to_excel_layout(final):
    out = final[list(EXCEL_COLUMNS)].rename(columns=EXCEL_COLUMNS).copy()
    scac = out["SCAC"].astype("string").str.strip()
    out["SCAC"] = scac.mask(scac.isna() | (scac == ""), BLANK_SCAC_TEXT)
    for c in ("ship_date", "delivery_date", "EXPCTD_ARVL_DT"):
        out[c] = pd.to_datetime(out[c], errors="coerce")
    return out.sort_values(["event", "vendor", "ship_date", "load_id"], kind="stable").reset_index(drop=True)


def _style(ws):
    font, head = Font(name="Arial", size=10), Font(name="Arial", size=10, bold=True, color="FFFFFF")
    head_fill = PatternFill("solid", start_color="F96302")
    flag_fill = PatternFill("solid", start_color="FFF2CC")
    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    headers = [c.value for c in ws[1]]
    dates = {i + 1 for i, h in enumerate(headers) if h in ("ship_date", "delivery_date", "EXPCTD_ARVL_DT")}
    scac = headers.index("SCAC") + 1
    for c in ws[1]:
        c.font, c.fill, c.border = head, head_fill, border
        c.alignment = Alignment(horizontal="center", vertical="center")
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.font, c.border = font, border
            if c.column in dates:
                c.number_format = "mm/dd/yyyy"
            if c.column == scac and c.value == BLANK_SCAC_TEXT:
                c.fill = flag_fill
    for i, h in enumerate(headers, start=1):
        col = get_column_letter(i)
        w = max([len(str(h))] + [len(str(c.value)) for c in ws[col][1:] if c.value is not None])
        ws.column_dimensions[col].width = 13 if i in dates else min(max(w + 2, 10), 40)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


def _write_xlsx(df, path, sheet):
    with pd.ExcelWriter(path, engine="openpyxl") as xw:
        df.to_excel(xw, sheet_name=sheet, index=False)
    wb = load_workbook(path)
    _style(wb.active)
    wb.save(path)
    return path


def export_final_lp(final, event=None, out_dir=OUTPUT_DIR, combined=SAVE_COMBINED_FILE):
    os.makedirs(out_dir, exist_ok=True)
    xl = to_excel_layout(final)
    stamp_ = datetime.now().strftime("%Y%m%d")
    label = _safe_name(event, 60) + " " if event else ""
    files = []
    if combined:
        files.append(_write_xlsx(xl, os.path.join(out_dir, f"{FILE_PREFIX} {label}ALL SUPPLIERS {stamp_}.xlsx"),
                                 "All Loads"))
    for vendor, g in xl.groupby(xl["vendor"].fillna("Blank"), sort=True):
        files.append(_write_xlsx(g.reset_index(drop=True),
                                 os.path.join(out_dir, f"{FILE_PREFIX} {label}{_safe_name(vendor, 60)} {stamp_}.xlsx"),
                                 _safe_name(vendor, 31)))
    return files

# =============================================================================
# ENTRY POINT (notebook, command line, or agent)
# =============================================================================

def run_final_lp(
    event=None,
    publish=False,
    requested_by=None,
    mode="bq",
    out_dir=None,
    plan_file=None,
    mods_file=None,
    sid_file=None,
    show=print
):
    """Returns a dict the agent can read: status, message, counts, files."""

    bq = None

    if mode == "bq":
        from google.cloud import bigquery
        bq = bigquery.Client(project=BQ_PROJECT)

    run = new_run()

    if requested_by:
        run["UPLOADED_BY"] = requested_by

    if out_dir is None:
        event_folder = _safe_name(
            event or "ALL_EVENTS",
            60
        )

        out_dir = os.path.join(
            OUTPUT_DIR,
            event_folder
        )

    show(
        f"RUN_ID {run['RUN_ID']} | "
        f"{run['UPLOADED_BY']} | "
        f"event={event} | publish={publish}"
    )

    def fail(msg, **kw):
        log_run(
            run,
            bq,
            "FAILED",
            "FINAL_LP: " + msg,
            event,
            **kw
        )

        show("STOP: " + msg)

        return {
            "status": "FAILED",
            "message": msg,
            "run_id": run["RUN_ID"],
            **kw
        }

    if publish and not event:
        return fail(
            "publish needs an event (one event at a time)"
        )

    all_plan = read_plan(
        bq,
        None,
        plan_file
    )

    plan = (
        all_plan[
            all_plan["event"] == event
        ].reset_index(drop=True)
        if event
        else all_plan
    )

    if plan.empty:
        return fail(
            f"no loads in sep_load_schedule_trans for event '{event}'"
        )

    mods = read_mods(
        bq,
        mods_file
    )

    sids = read_sids(
        bq,
        sid_file
    )

    show(
        f"{len(plan)} planned loads | "
        f"{len(sids)} SID rows | "
        f"{len(mods)} modification rows"
    )

    ids = set(all_plan["load_id"].dropna())
    issues = pd.concat([validate_sids(sids, plan, ids), validate_mods(mods, plan, ids)], ignore_index=True)
    errors = issues[issues["severity"] == "ERROR"]
    n_warn = int((issues["severity"] == "WARN").sum())
    if len(issues):
        show(issues.to_string(index=False))
    if not errors.empty:
        return fail(f"{len(errors)} errors - fix Sid_Events_Agent / Modifications_event_agent and rerun",
                    load_count=len(plan), errors=len(errors), warnings=n_warn)

    with_sid, sid_changes = apply_sids(plan, sids)
    final, mod_changes = apply_mods(with_sid, mods)
    changes = pd.concat([pd.DataFrame(sid_changes, columns=["load_id", "field", "old", "new"]), mod_changes],
                        ignore_index=True)
    n_sid = int(final["tc_ship_id"].notna().sum())
    show(f"{n_sid}/{len(final)} loads have a SID | {int(final['modified'].sum())} loads modified | "
         f"{len(changes)} field changes")

    # Publishing requires a SID on every load
    no_sid = final.loc[final["tc_ship_id"].isna(), "load_id"].tolist()
    if publish and no_sid:
        return fail(f"cannot publish: {len(no_sid)} loads have no SID "
                    f"({', '.join(no_sid[:10])}{' ...' if len(no_sid) > 10 else ''}). "
                    f"Add them to Sid_Events_Agent and rerun",
                    load_count=len(final), errors=len(no_sid), warnings=n_warn)
    write_table(final, TBL_FINAL, FINAL_SCHEMA, bq, "final_load_plan.csv")

    if publish:
        publish_to_repository(final, event, run, bq)
    files = export_final_lp(final, event, out_dir)
    for f in files:
        show("  saved " + os.path.abspath(f))

    msg = (
        f"{'PUBLISHED' if publish else 'DRAFT'}: "
        f"{n_sid}/{len(final)} loads with SID, "
        f"{int(final['modified'].sum())} loads modified"
    )

    log_run(
        run,
        bq,
        "SUCCESS",
        "FINAL_LP " + msg,
        event,
        len(final),
        0,
        n_warn
    )

    changes_json = (
        changes
        .head(100)
        .where(pd.notna(changes), None)
        .to_dict(orient="records")
    )

    issues_json = (
        issues
        .head(100)
        .where(pd.notna(issues), None)
        .to_dict(orient="records")
    )

    return {
        "status": "SUCCESS",
        "message": msg,
        "run_id": run["RUN_ID"],
        "event": event,
        "load_count": int(len(final)),
        "modified_loads": int(final["modified"].sum()),
        "loads_with_sid": n_sid,
        "loads_missing_sid": int(len(final) - n_sid),
        "warning_count": n_warn,
        "change_count": int(len(changes)),
        "issue_count": int(len(issues)),
        "files": [
            {
                "file_name": os.path.basename(path),
                "file_path": os.path.abspath(path)
            }
            for path in files
        ],
        "published": publish,
        "changes": changes_json,
        "issues": issues_json
    }