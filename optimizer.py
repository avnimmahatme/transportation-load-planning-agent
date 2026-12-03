#!/usr/bin/env python
# coding: utf-8

# # Event Load Planner (v1.6)
# Run the cells top to bottom. Change settings only in **Imports and config** and **Run settings**.
# 
# Pipeline: validate → transit + SCAC → staging → CP-SAT optimize → delivery dates → final SWFO table → master history.
# 
# `RUN_ID`, `EVENT_ID`, `UPLOADED_BY`, `UPLOAD_TIMESTAMP` are added to `LP_SWFO_HISTORY`, `LP_RUN_LOG` and `LP_VALIDATION_ISSUES`. `sep_load_schedule_trans` and `LP_STAGING` keep their original columns.

# ## Step 0: Install packages (run once, then restart the kernel)

# In[1]:


#%pip install --upgrade ortools pandas numpy google-cloud-bigquery db-dtypes pyarrow openpyxl


# ## Imports and config
# Table names, holidays, bell curve and weights are set here.

# In[2]:


import getpass
import math
import os
import sys
import uuid
from datetime import date, datetime, timedelta, timezone

import pandas as pd

# =============================================================================
# CONFIG - edit here
# =============================================================================
BQ_PROJECT = "analytics-supplychain-trans"
BQ_DATASET = "LAB_TRANS_ANALYTICS"

# Inputs
TBL_PO       = f"{BQ_PROJECT}.{BQ_DATASET}.PO_Events_Agent"
TBL_BID      = f"{BQ_PROJECT}.{BQ_DATASET}.Bid_Events_Agent"
TBL_CAPACITY = f"{BQ_PROJECT}.{BQ_DATASET}.Constraints_event_agent"

# Outputs (replaced each run)
TBL_STAGING  = f"{BQ_PROJECT}.{BQ_DATASET}.LP_STAGING"
TBL_FINAL    = f"{BQ_PROJECT}.{BQ_DATASET}.sep_load_schedule_trans"   # SWFO upload table
TBL_ISSUES   = f"{BQ_PROJECT}.{BQ_DATASET}.LP_VALIDATION_ISSUES"

# Master repository (appended each run, never replaced)
TBL_HISTORY  = f"{BQ_PROJECT}.{BQ_DATASET}.LP_SWFO_HISTORY"   # every SWFO row from every run
TBL_RUN_LOG  = f"{BQ_PROJECT}.{BQ_DATASET}.LP_RUN_LOG"        # one row per run (success or fail)

# UPLOADED_BY: None = your computer login (e.g. XU73AN3). Or set a name/email.
UPLOADED_BY = None

# Audit columns - added to LP_SWFO_HISTORY, LP_RUN_LOG and LP_VALIDATION_ISSUES
AUDIT_SCHEMA = [("RUN_ID", "STRING"), ("EVENT_ID", "STRING"),
                ("UPLOADED_BY", "STRING"), ("UPLOAD_TIMESTAMP", "TIMESTAMP")]

# Schema of sep_load_schedule_trans (Upload File to run SWFO 1) - no audit columns
SWFO_SCHEMA = [
    ("event", "STRING"), ("event_wave", "STRING"), ("expctd_arvl_dt", "DATE"), ("load_id", "STRING"),
    ("leading_po", "STRING"), ("po_count", "INTEGER"), ("dc_type", "STRING"), ("mode", "STRING"),
    ("ship_date", "DATE"), ("delivery_date", "DATE"), ("transit", "FLOAT"), ("vendor", "STRING"),
    ("mvndr_nbr", "INTEGER"), ("org_city", "STRING"), ("org_state", "STRING"), ("dest_city", "STRING"),
    ("dest_state", "STRING"), ("loc_nbr", "STRING"), ("backhaul", "STRING"), ("tms_ship_id", "STRING"),
    ("scac", "STRING"), ("carrier_nm", "STRING"), ("po", "STRING"), ("po_type", "STRING"),
    ("tc_ship_id", "STRING"), ("comment", "STRING"), ("scac_2", "STRING"),
]

# Master repository = SWFO columns + audit columns
HISTORY_SCHEMA = SWFO_SCHEMA + AUDIT_SCHEMA

# Validation issues + audit columns
ISSUES_SCHEMA = [("Event_name", "STRING"), ("Event_Wave", "STRING"), ("Load_ID", "STRING"),
                 ("PO", "STRING"), ("check", "STRING"), ("severity", "STRING")] + AUDIT_SCHEMA

RUN_LOG_SCHEMA = AUDIT_SCHEMA + [
    ("STATUS", "STRING"), ("MESSAGE", "STRING"), ("LOAD_COUNT", "INTEGER"),
    ("ERROR_COUNT", "INTEGER"), ("WARNING_COUNT", "INTEGER"), ("SOLVER_STATUS", "STRING"),
]

# Public zip centroid table (used only for the transit fallback)
TBL_ZIP_GEO = "bigquery-public-data.geo_us_boundaries.zip_codes"

# Transit fallback: miles = straight-line distance * ROAD_FACTOR; days = ceil(miles / MILES_PER_DAY)
ROAD_FACTOR   = 1.2
MILES_PER_DAY = 500

# Holidays: major US holidays are blocked automatically. Edit these per event.
EXTRA_BLOCKED_DATES = []   # e.g. [date(2026, 12, 24)]
UNBLOCK_DATES       = []   # e.g. force a holiday to be a ship day

# If a delivery lands on Sat/Sun, roll it to Monday (DC capacity and DDD use the rolled date)
ROLL_WEEKEND_DELIVERY = True

# Bell curve: peak position as a fraction of the window (lower = earlier), and width
BELL_PEAK = 0.375
BELL_SIGMA_LEFT  = 0.20    # ramp-up width (fraction of the window)
BELL_SIGMA_RIGHT = 0.30    # ramp-down width (wider = longer tail)

# Objective weights (raise W_SEQ for a stricter long-to-short transit order)
W_BELL = 10
W_SEQ  = 1

SOLVER_TIME_LIMIT_SEC = 120
DEFAULT_PO_TYPE = "170"


# ## Functions: RUN TRACKING

# In[3]:


# =============================================================================
# RUN TRACKING
# =============================================================================
def _current_user():
    """Login name, or 'service' when running in a container without one."""
    try:
        return getpass.getuser()
    except Exception:
        return "service"


def new_run():
    """Auto-generated for every run. Nothing for the user to enter."""
    ts = datetime.now(timezone.utc).replace(microsecond=0)
    return {"RUN_ID": ts.strftime("%Y%m%d_%H%M%S") + "_" + uuid.uuid4().hex[:6].upper(),
            "UPLOADED_BY": UPLOADED_BY or _current_user(),
            "UPLOAD_TIMESTAMP": pd.Timestamp(ts)}


def stamp(df, run, event_col):
    """Add RUN_ID, EVENT_ID (= event name), UPLOADED_BY, UPLOAD_TIMESTAMP to every row."""
    out = df.copy()
    out["RUN_ID"] = run["RUN_ID"]
    out["EVENT_ID"] = out[event_col] if event_col in out.columns else None
    out["UPLOADED_BY"] = run["UPLOADED_BY"]
    out["UPLOAD_TIMESTAMP"] = run["UPLOAD_TIMESTAMP"]
    return out


def log_run(run, args, bq, status, message="", events=None, load_count=None,
            error_count=None, warning_count=None, solver_status=None):
    row = pd.DataFrame([{
        "RUN_ID": run["RUN_ID"], "EVENT_ID": ", ".join(sorted(events)) if events else None,
        "UPLOADED_BY": run["UPLOADED_BY"], "UPLOAD_TIMESTAMP": run["UPLOAD_TIMESTAMP"],
        "STATUS": status, "MESSAGE": message, "LOAD_COUNT": load_count,
        "ERROR_COUNT": error_count, "WARNING_COUNT": warning_count, "SOLVER_STATUS": solver_status,
    }])
    for c in ("LOAD_COUNT", "ERROR_COUNT", "WARNING_COUNT"):
        row[c] = row[c].astype("Int64")
    write(row, TBL_RUN_LOG, args, bq, "run_log.csv", schema=RUN_LOG_SCHEMA, append=True)


# ## Functions: 1. LOAD

# In[4]:


# =============================================================================
# 1. LOAD
# =============================================================================
STR_COLS = ["Event_name", "Event_Wave", "Load_ID", "PO", "DC_type", "Vendor", "MVNDR",
            "OD_Pair", "Org_ID", "Org_city", "Org_state", "Org_zip", "Dest_City",
            "Dest_State", "Dest_Zip", "Destination_ID", "Origin", "Destination",
            "Backhaul", "Mode", "SCAC", "Facility", "Facility_Type"]
DATE_COLS = ["Earliest_ship_date", "Latest_ship_date", "DDD"]


def clean_columns(df):
    """Standardize headers: 'Earliest _ship_date' -> 'Earliest_ship_date', 'Transit Time' -> 'Transit_Time'."""
    df.columns = ["_".join(str(c).replace("_", " ").split()) for c in df.columns]
    return df


CANONICAL_COLS = STR_COLS + DATE_COLS + ["Transit_Time", "Daily_Capacity"]


def canonical_columns(df):
    """Map headers to the names this script uses, ignoring case/spaces/underscores
    (e.g. Event_Name -> Event_name, Earliest_Ship_Date -> Earliest_ship_date)."""
    key = lambda c: "".join(ch for ch in str(c).lower() if ch.isalnum())
    lookup = {key(c): c for c in CANONICAL_COLS}
    return df.rename(columns={c: lookup[key(c)] for c in df.columns if key(c) in lookup})


def normalize(df):
    df = canonical_columns(clean_columns(df))
    for c in df.columns:
        if c in STR_COLS:
            s = df[c].astype("string").str.strip()
            s = s.str.replace(r"\.0$", "", regex=True)          # 6705.0 -> 6705
            df[c] = s.replace({"": pd.NA, "nan": pd.NA, "None": pd.NA, "<NA>": pd.NA})
        if c in DATE_COLS:
            df[c] = pd.to_datetime(df[c], errors="coerce").dt.date
    for z in ("Org_zip", "Dest_Zip"):
        if z in df.columns:
            df[z] = df[z].str.split("-").str[0].str.zfill(5)
    return df


def read_local(path):
    return pd.read_excel(path, dtype=str) if str(path).lower().endswith((".xlsx", ".xls")) \
        else pd.read_csv(path, dtype=str)


def load_inputs(args, bq=None):
    if args.mode == "bq":
        po  = bq.query(f"SELECT * FROM `{TBL_PO}`").to_dataframe()
        bid = bq.query(f"SELECT * FROM `{TBL_BID}`").to_dataframe()
        cap = bq.query(f"SELECT * FROM `{TBL_CAPACITY}`").to_dataframe()
        po, bid, cap = (canonical_columns(df) for df in (po, bid, cap))
        po, bid, cap = (df.astype({c: "string" for c in df.columns if c not in DATE_COLS}) for df in (po, bid, cap))
    else:
        po, bid, cap = read_local(args.po), read_local(args.bid), read_local(args.cap)
    po, bid, cap = normalize(po), normalize(bid), normalize(cap)
    if args.event:
        po = po[po["Event_name"] == args.event].copy()
    bid["Transit_Time"] = pd.to_numeric(bid.get("Transit_Time"), errors="coerce")
    cap["Daily_Capacity"] = pd.to_numeric(cap["Daily_Capacity"], errors="coerce")
    return po.reset_index(drop=True), bid, cap


# ## Functions: CALENDAR

# In[5]:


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
        out.add(_last_weekday(y, 5, 0))        # Memorial Day
        out.add(_nth_weekday(y, 9, 0, 1))      # Labor Day
        out.add(_nth_weekday(y, 11, 3, 4))     # Thanksgiving
    return (out | set(EXTRA_BLOCKED_DATES)) - set(UNBLOCK_DATES)


def ship_days(start, end, holidays):
    days, d = [], start
    while d <= end:
        if d.weekday() < 5 and d not in holidays:
            days.append(d)
        d += timedelta(days=1)
    return days


def delivery_date(ship, transit_days):
    d = ship + timedelta(days=int(transit_days))
    if ROLL_WEEKEND_DELIVERY and d.weekday() >= 5:
        d += timedelta(days=7 - d.weekday())
    return d


# ## Functions: 2. VALIDATE

# In[6]:


# =============================================================================
# 2. VALIDATE
# =============================================================================
def validate(po, cap):
    issues = []

    def flag(mask, check, severity):
        for _, r in po[mask].iterrows():
            issues.append({"Event_name": r.get("Event_name"), "Event_Wave": r.get("Event_Wave"),
                           "Load_ID": r.get("Load_ID"), "PO": r.get("PO"),
                           "check": check, "severity": severity})

    flag(po["Load_ID"].isna(), "Missing Load_ID", "ERROR")
    flag(po["Load_ID"].notna() & po.duplicated("Load_ID", keep=False), "Duplicate Load_ID", "ERROR")
    flag(po["PO"].isna(), "Missing PO", "ERROR")
    flag(po["PO"].notna() & po.duplicated("PO", keep=False), "Duplicate PO (1 PO = 1 Load_ID)", "ERROR")
    flag(po["Org_ID"].isna() | po["Destination_ID"].isna(), "Missing OD pair (Org_ID / Destination_ID)", "ERROR")
    flag(po["Earliest_ship_date"].isna() | po["Latest_ship_date"].isna(), "Missing ship window", "ERROR")
    flag(po["DDD"].isna(), "Missing DDD", "ERROR")

    ok = po["Earliest_ship_date"].notna() & po["Latest_ship_date"].notna()
    flag(ok & (po["Earliest_ship_date"] > po["Latest_ship_date"]), "Earliest ship date after latest", "ERROR")
    flag(ok & po["DDD"].notna() & (po["Latest_ship_date"] > po["DDD"]), "Latest ship date after DDD", "WARN")
    flag(po["Org_zip"].isna() | po["Dest_Zip"].isna(), "Missing origin/destination zip", "WARN")

    expected = po["Org_ID"].fillna("") + po["Dest_Zip"].fillna("")
    flag(po["OD_Pair"].notna() & (po["OD_Pair"] != expected), "OD_Pair != Org_ID + Dest_Zip", "WARN")

    for col in ("Earliest_ship_date", "Latest_ship_date", "DDD"):
        n = po.groupby(["Event_Wave", "Destination_ID"])[col].transform("nunique")
        flag(n > 1, f"{col} differs within wave + DC", "WARN")

    sup = cap[cap["Facility_Type"].str.lower().str.startswith("sup", na=False)]
    dst = cap[cap["Facility_Type"].str.lower().str.startswith("dest", na=False)]
    flag(po["Org_ID"].notna() & ~po["Org_ID"].isin(sup["Facility"]), "Origin missing from capacity table", "ERROR")
    flag(po["Destination_ID"].notna() & ~po["Destination_ID"].isin(dst["Facility"]), "DC missing from capacity table", "ERROR")
    for _, r in cap[cap["Daily_Capacity"].isna() | (cap["Daily_Capacity"] <= 0)].iterrows():
        issues.append({"Event_name": None, "Event_Wave": None, "Load_ID": None, "PO": None,
                       "check": f"Invalid Daily_Capacity for {r['Facility']}", "severity": "ERROR"})

    return pd.DataFrame(issues, columns=["Event_name", "Event_Wave", "Load_ID", "PO", "check", "severity"])


# ## Functions: 3. TRANSIT + SCAC

# In[7]:


# =============================================================================
# 3. TRANSIT + SCAC
# =============================================================================
def haversine_miles(lat1, lon1, lat2, lon2):
    r = 3958.8
    p1, p2 = math.radians(lat1), math.radians(lat2)
    dp, dl = p2 - p1, math.radians(lon2 - lon1)
    a = math.sin(dp / 2) ** 2 + math.cos(p1) * math.cos(p2) * math.sin(dl / 2) ** 2
    return 2 * r * math.asin(math.sqrt(a))


def get_zip_coords(zips, args, bq=None):
    zips = sorted({z for z in zips if isinstance(z, str)})
    if not zips:
        return {}
    if args.mode == "bq":
        sql = f"""SELECT zip_code, internal_point_lat AS lat, internal_point_lon AS lon
                  FROM `{TBL_ZIP_GEO}` WHERE zip_code IN UNNEST(@zips)"""
        from google.cloud import bigquery
        cfg = bigquery.QueryJobConfig(query_parameters=[bigquery.ArrayQueryParameter("zips", "STRING", zips)])
        df = bq.query(sql, job_config=cfg).to_dataframe()
    elif args.zips:
        df = clean_columns(read_local(args.zips))
        df.columns = [c.lower() for c in df.columns]
        df = df.rename(columns={"zip": "zip_code", "latitude": "lat", "longitude": "lon"})
        df["zip_code"] = df["zip_code"].astype(str).str.zfill(5)
    else:
        return {}
    return {r.zip_code: (float(r.lat), float(r.lon)) for r in df.itertuples()}


def assign_transit_and_scac(po, bid, args, bq=None):
    bid = bid.copy()
    lane_counts = bid.groupby(["Origin", "Destination"]).size().rename("bid_rows").reset_index()
    bid_first = bid.drop_duplicates(["Origin", "Destination"], keep="first")  # backup carriers: next iteration

    df = po.merge(bid_first[["Origin", "Destination", "Backhaul", "Transit_Time", "Mode", "SCAC"]],
                  how="left", left_on=["Org_ID", "Destination_ID"], right_on=["Origin", "Destination"])
    df = df.merge(lane_counts, how="left", on=["Origin", "Destination"]).drop(columns=["Origin", "Destination"])

    df["in_bid"] = df["bid_rows"].notna()
    df["transit_source"] = "BID"
    need_calc = df["Transit_Time"].isna()
    df.loc[need_calc, "transit_source"] = "CALC"

    if need_calc.any():
        coords = get_zip_coords(pd.concat([df.loc[need_calc, "Org_zip"], df.loc[need_calc, "Dest_Zip"]]), args, bq)
        for i in df.index[need_calc]:
            o, d = coords.get(df.at[i, "Org_zip"]), coords.get(df.at[i, "Dest_Zip"])
            if o and d:
                miles = haversine_miles(*o, *d) * ROAD_FACTOR
                df.at[i, "Transit_Time"] = max(1, math.ceil(miles / MILES_PER_DAY))
            else:
                df.at[i, "transit_source"] = "UNKNOWN"

    df["transit_days"] = df["Transit_Time"].apply(lambda t: int(math.ceil(t)) if pd.notna(t) else None)

    # SCAC: bid SCAC; lane not in bid -> blank; backhaul lane -> blank (backhaul carrier table: next iteration)
    df["Backhaul"] = df["Backhaul"].str.upper().fillna("N")
    df["scac_final"] = df["SCAC"]
    df.loc[~df["in_bid"], "scac_final"] = pd.NA
    df.loc[df["Backhaul"] == "Y", "scac_final"] = pd.NA

    notes = []
    for _, r in df.iterrows():
        n = []
        if not r["in_bid"]:
            n.append("No bid / unsourced")
        if r["transit_source"] == "CALC":
            n.append("Transit calculated from zips")
        if r["transit_source"] == "UNKNOWN":
            n.append("Transit unknown (zip not found)")
        if r["Backhaul"] == "Y":
            n.append("Backhaul lane")
        if pd.notna(r["bid_rows"]) and r["bid_rows"] > 1:
            n.append("Multiple carriers in bid")
        notes.append(n)
    df["notes"] = notes
    return df


# ## Functions: 4. STAGING

# In[8]:


# =============================================================================
# 4. STAGING
# =============================================================================
def build_staging(df):
    return pd.DataFrame({
        "Load_ID": df["Load_ID"], "Event_name": df["Event_name"], "Event_Wave": df["Event_Wave"],
        "OD_Pair": df["OD_Pair"], "Org_ID": df["Org_ID"], "Destination_ID": df["Destination_ID"],
        "Earliest_ship_date": df["Earliest_ship_date"], "Latest_ship_date": df["Latest_ship_date"],
        "DDD": df["DDD"], "Transit_Time": df["transit_days"], "Transit_Source": df["transit_source"],
    })


# ## Functions: 5. OPTIMIZE

# In[9]:


# =============================================================================
# 5. OPTIMIZE
# =============================================================================
def bell_weights(n):
    """Skewed bell over n days, peak at BELL_PEAK of the window."""
    if n == 1:
        return [1.0]
    out = []
    for i in range(n):
        x = i / (n - 1)
        s = BELL_SIGMA_LEFT if x <= BELL_PEAK else BELL_SIGMA_RIGHT
        out.append(math.exp(-0.5 * ((x - BELL_PEAK) / s) ** 2))
    return out


def _round_to_total(vals, cap, total):
    base = [min(cap, int(math.floor(v))) for v in vals]
    rem = total - sum(base)
    order = sorted(range(len(vals)), key=lambda i: vals[i] - math.floor(vals[i]), reverse=True)
    while rem > 0:
        moved = False
        for i in order:
            if rem and base[i] < cap:
                base[i] += 1; rem -= 1; moved = True
        if not moved:
            break
    return base


def bell_targets(n_loads, n_days, cap):
    """Daily targets: peak days at cap. Low volume -> a shorter bell at the front of the window."""
    if n_loads == 0 or n_days == 0:
        return [0] * n_days
    for span in range(1, n_days + 1):
        w = bell_weights(span)
        if sum(min(cap, cap * x / max(w)) for x in w) >= n_loads:
            break
    w = bell_weights(span)
    lo, hi = 0.0, cap * 1e3
    for _ in range(60):
        mid = (lo + hi) / 2
        lo, hi = (mid, hi) if sum(min(cap, mid * x) for x in w) < n_loads else (lo, mid)
    t = _round_to_total([min(cap, hi * x) for x in w], cap, n_loads)
    return t + [0] * (n_days - span)


def feasibility_precheck(df, cap_sup, cap_dc, holidays):
    problems = []
    for (wave, org), g in df.groupby(["Event_Wave", "Org_ID"]):
        days = ship_days(g["Earliest_ship_date"].min(), g["Latest_ship_date"].max(), holidays)
        maxc = int(cap_sup[org]) * len(days)
        if len(g) > maxc:
            problems.append(f"{wave} | origin {org}: {len(g)} loads > {maxc} capacity "
                            f"({cap_sup[org]}/day x {len(days)} ship days) -> short {len(g) - maxc}")
    for i, r in df.iterrows():
        if not r["cand_days"]:
            problems.append(f"Load {r['Load_ID']}: no ship day in window can deliver by DDD {r['DDD']} "
                            f"(transit {r['transit_days']}d)")
    return problems


def optimize(df, cap_sup, cap_dc, holidays):
    from ortools.sat.python import cp_model
    m = cp_model.CpModel()
    x = {}
    for i, r in df.iterrows():
        for d in r["cand_days"]:
            x[(i, d)] = m.NewBoolVar(f"x_{i}_{d}")
        m.AddExactlyOne(x[(i, d)] for d in r["cand_days"])

    # HARD: DC receiving capacity on the delivery date
    dc_day = {}
    for (i, d), v in x.items():
        key = (df.at[i, "Destination_ID"], delivery_date(d, df.at[i, "transit_days"]))
        dc_day.setdefault(key, []).append(v)
    for (dc, _), vs in dc_day.items():
        m.Add(sum(vs) <= int(cap_dc[dc]))

    objective = []
    for (wave, org), g in df.groupby(["Event_Wave", "Org_ID"]):
        days = ship_days(g["Earliest_ship_date"].min(), g["Latest_ship_date"].max(), holidays)
        cap = int(cap_sup[org])
        targets = bell_targets(len(g), len(days), cap)
        day_idx = {d: k for k, d in enumerate(days)}

        # HARD: origin max per day.  SOFT: stay close to the bell target.
        for k, d in enumerate(days):
            vs = [x[(i, d)] for i in g.index if (i, d) in x]
            if not vs:
                continue
            m.Add(sum(vs) <= cap)
            dev = m.NewIntVar(0, cap, f"dev_{org}_{wave}_{k}")
            m.AddAbsEquality(dev, sum(vs) - targets[k])
            objective.append(W_BELL * dev)

        # SOFT: longest transit -> earliest slot
        slots = [k for k, t in enumerate(targets) for _ in range(t)]
        ranked = g.sort_values(["transit_days", "Destination_ID", "Load_ID"],
                               ascending=[False, True, True]).index
        for pos, i in enumerate(ranked):
            idx = m.NewIntVar(0, len(days), f"idx_{i}")
            m.Add(idx == sum(day_idx[d] * x[(i, d)] for d in df.at[i, "cand_days"]))
            gap = m.NewIntVar(0, len(days), f"gap_{i}")
            m.AddAbsEquality(gap, idx - slots[pos])
            objective.append(W_SEQ * gap)

    m.Minimize(sum(objective))
    solver = cp_model.CpSolver()
    solver.parameters.max_time_in_seconds = SOLVER_TIME_LIMIT_SEC
    solver.parameters.num_workers = 8
    status = solver.Solve(m)
    if status not in (cp_model.OPTIMAL, cp_model.FEASIBLE):
        return None, solver.StatusName(status)
    ship = {i: d for (i, d), v in x.items() if solver.Value(v)}
    return df.index.map(ship), solver.StatusName(status)


def flag_out_of_sequence(df):
    out = pd.Series(False, index=df.index)
    for _, g in df.groupby(["Event_Wave", "Org_ID"]):
        for i, r in g.iterrows():
            longer_later = g[(g["transit_days"] > r["transit_days"]) & (g["ship_date"] > r["ship_date"])]
            out[i] = not longer_later.empty
    return out


# ## Functions: 7. FINAL SWFO TABLE  (Upload File to run SWFO 1 schema)

# In[10]:


# =============================================================================
# 7. FINAL SWFO TABLE  (Upload File to run SWFO 1 schema)
# =============================================================================
def build_final(df):
    return pd.DataFrame({
        "event": df["Event_name"], "event_wave": df["Event_Wave"],
        "expctd_arvl_dt": df["delivery_date"], "load_id": df["Load_ID"],
        "leading_po": df["PO"], "po_count": 1, "dc_type": df["DC_type"], "mode": df["Mode"].fillna("TL"),
        "ship_date": df["ship_date"], "delivery_date": df["delivery_date"],
        "transit": df["transit_days"].astype(float), "vendor": df["Vendor"],
        "mvndr_nbr": pd.to_numeric(df["MVNDR"], errors="coerce").astype("Int64"),
        "org_city": df["Org_city"], "org_state": df["Org_state"],
        "dest_city": df["Dest_City"], "dest_state": df["Dest_State"], "loc_nbr": df["Destination_ID"],
        "backhaul": df["Backhaul"],
        "tms_ship_id": df["Org_ID"],              # TMS ship ID = origin ID
        "scac": df["scac_final"],
        "carrier_nm": df["scac_final"],           # carrier name = SCAC
        "po": df["PO"], "po_type": DEFAULT_PO_TYPE, "tc_ship_id": None,
        "comment": None,                          # left blank
        "scac_2": None,
    })


# ## Functions: OUTPUT

# In[11]:


# =============================================================================
# OUTPUT
# =============================================================================
def write(df, table, args, bq=None, local_name=None, schema=None, append=False):
    """append=False replaces the table; append=True adds rows (master repository)."""
    if schema:
        df = df.astype({n: "string" for n, t in schema if t == "STRING" and n in df.columns})
    if args.mode == "bq":
        from google.cloud import bigquery
        cfg = bigquery.LoadJobConfig(write_disposition="WRITE_APPEND" if append else "WRITE_TRUNCATE")
        if schema:
            cfg.schema = [bigquery.SchemaField(n, t, mode="NULLABLE") for n, t in schema]
        bq.load_table_from_dataframe(df, table, job_config=cfg).result()
        print(f"  {'appended' if append else 'wrote'} {len(df)} rows -> {table}")
    else:
        exists = append and os.path.exists(local_name)
        df.to_csv(local_name, index=False, mode="a" if exists else "w", header=not exists)
        print(f"  {'appended' if append else 'wrote'} {len(df)} rows -> {local_name}")


def run_optimizer(
    event=None,
    requested_by=None
):
    """
    Run the Event Load Planner using BigQuery inputs.

    Parameters
    ----------
    event : str, optional
        Event_name to plan. If None, all events in PO_Events_Agent
        are included.

    requested_by : str, optional
        User who initiated the request.

    Returns
    -------
    dict
        JSON-friendly result for FastAPI / Copilot Studio.
    """

    from types import SimpleNamespace
    from google.cloud import bigquery

    args = SimpleNamespace(
        mode="bq",
        event=event,
        po=None,
        bid=None,
        cap=None,
        zips=None
    )

    bq = bigquery.Client(
        project=BQ_PROJECT
    )

    run = new_run()

    if requested_by:
        run["UPLOADED_BY"] = requested_by

    events = set()
    warning_count = 0

    try:

        # ---------------------------------------------------------
        # 1. LOAD
        # ---------------------------------------------------------

        po, bid, cap = load_inputs(
            args,
            bq
        )

        if po.empty:
            raise ValueError(
                f"No PO data found for event '{event}'."
                if event
                else "No PO data found."
            )

        events = set(
            po["Event_name"].dropna()
        )

        # ---------------------------------------------------------
        # 2. VALIDATE
        # ---------------------------------------------------------

        issues = validate(
            po,
            cap
        )

        issues_out = stamp(
            issues,
            run,
            "Event_name"
        )

        issues_out["EVENT_ID"] = (
            issues_out["EVENT_ID"].fillna(
                ", ".join(sorted(events))
            )
        )

        write(
            issues_out,
            TBL_ISSUES,
            args,
            bq,
            "validation_issues.csv",
            schema=ISSUES_SCHEMA
        )

        errors = issues[
            issues["severity"] == "ERROR"
        ]

        warning_count = int(
            (
                issues["severity"]
                == "WARN"
            ).sum()
        )

        if not errors.empty:
            raise ValueError(
                f"{len(errors)} validation errors. "
                "Review LP_VALIDATION_ISSUES."
            )

        # ---------------------------------------------------------
        # 3. TRANSIT + SCAC
        # ---------------------------------------------------------

        df = assign_transit_and_scac(
            po,
            bid,
            args,
            bq
        )

        unknown = df[
            df["transit_source"] == "UNKNOWN"
        ]

        if not unknown.empty:
            raise ValueError(
                f"No transit time found for "
                f"{len(unknown)} loads."
            )

        # ---------------------------------------------------------
        # 4. STAGING
        # ---------------------------------------------------------

        staging = build_staging(df)

        write(
            staging,
            TBL_STAGING,
            args,
            bq,
            "staging.csv"
        )

        # ---------------------------------------------------------
        # 5. CALENDAR + CAPACITY
        # ---------------------------------------------------------

        years = {
            d.year
            for d in df["Earliest_ship_date"]
            if pd.notna(d)
        } | {
            d.year
            for d in df["DDD"]
            if pd.notna(d)
        }

        holidays = us_major_holidays(
            years
        )

        cap_sup = (
            cap[
                cap["Facility_Type"]
                .str.lower()
                .str.startswith(
                    "sup",
                    na=False
                )
            ]
            .set_index("Facility")[
                "Daily_Capacity"
            ]
        )

        cap_dc = (
            cap[
                cap["Facility_Type"]
                .str.lower()
                .str.startswith(
                    "dest",
                    na=False
                )
            ]
            .set_index("Facility")[
                "Daily_Capacity"
            ]
        )

        df["cand_days"] = [
            [
                d
                for d in ship_days(
                    r.Earliest_ship_date,
                    r.Latest_ship_date,
                    holidays
                )
                if delivery_date(
                    d,
                    r.transit_days
                ) <= r.DDD
            ]
            for r in df.itertuples()
        ]

        # ---------------------------------------------------------
        # 6. FEASIBILITY
        # ---------------------------------------------------------

        problems = feasibility_precheck(
            df,
            cap_sup,
            cap_dc,
            holidays
        )

        if problems:
            raise ValueError(
                "Plan cannot fit: "
                + " | ".join(problems)[:1000]
            )

        # ---------------------------------------------------------
        # 7. OPTIMIZE
        # ---------------------------------------------------------

        ship, solver_status = optimize(
            df,
            cap_sup,
            cap_dc,
            holidays
        )

        if ship is None:
            raise ValueError(
                f"Solver returned "
                f"{solver_status}."
            )

        # ---------------------------------------------------------
        # 8. DELIVERY DATES
        # ---------------------------------------------------------

        df["ship_date"] = list(ship)

        df["delivery_date"] = [
            delivery_date(
                ship_date,
                transit
            )
            for ship_date, transit
            in zip(
                df["ship_date"],
                df["transit_days"]
            )
        ]

        df["out_of_sequence"] = (
            flag_out_of_sequence(df)
        )

        out_of_sequence_count = int(
            df["out_of_sequence"].sum()
        )

        # ---------------------------------------------------------
        # 9. FINAL SWFO TABLE
        # ---------------------------------------------------------

        final = build_final(df)

        write(
            final,
            TBL_FINAL,
            args,
            bq,
            "swfo_final.csv",
            schema=SWFO_SCHEMA
        )

        # ---------------------------------------------------------
        # 10. HISTORY
        # ---------------------------------------------------------

        write(
            stamp(
                final,
                run,
                "event"
            ),
            TBL_HISTORY,
            args,
            bq,
            "swfo_history.csv",
            schema=HISTORY_SCHEMA,
            append=True
        )

        # ---------------------------------------------------------
        # 11. RUN LOG
        # ---------------------------------------------------------

        log_run(
            run,
            args,
            bq,
            "SUCCESS",
            (
                f"{out_of_sequence_count} "
                "loads out of transit sequence"
            ),
            events=events,
            load_count=len(final),
            error_count=0,
            warning_count=warning_count,
            solver_status=solver_status
        )

        # ---------------------------------------------------------
        # RESPONSE TO AGENT
        # ---------------------------------------------------------

        return {
            "status": "SUCCESS",
            "message": (
                "Event load plan completed successfully."
            ),
            "run_id": run["RUN_ID"],
            "events": sorted(events),
            "load_count": int(len(final)),
            "warning_count": warning_count,
            "solver_status": solver_status,
            "out_of_sequence_count": (
                out_of_sequence_count
            )
        }

    except Exception as error:

        message = str(error)

        try:
            log_run(
                run,
                args,
                bq,
                "FAILED",
                message,
                events=(
                    events
                    if events
                    else None
                ),
                load_count=None,
                error_count=1,
                warning_count=warning_count,
                solver_status=None
            )
        except Exception:
            pass

        return {
            "status": "FAILED",
            "message": message,
            "run_id": run["RUN_ID"],
            "events": sorted(events),
            "warning_count": warning_count
        }