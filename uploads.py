import io
import re

import pandas as pd
from google.cloud import bigquery


BQ_PROJECT = "analytics-supplychain-trans"
BQ_DATASET = "LAB_TRANS_ANALYTICS"


TABLES = {
    "po": f"{BQ_PROJECT}.{BQ_DATASET}.PO_Events_Agent",
    "bid": f"{BQ_PROJECT}.{BQ_DATASET}.Bid_Events_Agent",
    "constraints": f"{BQ_PROJECT}.{BQ_DATASET}.Constraints_event_agent",
    "sid": f"{BQ_PROJECT}.{BQ_DATASET}.Sid_Events_Agent",
    "modifications": f"{BQ_PROJECT}.{BQ_DATASET}.Modifications_event_agent",
}


# Column names saved to BigQuery. optimizer.py and final_draft.py match these ignoring case/underscores.
SCHEMAS = {
    "po": {
        "Event_Name": "STRING",
        "Event_Wave": "STRING",
        "Load_ID": "STRING",
        "PO": "STRING",
        "DC_Type": "STRING",
        "Vendor": "STRING",
        "MVNDR": "STRING",
        "OD_Pair": "STRING",
        "Org_ID": "STRING",
        "Org_City": "STRING",
        "Org_State": "STRING",
        "Org_Zip": "STRING",
        "Dest_City": "STRING",
        "Dest_State": "STRING",
        "Dest_Zip": "STRING",
        "Destination_ID": "STRING",
        "Earliest_Ship_Date": "DATE",
        "Latest_Ship_Date": "DATE",
        "DDD": "DATE",
    },
    "bid": {
        "Origin": "STRING",
        "Destination": "STRING",
        "Backhaul": "STRING",
        "Transit_Time": "FLOAT64",
        "Mode": "STRING",
        "SCAC": "STRING",
    },
    "constraints": {
        "Facility": "STRING",
        "Facility_Type": "STRING",
        "Daily_Capacity": "INT64",
    },
    "sid": {
        "Load_ID": "STRING",
        "SID": "INTEGER",
    },
    "modifications": {
        "Load_ID": "STRING",
        "DC_Type": "STRING",
        "Mode": "STRING",
        "SCAC": "STRING",
        "Ship_Date": "DATE",
        "Origin_City": "STRING",
        "Origin_State": "STRING",
        "Origin_ID": "STRING",
        "Transit": "INTEGER",
        "Comment": "STRING",
    },
}

# Other spellings users may put in a file header -> the column name above
ALIASES = {
    "po": {"event": "Event_Name", "wave": "Event_Wave"},
    "bid": {"transit": "Transit_Time", "transittime": "Transit_Time", "tt": "Transit_Time"},
    "constraints": {"capacity": "Daily_Capacity", "dailycapacity": "Daily_Capacity"},
    "sid": {"shipmentid": "SID", "loadid": "Load_ID"},
    "modifications": {
        "origncity": "Origin_City", "orgcity": "Origin_City",
        "orignstate": "Origin_State", "orgstate": "Origin_State",
        "orignid": "Origin_ID", "orgid": "Origin_ID",
        "transittime": "Transit",
    },
}


def _key(name):
    """Header match key: case, spaces and underscores ignored ('Earliest _Ship Date' -> 'earliestshipdate')."""
    return re.sub(r"[^a-z0-9]", "", str(name).lower())


def read_uploaded_file(file_bytes, file_name):

    file_name = file_name.lower()

    if file_name.endswith(".csv"):
        return pd.read_csv(
            io.BytesIO(file_bytes),
            dtype=str
        )

    if file_name.endswith((".xlsx", ".xls")):
        return pd.read_excel(
            io.BytesIO(file_bytes),
            dtype=str
        )

    raise ValueError(
        "Only CSV and Excel files are supported."
    )
def standardize_columns(df, data_type):
    """Rename file headers to the schema names, ignoring case, spaces and underscores."""
    lookup = {_key(c): c for c in SCHEMAS[data_type]}
    lookup.update(ALIASES.get(data_type, {}))
    rename_map = {}
    for col in df.columns:
        target = lookup.get(_key(col))
        if target and target not in rename_map.values():
            rename_map[col] = target
    return df.rename(columns=rename_map)


def validate_columns(df, data_type):

    expected = SCHEMAS[data_type]

    actual = set(df.columns)
    required = set(expected.keys())

    missing = sorted(required - actual)

    if missing:
        raise ValueError(
            "Missing required columns: "
            + ", ".join(missing)
        )

    return df[list(expected.keys())].copy()
def normalize_for_bigquery(df, data_type):

    schema = SCHEMAS[data_type]

    df = df.copy()

    for column, data_type_name in schema.items():

        if data_type_name == "STRING":

            df[column] = (
                df[column]
                .astype("string")
                .str.strip()
            )

            df[column] = df[column].replace({
                "": pd.NA,
                "nan": pd.NA,
                "None": pd.NA,
                "<NA>": pd.NA
            })

        elif data_type_name == "DATE":

            df[column] = pd.to_datetime(
                df[column],
                errors="coerce"
            ).dt.date

        elif data_type_name in ("INTEGER", "INT64"):

            df[column] = pd.to_numeric(
                df[column],
                errors="coerce"
            ).astype("Int64")

        elif data_type_name in ("FLOAT", "FLOAT64"):

            df[column] = pd.to_numeric(
                df[column],
                errors="coerce"
            )

    return df
def upload_to_bigquery(
    file_bytes,
    file_name,
    data_type
):

    data_type = data_type.lower()

    if data_type not in TABLES:
        raise ValueError(
            f"Unknown data type: {data_type}"
        )

    df = read_uploaded_file(
        file_bytes,
        file_name
    )

    rows_received = len(df)

    df = standardize_columns(
    df,
    data_type
    )

    df = validate_columns(
        df,
        data_type
    )

    df = normalize_for_bigquery(
        df,
        data_type
    )

    client = bigquery.Client(
        project=BQ_PROJECT
    )

    schema = [
        bigquery.SchemaField(
            column,
            column_type,
            mode="NULLABLE"
        )
        for column, column_type
        in SCHEMAS[data_type].items()
    ]

    config = bigquery.LoadJobConfig(
        schema=schema,
        write_disposition="WRITE_TRUNCATE"
    )

    destination = TABLES[data_type]

    client.load_table_from_dataframe(
        df,
        destination,
        job_config=config
    ).result()

    return {
        "status": "SUCCESS",
        "data_type": data_type,
        "table": destination,
        "file_name": file_name,
        "rows_received": int(rows_received),
        "rows_loaded": int(len(df))
    }