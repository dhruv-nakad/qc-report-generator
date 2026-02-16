import argparse
import json
from datetime import datetime
from pathlib import Path

import numpy as np
import pandas as pd
from xlsxwriter.utility import xl_rowcol_to_cell

from db_utils import connect_postgres, run_query, load_env

# Thresholds (as decimals for percentages)
ORPHAN_YELLOW_MIN = 0.03
ORPHAN_YELLOW_MAX = 0.05
ORPHAN_RED_MIN = 0.05
ORPHAN_PAID_THRESHOLD = 10000
RCA_WRONG_MATCHES_SHEET = "RCA Wrong Matches"
RCA_WRONG_MATCHES_NOTE = (
    "Wrong matches: orphan partner paid GRNs whose invoice numbers "
    "match exactly with own invoice numbers (after sanitization)."
)

OVERDUE_YELLOW_MIN = 0.10
OVERDUE_YELLOW_MAX = 0.15
OVERDUE_RED_MIN = 0.15

NO_GRN_YELLOW_MIN = 0.07
NO_GRN_YELLOW_MAX = 0.10
NO_GRN_RED_MIN = 0.10

# Note: Update these thresholds if Report.md changes.
SHORT_GRN_YELLOW_MIN = 0.45
SHORT_GRN_YELLOW_MAX = 0.55
SHORT_GRN_RED_MIN = 0.55
GRN_TOLERANCE = 10

PAID_YELLOW_MIN = 0.50
PAID_YELLOW_MAX = 0.55
PAID_RED_MAX = 0.50

UPDATE_YELLOW_MIN_DAYS = 7
UPDATE_YELLOW_MAX_DAYS = 14
UPDATE_RED_MIN_DAYS = 14

DUPLICATE_RED_MIN = 1
REJECTED_YELLOW_MIN = 0.10
REJECTED_YELLOW_MAX = 0.15
REJECTED_RED_MIN = 0.15


def safe_query(conn, query, label, expected_columns=None):
    df = run_query(query, conn)
    if df is None:
        print(f"WARNING: Skipping '{label}' due to query failure.")
        return pd.DataFrame(columns=expected_columns or [])
    if expected_columns:
        for col in expected_columns:
            if col not in df.columns:
                df[col] = pd.Series(dtype="object")
    return df


def get_date_column_expr(conn, table_name, column_name):
    df_type = safe_query(
        conn,
        f"""
        SELECT data_type
        FROM information_schema.columns
        WHERE table_name = '{table_name}'
          AND column_name = '{column_name}';
        """,
        f"{table_name}.{column_name} type",
        expected_columns=["data_type"],
    )
    data_type = ""
    if not df_type.empty and "data_type" in df_type.columns:
        data_type = str(df_type.iloc[0]["data_type"]).lower()

    if data_type == "date":
        return f"{column_name}::date"
    if "timestamp" in data_type:
        return f"{column_name}::date"
    if data_type in {"bigint", "integer", "numeric", "double precision", "real", "smallint"}:
        return f"to_timestamp({column_name}::double precision/1000.0)::date"
    # Fallback: assume epoch milliseconds
    return f"to_timestamp({column_name}::double precision/1000.0)::date"


def get_own_invoice_number_column(conn):
    df_cols = safe_query(
        conn,
        """
        SELECT column_name
        FROM information_schema.columns
        WHERE table_name = 'own_invoice';
        """,
        "own_invoice columns",
    )
    if df_cols.empty:
        return "reference_number"
    cols = set(df_cols["column_name"].str.lower())
    for candidate in [
        "own_invoice_number",
        "reference_number",
        "invoice_number",
        "deduplication_id",
    ]:
        if candidate in cols:
            return candidate
    return "reference_number"


def sanitize_invoice_number(series):
    return (
        series.fillna("")
        .astype(str)
        .str.upper()
        .str.replace(r"[^A-Z0-9]", "", regex=True)
    )


def ms_to_date(series):
    return pd.to_datetime(series, unit="ms", errors="coerce").dt.date


def normalize_platform_name(name):
    if pd.isna(name):
        return ""
    return str(name).strip().upper()


def normalize_platform_list(values):
    return [normalize_platform_name(v) for v in values or [] if str(v).strip()]


def apply_customer_filters(df_customers, customers_all, customers_by_client, strict_by_client=False):
    df_customers = df_customers.copy()
    df_customers["platform_norm"] = df_customers["platform"].apply(normalize_platform_name)

    if strict_by_client and customers_by_client:
        allowed_rows = []
        for client_id, platforms in customers_by_client.items():
            if not platforms:
                continue
            for platform in platforms:
                allowed_rows.append((client_id, platform))
        if not allowed_rows:
            return df_customers.iloc[0:0]
        allowed_df = pd.DataFrame(allowed_rows, columns=["client_id", "platform_norm"])
        df_customers = df_customers.merge(
            allowed_df, on=["client_id", "platform_norm"], how="inner"
        )
        return df_customers

    if customers_all:
        df_customers = df_customers[df_customers["platform_norm"].isin(customers_all)]

    if customers_by_client:
        def keep_row(row):
            per_client = customers_by_client.get(int(row["client_id"]), None)
            if per_client is None or len(per_client) == 0:
                return True
            return row["platform_norm"] in per_client

        df_customers = df_customers[df_customers.apply(keep_row, axis=1)]

    return df_customers


def build_customer_pair_filter(df_customers, alias=None):
    if df_customers.empty:
        return ""
    pairs = (
        df_customers[["client_id", "customer_id"]]
        .dropna()
        .drop_duplicates()
        .astype(int)
        .values.tolist()
    )
    if not pairs:
        return ""
    tuple_list = ", ".join(f"({cid}, {cust_id})" for cid, cust_id in pairs)
    if alias:
        return f" AND ({alias}.client_id, {alias}.customer_id) IN ({tuple_list})"
    return f" AND (client_id, customer_id) IN ({tuple_list})"


def build_customers_included_map(df_customers):
    if df_customers.empty:
        return {}
    grouped = (
        df_customers.groupby("client_id")["platform"]
        .apply(
            lambda s: ", ".join(
                sorted({str(x).strip() for x in s if str(x).strip()})
            )
        )
        .to_dict()
    )
    return grouped


def build_ids_filter(ids, column_name):
    if not ids:
        return ""
    ids_str = ",".join(str(int(cid)) for cid in ids)
    return f" AND {column_name} IN ({ids_str})"


def extract_short_grn_tolerance(raw_value):
    if raw_value is None:
        return None
    if isinstance(raw_value, dict):
        value = raw_value.get("shortGrnTolerance")
    elif isinstance(raw_value, str):
        try:
            parsed = json.loads(raw_value)
        except Exception:
            parsed = None
        if isinstance(parsed, dict):
            value = parsed.get("shortGrnTolerance")
        else:
            value = None
    else:
        value = None
    try:
        return float(value)
    except Exception:
        return None


def load_short_grn_tolerance_map(conn, client_ids):
    client_filter = build_ids_filter(client_ids or [], "client_uid")
    df_settings = safe_query(
        conn,
        f"""
        SELECT client_uid AS client_id, key, value
        FROM settings_kv
        WHERE key = 'SHORT_LEVEL_GRN_TOLERANCE'
        {client_filter};
        """,
        "short GRN tolerance settings",
        expected_columns=["client_id", "key", "value"],
    )
    tolerance_map = {}
    if df_settings.empty:
        return tolerance_map
    for _, row in df_settings.iterrows():
        try:
            client_id = int(row["client_id"])
        except Exception:
            continue
        tol = extract_short_grn_tolerance(row.get("value"))
        if tol is not None:
            tolerance_map[client_id] = tol
    return tolerance_map


def build_tolerance_expr(client_ids, tolerance_map, default_value, column_name):
    if not client_ids:
        return str(default_value)
    cases = []
    for cid in client_ids:
        tol = tolerance_map.get(int(cid), default_value)
        cases.append(f"WHEN {int(cid)} THEN {tol}")
    return f"(CASE {column_name} {' '.join(cases)} ELSE {default_value} END)"


def build_qc_report(db_name, client_ids=None, customers_all=None, customers_by_client=None):
    env_path = Path(__file__).resolve().parent / ".env"
    if env_path.exists():
        load_env(str(env_path))
    report_generated_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    conn, _ = connect_postgres(db_name)
    if conn is None:
        raise RuntimeError(
            "Database connection failed. Check .env in HELPER_SCRIPTS and the DB prefix."
        )

    client_filter_own = ""
    client_filter_invoice = ""
    client_filter_im = ""
    client_filter_uid = ""
    if client_ids:
        ids_str = ",".join(str(int(cid)) for cid in client_ids)
        client_filter_own = f" AND client_id IN ({ids_str})"
        client_filter_invoice = f" AND client_id IN ({ids_str})"
        client_filter_im = f" AND im.client_id IN ({ids_str})"
        client_filter_uid = f" AND client_uid IN ({ids_str})"

    df_clients = safe_query(
        conn,
        f"""
        SELECT DISTINCT client_id FROM own_invoice
        UNION
        SELECT DISTINCT client_id FROM invoice_master
        UNION
        SELECT DISTINCT client_uid AS client_id FROM customers
        UNION
        SELECT DISTINCT client_uid AS client_id FROM own_data_sync_tasks
        UNION
        SELECT DISTINCT client_uid AS client_id FROM platform_data_sync_tasks
        ORDER BY client_id;
        """,
        "client list",
        expected_columns=["client_id"],
    )

    if df_clients.empty:
        raise RuntimeError("No clients found to report.")
    if client_ids:
        df_clients = df_clients[df_clients["client_id"].isin(client_ids)]
        if df_clients.empty:
            raise RuntimeError("No matching client IDs found for the report.")
    elif USE_EXTERNAL_CLIENTS:
        df_external = safe_query(
            conn,
            """
            SELECT uid AS client_id
            FROM clients
            WHERE client_type = 'EXTERNAL';
            """,
            "external clients",
            expected_columns=["client_id"],
        )
        if not df_external.empty:
            df_clients = df_clients[df_clients["client_id"].isin(df_external["client_id"])]
        if df_clients.empty:
            raise RuntimeError("No EXTERNAL clients found to report.")

    df_customers = safe_query(
        conn,
        f"""
        SELECT id AS customer_id, name AS platform, client_uid AS client_id
        FROM customers
        WHERE 1=1 {client_filter_uid};
        """,
        "customers",
        expected_columns=["customer_id", "platform", "client_id"],
    )

    customers_all_norm = normalize_platform_list(customers_all)
    customers_by_client_norm = {
        int(k): normalize_platform_list(v) for k, v in (customers_by_client or {}).items()
    }
    apply_customer_filter = bool(customers_all_norm or customers_by_client_norm)
    strict_by_client = bool(customers_by_client_norm)

    if not df_customers.empty and apply_customer_filter:
        df_customers = apply_customer_filters(
            df_customers, customers_all_norm, customers_by_client_norm, strict_by_client
        )

    if apply_customer_filter:
        allowed_clients = set(df_customers["client_id"].dropna().unique().tolist())
        df_clients = df_clients[df_clients["client_id"].isin(allowed_clients)]
        if df_clients.empty:
            raise RuntimeError("No clients matched the selected customer filters.")

    client_ids_for_report = sorted(df_clients["client_id"].dropna().unique().tolist())
    tolerance_map = load_short_grn_tolerance_map(conn, client_ids_for_report)
    tolerance_expr_im = build_tolerance_expr(
        client_ids_for_report, tolerance_map, GRN_TOLERANCE, "im.client_id"
    )
    tolerance_expr_ob = build_tolerance_expr(
        client_ids_for_report, tolerance_map, GRN_TOLERANCE, "ob.client_id"
    )
    client_filter_clients = build_ids_filter(client_ids_for_report, "uid")
    client_filter_pan = build_ids_filter(client_ids_for_report, "cpm.client_id")

    platforms = sorted(df_customers["platform"].dropna().unique().tolist())
    customers_included_map = build_customers_included_map(df_customers)
    customer_filter_own = build_customer_pair_filter(df_customers)
    customer_filter_invoice = build_customer_pair_filter(df_customers)
    customer_filter_im = build_customer_pair_filter(df_customers, alias="im")

    df_client_names = safe_query(
        conn,
        f"""
        SELECT uid AS client_id, name AS brand_name
        FROM clients
        WHERE 1=1 {client_filter_clients};
        """,
        "client names",
        expected_columns=["client_id", "brand_name"],
    )

    own_invoice_number_col = get_own_invoice_number_column(conn)

    last_sync_expr = "cgr.last_sync_at::date"
    try:
        last_sync_expr = get_date_column_expr(conn, "client_gst_records", "last_sync_at")
    except Exception as exc:
        print(f"WARNING: Falling back to cgr.last_sync_at::date for GST sync dates: {exc}")
    df_gst_reports = safe_query(
        conn,
        f"""
        SELECT cpm.client_id AS client_id,
               cgr.gst_number AS gst_number,
               {last_sync_expr} AS last_sync_date
        FROM client_pan_mapping cpm
        JOIN client_gst_records cgr ON cgr.pan_id = cpm.id
        WHERE 1=1
        {client_filter_pan};
        """,
        "gst last_sync report",
        expected_columns=["client_id", "gst_number", "last_sync_date"],
    )
    df_einvoice_update = pd.DataFrame(columns=["client_id", "einvoice_updated_at"])
    if not df_gst_reports.empty:
        df_einvoice_update = df_gst_reports.copy()
        df_einvoice_update["last_sync_date"] = pd.to_datetime(
            df_einvoice_update["last_sync_date"], errors="coerce"
        )
        df_einvoice_update = (
            df_einvoice_update.groupby("client_id", as_index=False)["last_sync_date"]
            .min()
            .rename(columns={"last_sync_date": "einvoice_updated_at"})
        )

    document_date_expr = get_date_column_expr(conn, "own_invoice", "document_date")

    df_net_own = safe_query(
        conn,
        f"""
        SELECT
            client_id,
            COUNT(*) AS net_own_count,
            SUM(total_amount) AS net_own_value
        FROM own_invoice
        WHERE doctype = 'INV' AND reversal_id IS NULL
        {client_filter_own}
        {customer_filter_own}
        GROUP BY client_id;
        """,
        "net own value",
        expected_columns=["client_id", "net_own_count", "net_own_value"],
    )

    df_net_own_platform = safe_query(
        conn,
        f"""
        SELECT
            client_id,
            customer_id,
            COUNT(*) AS net_own_count,
            SUM(total_amount) AS net_own_value
        FROM own_invoice
        WHERE doctype = 'INV' AND reversal_id IS NULL
        {client_filter_own}
        {customer_filter_own}
        GROUP BY client_id, customer_id;
        """,
        "net own value (platform)",
        expected_columns=["client_id", "customer_id", "net_own_count", "net_own_value"],
    )

    df_duplicate_own = safe_query(
        conn,
        f"""
        SELECT client_id, SUM(cnt) AS duplicate_own_invoice_count
        FROM (
            SELECT client_id, {own_invoice_number_col} AS invoice_no, COUNT(*) AS cnt
            FROM own_invoice
            WHERE doctype = 'INV'
              AND reversal_id IS NULL
              AND {own_invoice_number_col} IS NOT NULL AND {own_invoice_number_col} <> ''
            {client_filter_own}
            {customer_filter_own}
            GROUP BY client_id, {own_invoice_number_col}
            HAVING COUNT(*) > 1
        ) d
        GROUP BY client_id;
        """,
        "duplicate own invoices",
        expected_columns=["client_id", "duplicate_own_invoice_count"],
    )

    df_duplicate_own_platform = safe_query(
        conn,
        f"""
        SELECT client_id, customer_id, SUM(cnt) AS duplicate_own_invoice_count
        FROM (
            SELECT client_id, customer_id, {own_invoice_number_col} AS invoice_no, COUNT(*) AS cnt
            FROM own_invoice
            WHERE doctype = 'INV'
              AND reversal_id IS NULL
              AND {own_invoice_number_col} IS NOT NULL AND {own_invoice_number_col} <> ''
            {client_filter_own}
            {customer_filter_own}
            GROUP BY client_id, customer_id, {own_invoice_number_col}
            HAVING COUNT(*) > 1
        ) d
        GROUP BY client_id, customer_id;
        """,
        "duplicate own invoices (platform)",
        expected_columns=["client_id", "customer_id", "duplicate_own_invoice_count"],
    )

    df_platform_update = safe_query(
        conn,
        f"""
        SELECT t.client_uid AS client_id, c.name AS platform, MAX(t.updated_at) AS platform_updated_at
        FROM platform_data_sync_tasks t
        JOIN customers c ON c.id = t.customer_id
        WHERE t.step = 'LOAD' AND t.status = 'COMPLETED'
        {client_filter_uid}
        GROUP BY t.client_uid, c.name;
        """,
        "platform updates",
        expected_columns=["client_id", "platform", "platform_updated_at"],
    )
    if not df_platform_update.empty:
        df_platform_update["platform_updated_at"] = ms_to_date(
            df_platform_update["platform_updated_at"]
        )
        if not df_customers.empty:
            df_platform_update = df_platform_update.merge(
                df_customers[["client_id", "platform"]].drop_duplicates(),
                on=["client_id", "platform"],
                how="inner",
            )

    df_duplicate_grn = safe_query(
        conn,
        f"""
        SELECT client_id, customer_id, SUM(cnt) AS duplicate_grn_count
        FROM (
            SELECT client_id, customer_id, platform_invoice_number, COUNT(*) AS cnt
            FROM invoice_master
            WHERE COALESCE(platform_invoice_number, '') <> ''
              AND platform_entry_source = 'PRIMARY'
            {client_filter_invoice}
            {customer_filter_invoice}
            GROUP BY client_id, customer_id, platform_invoice_number
            HAVING COUNT(*) > 1
        ) d
        GROUP BY client_id, customer_id;
        """,
        "duplicate GRN counts",
        expected_columns=["client_id", "customer_id", "duplicate_grn_count"],
    )

    df_orphan_paid = safe_query(
        conn,
        f"""
        WITH own_ids AS (
            SELECT DISTINCT invoice_master_id, client_id
            FROM own_invoice
            WHERE doctype = 'INV'
              AND reversal_id IS NULL
              AND invoice_master_id IS NOT NULL
            {client_filter_own}
            {customer_filter_own}
        ),
        linked_grn AS (
            SELECT im.client_id, im.customer_id,
                   SUM(im.grn_total_amount) AS total_grn_value
            FROM invoice_master im
            JOIN own_ids oi ON oi.invoice_master_id = im.id AND oi.client_id = im.client_id
            WHERE COALESCE(im.platform_invoice_number, '') <> ''
              AND im.platform_entry_source = 'PRIMARY'
            {client_filter_im}
            {customer_filter_im}
            GROUP BY im.client_id, im.customer_id
        ),
        orphan_paid AS (
            SELECT im.client_id, im.customer_id,
                   SUM(im.grn_total_amount) AS orphan_paid_grn_value
            FROM invoice_master im
            LEFT JOIN own_ids oi ON oi.invoice_master_id = im.id AND oi.client_id = im.client_id
            WHERE COALESCE(im.platform_invoice_number, '') <> ''
              AND im.platform_entry_source = 'PRIMARY'
              AND oi.invoice_master_id IS NULL
              AND (
                  im.payment_status = 'PAID'
                  OR COALESCE(im.total_paid_amount, 0) > {ORPHAN_PAID_THRESHOLD}
              )
            {client_filter_im}
            {customer_filter_im}
            GROUP BY im.client_id, im.customer_id
        )
        SELECT COALESCE(op.client_id, lg.client_id) AS client_id,
               COALESCE(op.customer_id, lg.customer_id) AS customer_id,
               COALESCE(op.orphan_paid_grn_value, 0) AS orphan_paid_grn_value,
               lg.total_grn_value
        FROM linked_grn lg
        FULL OUTER JOIN orphan_paid op
          ON lg.client_id = op.client_id AND lg.customer_id = op.customer_id;
        """,
        "orphan paid GRN values",
        expected_columns=["client_id", "customer_id", "orphan_paid_grn_value", "total_grn_value"],
    )
    if not df_orphan_paid.empty:
        df_orphan_paid["orphan_paid_grn_pct"] = np.where(
            df_orphan_paid["total_grn_value"].fillna(0) == 0,
            np.nan,
            df_orphan_paid["orphan_paid_grn_value"] / df_orphan_paid["total_grn_value"],
        )

    df_orphan_paid_rows = safe_query(
        conn,
        f"""
        WITH own_ids AS (
            SELECT DISTINCT invoice_master_id, client_id
            FROM own_invoice
            WHERE doctype = 'INV'
              AND reversal_id IS NULL
              AND invoice_master_id IS NOT NULL
            {client_filter_own}
            {customer_filter_own}
        )
        SELECT im.client_id,
               im.customer_id,
               im.platform_invoice_number,
               im.payment_status,
               im.total_paid_amount,
               im.grn_total_amount
        FROM invoice_master im
        LEFT JOIN own_ids oi ON oi.invoice_master_id = im.id AND oi.client_id = im.client_id
        WHERE COALESCE(im.platform_invoice_number, '') <> ''
          AND im.platform_entry_source = 'PRIMARY'
          AND oi.invoice_master_id IS NULL
          AND (
              im.payment_status = 'PAID'
              OR COALESCE(im.total_paid_amount, 0) > {ORPHAN_PAID_THRESHOLD}
          )
        {client_filter_im}
        {customer_filter_im};
        """,
        "orphan paid rows",
        expected_columns=[
            "client_id",
            "customer_id",
            "platform_invoice_number",
            "payment_status",
            "total_paid_amount",
            "grn_total_amount",
        ],
    )

    df_own_numbers = safe_query(
        conn,
        f"""
        SELECT client_id, {own_invoice_number_col} AS invoice_number
        FROM own_invoice
        WHERE doctype = 'INV'
          AND reversal_id IS NULL
          AND {own_invoice_number_col} IS NOT NULL AND {own_invoice_number_col} <> ''
        {client_filter_own}
        {customer_filter_own};
        """,
        "own invoice numbers",
        expected_columns=["client_id", "invoice_number"],
    )

    df_wrong_matches = pd.DataFrame(columns=["client_id", "wrong_matches_count"])
    df_wrong_matches_platform = pd.DataFrame(
        columns=["client_id", "customer_id", "wrong_matches_count"]
    )
    df_rca_wrong_matches = pd.DataFrame()
    if not df_orphan_paid_rows.empty and not df_own_numbers.empty:
        df_orphan_paid_rows = df_orphan_paid_rows.copy()
        df_own_numbers = df_own_numbers.copy()
        df_orphan_paid_rows["sanitized"] = sanitize_invoice_number(
            df_orphan_paid_rows["platform_invoice_number"]
        )
        df_own_numbers["sanitized"] = sanitize_invoice_number(
            df_own_numbers["invoice_number"]
        )
        df_own_numbers = df_own_numbers[
            ["client_id", "sanitized", "invoice_number"]
        ].drop_duplicates()
        df_wrong = df_orphan_paid_rows.merge(
            df_own_numbers, on=["client_id", "sanitized"], how="inner"
        )
        if DEBUG_PRINT_WRONG_MATCHES and not df_wrong.empty:
            print("DEBUG: Wrong matches rows (orphan paid vs own invoice):")
            print(
                df_wrong[
                    ["client_id", "customer_id", "platform_invoice_number", "sanitized"]
                ]
                .drop_duplicates()
                .to_string(index=False)
            )
        if not df_wrong.empty:
            df_rca_wrong_matches = df_wrong.merge(
                df_customers[["client_id", "customer_id", "platform"]].drop_duplicates(),
                on=["client_id", "customer_id"],
                how="left",
            )
            df_rca_wrong_matches["Report Generated At"] = report_generated_at
            df_rca_wrong_matches["Latest Run"] = "Yes"
            df_rca_wrong_matches = df_rca_wrong_matches[
                [
                    "Report Generated At",
                    "Latest Run",
                    "client_id",
                    "customer_id",
                    "platform",
                    "platform_invoice_number",
                    "invoice_number",
                    "payment_status",
                    "total_paid_amount",
                    "grn_total_amount",
                ]
            ].rename(
                columns={
                    "client_id": "Client ID",
                    "customer_id": "Customer ID",
                    "platform": "Platform",
                    "platform_invoice_number": "Partner Invoice Number",
                    "invoice_number": "E-invoice Invoice Number",
                    "payment_status": "Payment Status",
                    "total_paid_amount": "Total Paid Amount",
                    "grn_total_amount": "GRN Total Amount",
                }
            )
        if not df_wrong.empty:
            df_wrong_matches = (
                df_wrong.groupby("client_id")
                .size()
                .reset_index(name="wrong_matches_count")
            )
            df_wrong_matches_platform = (
                df_wrong.groupby(["client_id", "customer_id"])
                .size()
                .reset_index(name="wrong_matches_count")
            )

    df_total_invoice = safe_query(
        conn,
        f"""
        SELECT client_id, SUM(total_amount) AS total_invoice_value
        FROM own_invoice
        WHERE doctype = 'INV' AND reversal_id IS NULL
        {client_filter_own}
        {customer_filter_own}
        GROUP BY client_id;
        """,
        "total invoice value",
        expected_columns=["client_id", "total_invoice_value"],
    )

    df_total_invoice_platform = safe_query(
        conn,
        f"""
        SELECT client_id, customer_id, SUM(total_amount) AS total_invoice_value
        FROM own_invoice
        WHERE doctype = 'INV' AND reversal_id IS NULL
        {client_filter_own}
        {customer_filter_own}
        GROUP BY client_id, customer_id;
        """,
        "total invoice value (platform)",
        expected_columns=["client_id", "customer_id", "total_invoice_value"],
    )

    df_overdue = safe_query(
        conn,
        f"""
        WITH own_ids AS (
            SELECT DISTINCT invoice_master_id, client_id
            FROM own_invoice
            WHERE doctype = 'INV'
              AND reversal_id IS NULL
              AND invoice_master_id IS NOT NULL
            {client_filter_own}
            {customer_filter_own}
        )
        SELECT im.client_id,
               SUM(
                   COALESCE(im.grn_total_amount, 0)
                   - COALESCE(im.dn_total_amount, 0)
                   - COALESCE(im.total_paid_amount, 0)
               ) AS overdue_value
        FROM invoice_master im
        JOIN own_ids oi ON oi.invoice_master_id = im.id AND oi.client_id = im.client_id
        WHERE COALESCE(im.platform_invoice_number, '') <> ''
          AND im.platform_entry_source = 'PRIMARY'
          AND im.payment_status = 'OVERDUE'
        {client_filter_im}
        {customer_filter_im}
        GROUP BY im.client_id;
        """,
        "overdue value",
        expected_columns=["client_id", "overdue_value"],
    )

    df_overdue_platform = safe_query(
        conn,
        f"""
        WITH own_ids AS (
            SELECT DISTINCT invoice_master_id, client_id
            FROM own_invoice
            WHERE doctype = 'INV'
              AND reversal_id IS NULL
              AND invoice_master_id IS NOT NULL
            {client_filter_own}
            {customer_filter_own}
        )
        SELECT im.client_id, im.customer_id,
               SUM(
                   COALESCE(im.grn_total_amount, 0)
                   - COALESCE(im.dn_total_amount, 0)
                   - COALESCE(im.total_paid_amount, 0)
               ) AS overdue_value
        FROM invoice_master im
        JOIN own_ids oi ON oi.invoice_master_id = im.id AND oi.client_id = im.client_id
        WHERE COALESCE(im.platform_invoice_number, '') <> ''
          AND im.platform_entry_source = 'PRIMARY'
          AND im.payment_status = 'OVERDUE'
        {client_filter_im}
        {customer_filter_im}
        GROUP BY im.client_id, im.customer_id;
        """,
        "overdue value (platform)",
        expected_columns=["client_id", "customer_id", "overdue_value"],
    )

    df_no_grn = safe_query(
        conn,
        f"""
        SELECT client_id, SUM(total_amount) AS no_grn_30d_value
        FROM own_invoice
        WHERE doctype = 'INV'
          AND reversal_id IS NULL
          AND invoice_master_id IS NULL
          AND {document_date_expr} <= CURRENT_DATE - INTERVAL '30 days'
        {client_filter_own}
        {customer_filter_own}
        GROUP BY client_id;
        """,
        "30+D no GRN",
        expected_columns=["client_id", "no_grn_30d_value"],
    )

    df_no_grn_platform = safe_query(
        conn,
        f"""
        SELECT client_id, customer_id, SUM(total_amount) AS no_grn_30d_value
        FROM own_invoice
        WHERE doctype = 'INV'
          AND reversal_id IS NULL
          AND invoice_master_id IS NULL
          AND {document_date_expr} <= CURRENT_DATE - INTERVAL '30 days'
        {client_filter_own}
        {customer_filter_own}
        GROUP BY client_id, customer_id;
        """,
        "30+D no GRN (platform)",
        expected_columns=["client_id", "customer_id", "no_grn_30d_value"],
    )

    df_short_grn = safe_query(
        conn,
        f"""
        WITH own_amount AS (
            SELECT client_id, invoice_master_id, MAX(total_amount) AS own_total_amount
            FROM own_invoice
            WHERE doctype = 'INV'
              AND reversal_id IS NULL
              AND invoice_master_id IS NOT NULL
            {client_filter_own}
            {customer_filter_own}
            GROUP BY client_id, invoice_master_id
        )
        SELECT im.client_id,
               SUM(CASE WHEN (COALESCE(oa.own_total_amount, 0) - COALESCE(im.grn_total_amount, 0)) > {tolerance_expr_im}
                        THEN COALESCE(oa.own_total_amount, 0) ELSE 0 END) AS short_grn_value,
               SUM(COALESCE(im.total_paid_amount, 0) + COALESCE(im.dn_total_amount, 0)) AS grn_done_paid_value
        FROM invoice_master im
        JOIN own_amount oa ON oa.invoice_master_id = im.id AND oa.client_id = im.client_id
        WHERE COALESCE(im.platform_invoice_number, '') <> ''
          AND im.platform_entry_source = 'PRIMARY'
        {client_filter_im}
        {customer_filter_im}
        GROUP BY im.client_id;
        """,
        "short GRN and paid value",
        expected_columns=["client_id", "short_grn_value", "grn_done_paid_value"],
    )

    df_short_grn_platform = safe_query(
        conn,
        f"""
        WITH own_amount AS (
            SELECT client_id, invoice_master_id, MAX(total_amount) AS own_total_amount
            FROM own_invoice
            WHERE doctype = 'INV'
              AND reversal_id IS NULL
              AND invoice_master_id IS NOT NULL
            {client_filter_own}
            {customer_filter_own}
            GROUP BY client_id, invoice_master_id
        )
        SELECT im.client_id, im.customer_id,
               SUM(CASE WHEN (COALESCE(oa.own_total_amount, 0) - COALESCE(im.grn_total_amount, 0)) > {tolerance_expr_im}
                        THEN COALESCE(oa.own_total_amount, 0) ELSE 0 END) AS short_grn_value,
               SUM(COALESCE(im.total_paid_amount, 0) + COALESCE(im.dn_total_amount, 0)) AS grn_done_paid_value
        FROM invoice_master im
        JOIN own_amount oa ON oa.invoice_master_id = im.id AND oa.client_id = im.client_id
        WHERE COALESCE(im.platform_invoice_number, '') <> ''
          AND im.platform_entry_source = 'PRIMARY'
        {client_filter_im}
        {customer_filter_im}
        GROUP BY im.client_id, im.customer_id;
        """,
        "short GRN and paid value (platform)",
        expected_columns=["client_id", "customer_id", "short_grn_value", "grn_done_paid_value"],
    )

    df_rejected = safe_query(
        conn,
        f"""
        WITH own_ids AS (
            SELECT DISTINCT invoice_master_id, client_id
            FROM own_invoice
            WHERE doctype = 'INV'
              AND reversal_id IS NULL
              AND invoice_master_id IS NOT NULL
            {client_filter_own}
            {customer_filter_own}
        )
        SELECT im.client_id,
               COUNT(*) AS rejected_invoice_count,
               SUM(COALESCE(im.grn_total_amount, 0)) AS rejected_invoice_value
        FROM invoice_master im
        JOIN own_ids oi ON oi.invoice_master_id = im.id AND oi.client_id = im.client_id
        WHERE COALESCE(im.platform_invoice_number, '') <> ''
          AND im.platform_entry_source = 'PRIMARY'
          AND im.platform_invoice_status = 'REJECTED'
        {client_filter_im}
        {customer_filter_im}
        GROUP BY im.client_id;
        """,
        "rejected invoices",
        expected_columns=["client_id", "rejected_invoice_count", "rejected_invoice_value"],
    )

    df_rejected_platform = safe_query(
        conn,
        f"""
        WITH own_ids AS (
            SELECT DISTINCT invoice_master_id, client_id
            FROM own_invoice
            WHERE doctype = 'INV'
              AND reversal_id IS NULL
              AND invoice_master_id IS NOT NULL
            {client_filter_own}
            {customer_filter_own}
        )
        SELECT im.client_id, im.customer_id,
               COUNT(*) AS rejected_invoice_count,
               SUM(COALESCE(im.grn_total_amount, 0)) AS rejected_invoice_value
        FROM invoice_master im
        JOIN own_ids oi ON oi.invoice_master_id = im.id AND oi.client_id = im.client_id
        WHERE COALESCE(im.platform_invoice_number, '') <> ''
          AND im.platform_entry_source = 'PRIMARY'
          AND im.platform_invoice_status = 'REJECTED'
        {client_filter_im}
        {customer_filter_im}
        GROUP BY im.client_id, im.customer_id;
        """,
        "rejected invoices (platform)",
        expected_columns=["client_id", "customer_id", "rejected_invoice_count", "rejected_invoice_value"],
    )

    df_funnel_own = safe_query(
        conn,
        f"""
        WITH own_base AS (
            SELECT client_id,
                   customer_id,
                   invoice_master_id,
                   total_amount,
                   {document_date_expr} AS doc_date
            FROM own_invoice
            WHERE doctype = 'INV'
              AND reversal_id IS NULL
            {client_filter_own}
            {customer_filter_own}
        )
        SELECT client_id,
               customer_id,
               COUNT(*) AS total_invoice_count,
               SUM(total_amount) AS total_invoice_value,
               COUNT(*) FILTER (WHERE invoice_master_id IS NULL) AS no_grn_count,
               SUM(CASE WHEN invoice_master_id IS NULL THEN total_amount ELSE 0 END) AS no_grn_value,
               COUNT(*) FILTER (
                   WHERE invoice_master_id IS NULL
                     AND doc_date >= CURRENT_DATE - INTERVAL '10 days'
               ) AS no_grn_lt_10_count,
               SUM(CASE WHEN invoice_master_id IS NULL
                        AND doc_date >= CURRENT_DATE - INTERVAL '10 days'
                        THEN total_amount ELSE 0 END) AS no_grn_lt_10_value,
               COUNT(*) FILTER (
                   WHERE invoice_master_id IS NULL
                     AND doc_date < CURRENT_DATE - INTERVAL '10 days'
                     AND doc_date >= CURRENT_DATE - INTERVAL '20 days'
               ) AS no_grn_10_20_count,
               SUM(CASE WHEN invoice_master_id IS NULL
                        AND doc_date < CURRENT_DATE - INTERVAL '10 days'
                        AND doc_date >= CURRENT_DATE - INTERVAL '20 days'
                        THEN total_amount ELSE 0 END) AS no_grn_10_20_value,
               COUNT(*) FILTER (
                   WHERE invoice_master_id IS NULL
                     AND doc_date < CURRENT_DATE - INTERVAL '20 days'
                     AND doc_date >= CURRENT_DATE - INTERVAL '30 days'
               ) AS no_grn_20_30_count,
               SUM(CASE WHEN invoice_master_id IS NULL
                        AND doc_date < CURRENT_DATE - INTERVAL '20 days'
                        AND doc_date >= CURRENT_DATE - INTERVAL '30 days'
                        THEN total_amount ELSE 0 END) AS no_grn_20_30_value,
               COUNT(*) FILTER (
                   WHERE invoice_master_id IS NULL
                     AND doc_date < CURRENT_DATE - INTERVAL '30 days'
               ) AS no_grn_30_plus_count,
               SUM(CASE WHEN invoice_master_id IS NULL
                        AND doc_date < CURRENT_DATE - INTERVAL '30 days'
                        THEN total_amount ELSE 0 END) AS no_grn_30_plus_value
        FROM own_base
        GROUP BY client_id, customer_id;
        """,
        "funnel own invoice buckets",
        expected_columns=[
            "client_id",
            "customer_id",
            "total_invoice_count",
            "total_invoice_value",
            "no_grn_count",
            "no_grn_value",
            "no_grn_lt_10_count",
            "no_grn_lt_10_value",
            "no_grn_10_20_count",
            "no_grn_10_20_value",
            "no_grn_20_30_count",
            "no_grn_20_30_value",
            "no_grn_30_plus_count",
            "no_grn_30_plus_value",
        ],
    )

    df_funnel_grn = safe_query(
        conn,
        f"""
        WITH own_base AS (
            SELECT client_id,
                   customer_id,
                   invoice_master_id,
                   total_amount
            FROM own_invoice
            WHERE doctype = 'INV'
              AND reversal_id IS NULL
              AND invoice_master_id IS NOT NULL
            {client_filter_own}
            {customer_filter_own}
        )
        SELECT ob.client_id,
               ob.customer_id,
               COUNT(*) AS grn_done_count,
               SUM(im.grn_total_amount) AS grn_done_value,
               COUNT(*) FILTER (
                   WHERE (COALESCE(ob.total_amount, 0) - COALESCE(im.grn_total_amount, 0)) <= {tolerance_expr_ob}
               ) AS full_grn_count,
               SUM(CASE WHEN (COALESCE(ob.total_amount, 0) - COALESCE(im.grn_total_amount, 0)) <= {tolerance_expr_ob}
                        THEN COALESCE(im.grn_total_amount, 0) ELSE 0 END) AS full_grn_value,
               COUNT(*) FILTER (
                   WHERE (COALESCE(ob.total_amount, 0) - COALESCE(im.grn_total_amount, 0)) > {tolerance_expr_ob}
               ) AS short_grn_count,
               SUM(CASE WHEN (COALESCE(ob.total_amount, 0) - COALESCE(im.grn_total_amount, 0)) > {tolerance_expr_ob}
                        THEN COALESCE(im.grn_total_amount, 0) ELSE 0 END) AS short_grn_value,
               SUM(CASE WHEN (COALESCE(ob.total_amount, 0) - COALESCE(im.grn_total_amount, 0)) > {tolerance_expr_ob}
                        THEN (COALESCE(ob.total_amount, 0) - COALESCE(im.grn_total_amount, 0)) ELSE 0 END) AS discrepancy_value,
               SUM(COALESCE(im.total_paid_amount, 0) + COALESCE(im.dn_total_amount, 0)) AS paid_adjusted_value,
               SUM(CASE WHEN (COALESCE(im.grn_total_amount, 0) - COALESCE(im.dn_total_amount, 0) - COALESCE(im.total_paid_amount, 0)) = 0
                        THEN 1 ELSE 0 END) AS paid_adjusted_count,
               SUM(CASE WHEN im.payment_status = 'NOT_DUE'
                        THEN (COALESCE(im.grn_total_amount, 0) - COALESCE(im.dn_total_amount, 0) - COALESCE(im.total_paid_amount, 0))
                        ELSE 0 END) AS not_due_value,
               COUNT(*) FILTER (
                   WHERE im.payment_status = 'NOT_DUE'
                     AND (COALESCE(im.grn_total_amount, 0) - COALESCE(im.dn_total_amount, 0) - COALESCE(im.total_paid_amount, 0)) > 0
               ) AS not_due_count,
               SUM(CASE WHEN im.payment_status = 'OVERDUE'
                        THEN (COALESCE(im.grn_total_amount, 0) - COALESCE(im.dn_total_amount, 0) - COALESCE(im.total_paid_amount, 0))
                        ELSE 0 END) AS overdue_value,
               COUNT(*) FILTER (
                   WHERE im.payment_status = 'OVERDUE'
                     AND (COALESCE(im.grn_total_amount, 0) - COALESCE(im.dn_total_amount, 0) - COALESCE(im.total_paid_amount, 0)) > 0
               ) AS overdue_count,
               SUM(CASE WHEN im.platform_invoice_status = 'REJECTED'
                        THEN COALESCE(im.grn_total_amount, 0) ELSE 0 END) AS rejected_value,
               COUNT(*) FILTER (WHERE im.platform_invoice_status = 'REJECTED') AS rejected_count
        FROM own_base ob
        JOIN invoice_master im ON im.id = ob.invoice_master_id AND im.client_id = ob.client_id
        WHERE COALESCE(im.platform_invoice_number, '') <> ''
          AND im.platform_entry_source = 'PRIMARY'
        {client_filter_im}
        {customer_filter_im}
        GROUP BY ob.client_id, ob.customer_id;
        """,
        "funnel GRN buckets",
        expected_columns=[
            "client_id",
            "customer_id",
            "grn_done_count",
            "grn_done_value",
            "full_grn_count",
            "full_grn_value",
            "short_grn_count",
            "short_grn_value",
            "discrepancy_value",
            "paid_adjusted_value",
            "paid_adjusted_count",
            "not_due_value",
            "not_due_count",
            "overdue_value",
            "overdue_count",
            "rejected_value",
            "rejected_count",
        ],
    )

    # Merge base metrics
    df_final = df_clients.copy()
    df_final = df_final.merge(df_einvoice_update, on="client_id", how="left")
    df_final = df_final.merge(df_net_own, on="client_id", how="left")
    df_final = df_final.merge(df_duplicate_own, on="client_id", how="left")
    df_final = df_final.merge(df_wrong_matches, on="client_id", how="left")
    df_final = df_final.merge(df_total_invoice, on="client_id", how="left")
    df_final = df_final.merge(df_overdue, on="client_id", how="left")
    df_final = df_final.merge(df_no_grn, on="client_id", how="left")
    df_final = df_final.merge(df_short_grn, on="client_id", how="left")
    df_final = df_final.merge(df_rejected, on="client_id", how="left")
    df_final = df_final.merge(df_client_names, on="client_id", how="left")

    # Platform pivots
    if not df_platform_update.empty:
        pivot_update = df_platform_update.pivot(
            index="client_id", columns="platform", values="platform_updated_at"
        )
        pivot_update.columns = [f"{c} UPDATE DATE" for c in pivot_update.columns]
        df_final = df_final.merge(pivot_update, left_on="client_id", right_index=True, how="left")

    if not df_duplicate_grn.empty:
        pivot_dup = df_duplicate_grn.merge(
            df_customers, on=["client_id", "customer_id"], how="left"
        )
        pivot_dup = pivot_dup[pivot_dup["platform"].notna()]
        pivot_dup = pivot_dup.pivot(
            index="client_id", columns="platform", values="duplicate_grn_count"
        )
        pivot_dup.columns = [f"{c} DUPLICATE GRN COUNT" for c in pivot_dup.columns]
        df_final = df_final.merge(pivot_dup, left_on="client_id", right_index=True, how="left")

    if not df_orphan_paid.empty:
        pivot_orphan = df_orphan_paid.merge(
            df_customers, on=["client_id", "customer_id"], how="left"
        )
        pivot_orphan = pivot_orphan[pivot_orphan["platform"].notna()]
        pivot_orphan = pivot_orphan.pivot(
            index="client_id", columns="platform", values="orphan_paid_grn_pct"
        )
        pivot_orphan.columns = [f"{c} ORPHAN PAID GRN %" for c in pivot_orphan.columns]
        df_final = df_final.merge(pivot_orphan, left_on="client_id", right_index=True, how="left")

    # Calculate percentage metrics
    df_final["overdue_pct"] = np.where(
        df_final["total_invoice_value"].fillna(0) == 0,
        np.nan,
        df_final["overdue_value"] / df_final["total_invoice_value"],
    )
    df_final["no_grn_30d_pct"] = np.where(
        df_final["total_invoice_value"].fillna(0) == 0,
        np.nan,
        df_final["no_grn_30d_value"] / df_final["total_invoice_value"],
    )
    df_final["short_grn_pct"] = np.where(
        df_final["total_invoice_value"].fillna(0) == 0,
        np.nan,
        df_final["short_grn_value"] / df_final["total_invoice_value"],
    )
    df_final["paid_pct"] = np.where(
        df_final["total_invoice_value"].fillna(0) == 0,
        np.nan,
        df_final["grn_done_paid_value"] / df_final["total_invoice_value"],
    )
    df_final["rejected_pct"] = np.where(
        df_final["total_invoice_value"].fillna(0) == 0,
        np.nan,
        df_final["rejected_invoice_value"] / df_final["total_invoice_value"],
    )

    report_generated_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    # Rename columns for report
    df_final = df_final.rename(
        columns={
            "client_id": "Client ID",
            "einvoice_updated_at": "E-invoice Update Date",
            "net_own_count": "Net Own Invoice #",
            "net_own_value": "Net Own Invoice",
            "duplicate_own_invoice_count": "Duplicate Own Invoice Count",
            "wrong_matches_count": "Wrong Matches (Orphan Paid vs Own Invoice)",
            "brand_name": "Brand Name",
            "overdue_pct": "Overdue %",
            "no_grn_30d_pct": "30+D No GRN %",
            "short_grn_pct": "Short GRN Invoice %",
            "paid_pct": "Paid %",
            "rejected_pct": "% Rejected Invoices",
            "rejected_invoice_count": "# Rejected Invoices",
        }
    )
    df_final["Report Generated At"] = report_generated_at
    df_final["Latest Run"] = "Yes"

    # Fill missing numeric values with 0 where appropriate
    numeric_cols = [
        "Net Own Invoice #",
        "Net Own Invoice",
        "Duplicate Own Invoice Count",
        "Wrong Matches (Orphan Paid vs Own Invoice)",
        "# Rejected Invoices",
    ]
    for col in numeric_cols:
        if col in df_final.columns:
            df_final[col] = df_final[col].fillna(0)

    if "Net Own Invoice" in df_final.columns:
        df_final["Net Own Invoice"] = (
            pd.to_numeric(df_final["Net Own Invoice"], errors="coerce")
            .fillna(0)
            .div(100000.0)
            .round(0)
        )

    update_date_cols = [
        col for col in df_final.columns if col.strip().upper().endswith("UPDATE DATE")
    ]
    for col in update_date_cols:
        df_final[col] = df_final[col].fillna("No data found")

    df_final["Customers Included"] = df_final["Client ID"].map(customers_included_map).fillna("")
    red_flags, yellow_flags = compute_flag_counts(df_final)
    df_final["# Red Flags"] = red_flags
    df_final["# Yellow Flags"] = yellow_flags
    df_final = df_final.sort_values(
        by=["# Red Flags", "# Yellow Flags", "Client ID"],
        ascending=[False, False, True],
    )

    # Order columns
    platform_update_columns = [f"{platform} UPDATE DATE" for platform in platforms]
    platform_orphan_columns = [f"{platform} ORPHAN PAID GRN %" for platform in platforms]
    platform_duplicate_columns = [
        f"{platform} DUPLICATE GRN COUNT" for platform in platforms
    ]

    base_columns = [
        "Latest Run",
        "Report Generated At",
        "Client ID",
        "Brand Name",
        "# Red Flags",
        "# Yellow Flags",
        "Customers Included",
        "E-invoice Update Date",
    ]
    mid_columns = [
        "Wrong Matches (Orphan Paid vs Own Invoice)",
        "Duplicate Own Invoice Count",
        "Net Own Invoice #",
        "Net Own Invoice",
    ]

    tail_columns = [
        "Overdue %",
        "30+D No GRN %",
        "Short GRN Invoice %",
        "Paid %",
        "% Rejected Invoices",
        "# Rejected Invoices",
    ]
    delta_columns = [
        "Overdue % Delta",
        "30+D No GRN % Delta",
        "Short GRN Invoice % Delta",
        "Paid % Delta",
        "% Rejected Invoices Delta",
    ]

    ordered_columns = [
        col
        for col in (
            base_columns
            + platform_update_columns
            + platform_orphan_columns
            + mid_columns
            + platform_duplicate_columns
            + tail_columns
            + delta_columns
        )
        if col in df_final.columns
    ]
    df_final = df_final[ordered_columns]

    df_platform = pd.DataFrame()
    if not df_customers.empty:
        df_platform = (
            df_customers[["client_id", "customer_id", "platform"]]
            .drop_duplicates()
            .reset_index(drop=True)
        )
        df_platform = df_platform.merge(df_client_names, on="client_id", how="left")
        df_platform = df_platform.merge(df_einvoice_update, on="client_id", how="left")
        if not df_net_own_platform.empty:
            df_platform = df_platform.merge(
                df_net_own_platform, on=["client_id", "customer_id"], how="left"
            )
        if not df_duplicate_own_platform.empty:
            df_platform = df_platform.merge(
                df_duplicate_own_platform, on=["client_id", "customer_id"], how="left"
            )
        if not df_total_invoice_platform.empty:
            df_platform = df_platform.merge(
                df_total_invoice_platform, on=["client_id", "customer_id"], how="left"
            )
        if not df_no_grn_platform.empty:
            df_platform = df_platform.merge(
                df_no_grn_platform, on=["client_id", "customer_id"], how="left"
            )

        if not df_platform_update.empty:
            df_platform = df_platform.merge(
                df_platform_update[["client_id", "platform", "platform_updated_at"]],
                on=["client_id", "platform"],
                how="left",
            )
        if not df_duplicate_grn.empty:
            df_platform = df_platform.merge(
                df_duplicate_grn, on=["client_id", "customer_id"], how="left"
            )
        if not df_orphan_paid.empty:
            df_platform = df_platform.merge(
                df_orphan_paid[["client_id", "customer_id", "orphan_paid_grn_pct"]],
                on=["client_id", "customer_id"],
                how="left",
            )
        if not df_wrong_matches_platform.empty:
            df_platform = df_platform.merge(
                df_wrong_matches_platform, on=["client_id", "customer_id"], how="left"
            )
        if not df_overdue_platform.empty:
            df_platform = df_platform.merge(
                df_overdue_platform, on=["client_id", "customer_id"], how="left"
            )
        if not df_short_grn_platform.empty:
            df_platform = df_platform.merge(
                df_short_grn_platform, on=["client_id", "customer_id"], how="left"
            )
        if not df_rejected_platform.empty:
            df_platform = df_platform.merge(
                df_rejected_platform, on=["client_id", "customer_id"], how="left"
            )

        # Ensure expected numeric columns exist even when upstream merges are empty.
        for col in [
            "total_invoice_value",
            "overdue_value",
            "no_grn_30d_value",
            "short_grn_value",
            "grn_done_paid_value",
            "rejected_invoice_value",
        ]:
            if col not in df_platform.columns:
                df_platform[col] = 0

        df_platform["overdue_pct"] = np.where(
            df_platform["total_invoice_value"].fillna(0) == 0,
            np.nan,
            df_platform["overdue_value"] / df_platform["total_invoice_value"],
        )
        df_platform["no_grn_30d_pct"] = np.where(
            df_platform["total_invoice_value"].fillna(0) == 0,
            np.nan,
            df_platform["no_grn_30d_value"] / df_platform["total_invoice_value"],
        )
        df_platform["short_grn_pct"] = np.where(
            df_platform["total_invoice_value"].fillna(0) == 0,
            np.nan,
            df_platform["short_grn_value"] / df_platform["total_invoice_value"],
        )
        df_platform["paid_pct"] = np.where(
            df_platform["total_invoice_value"].fillna(0) == 0,
            np.nan,
            df_platform["grn_done_paid_value"] / df_platform["total_invoice_value"],
        )
        df_platform["rejected_pct"] = np.where(
            df_platform["total_invoice_value"].fillna(0) == 0,
            np.nan,
            df_platform["rejected_invoice_value"] / df_platform["total_invoice_value"],
        )

        df_platform = df_platform.rename(
            columns={
                "client_id": "Client ID",
                "platform": "Platform",
                "brand_name": "Brand Name",
                "einvoice_updated_at": "E-invoice Update Date",
                "net_own_count": "Net Own Invoice #",
                "net_own_value": "Net Own Invoice",
                "duplicate_own_invoice_count": "Duplicate Own Invoice Count",
                "platform_updated_at": "Platform Update Date",
                "duplicate_grn_count": "Duplicate GRN Count",
                "orphan_paid_grn_pct": "Orphan Paid GRN %",
                "wrong_matches_count": "Wrong Matches (Orphan Paid vs Own Invoice)",
                "overdue_pct": "Overdue %",
                "no_grn_30d_pct": "30+D No GRN %",
                "short_grn_pct": "Short GRN Invoice %",
                "paid_pct": "Paid %",
                "rejected_pct": "% Rejected Invoices",
                "rejected_invoice_count": "# Rejected Invoices",
            }
        )
        df_platform["Report Generated At"] = report_generated_at
        df_platform["Latest Run"] = "Yes"

        numeric_cols_platform = [
            "Net Own Invoice #",
            "Net Own Invoice",
            "Duplicate Own Invoice Count",
            "Duplicate GRN Count",
            "Wrong Matches (Orphan Paid vs Own Invoice)",
            "# Rejected Invoices",
        ]
        for col in numeric_cols_platform:
            if col in df_platform.columns:
                df_platform[col] = df_platform[col].fillna(0)

        if "Net Own Invoice" in df_platform.columns:
            df_platform["Net Own Invoice"] = (
                pd.to_numeric(df_platform["Net Own Invoice"], errors="coerce")
                .fillna(0)
                .div(100000.0)
                .round(0)
            )

        update_date_cols_platform = [
            col for col in df_platform.columns if col.strip().upper().endswith("UPDATE DATE")
        ]
        for col in update_date_cols_platform:
            df_platform[col] = df_platform[col].fillna("No data found")

        red_flags_platform, yellow_flags_platform = compute_flag_counts(df_platform)
        df_platform["# Red Flags"] = red_flags_platform
        df_platform["# Yellow Flags"] = yellow_flags_platform
        df_platform = df_platform.sort_values(
            by=["# Red Flags", "# Yellow Flags", "Client ID", "Platform"],
            ascending=[False, False, True, True],
        )

        platform_columns_order = [
            "Latest Run",
            "Report Generated At",
            "Client ID",
            "Brand Name",
            "Platform",
            "# Red Flags",
            "# Yellow Flags",
            "E-invoice Update Date",
            "Platform Update Date",
            "Orphan Paid GRN %",
            "Wrong Matches (Orphan Paid vs Own Invoice)",
            "Duplicate Own Invoice Count",
            "Duplicate GRN Count",
            "Net Own Invoice #",
            "Net Own Invoice",
            "Overdue %",
            "30+D No GRN %",
            "Short GRN Invoice %",
            "Paid %",
            "% Rejected Invoices",
            "# Rejected Invoices",
            "Overdue % Delta",
            "30+D No GRN % Delta",
            "Short GRN Invoice % Delta",
            "Paid % Delta",
            "% Rejected Invoices Delta",
        ]
    df_platform = df_platform[
            [col for col in platform_columns_order if col in df_platform.columns]
        ]

    df_funnel = pd.DataFrame()
    if not df_customers.empty:
        df_funnel = (
            df_customers[["client_id", "customer_id", "platform"]]
            .drop_duplicates()
            .reset_index(drop=True)
        )
        df_funnel = df_funnel.merge(df_client_names, on="client_id", how="left")
        if not df_funnel_own.empty:
            df_funnel = df_funnel.merge(
                df_funnel_own, on=["client_id", "customer_id"], how="left"
            )
        if not df_funnel_grn.empty:
            df_funnel = df_funnel.merge(
                df_funnel_grn, on=["client_id", "customer_id"], how="left"
            )

        numeric_funnel_cols = [
            "total_invoice_count",
            "total_invoice_value",
            "grn_done_count",
            "grn_done_value",
            "full_grn_count",
            "full_grn_value",
            "short_grn_count",
            "short_grn_value",
            "discrepancy_value",
            "paid_adjusted_value",
            "paid_adjusted_count",
            "not_due_value",
            "not_due_count",
            "overdue_value",
            "overdue_count",
            "rejected_value",
            "rejected_count",
            "no_grn_count",
            "no_grn_value",
            "no_grn_lt_10_count",
            "no_grn_lt_10_value",
            "no_grn_10_20_count",
            "no_grn_10_20_value",
            "no_grn_20_30_count",
            "no_grn_20_30_value",
            "no_grn_30_plus_count",
            "no_grn_30_plus_value",
        ]
        for col in numeric_funnel_cols:
            if col in df_funnel.columns:
                df_funnel[col] = pd.to_numeric(df_funnel[col], errors="coerce").fillna(0)

        def pct(series):
            return np.where(
                df_funnel["total_invoice_value"].fillna(0) == 0,
                np.nan,
                series / df_funnel["total_invoice_value"],
            )

        df_funnel["GRN Done %"] = pct(df_funnel["grn_done_value"])
        df_funnel["Full GRN %"] = pct(df_funnel["full_grn_value"])
        df_funnel["Short GRN %"] = pct(df_funnel["short_grn_value"])
        df_funnel["Paid/Adjusted %"] = pct(df_funnel["paid_adjusted_value"])
        df_funnel["Not Due %"] = pct(df_funnel["not_due_value"])
        df_funnel["Overdue %"] = pct(df_funnel["overdue_value"])
        df_funnel["Rejected %"] = pct(df_funnel["rejected_value"])
        df_funnel["No GRN %"] = pct(df_funnel["no_grn_value"])
        df_funnel["No GRN <10 Days %"] = pct(df_funnel["no_grn_lt_10_value"])
        df_funnel["No GRN 10-20 Days %"] = pct(df_funnel["no_grn_10_20_value"])
        df_funnel["No GRN 20-30 Days %"] = pct(df_funnel["no_grn_20_30_value"])
        df_funnel["No GRN 30+ Days %"] = pct(df_funnel["no_grn_30_plus_value"])

        df_funnel = df_funnel.rename(
            columns={
                "client_id": "Client ID",
                "customer_id": "Customer ID",
                "platform": "Platform",
                "brand_name": "Brand Name",
                "total_invoice_count": "Total Invoices #",
                "total_invoice_value": "Total Invoices Value",
                "grn_done_count": "GRN Done #",
                "grn_done_value": "GRN Done Value",
                "full_grn_count": "Full GRN #",
                "full_grn_value": "Full GRN Value",
                "short_grn_count": "Short GRN #",
                "short_grn_value": "Short GRN Value",
                "discrepancy_value": "Discrepancy Value",
                "paid_adjusted_count": "Paid/Adjusted #",
                "paid_adjusted_value": "Paid/Adjusted Value",
                "not_due_count": "Not Due #",
                "not_due_value": "Not Due Value",
                "overdue_count": "Overdue #",
                "overdue_value": "Overdue Value",
                "rejected_count": "Rejected #",
                "rejected_value": "Rejected Value",
                "no_grn_count": "No GRN #",
                "no_grn_value": "No GRN Value",
                "no_grn_lt_10_count": "No GRN <10 Days #",
                "no_grn_lt_10_value": "No GRN <10 Days Value",
                "no_grn_10_20_count": "No GRN 10-20 Days #",
                "no_grn_10_20_value": "No GRN 10-20 Days Value",
                "no_grn_20_30_count": "No GRN 20-30 Days #",
                "no_grn_20_30_value": "No GRN 20-30 Days Value",
                "no_grn_30_plus_count": "No GRN 30+ Days #",
                "no_grn_30_plus_value": "No GRN 30+ Days Value",
            }
        )
        df_funnel["Report Generated At"] = report_generated_at
        df_funnel["Latest Run"] = "Yes"

        funnel_value_columns = [col for col in df_funnel.columns if col.endswith("Value")]
        for col in funnel_value_columns:
            df_funnel[col] = (
                pd.to_numeric(df_funnel[col], errors="coerce").fillna(0) / 100000.0
            ).round(0)

        funnel_columns_order = [
            "Latest Run",
            "Report Generated At",
            "Client ID",
            "Customer ID",
            "Brand Name",
            "Platform",
            "Total Invoices #",
            "Total Invoices Value",
            "GRN Done #",
            "GRN Done Value",
            "GRN Done %",
            "Full GRN #",
            "Full GRN Value",
            "Full GRN %",
            "Short GRN #",
            "Short GRN Value",
            "Short GRN %",
            "Discrepancy Value",
            "Paid/Adjusted #",
            "Paid/Adjusted Value",
            "Paid/Adjusted %",
            "Not Due #",
            "Not Due Value",
            "Not Due %",
            "Overdue #",
            "Overdue Value",
            "Overdue %",
            "Rejected #",
            "Rejected Value",
            "Rejected %",
            "No GRN #",
            "No GRN Value",
            "No GRN %",
            "No GRN <10 Days #",
            "No GRN <10 Days Value",
            "No GRN <10 Days %",
            "No GRN 10-20 Days #",
            "No GRN 10-20 Days Value",
            "No GRN 10-20 Days %",
            "No GRN 20-30 Days #",
            "No GRN 20-30 Days Value",
            "No GRN 20-30 Days %",
            "No GRN 30+ Days #",
            "No GRN 30+ Days Value",
            "No GRN 30+ Days %",
        ]
        df_funnel = df_funnel[
            [col for col in funnel_columns_order if col in df_funnel.columns]
        ]

    if not df_gst_reports.empty:
        df_gst_reports = df_gst_reports.merge(df_client_names, on="client_id", how="left")
        df_gst_reports["Date"] = datetime.now().date()
        df_gst_reports["Report Generated At"] = report_generated_at
        df_gst_reports["Latest Run"] = "Yes"
        df_gst_reports = df_gst_reports.rename(
            columns={
                "client_id": "Client ID",
                "brand_name": "Brand Name",
                "gst_number": "GST Number",
                "last_sync_date": "Last Sync Date",
            }
        )
        gst_columns = [
            "Latest Run",
            "Report Generated At",
            "Client ID",
            "Brand Name",
            "Date",
            "GST Number",
            "Last Sync Date",
        ]
        df_gst_reports = df_gst_reports[
            [col for col in gst_columns if col in df_gst_reports.columns]
        ]
    else:
        df_gst_reports = pd.DataFrame(
            columns=[
                "Latest Run",
                "Report Generated At",
                "Client ID",
                "Brand Name",
                "Date",
                "GST Number",
                "Last Sync Date",
            ]
        )

    return df_final, df_platform, df_funnel, df_gst_reports, df_rca_wrong_matches, platforms


def compute_flag_counts(df):
    red = pd.Series(0, index=df.index, dtype="int")
    yellow = pd.Series(0, index=df.index, dtype="int")

    today = pd.Timestamp.today().normalize()

    # Date columns
    date_columns = [
        col for col in df.columns if col.strip().upper().endswith("UPDATE DATE")
    ]
    if "Last Sync Date" in df.columns:
        date_columns.append("Last Sync Date")
    for col in date_columns:
        if col not in df.columns:
            continue
        dates = pd.to_datetime(df[col], errors="coerce")
        days = (today - dates).dt.days
        # If this is a platform update column, only flag when that platform is included.
        platform_mask = pd.Series(True, index=df.index)
        if col.strip().upper().endswith("UPDATE DATE") and "Customers Included" in df.columns:
            platform_name = col[: -len(" UPDATE DATE")].strip()
            if platform_name:
                platform_mask = df["Customers Included"].fillna("").str.upper().str.contains(
                    platform_name.upper()
                )
        red += ((days > UPDATE_RED_MIN_DAYS) & platform_mask).fillna(False).astype(int)
        red += (dates.isna() & platform_mask).astype(int)
        yellow += (
            (days >= UPDATE_YELLOW_MIN_DAYS)
            & (days <= UPDATE_YELLOW_MAX_DAYS)
            & platform_mask
        ).fillna(False).astype(int)

    # Count columns (red only)
    count_columns = [
        "Duplicate Own Invoice Count",
        "Duplicate GRN Count",
        "Wrong Matches (Orphan Paid vs Own Invoice)",
    ] + [
        col for col in df.columns if "DUPLICATE GRN COUNT" in col.upper()
    ]
    for col in count_columns:
        if col not in df.columns:
            continue
        values = pd.to_numeric(df[col], errors="coerce")
        red += (values >= DUPLICATE_RED_MIN).fillna(False).astype(int)

    # Orphan paid GRN % (platform columns)
    orphan_columns = [
        col for col in df.columns if "ORPHAN PAID GRN %" in col.upper()
    ]
    for col in orphan_columns:
        values = pd.to_numeric(df[col], errors="coerce")
        red += (values > ORPHAN_RED_MIN).fillna(False).astype(int)
        yellow += (
            (values >= ORPHAN_YELLOW_MIN) & (values <= ORPHAN_YELLOW_MAX)
        ).fillna(False).astype(int)

    # Overdue %
    if "Overdue %" in df.columns:
        values = pd.to_numeric(df["Overdue %"], errors="coerce")
        red += (values > OVERDUE_RED_MIN).fillna(False).astype(int)
        yellow += (
            (values >= OVERDUE_YELLOW_MIN) & (values <= OVERDUE_YELLOW_MAX)
        ).fillna(False).astype(int)

    # 30+D No GRN %
    if "30+D No GRN %" in df.columns:
        values = pd.to_numeric(df["30+D No GRN %"], errors="coerce")
        red += (values > NO_GRN_RED_MIN).fillna(False).astype(int)
        yellow += (
            (values >= NO_GRN_YELLOW_MIN) & (values <= NO_GRN_YELLOW_MAX)
        ).fillna(False).astype(int)

    # Short GRN Invoice %
    if "Short GRN Invoice %" in df.columns:
        values = pd.to_numeric(df["Short GRN Invoice %"], errors="coerce")
        red += (values > SHORT_GRN_RED_MIN).fillna(False).astype(int)
        yellow += (
            (values >= SHORT_GRN_YELLOW_MIN) & (values <= SHORT_GRN_YELLOW_MAX)
        ).fillna(False).astype(int)

    # Paid %
    if "Paid %" in df.columns:
        values = pd.to_numeric(df["Paid %"], errors="coerce")
        red += (values < PAID_RED_MAX).fillna(False).astype(int)
        yellow += (
            (values >= PAID_YELLOW_MIN) & (values <= PAID_YELLOW_MAX)
        ).fillna(False).astype(int)

    # % Rejected Invoices
    if "% Rejected Invoices" in df.columns:
        values = pd.to_numeric(df["% Rejected Invoices"], errors="coerce")
        red += (values > REJECTED_RED_MIN).fillna(False).astype(int)
        yellow += (
            (values >= REJECTED_YELLOW_MIN) & (values <= REJECTED_YELLOW_MAX)
        ).fillna(False).astype(int)

    # Delta columns (red if abs(delta) > 2%)
    delta_columns = [col for col in df.columns if col.endswith(" % Delta")]
    for col in delta_columns:
        values = pd.to_numeric(df[col], errors="coerce")
        red += (values.abs() > 0.02).fillna(False).astype(int)

    return red, yellow


def apply_formatting(writer, df, sheet_name, header_row=0):
    workbook = writer.book
    worksheet = writer.sheets[sheet_name]

    num_rows = len(df.index)
    if num_rows == 0:
        return

    red_fmt = workbook.add_format({"bg_color": "#FFC7CE", "font_color": "#9C0006"})
    yellow_fmt = workbook.add_format({"bg_color": "#FFEB9C", "font_color": "#9C6500"})
    percent_fmt = workbook.add_format({"num_format": "0.00%"})
    lakh_fmt = workbook.add_format({"num_format": "0"})
    date_fmt = workbook.add_format({"num_format": "yyyy-mm-dd"})
    header_base_fmt = workbook.add_format(
        {"bold": True, "bg_color": "#D9E1F2", "border": 1, "align": "center", "valign": "vcenter"}
    )
    header_update_fmt = workbook.add_format(
        {"bold": True, "bg_color": "#E2F0D9", "border": 1, "align": "center", "valign": "vcenter"}
    )
    header_dup_fmt = workbook.add_format(
        {"bold": True, "bg_color": "#FCE4D6", "border": 1, "align": "center", "valign": "vcenter"}
    )
    header_orphan_fmt = workbook.add_format(
        {"bold": True, "bg_color": "#D0E8E6", "border": 1, "align": "center", "valign": "vcenter"}
    )
    header_percent_fmt = workbook.add_format(
        {"bold": True, "bg_color": "#E7E6E6", "border": 1, "align": "center", "valign": "vcenter"}
    )
    header_red_flag_fmt = workbook.add_format(
        {"bold": True, "bg_color": "#FFC7CE", "border": 1, "align": "center", "valign": "vcenter"}
    )
    header_yellow_flag_fmt = workbook.add_format(
        {"bold": True, "bg_color": "#FFEB9C", "border": 1, "align": "center", "valign": "vcenter"}
    )
    header_customers_fmt = workbook.add_format(
        {"bold": True, "bg_color": "#FFF2CC", "border": 1, "align": "center", "valign": "vcenter"}
    )

    col_map = {name: idx for idx, name in enumerate(df.columns)}
    first_row = header_row + 1
    last_row = header_row + num_rows

    worksheet.freeze_panes(first_row, 0)
    worksheet.autofilter(header_row, 0, header_row, len(df.columns) - 1)

    # Column widths based on content + header (leave a bit of extra room for filters)
    def col_width(series, header):
        max_len = len(str(header))
        if series is not None:
            lengths = (
                series.astype(str)
                .replace({"nan": "", "NaT": ""})
                .map(len)
            )
            data_len = lengths.max() if not lengths.empty else 0
            if pd.isna(data_len):
                data_len = 0
            max_len = max(max_len, int(data_len))
        # Extra room for filter dropdown
        return min(max_len + 4, 60)

    for col_name, col_idx in col_map.items():
        series = df[col_name] if col_name in df.columns else None
        width = col_width(series, col_name)
        fmt = None
        if col_name == "Last Sync Date" or col_name.strip().upper().endswith("UPDATE DATE"):
            fmt = date_fmt
            width = max(width, 22)
        worksheet.set_column(col_idx, col_idx, width, fmt)

    # Date columns
    date_columns = [
        col for col in df.columns if col.strip().upper().endswith("UPDATE DATE")
    ]
    for col_name in date_columns:
        if col_name not in col_map:
            continue
        col_idx = col_map[col_name]
        worksheet.set_column(col_idx, col_idx, 18, date_fmt)

        cell = xl_rowcol_to_cell(first_row, col_idx)
        # Red: blank/invalid date
        worksheet.conditional_format(
            first_row,
            col_idx,
            last_row,
            col_idx,
            {
                "type": "blanks",
                "format": red_fmt,
                "stop_if_true": True,
            },
        )
        # Red: non-date text like "No data found"
        worksheet.conditional_format(
            first_row,
            col_idx,
            last_row,
            col_idx,
            {
                "type": "formula",
                "criteria": f"=AND(NOT(ISNUMBER({cell})),LEN({cell})>0)",
                "format": red_fmt,
                "stop_if_true": True,
            },
        )
        # Red: >14 days
        worksheet.conditional_format(
            first_row,
            col_idx,
            last_row,
            col_idx,
            {
                "type": "formula",
                "criteria": f"=AND(ISNUMBER({cell}),TODAY()-{cell}>{UPDATE_RED_MIN_DAYS})",
                "format": red_fmt,
                "stop_if_true": True,
            },
        )
        # Yellow: 7-14 days
        worksheet.conditional_format(
            first_row,
            col_idx,
            last_row,
            col_idx,
            {
                "type": "formula",
                "criteria": (
                    f"=AND(ISNUMBER({cell}),TODAY()-{cell}>={UPDATE_YELLOW_MIN_DAYS},"
                    f"TODAY()-{cell}<={UPDATE_YELLOW_MAX_DAYS})"
                ),
                "format": yellow_fmt,
            },
        )

    # Count columns (red if >1)
    count_columns = [
        "Duplicate Own Invoice Count",
        "Duplicate GRN Count",
        "Wrong Matches (Orphan Paid vs Own Invoice)",
    ] + [col for col in df.columns if "DUPLICATE GRN COUNT" in col.upper()]

    for col_name in count_columns:
        if col_name not in col_map:
            continue
        col_idx = col_map[col_name]
        worksheet.conditional_format(
            first_row,
            col_idx,
            last_row,
            col_idx,
            {
                "type": "cell",
                "criteria": ">=",
                "value": DUPLICATE_RED_MIN,
                "format": red_fmt,
            },
        )

    # Percentage columns with formatting and thresholds
    percent_columns = [
        col
        for col in df.columns
        if col.strip().endswith("%")
        or col.strip().startswith("%")
        or col.strip().endswith("% Delta")
    ]

    for col_name in percent_columns:
        if col_name not in col_map:
            continue
        col_idx = col_map[col_name]
        worksheet.set_column(col_idx, col_idx, 16, percent_fmt)

    # Delta columns: red if abs(delta) > 2%
    delta_columns = [col for col in df.columns if col.endswith(" % Delta")]
    for col_name in delta_columns:
        if col_name not in col_map:
            continue
        col_idx = col_map[col_name]
        cell = xl_rowcol_to_cell(first_row, col_idx)
        worksheet.conditional_format(
            first_row,
            col_idx,
            last_row,
            col_idx,
            {
                "type": "formula",
                "criteria": f"=ABS({cell})>0.02",
                "format": red_fmt,
            },
        )

    if sheet_name == "Funnel Data":
        value_columns = [col for col in df.columns if col.endswith("Value")]
        for col_name in value_columns:
            if col_name not in col_map:
                continue
            col_idx = col_map[col_name]
            worksheet.set_column(col_idx, col_idx, 16, lakh_fmt)

    # Orphan paid GRN % (platform columns)
    orphan_columns = [
        col for col in df.columns if "ORPHAN PAID GRN %" in col.upper()
    ]
    for col_name in orphan_columns:
        col_idx = col_map[col_name]
        cell = xl_rowcol_to_cell(first_row, col_idx)
        worksheet.conditional_format(
            first_row,
            col_idx,
            last_row,
            col_idx,
            {
                "type": "formula",
                "criteria": (
                    f"=IFERROR(VALUE(SUBSTITUTE({cell},\"%\",\"\"))/100,"
                    f"{cell})>{ORPHAN_RED_MIN}"
                ),
                "format": red_fmt,
                "stop_if_true": True,
            },
        )
        worksheet.conditional_format(
            first_row,
            col_idx,
            last_row,
            col_idx,
            {
                "type": "formula",
                "criteria": (
                    f"=AND(IFERROR(VALUE(SUBSTITUTE({cell},\"%\",\"\"))/100,{cell})"
                    f">={ORPHAN_YELLOW_MIN},"
                    f"IFERROR(VALUE(SUBSTITUTE({cell},\"%\",\"\"))/100,{cell})"
                    f"<={ORPHAN_YELLOW_MAX})"
                ),
                "format": yellow_fmt,
            },
        )

        # Hyperlinks removed to keep numeric % cells (no RCA link).

    # Overdue %
    if "Overdue %" in col_map:
        col_idx = col_map["Overdue %"]
        worksheet.conditional_format(
            first_row,
            col_idx,
            last_row,
            col_idx,
            {
                "type": "cell",
                "criteria": ">",
                "value": OVERDUE_RED_MIN,
                "format": red_fmt,
                "stop_if_true": True,
            },
        )
        worksheet.conditional_format(
            first_row,
            col_idx,
            last_row,
            col_idx,
            {
                "type": "cell",
                "criteria": "between",
                "minimum": OVERDUE_YELLOW_MIN,
                "maximum": OVERDUE_YELLOW_MAX,
                "format": yellow_fmt,
            },
        )

    # 30+D No GRN %
    if "30+D No GRN %" in col_map:
        col_idx = col_map["30+D No GRN %"]
        worksheet.conditional_format(
            first_row,
            col_idx,
            last_row,
            col_idx,
            {
                "type": "cell",
                "criteria": ">",
                "value": NO_GRN_RED_MIN,
                "format": red_fmt,
                "stop_if_true": True,
            },
        )
        worksheet.conditional_format(
            first_row,
            col_idx,
            last_row,
            col_idx,
            {
                "type": "cell",
                "criteria": "between",
                "minimum": NO_GRN_YELLOW_MIN,
                "maximum": NO_GRN_YELLOW_MAX,
                "format": yellow_fmt,
            },
        )

    # Short GRN Invoice %
    if "Short GRN Invoice %" in col_map:
        col_idx = col_map["Short GRN Invoice %"]
        worksheet.conditional_format(
            first_row,
            col_idx,
            last_row,
            col_idx,
            {
                "type": "cell",
                "criteria": ">",
                "value": SHORT_GRN_RED_MIN,
                "format": red_fmt,
                "stop_if_true": True,
            },
        )
        worksheet.conditional_format(
            first_row,
            col_idx,
            last_row,
            col_idx,
            {
                "type": "cell",
                "criteria": "between",
                "minimum": SHORT_GRN_YELLOW_MIN,
                "maximum": SHORT_GRN_YELLOW_MAX,
                "format": yellow_fmt,
            },
        )

    # Paid %
    if "Paid %" in col_map:
        col_idx = col_map["Paid %"]
        worksheet.conditional_format(
            first_row,
            col_idx,
            last_row,
            col_idx,
            {
                "type": "cell",
                "criteria": "<",
                "value": PAID_RED_MAX,
                "format": red_fmt,
                "stop_if_true": True,
            },
        )
        worksheet.conditional_format(
            first_row,
            col_idx,
            last_row,
            col_idx,
            {
                "type": "cell",
                "criteria": "between",
                "minimum": PAID_YELLOW_MIN,
                "maximum": PAID_YELLOW_MAX,
                "format": yellow_fmt,
            },
        )

    # % Rejected Invoices
    if "% Rejected Invoices" in col_map:
        col_idx = col_map["% Rejected Invoices"]
        worksheet.conditional_format(
            first_row,
            col_idx,
            last_row,
            col_idx,
            {
                "type": "cell",
                "criteria": ">",
                "value": REJECTED_RED_MIN,
                "format": red_fmt,
                "stop_if_true": True,
            },
        )
        worksheet.conditional_format(
            first_row,
            col_idx,
            last_row,
            col_idx,
            {
                "type": "cell",
                "criteria": "between",
                "minimum": REJECTED_YELLOW_MIN,
                "maximum": REJECTED_YELLOW_MAX,
                "format": yellow_fmt,
            },
        )

    # Header color coding
    header_columns = df.columns.tolist()
    percent_columns = [
        col
        for col in df.columns
        if col.strip().endswith("%")
        or col.strip().startswith("%")
        or col.strip().endswith("% Delta")
    ]

    for col_name in header_columns:
        col_idx = col_map[col_name]
        if col_name == "# Red Flags":
            fmt = header_red_flag_fmt
        elif col_name == "# Yellow Flags":
            fmt = header_yellow_flag_fmt
        elif col_name == "Customers Included":
            fmt = header_customers_fmt
        elif col_name in date_columns:
            fmt = header_update_fmt
        elif col_name.upper().endswith("DUPLICATE GRN COUNT") or col_name in [
            "Duplicate Own Invoice Count",
            "Duplicate GRN Count",
        ]:
            fmt = header_dup_fmt
        elif "ORPHAN PAID GRN %" in col_name.upper():
            fmt = header_orphan_fmt
        elif col_name in percent_columns:
            fmt = header_percent_fmt
        else:
            fmt = header_base_fmt
        worksheet.write(header_row, col_idx, col_name, fmt)


def prepend_rows(existing_df, new_df):
    if existing_df is None or existing_df.empty:
        return new_df.copy() if new_df is not None else pd.DataFrame()
    if new_df is None or new_df.empty:
        return existing_df.copy()
    return pd.concat([new_df, existing_df], ignore_index=True)


def get_previous_snapshot(existing_df, key_cols):
    if existing_df is None or existing_df.empty:
        return pd.DataFrame()
    df_prev = existing_df.copy()
    if "Report Generated At" in df_prev.columns:
        df_prev["Report Generated At"] = pd.to_datetime(
            df_prev["Report Generated At"], errors="coerce"
        )
        df_prev = df_prev.sort_values("Report Generated At")
    return df_prev.drop_duplicates(subset=key_cols, keep="last")


def add_delta_columns(current_df, previous_df, key_cols, percent_cols):
    if current_df is None or current_df.empty:
        return current_df
    if previous_df is None or previous_df.empty:
        for col in percent_cols:
            current_df[f"{col} Delta"] = np.nan
        return current_df

    prev = previous_df[key_cols + percent_cols].copy()
    merged = current_df.merge(prev, on=key_cols, how="left", suffixes=("", "_prev"))
    for col in percent_cols:
        merged[f"{col} Delta"] = merged[col] - merged[f"{col}_prev"]
        merged.drop(columns=[f"{col}_prev"], inplace=True, errors="ignore")
    return merged

def read_sheet_with_optional_toprow(xl, sheet_name):
    try:
        df = xl.parse(sheet_name, header=1)
        if not df.empty:
            return df
    except Exception:
        pass
    try:
        return xl.parse(sheet_name)
    except Exception:
        return pd.DataFrame()


def load_existing_sheets(path):
    sheets = {}
    if not path.exists():
        return sheets
    try:
        existing_xl = pd.ExcelFile(path)
        for sheet in existing_xl.sheet_names:
            sheets[sheet] = read_sheet_with_optional_toprow(existing_xl, sheet)
    except Exception as exc:
        print(f"WARNING: Failed to read existing report for append: {exc}")
    return sheets


RUN_CLIENT_IDS = []
# Example: RUN_CUSTOMERS = ["ZEPTO", "INSTAMART"]
RUN_CUSTOMERS = []
# Example: RUN_CUSTOMERS_BY_CLIENT = {9: ["ZEPTO", "BLINKIT"], 14: ["INSTAMART"]}
RUN_CUSTOMERS_BY_CLIENT = {
                           }
DEBUG_PRINT_WRONG_MATCHES = False
USE_EXTERNAL_CLIENTS = True


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Generate QC report.xlsx based on Report.md metrics.")
    parser.add_argument("--db-name", default="base_data_db", help="Database name prefix from .env")
    parser.add_argument(
        "--client-ids",
        default="",
        help="Comma-separated client IDs to include (optional)",
    )
    parser.add_argument(
        "--output-dir",
        default="",
        help="Optional output directory (defaults to QC_REPORT_OUTPUT next to this script)",
    )
    parser.add_argument(
        "--output-name",
        default="",
        help="Optional output file name (defaults to QC_report_<timestamp>.xlsx)",
    )
    args = parser.parse_args()

    cli_client_ids = [int(x.strip()) for x in args.client_ids.split(",") if x.strip()]
    client_ids = cli_client_ids or RUN_CLIENT_IDS or None

    df_status_report, df_platform_report, df_funnel_report, df_gst_report, df_rca_wrong_matches, platforms = build_qc_report(
        args.db_name,
        client_ids=client_ids,
        customers_all=RUN_CUSTOMERS,
        customers_by_client=RUN_CUSTOMERS_BY_CLIENT,
    )

    output_root = (
        Path(args.output_dir)
        if args.output_dir
        else Path(__file__).resolve().parent / "QC_REPORT_OUTPUT"
    )
    output_root.mkdir(parents=True, exist_ok=True)

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    timestamp_human = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    # Constant filename for append-only runs.
    output_name = args.output_name or "QC_report.xlsx"
    output_path = output_root / output_name

    # Append-only report: load existing sheets and prepend new rows.
    existing_sheets = load_existing_sheets(output_path)

    status_percent_cols = [
        "Overdue %",
        "30+D No GRN %",
        "Short GRN Invoice %",
        "Paid %",
        "% Rejected Invoices",
    ]
    platform_percent_cols = [
        "Overdue %",
        "30+D No GRN %",
        "Short GRN Invoice %",
        "Paid %",
        "% Rejected Invoices",
    ]

    prev_status = get_previous_snapshot(existing_sheets.get("Status report"), ["Client ID"])
    prev_platform = get_previous_snapshot(
        existing_sheets.get("Platform report"), ["Client ID", "Platform"]
    )

    df_status_report = add_delta_columns(
        df_status_report, prev_status, ["Client ID"], status_percent_cols
    )
    df_platform_report = add_delta_columns(
        df_platform_report, prev_platform, ["Client ID", "Platform"], platform_percent_cols
    )

    for sheet_df in (
        df_status_report,
        df_platform_report,
        df_funnel_report,
        df_gst_report,
        df_rca_wrong_matches,
    ):
        if sheet_df is not None and not sheet_df.empty:
            sheet_df["Latest Run"] = "Yes"

    def mark_existing(df):
        if df is None or df.empty:
            return df
        df["Latest Run"] = ""
        return df

    existing_sheets = {k: mark_existing(v) for k, v in existing_sheets.items()}

    if df_status_report is not None and not df_status_report.empty:
        red_flags, yellow_flags = compute_flag_counts(df_status_report)
        df_status_report["# Red Flags"] = red_flags
        df_status_report["# Yellow Flags"] = yellow_flags
        df_status_report = df_status_report.sort_values(
            by=["# Red Flags", "# Yellow Flags", "Client ID"],
            ascending=[False, False, True],
        )

    if df_platform_report is not None and not df_platform_report.empty:
        red_flags_platform, yellow_flags_platform = compute_flag_counts(df_platform_report)
        df_platform_report["# Red Flags"] = red_flags_platform
        df_platform_report["# Yellow Flags"] = yellow_flags_platform
        df_platform_report = df_platform_report.sort_values(
            by=["# Red Flags", "# Yellow Flags", "Client ID", "Platform"],
            ascending=[False, False, True, True],
        )

    df_status_final = prepend_rows(existing_sheets.get("Status report"), df_status_report)
    df_platform_final = prepend_rows(
        existing_sheets.get("Platform report"), df_platform_report
    )
    df_funnel_final = prepend_rows(existing_sheets.get("Funnel Data"), df_funnel_report)
    df_gst_final = prepend_rows(
        existing_sheets.get("e-invoice reports"), df_gst_report
    )

    def sort_by_report_time(df):
        if df is None or df.empty or "Report Generated At" not in df.columns:
            return df
        df = df.copy()
        df["Report Generated At"] = pd.to_datetime(
            df["Report Generated At"], errors="coerce"
        )
        return df.sort_values("Report Generated At", ascending=False)

    df_status_final = sort_by_report_time(df_status_final)
    df_platform_final = sort_by_report_time(df_platform_final)
    df_funnel_final = sort_by_report_time(df_funnel_final)
    df_gst_final = sort_by_report_time(df_gst_final)

    last_updated_label = f"Last Updated At: {timestamp_human}"

    try:
        with pd.ExcelWriter(output_path, engine="xlsxwriter") as writer:
            df_status_final.to_excel(
                writer, sheet_name="Status report", index=False, startrow=1
            )
            writer.sheets["Status report"].write(0, 0, last_updated_label)
            apply_formatting(writer, df_status_final, "Status report", header_row=1)

            if df_platform_final is not None and not df_platform_final.empty:
                df_platform_final.to_excel(
                    writer, sheet_name="Platform report", index=False, startrow=1
                )
                writer.sheets["Platform report"].write(0, 0, last_updated_label)
                apply_formatting(
                    writer, df_platform_final, "Platform report", header_row=1
                )
            else:
                pd.DataFrame().to_excel(
                    writer, sheet_name="Platform report", index=False, startrow=1
                )
                writer.sheets["Platform report"].write(0, 0, last_updated_label)

            if df_funnel_final is not None and not df_funnel_final.empty:
                df_funnel_final.to_excel(
                    writer, sheet_name="Funnel Data", index=False, startrow=1
                )
                writer.sheets["Funnel Data"].write(0, 0, last_updated_label)
                apply_formatting(writer, df_funnel_final, "Funnel Data", header_row=1)
            else:
                pd.DataFrame().to_excel(
                    writer, sheet_name="Funnel Data", index=False, startrow=1
                )
                writer.sheets["Funnel Data"].write(0, 0, last_updated_label)

            if df_gst_final is not None and not df_gst_final.empty:
                df_gst_final.to_excel(
                    writer, sheet_name="e-invoice reports", index=False, startrow=1
                )
                writer.sheets["e-invoice reports"].write(0, 0, last_updated_label)
                apply_formatting(
                    writer, df_gst_final, "e-invoice reports", header_row=1
                )
            else:
                pd.DataFrame().to_excel(
                    writer, sheet_name="e-invoice reports", index=False, startrow=1
                )
                writer.sheets["e-invoice reports"].write(0, 0, last_updated_label)

            # RCA sheet for the latest run only (no append)
            if df_rca_wrong_matches is not None and not df_rca_wrong_matches.empty:
                df_rca_wrong_matches.to_excel(
                    writer, sheet_name=RCA_WRONG_MATCHES_SHEET, index=False, startrow=1
                )
                writer.sheets[RCA_WRONG_MATCHES_SHEET].write(0, 0, last_updated_label)
                writer.sheets[RCA_WRONG_MATCHES_SHEET].write(0, 1, RCA_WRONG_MATCHES_NOTE)
                apply_formatting(
                    writer, df_rca_wrong_matches, RCA_WRONG_MATCHES_SHEET, header_row=1
                )
            else:
                pd.DataFrame().to_excel(
                    writer, sheet_name=RCA_WRONG_MATCHES_SHEET, index=False, startrow=1
                )
                writer.sheets[RCA_WRONG_MATCHES_SHEET].write(0, 0, last_updated_label)
                writer.sheets[RCA_WRONG_MATCHES_SHEET].write(0, 1, RCA_WRONG_MATCHES_NOTE)

            # Preserve any extra sheets from the template or existing report.
            template_path = Path(__file__).resolve().parent / "QC report.xlsx"
            if template_path.exists():
                try:
                    template_xl = pd.ExcelFile(template_path)
                    for sheet in template_xl.sheet_names:
                        if sheet in writer.sheets:
                            continue
                        template_df = template_xl.parse(sheet)
                        template_df.head(0).to_excel(
                            writer, sheet_name=sheet, index=False, startrow=1
                        )
                        writer.sheets[sheet].write(0, 0, last_updated_label)
                except Exception as exc:
                    print(f"WARNING: Failed to read template file: {exc}")
            for sheet_name, sheet_df in existing_sheets.items():
                if sheet_name in writer.sheets:
                    continue
                sheet_df.to_excel(writer, sheet_name=sheet_name, index=False, startrow=1)
                writer.sheets[sheet_name].write(0, 0, last_updated_label)
    except PermissionError as exc:
        print(
            f"ERROR: Unable to write report file because it is open or locked: {output_path}"
        )
        print("Please close the Excel file and retry.")
        raise

    print(f"QC report generated: {output_path}")
