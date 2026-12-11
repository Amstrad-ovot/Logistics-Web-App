# After removing st.rerun

import io
import re
import time
import uuid
import gspread
import numpy as np
import pandas as pd
import streamlit as st
from gspread.utils import rowcol_to_a1
from google.auth.transport.requests import Request
from datetime import datetime, timedelta,date
from google.oauth2.service_account import Credentials



# ──────────────────────────────────────────────
# Google Sheet names — ALL come from .streamlit/secrets.toml
# ([connections.gsheets]). Do not hard-code sheet names anywhere else.
# ──────────────────────────────────────────────
_gsheets_cfg = st.secrets["connections"]["gsheets"]

sales_db = str(_gsheets_cfg["sales_sheet"]).strip()
custom_db = str(_gsheets_cfg["custom_sheet"]).strip()
purchase_db = str(_gsheets_cfg["purchase_sheet"]).strip()
# freight_db = str(_gsheets_cfg["freight_sheet"]).strip()
sales_freight_db = str(_gsheets_cfg["sales_freight_sheet"]).strip()
purchase_freight_db = str(_gsheets_cfg["purchase_freight_sheet"]).strip()

# Missing-model report filters (also from secrets.toml)
#   sales    -> only rows whose invoice_type_desc is in this list
#   purchase -> only rows whose item_category is in this list
sales_missing_model_invoice_types = list(
    _gsheets_cfg["sales_missing_model_invoice_types"]
)
purchase_missing_model_item_categories = list(
    _gsheets_cfg["purchase_missing_model_item_categories"]
)


def get_freight_sheet_for_target(target_sheet_name):
    """
    Return the freight rate sheet that belongs to a target sheet.
    Mapping (all names from secrets.toml):
        sales_sheet    -> sales_freight_sheet
        purchase_sheet -> purchase_freight_sheet
    """
    target = str(target_sheet_name).strip().lower()

    if target == sales_db.lower():
        return sales_freight_db
    if target == purchase_db.lower():
        return purchase_freight_db

    raise ValueError(
        f"No freight sheet is configured for target sheet '{target_sheet_name}'."
    )


def _normalize_filter_value(value):
    """
    Make filter values comparable regardless of case/spacing:
        'FG - SALES INVOICE' == 'fg-sales invoice'
        'FINISHED_GOODS'     == 'Finished Goods' == 'finished-goods'
    """
    if pd.isna(value):
        return ""
    text = str(value).upper().replace("_", " ")
    text = re.sub(r"\s*-\s*", "-", text)      # remove spaces around hyphens
    text = re.sub(r"\s+", " ", text).strip()  # collapse whitespace
    return text


def get_missing_model_filter(target_sheet_name):
    """
    Return (filter_column, allowed_values, require_positive_qty)
    for the missing-model report.

        sales_sheet    -> invoice_type_desc in sales_missing_model_invoice_types
        purchase_sheet -> item_category     in purchase_missing_model_item_categories
                          AND item qty > 0

    Why qty > 0 for purchase: one GRN row can hold several categories
    (e.g. "FINISHED_GOODS, SPARES"). During upload, non-Finished-Goods
    items are stored with qty 0, so qty > 0 identifies the FG items.
    """
    target = str(target_sheet_name).strip().lower()

    if target == sales_db.lower():
        return "invoice_type_desc", sales_missing_model_invoice_types, False
    if target == purchase_db.lower():
        return "item_category", purchase_missing_model_item_categories, True

    raise ValueError(
        f"No missing-model filter is configured for '{target_sheet_name}'."
    )


def filter_missing_models(missing_df, source_df, target_sheet_name):
    """
    Keep only missing models whose source row passes the target's filter.
    The filter column may contain comma-joined values
    (e.g. "FINISHED_GOODS, SPARES"); a row passes if ANY value is allowed.
    Returns (filtered_missing_df, filter_column).
    """
    filter_column, allowed_values, require_positive_qty = (
        get_missing_model_filter(target_sheet_name)
    )

    if missing_df is None or missing_df.empty:
        return missing_df, filter_column

    if filter_column not in source_df.columns:
        raise ValueError(
            f"Column '{filter_column}' not found in '{target_sheet_name}' data. "
            "Cannot build the missing-models report."
        )

    allowed = {_normalize_filter_value(v) for v in allowed_values}

    def row_is_allowed(value):
        if pd.isna(value):
            return False
        parts = {_normalize_filter_value(p) for p in str(value).split(",")}
        return bool(parts & allowed)

    keep = (
        source_df[filter_column]
        .reindex(missing_df["_row_index"])
        .apply(row_is_allowed)
        .to_numpy(dtype=bool, copy=True)
    )

    if require_positive_qty:
        qty = pd.to_numeric(missing_df["qty"], errors="coerce").fillna(0)
        keep = keep & (qty > 0).to_numpy(dtype=bool)

    filtered = missing_df.loc[keep].copy()
    return filtered, filter_column


def create_missing_models_report(
    missing_df,
    source_df,
    target_sheet_name,
    freight_sheet_name,
    invoice_column,
    date_column,
    state_key,
    source_label,
    from_date=None,
    to_date=None,
):
    """
    Filter missing models, build the Excel and store it in
    st.session_state[state_key] for app.py to show a download button.

    Used by:
        refresh_budgeted_freight  -> state_key "freight_missing_report"
        process_and_upload_excel  -> state_key "sales_upload_missing_report"
        upload_inward_data_excel  -> state_key "purchase_upload_missing_report"

    Returns the number of missing models (0 = nothing missing).
    """
    st.session_state.pop(state_key, None)

    missing_df, filter_column = filter_missing_models(
        missing_df=missing_df,
        source_df=source_df,
        target_sheet_name=target_sheet_name,
    )

    if missing_df is None or missing_df.empty:
        st.info(
            f"All models (filtered by '{filter_column}') are present "
            f"in '{freight_sheet_name}'."
        )
        return 0

    # For uploads no date range is selected: use the file's own dates.
    if (from_date is None or to_date is None) and date_column in source_df.columns:
        dates = pd.to_datetime(
            source_df[date_column], errors="coerce", dayfirst=True
        ).dropna()
        if not dates.empty:
            from_date = from_date or dates.min().date()
            to_date = to_date or dates.max().date()

    excel_bytes = build_missing_models_excel(
        missing_df=missing_df,
        source_df=source_df,
        target_sheet_name=target_sheet_name,
        freight_sheet_name=freight_sheet_name,
        invoice_column=invoice_column,
        date_column=date_column,
        from_date=from_date,
        to_date=to_date,
        extra_detail_columns=[filter_column],
    )

    model_count = int(missing_df["item_code"].nunique())

    st.session_state[state_key] = {
        "data": excel_bytes,
        "file_name": (
            f"missing_models_{source_label}_{target_sheet_name}_"
            f"{from_date or 'start'}_to_{to_date or 'end'}.xlsx"
        ),
        "model_count": model_count,
        "target_sheet": target_sheet_name,
        "freight_sheet": freight_sheet_name,
    }
    return model_count


# ──────────────────────────────────────────────
# Connection & UI Layer (Fixed Connection Drops)
# ──────────────────────────────────────────────

# ──────────────────────────────────────────────
# Google Sheets Connection / Resilient API Layer
# ──────────────────────────────────────────────

# Google APIs can temporarily return 429/5xx responses.  Do not immediately
# fail the Streamlit request; retry only transient errors with exponential backoff.
TRANSIENT_GSHEET_STATUS_CODES = {429, 500, 502, 503, 504}


def _is_transient_gsheet_error(exc: Exception) -> bool:
    """Return True when an exception is likely temporary and safe to retry."""
    try:
        response = getattr(exc, "response", None)
        status_code = getattr(response, "status_code", None)
        if status_code in TRANSIENT_GSHEET_STATUS_CODES:
            return True
    except Exception:
        pass

    text = str(exc).lower()
    transient_terms = (
        "service is currently unavailable",
        "service unavailable",
        "timed out",
        "timeout",
        "connection reset",
        "connection aborted",
        "connection broken",
        "temporarily unavailable",
        "remote end closed",
        "502",
        "503",
        "504",
        "429",
    )
    return any(term in text for term in transient_terms)


def _run_gsheet_call(operation, max_retries: int = 4, base_delay: float = 1.0):
    """Execute one Google Sheets operation with exponential backoff."""
    last_error = None

    for attempt in range(max_retries):
        try:
            return operation()
        except Exception as exc:
            last_error = exc

            if not _is_transient_gsheet_error(exc) or attempt >= max_retries - 1:
                raise

            # 1s, 2s, 4s ... plus a tiny cap keeps retries predictable.
            delay = min(base_delay * (2 ** attempt), 8.0)
            time.sleep(delay)

    raise last_error


@st.cache_resource(ttl=1800, show_spinner=False)
def get_gsheet_conn():
    """Create one reusable gspread client per Streamlit process."""
    gsheets = st.secrets["connections"]["gsheets"]

    creds_dict = {
        "type": gsheets["type"],
        "project_id": gsheets["project_id"],
        "private_key_id": gsheets["private_key_id"],
        "private_key": gsheets["private_key"],
        "client_email": gsheets["client_email"],
        "client_id": gsheets["client_id"],
        "auth_uri": gsheets["auth_uri"],
        "token_uri": gsheets["token_uri"],
    }

    scopes = [
        "https://www.googleapis.com/auth/spreadsheets",
        "https://www.googleapis.com/auth/drive",
    ]

    creds = Credentials.from_service_account_info(creds_dict, scopes=scopes)

    if not creds.valid or creds.expired:
        creds.refresh(Request())

    return gspread.authorize(creds)


@st.cache_resource(ttl=1800, show_spinner=False)
def connect_gsheet():
    """Open the configured spreadsheet with retry handling for transient errors."""
    spreadsheet_id = st.secrets["connections"]["gsheets"]["spreadsheet_id"]

    try:
        client = get_gsheet_conn()
        return _run_gsheet_call(
            lambda: client.open_by_key(spreadsheet_id),
            max_retries=4,
            base_delay=1.0,
        )
    except Exception:
        # If the cached client became stale, rebuild it once on the next attempt.
        try:
            get_gsheet_conn.clear()
        except Exception:
            pass
        raise


def gsheet_call(operation, max_retries: int = 4):
    """Public helper for individual worksheet reads/writes.

    Use this around get_all_records(), get_all_values(), update(), batch_update(),
    etc. so a temporary Google 503 does not immediately break the app.
    """
    return _run_gsheet_call(operation, max_retries=max_retries, base_delay=1.0)


def show_popup(message, type="success"):
    if type == "success":
        st.toast(f"✅ {message}")
    elif type == "error":
        st.toast(f"❌ {message}")
    elif type == "warning":
        st.toast(f"⚠️ {message}")
    elif type == "info":
        st.toast(f"ℹ️ {message}")


# ──────────────────────────────────────────────
# Data Ingestion & Month Replacement Layer
# ──────────────────────────────────────────────


def calculate_budgeted_freight(
    df,
    spreadsheet,
    freight_sheet_name=None,
    custom_df=None,
    invoice_column = str,
    return_missing=False,
):
    """
    Calculate budgeted_freight_cost for every row of df.

    return_missing=False -> returns df            (old behaviour, unchanged)
    return_missing=True  -> returns (df, missing_df)
        missing_df has one row per (invoice, model) whose item_code is
        present in the target data but NOT in the freight sheet.
        Columns: _row_index, invoice_no, item_code, qty
    """
    if not freight_sheet_name:
        raise ValueError(
            "freight_sheet_name is required. Pass sales_freight_db or "
            "purchase_freight_db (configured in secrets.toml)."
        )

    missing_rows = []

    def _result(frame):
        if not return_missing:
            return frame
        missing_df = pd.DataFrame(
            missing_rows,
            columns=["_row_index", "invoice_no", "item_code", "qty"],
        )
        return frame, missing_df

    def normalize_invoice(value):
        if pd.isna(value):
            return ""
        return re.sub(r"\s+", "", str(value).strip().upper())

    def normalize_item(value):
        if pd.isna(value):
            return ""
        return re.sub(r"\s+", "", str(value).strip().upper())

    def normalize_group(value):
        if pd.isna(value):
            return ""
        return re.sub(r"\s+", " ", str(value).strip()).upper()

    def split_values(value):
        if pd.isna(value) or not str(value).strip():
            return []
        return [x.strip() for x in str(value).split(",")]

    def to_number(value):
        try:
            return float(str(value).replace(",", "").strip())
        except (ValueError, TypeError):
            return 0.0

    # Initialize the output column.
    df["budgeted_freight_cost"] = 0.0

    # Read the freight rate sheet.
    freight_ws = spreadsheet.worksheet(freight_sheet_name)
    freight_records = gsheet_call(
        lambda: freight_ws.get_all_records()
    )

    if not freight_records:
        st.warning(
            f"No freight rates found in '{freight_sheet_name}'. "
            "Budgeted freight will remain zero."
        )
        # Freight sheet is empty, so every model in df is missing.
        for idx, row in df.iterrows():
            items = split_values(row.get("item_code", ""))
            quantities = split_values(row.get("fg_qty_custom", ""))
            for i, item in enumerate(items):
                item_code = normalize_item(item)
                if item_code:
                    missing_rows.append({
                        "_row_index": idx,
                        "invoice_no": normalize_invoice(row.get(invoice_column, "")),
                        "item_code": item_code,
                        "qty": to_number(quantities[i]) if i < len(quantities) else 0.0,
                    })
        return _result(df)

    freight_df = pd.DataFrame(freight_records)
    freight_df.columns = [
        str(col).strip().lower().replace(" ", "_")
        for col in freight_df.columns
    ]

    required = ["item_code", "group_name", "freight_cost"]
    missing = [col for col in required if col not in freight_df.columns]

    if missing:
        raise ValueError(
            f"Missing columns in '{freight_sheet_name}': "
            + ", ".join(missing)
        )

    freight_df["item_code"] = freight_df["item_code"].apply(normalize_item)
    freight_df["group_name"] = freight_df["group_name"].apply(normalize_group)
    freight_df["freight_cost"] = freight_df["freight_cost"].apply(to_number)

    # Create lookup: (item_code, group_name) -> freight_cost.
    # If duplicate keys have different rates, treat them as ambiguous.
    freight_rates = {}

    for _, row in freight_df.iterrows():
        key = (row["item_code"], row["group_name"])
        if not key[0] or not key[1]:
            continue
        freight_rates.setdefault(key, set()).add(row["freight_cost"])

    # Get group information for each customized invoice, if available.
    invoice_groups = {}

    if custom_df is not None and not custom_df.empty:
        normalized_cols = {
            str(col).strip().lower().replace(" ", "_"): col
            for col in custom_df.columns
        }

        invoice_col = normalized_cols.get("commercial_invoice_no")
        group_col = normalized_cols.get("group_name")

        if invoice_col and group_col:
            for _, row in custom_df.iterrows():
                invoice = normalize_invoice(row[invoice_col])
                groups = split_values(row[group_col])

                if invoice:
                    invoice_groups.setdefault(invoice, set()).update(
                        normalize_group(group)
                        for group in groups
                        if normalize_group(group)
                    )

    missing_items = set()
    ambiguous_items = set()
    unmatched_invoices = 0

    for idx, row in df.iterrows():
        invoice = normalize_invoice(row.get(invoice_column, ""))
        # invoice = normalize_invoice(row.get("tax_invoice_no", ""))

        items = split_values(row.get("item_code", ""))
        quantities = split_values(row.get("fg_qty_custom", ""))

        if not items:
            unmatched_invoices += 1
            continue

        if len(items) != len(quantities):
            st.warning(
                f"Invoice {invoice}: {len(items)} item code(s) but "
                f"{len(quantities)} quantity value(s). "
                "Please check the customized sheet."
            )

        groups_for_invoice = invoice_groups.get(invoice, set())
        total_freight = 0.0

        for i, item in enumerate(items):
            item_code = normalize_item(item)

            if not item_code:
                continue

            qty = to_number(quantities[i]) if i < len(quantities) else 0.0

            matching_keys = [
                key for key in freight_rates
                if key[0] == item_code
            ]

            # Model present in target data but not in the freight sheet.
            # Checked BEFORE the qty filter so zero-qty models are reported too.
            if not matching_keys:
                missing_items.add(item_code)
                missing_rows.append({
                    "_row_index": idx,
                    "invoice_no": invoice,
                    "item_code": item_code,
                    "qty": qty,
                })
                continue

            # Zero or negative quantities do not add freight.
            if qty <= 0:
                continue

            # Prefer rates for the invoice's known group(s).
            group_keys = [
                key for key in matching_keys
                if key[1] in groups_for_invoice
            ]

            if group_keys:
                matching_keys = group_keys

            # Accept a rate only if exactly one unambiguous
            # item/group key and one cost remain.
            if len(matching_keys) != 1:
                ambiguous_items.add(item_code)
                continue

            costs = freight_rates[matching_keys[0]]

            if len(costs) != 1:
                ambiguous_items.add(item_code)
                continue

            freight_cost = next(iter(costs))
            total_freight += qty * freight_cost

        df.at[idx, "budgeted_freight_cost"] = round(total_freight, 2)

    # if missing_items:
    #     st.warning(
    #         "These item codes were not found in the freight sheet: "
    #         + ", ".join(sorted(missing_items)))

    if ambiguous_items:
        st.warning(
            "Multiple possible freight rates found for these item codes. "
            "Those items were skipped to avoid using the wrong rate: "
            + ", ".join(sorted(ambiguous_items)))

    if unmatched_invoices:
        st.info(
            f"{unmatched_invoices} invoice(s) have no item codes to calculate.")

    st.write(
        "Total calculated budgeted freight: "
        f"{df['budgeted_freight_cost'].sum():,.2f}")

    return _result(df)


def build_missing_models_excel(
    missing_df,
    source_df,
    target_sheet_name,
    freight_sheet_name,
    invoice_column,
    date_column,
    from_date=None,
    to_date=None,
    extra_detail_columns=None,
):
    """
    Build an in-memory Excel file listing models that exist in the
    target sheet but are missing from the freight sheet.

    Sheets:
      Missing_Models  - one row per model (summary)
      Invoice_Details - one row per invoice/model occurrence
    Returns bytes, or None when nothing is missing.
    """
    if missing_df is None or missing_df.empty:
        return None

    detail = missing_df.copy()

    # Bring in date (and location, if the sheet has it) from the source rows.
    wanted_cols = [date_column, "location_name"] + list(extra_detail_columns or [])
    extra_cols = [c for c in dict.fromkeys(wanted_cols) if c in source_df.columns]
    if extra_cols:
        detail = detail.join(source_df[extra_cols], on="_row_index")

    detail = detail.drop(columns=["_row_index"]).rename(columns={
        "invoice_no": invoice_column,
        "item_code": "item_code (model)",
    })

    # Summary: one row per missing model.
    summary = (
        missing_df.groupby("item_code")
        .agg(
            invoice_count=("invoice_no", "nunique"),
            total_qty=("qty", "sum"),
        )
        .reset_index()
        .rename(columns={"item_code": "item_code (model)"})
    )

    if date_column in detail.columns:
        dates = pd.to_datetime(detail[date_column], errors="coerce", dayfirst=True)
        date_span = (
            pd.DataFrame({"item_code (model)": detail["item_code (model)"], "_d": dates})
            .groupby("item_code (model)")["_d"]
            .agg(first_date="min", last_date="max")
            .reset_index()
        )
        for col in ("first_date", "last_date"):
            date_span[col] = date_span[col].dt.strftime("%d/%m/%Y")
        summary = summary.merge(date_span, on="item_code (model)", how="left")

    summary["target_sheet"] = target_sheet_name
    summary["freight_sheet"] = freight_sheet_name
    summary["date_range"] = f"{from_date or 'earliest'} to {to_date or 'latest'}"
    summary = summary.sort_values(
        ["invoice_count", "item_code (model)"], ascending=[False, True]
    )

    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        summary.to_excel(writer, sheet_name="Missing_Models", index=False)
        detail.to_excel(writer, sheet_name="Invoice_Details", index=False)

        for ws in writer.sheets.values():
            for column_cells in ws.columns:
                width = max(len(str(c.value or "")) for c in column_cells)
                ws.column_dimensions[column_cells[0].column_letter].width = min(width + 2, 50)
            ws.freeze_panes = "A2"

    return buffer.getvalue()



def refresh_budgeted_freight(
    target_sheet_name,
    freight_sheet_name=None,
    invoice_column="grn_document_no",
    date_column="grn_document_date",
    from_date=None,
    to_date=None,
    custom_df=None,
):
    """
    Refresh budgeted_freight_cost for existing Google Sheets records.

    If from_date/to_date are omitted, all records with valid dates
    in the target worksheet are refreshed.

    Updates only budgeted_freight_cost; all other columns are preserved.

    freight_sheet_name=None -> picked automatically from secrets.toml:
        sales_sheet    -> sales_freight_sheet
        purchase_sheet -> purchase_freight_sheet

    Models present in the target data but missing from the freight sheet
    are saved as an Excel file in st.session_state["freight_missing_report"]
    so app.py can show a download button.
    """

    # Clear any report from a previous run.
    st.session_state.pop("freight_missing_report", None)

    try:
        # 0. Resolve the freight sheet for this target sheet.
        if not freight_sheet_name:
            freight_sheet_name = get_freight_sheet_for_target(target_sheet_name)

        # 1. Connect to Google Sheets.
        spreadsheet = connect_gsheet()

        # 2. Read existing target worksheet.
        worksheet = spreadsheet.worksheet(target_sheet_name)

        all_rows = gsheet_call(
            lambda: worksheet.get_all_values()
        )

        if len(all_rows) < 2:
            st.warning(
                f"No existing records found in '{target_sheet_name}'."
            )
            return False

        # 3. Standardize header names.
        headers = [
            str(col).strip().lower().replace(" ", "_")
            for col in all_rows[0]
        ]

        if len(headers) != len(set(headers)):
            raise ValueError(
                "Duplicate column names found in the target worksheet."
            )

        required_columns = [
            invoice_column.lower(),
            date_column.lower(),
            "item_code",
            "fg_qty_custom",
        ]

        missing = [
            col for col in required_columns
            if col not in headers
        ]

        if missing:
            raise ValueError(
                "Required columns missing from target worksheet: "
                + ", ".join(missing)
            )

        # Preserve the actual worksheet row number for every record.
        records = []

        for sheet_row_number, values in enumerate(
            all_rows[1:], start=2
        ):
            padded_values = values + [""] * (
                len(headers) - len(values)
            )

            record = dict(zip(headers, padded_values[:len(headers)]))
            record["_sheet_row"] = sheet_row_number
            records.append(record)

        existing_df = pd.DataFrame(records)

        # 4. Parse dates and select records to refresh.
        parsed_dates = pd.to_datetime(
            existing_df[date_column.lower()],
            errors="coerce",
            dayfirst=True,
        ).dt.normalize()

        date_mask = parsed_dates.notna()

        if from_date is not None:
            start_date = pd.to_datetime(
                from_date, errors="coerce"
            )

            if pd.isna(start_date):
                raise ValueError("Invalid from_date.")

            date_mask &= parsed_dates >= start_date.normalize()

        if to_date is not None:
            end_date = pd.to_datetime(
                to_date, errors="coerce"
            )

            if pd.isna(end_date):
                raise ValueError("Invalid to_date.")

            date_mask &= parsed_dates <= end_date.normalize()

        if (
            from_date is not None
            and to_date is not None
            and start_date.normalize() > end_date.normalize()
        ):
            raise ValueError(
                "from_date cannot be later than to_date."
            )

        selected_df = existing_df.loc[date_mask].copy()

        if selected_df.empty:
            st.info("No records found in the selected date range.")
            return True

        # Keep the original sheet row numbers separately.
        selected_row_numbers = (
            selected_df["_sheet_row"].astype(int).tolist()
        )

        # Remove the internal helper column before calculation.
        selected_df = selected_df.drop(columns=["_sheet_row"])

        # 5. Calculate using the latest freight rates.
        calculated_df, missing_df = calculate_budgeted_freight(
            df=selected_df,
            spreadsheet=spreadsheet,
            freight_sheet_name=freight_sheet_name,
            custom_df=custom_df,
            invoice_column=invoice_column.lower(),
            return_missing=True,
        )

        # 5A. Missing-models report (filtered by invoice type / FG category).
        #     Freight calculation above is NOT affected by this filter.
        create_missing_models_report(
            missing_df=missing_df,
            source_df=selected_df,
            target_sheet_name=target_sheet_name,
            freight_sheet_name=freight_sheet_name,
            invoice_column=invoice_column.lower(),
            date_column=date_column.lower(),
            state_key="freight_missing_report",
            source_label="refresh",
            from_date=from_date,
            to_date=to_date,
        )

        if "budgeted_freight_cost" not in calculated_df.columns:
            raise ValueError(
                "Freight calculation did not produce "
                "'budgeted_freight_cost'."
            )

        # 6. Find or create the freight output column.
        freight_column_name = "budgeted_freight_cost"

        if freight_column_name in headers:
            freight_col_number = headers.index(freight_column_name) + 1
        else:
            freight_col_number = len(headers) + 1

            worksheet.update_cell(
                1,
                freight_col_number,
                freight_column_name,
            )

        # Convert column number to Google Sheets column letter.
        def column_letter(number):
            result = ""

            while number:
                number, remainder = divmod(number - 1, 26)
                result = chr(65 + remainder) + result

            return result

        column = column_letter(freight_col_number)

        # Reset the entire column to a numeric format.
        worksheet.format(
            f"{column}2:{column}",
            {
                "numberFormat": {
                    "type": "NUMBER",
                    "pattern": "0.00",
                }
            },
        )

        # 7. Update ONLY the freight cells in existing rows.
        updates = []

        for (_, row), sheet_row in zip(
            calculated_df.iterrows(),
            selected_row_numbers,
        ):
            value = pd.to_numeric(
                row["budgeted_freight_cost"],
                errors="coerce",
            )

            if pd.isna(value):
                freight_value = ""
            else:
                freight_value = float(value)

            updates.append({
                "range": f"{column}{sheet_row}",
                "values": [[freight_value]],
            })

        if updates:
            worksheet.batch_update(
                updates,
                value_input_option="RAW",
            )

            # Explicitly reset the format AFTER writing the values.
            worksheet.format(
                f"{column}2:{column}",
                {
                    "numberFormat": {
                        "type": "NUMBER",
                        "pattern": "0.00",
                    }
                },
            )

        # 8. Clear cached Streamlit data.
        st.cache_data.clear()

        message = (
            f"Freight refresh completed. Updated "
            f"{len(updates)} record(s) in '{target_sheet_name}'."
        )

        if from_date is not None or to_date is not None:
            message += (
                f" Date range: {from_date or 'earliest'} "
                f"to {to_date or 'latest'}."
            )

        st.success(message)

        return True

    except Exception as e:
        st.error(f"Freight refresh failed: {e}")
        print(f"Freight refresh error: {e}")
        return False


# Without adding category and item_category column
# def process_and_upload_excel(
#     uploaded_file,
#     target_sheet_name: str,
#     custom_sheet: str,
# ):
#     # Clear the missing-models report from a previous upload.
#     st.session_state.pop("sales_upload_missing_report", None)

#     try:
#         # ── 1. Read Excel file into Pandas DataFrame ──────────────
#         df = pd.read_excel(uploaded_file)

#         df.columns = [
#             str(col)
#             .strip()
#             .lower()
#             .replace(" ", "_")
#             .replace(".", "")
#             .replace("(", "")
#             .replace(")", "")
#             for col in df.columns
#         ]

#         selected_columns = [
#             "location_name",
#             "invoice_type_desc",
#             "invoice_doc_date",
#             "tax_invoice_no",
#             "customer_name",
#             "place_of_supply",
#             "fg_qty",
#             "selling_fc_value",
#             "igst",
#             "cgst",
#             "sgst",
#             "invoiced_value_fc",
#             "transporter_name",
#             "challan_no",
#             "vehicle_no",
#             "vehicle_type",
#             "approx_distance",
#             "eway_bill_no",
#         ]

#         for col in selected_columns:
#             if col not in df.columns:
#                 if col == "invoice_doc_date":
#                     show_popup(
#                         "Excel file missing required column: "
#                         "'invoice_doc_date'",
#                         type="error",
#                     )
#                     return False
#                 df[col] = ""

#         # ── 2. Remove summary/count rows ─────────────────────────
#         first_col = df.columns[0]

#         count_mask = (
#             df[first_col]
#             .astype(str)
#             .str.lower()
#             .str.contains("count", na=False)
#         )
#         df = df[~count_mask].copy()

#         # ── 3. Parse invoice dates ────────────────────────────────
#         parsed_dates = pd.to_datetime(
#             df["invoice_doc_date"],
#             format="%d/%m/%Y",
#             errors="coerce",
#         )

#         if parsed_dates.isna().all():
#             parsed_dates = pd.to_datetime(
#                 df["invoice_doc_date"],
#                 dayfirst=True,
#                 errors="coerce",
#             )

#         df["_parsed_invoice_date"] = parsed_dates
#         df = df[df["_parsed_invoice_date"].notna()].copy()

#         if df.empty:
#             show_popup(
#                 "No valid transaction rows found after dropping "
#                 "count/summary rows and invalid dates.",
#                 type="error",
#             )
#             return False

#         df = df[selected_columns + ["_parsed_invoice_date"]].copy()

#         df["tax_invoice_no"] = (
#             df["tax_invoice_no"].astype(str).str.strip()
#         )

#         df = df[df["tax_invoice_no"].ne("")].copy()

#         # ── 4. Group by invoice ──────────────────────────────────
#         numeric_cols = [
#             "fg_qty",
#             "selling_fc_value",
#             "igst",
#             "cgst",
#             "sgst",
#             "invoiced_value_fc",
#         ]

#         string_cols = [
#             "location_name",
#             "invoice_type_desc",
#             "customer_name",
#             "place_of_supply",
#             "transporter_name",
#             "challan_no",
#             "vehicle_no",
#             "vehicle_type",
#             "approx_distance",
#             "eway_bill_no",
#         ]

#         for col in numeric_cols:
#             df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0)

#         def unique_join(series):
#             values = [
#                 str(value).strip()
#                 for value in series.dropna().unique()
#                 if str(value).strip()
#             ]
#             return ", ".join(values)

#         agg_dict = {col: "sum" for col in numeric_cols}
#         agg_dict.update({col: unique_join for col in string_cols})
#         agg_dict["_parsed_invoice_date"] = "min"

#         df = (
#             df.groupby("tax_invoice_no", as_index=False)
#             .agg(agg_dict)
#         )

#         parsed_dates = df["_parsed_invoice_date"]

#         df["invoice_doc_date"] = parsed_dates.dt.strftime("%d/%m/%Y")
#         df["month"] = parsed_dates.dt.strftime("%b-%y")
#         df.drop(columns=["_parsed_invoice_date"], inplace=True)

#         # ── 5. Connect to Google Sheets ──────────────────────────
#         spreadsheet = connect_gsheet()

#         # ── 6. Fetch customized data ─────────────────────────────
#         custom_df = pd.DataFrame()

#         try:
#             custom_ws = spreadsheet.worksheet(custom_sheet)

#             custom_records = gsheet_call(
#                 lambda: custom_ws.get_all_records()
#             )

#             if custom_records:
#                 custom_df = pd.DataFrame(custom_records)

#                 custom_df.columns = [
#                     str(col).strip().lower().replace(" ", "_")
#                     for col in custom_df.columns
#                 ]

#                 required_custom_cols = [
#                     "commercial_invoice_no",
#                     "cust_city_name",
#                     "item_code",
#                     "fg_qty",
#                 ]

#                 missing_custom_cols = [
#                     col for col in required_custom_cols
#                     if col not in custom_df.columns
#                 ]

#                 if missing_custom_cols:
#                     raise ValueError(
#                         "Missing columns in customized sheet: "
#                         + ", ".join(missing_custom_cols)
#                     )

#                 def normalize_invoice(value):
#                     if pd.isna(value):
#                         return ""
#                     return (
#                         str(value)
#                         .strip()
#                         .upper()
#                         .replace(" ", "")
#                     )

#                 custom_df["commercial_invoice_no"] = (
#                     custom_df["commercial_invoice_no"]
#                     .apply(normalize_invoice)
#                 )

#                 df["tax_invoice_lookup"] = (
#                     df["tax_invoice_no"].apply(normalize_invoice)
#                 )

#                 # Aggregate multiple customized rows for an invoice
#                 # instead of dropping every row except the first.
#                 def join_invoice_values(series):
#                     values = []
#                     for value in series:
#                         if pd.isna(value) or not str(value).strip():
#                             continue
#                         value = str(value).strip()
#                         if value not in values:
#                             values.append(value)
#                     return ", ".join(values)

#                 custom_agg = {
#                     "cust_city_name": join_invoice_values,
#                     "item_code": join_invoice_values,
#                     "fg_qty": join_invoice_values,
#                 }

#                 if "group_name" in custom_df.columns:
#                     custom_agg["group_name"] = join_invoice_values

#                 custom_by_invoice = (
#                     custom_df.groupby(
#                         "commercial_invoice_no",
#                         as_index=False,
#                     )
#                     .agg(custom_agg)
#                     .set_index("commercial_invoice_no")
#                 )

#                 df["cust_city_name"] = (
#                     df["tax_invoice_lookup"]
#                     .map(custom_by_invoice["cust_city_name"])
#                     .fillna("")
#                 )

#                 df["item_code"] = (
#                     df["tax_invoice_lookup"]
#                     .map(custom_by_invoice["item_code"])
#                     .fillna("")
#                 )

#                 df["fg_qty_custom"] = (
#                     df["tax_invoice_lookup"]
#                     .map(custom_by_invoice["fg_qty"])
#                     .fillna("")
#                 )

#                 df.drop(columns=["tax_invoice_lookup"], inplace=True)

#             else:
#                 df["cust_city_name"] = ""
#                 df["item_code"] = ""
#                 df["fg_qty_custom"] = ""

#         except Exception as e:
#             print(
#                 f"Warning: Could not fetch customized data "
#                 f"from '{custom_sheet}': "
#                 f"{type(e).__name__}: {e}"
#             )

#             df["cust_city_name"] = ""
#             df["item_code"] = ""
#             df["fg_qty_custom"] = ""

#         # ── 7. Calculate budgeted freight ────────────────────────
#         # This runs after item_code and fg_qty_custom are populated.
#         missing_df = None
#         try:
#             df, missing_df = calculate_budgeted_freight(
#                 df=df,
#                 spreadsheet=spreadsheet,
#                 freight_sheet_name=sales_freight_db,
#                 custom_df=custom_df,
#                 invoice_column="tax_invoice_no",
#                 return_missing=True,
#             )

#         except Exception as e:
#             print(
#                 "Warning: Could not calculate budgeted freight: "
#                 f"{type(e).__name__}: {e}"
#             )
#             st.error(
#                 "Could not calculate budgeted freight: "
#                 f"{type(e).__name__}: {e}"
#             )
#             df["budgeted_freight_cost"] = 0.0

#         # ── 7A. Missing-models report (FG / ADVANCE BOOKING / AMSTRADSCH
#         #        sales invoices whose model is not in the sales freight sheet).
#         #        Covers every invoice in the uploaded file, including
#         #        duplicates that are skipped below.
#         if missing_df is not None:
#             try:
#                 create_missing_models_report(
#                     missing_df=missing_df,
#                     source_df=df,
#                     target_sheet_name=target_sheet_name,
#                     freight_sheet_name=sales_freight_db,
#                     invoice_column="tax_invoice_no",
#                     date_column="invoice_doc_date",
#                     state_key="sales_upload_missing_report",
#                     source_label="upload",
#                 )
#             except Exception as e:
#                 st.warning(f"Could not build missing-models report: {e}")

#         # ── 8. Add ID and created date ────────────────────────────
#         df.insert(
#             0,
#             "id",
#             [uuid.uuid4().hex for _ in range(len(df))],
#         )

#         df["created_date"] = date.today().strftime("%Y-%m-%d")

#         # ── 9. Target worksheet setup ─────────────────────────────
#         try:
#             worksheet = spreadsheet.worksheet(target_sheet_name)
#             all_rows = gsheet_call(lambda: worksheet.get_all_values())
#         except gspread.exceptions.WorksheetNotFound:
#             worksheet = spreadsheet.add_worksheet(
#                 title=target_sheet_name,
#                 rows=max(len(df) + 100, 1000),
#                 cols=max(len(df.columns) + 10, 20),
#             )
#             all_rows = []

#         def normalize_header(col):
#             return (
#                 str(col)
#                 .strip()
#                 .lower()
#                 .replace(" ", "_")
#                 .replace(".", "")
#                 .replace("(", "")
#                 .replace(")", "")
#             )

#         if all_rows and any(str(h).strip() for h in all_rows[0]):
#             sheet_headers = [str(h).strip() for h in all_rows[0]]
#         else:
#             sheet_headers = df.columns.tolist()

#         existing_normalized = {
#             normalize_header(header) for header in sheet_headers
#         }

#         for col in df.columns:
#             normalized_col = normalize_header(col)

#             if normalized_col not in existing_normalized:
#                 sheet_headers.append(col)
#                 existing_normalized.add(normalized_col)

#         if worksheet.col_count < len(sheet_headers):
#             worksheet.resize(cols=len(sheet_headers))

#         worksheet.update(
#             range_name="A1",
#             values=[sheet_headers],
#             value_input_option="RAW",
#         )

#         # ── 10. Skip existing invoices ────────────────────────────
#         normalized_headers = [
#             normalize_header(header) for header in sheet_headers
#         ]

#         existing_invoices = set()

#         if "tax_invoice_no" in normalized_headers and len(all_rows) > 1:
#             invoice_idx = normalized_headers.index("tax_invoice_no")

#             for row in all_rows[1:]:
#                 if invoice_idx < len(row):
#                     invoice_no = str(row[invoice_idx]).strip().upper()
#                     if invoice_no:
#                         existing_invoices.add(invoice_no)

#         df_normalized = df.copy()
#         df_normalized.columns = [
#             normalize_header(col) for col in df_normalized.columns
#         ]

#         df_normalized["_invoice_check"] = (
#             df_normalized["tax_invoice_no"]
#             .astype(str)
#             .str.strip()
#             .str.upper()
#         )

#         initial_count = len(df_normalized)

#         df_normalized = df_normalized[
#             ~df_normalized["_invoice_check"].isin(existing_invoices)
#         ].copy()

#         df_normalized.drop(columns=["_invoice_check"], inplace=True)

#         skipped_count = initial_count - len(df_normalized)

#         if df_normalized.empty:
#             msg = (
#                 f"All {skipped_count} record(s) already exist in "
#                 f"'{target_sheet_name}'. No new records added."
#             )
#             show_popup(msg, type="warning")
#             st.warning(msg)
#             return True

#         # ── 11. Align columns and append ──────────────────────────
#         aligned_df = pd.DataFrame(index=df_normalized.index)

#         for header in sheet_headers:
#             normalized_header = normalize_header(header)

#             if normalized_header in df_normalized.columns:
#                 aligned_df[header] = df_normalized[normalized_header]
#             else:
#                 aligned_df[header] = ""

#         aligned_df = aligned_df.astype(object).where(
#             pd.notna(aligned_df), ""
#         )

#         new_rows = aligned_df.values.tolist()

#         worksheet.append_rows(
#             new_rows,
#             value_input_option="RAW",
#         )

#         st.cache_data.clear()

#         uploaded_months = (
#             df_normalized["month"].dropna().unique().tolist()
#             if "month" in df_normalized.columns
#             else []
#         )

#         success_msg = (
#             f"Successfully appended {len(new_rows)} new record(s) "
#             f"for month(s): {', '.join(uploaded_months)}!"
#         )

#         if skipped_count > 0:
#             success_msg += (
#                 f" Skipped {skipped_count} duplicate invoice(s)."
#             )

#         show_popup(success_msg, type="success")
#         st.success(success_msg)

#         return True

#     except Exception as e:
#         show_popup(
#             f"Error processing file upload: {str(e)}",
#             type="error",
#         )
#         print(f"Upload Error: {type(e).__name__}: {e}")
#         return False



# With category and item_category column
import re


def derive_category(invoice_type, customer_name, item_category):
    """Derive billing category from invoice type, customer suffix and item category."""
    inv = str(invoice_type or "").strip().upper()
    cust = str(customer_name or "").strip().lower()
    cat = str(item_category or "").strip().upper()

    # ── SPARE - SALES INVOICE ──
    if "SPARE - SALES INVOICE" in inv:
        if re.search(r"-\s*(spr|spare)$", cust):
            return "Spare Billing"
        if re.search(r"-\s*rep$", cust):
            return "Replacement Billing"
        if re.search(r"-\s*ow$", cust):
            return "Spare-out of warranty"
        return "Spare Billing"

    # ── FG / ADVANCE BOOKING ──
    if "FG - SALES INVOICE" in inv or "ADVANCE BOOKING-SALES INVOICE" in inv:
        if re.search(r"-\s*rep$", cust):
            return "Replacement Billing"
        return "WH To Dealer/Customer"

    # ── WH to WH transfers (based on item_category) ──
    if "SALES INVOICE LTO FG - DIRECT" in inv:
        has_fg = "FG" in cat
        has_spare = "SPARE" in cat
        if has_fg and has_spare:
            return "FG/SPARE-WH To WH"
        if has_spare:
            return "Spare-WH To WH"
        if has_fg:
            return "FG-WH To WH"
        return ""

    # ── Services ──
    if "INVOICE SERVICES" in inv:
        return "Service Billing"

    return ""


def process_and_upload_excel(
    uploaded_file,
    target_sheet_name: str,
    custom_sheet: str,
):
    # Clear the missing-models report from a previous upload.
    st.session_state.pop("sales_upload_missing_report", None)

    try:
        # ── 1. Read Excel file into Pandas DataFrame ──────────────
        df = pd.read_excel(uploaded_file)

        df.columns = [
            str(col)
            .strip()
            .lower()
            .replace(" ", "_")
            .replace(".", "")
            .replace("(", "")
            .replace(")", "")
            for col in df.columns
        ]

        selected_columns = [
            "location_name",
            "invoice_type_desc",
            "invoice_doc_date",
            "tax_invoice_no",
            "customer_name",
            "place_of_supply",
            "fg_qty",
            "selling_fc_value",
            "igst",
            "cgst",
            "sgst",
            "invoiced_value_fc",
            "transporter_name",
            "challan_no",
            "vehicle_no",
            "vehicle_type",
            "approx_distance",
            "eway_bill_no",
        ]

        for col in selected_columns:
            if col not in df.columns:
                if col == "invoice_doc_date":
                    show_popup(
                        "Excel file missing required column: "
                        "'invoice_doc_date'",
                        type="error",
                    )
                    return False
                df[col] = ""

        # ── 2. Remove summary/count rows ─────────────────────────
        first_col = df.columns[0]

        count_mask = (
            df[first_col]
            .astype(str)
            .str.lower()
            .str.contains("count", na=False)
        )
        df = df[~count_mask].copy()

        # ── 3. Parse invoice dates ────────────────────────────────
        parsed_dates = pd.to_datetime(
            df["invoice_doc_date"],
            format="%d/%m/%Y",
            errors="coerce",
        )

        if parsed_dates.isna().all():
            parsed_dates = pd.to_datetime(
                df["invoice_doc_date"],
                dayfirst=True,
                errors="coerce",
            )

        df["_parsed_invoice_date"] = parsed_dates
        df = df[df["_parsed_invoice_date"].notna()].copy()

        if df.empty:
            show_popup(
                "No valid transaction rows found after dropping "
                "count/summary rows and invalid dates.",
                type="error",
            )
            return False

        df = df[selected_columns + ["_parsed_invoice_date"]].copy()

        df["tax_invoice_no"] = (
            df["tax_invoice_no"].astype(str).str.strip()
        )

        df = df[df["tax_invoice_no"].ne("")].copy()

        # ── 4. Group by invoice ──────────────────────────────────
        numeric_cols = [
            "fg_qty",
            "selling_fc_value",
            "igst",
            "cgst",
            "sgst",
            "invoiced_value_fc",
        ]

        string_cols = [
            "location_name",
            "invoice_type_desc",
            "customer_name",
            "place_of_supply",
            "transporter_name",
            "challan_no",
            "vehicle_no",
            "vehicle_type",
            "approx_distance",
            "eway_bill_no",
        ]

        for col in numeric_cols:
            df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0)

        def unique_join(series):
            values = [
                str(value).strip()
                for value in series.dropna().unique()
                if str(value).strip()
            ]
            return ", ".join(values)

        agg_dict = {col: "sum" for col in numeric_cols}
        agg_dict.update({col: unique_join for col in string_cols})
        agg_dict["_parsed_invoice_date"] = "min"

        df = (
            df.groupby("tax_invoice_no", as_index=False)
            .agg(agg_dict)
        )

        parsed_dates = df["_parsed_invoice_date"]

        df["invoice_doc_date"] = parsed_dates.dt.strftime("%d/%m/%Y")
        df["month"] = parsed_dates.dt.strftime("%b-%y")
        df.drop(columns=["_parsed_invoice_date"], inplace=True)

        # ── 5. Connect to Google Sheets ──────────────────────────
        spreadsheet = connect_gsheet()

        # ── 6. Fetch customized data ─────────────────────────────
        # item_category comes from the custom sheet and is written
        # to the target sheet; it is also used to derive `category`.
        df["item_category"] = ""
        custom_df = pd.DataFrame()

        try:
            custom_ws = spreadsheet.worksheet(custom_sheet)

            custom_records = gsheet_call(
                lambda: custom_ws.get_all_records()
            )

            if custom_records:
                custom_df = pd.DataFrame(custom_records)

                custom_df.columns = [
                    str(col).strip().lower().replace(" ", "_")
                    for col in custom_df.columns
                ]

                required_custom_cols = [
                    "commercial_invoice_no",
                    "cust_city_name",
                    "item_code",
                    "fg_qty",
                ]

                missing_custom_cols = [
                    col for col in required_custom_cols
                    if col not in custom_df.columns
                ]

                if missing_custom_cols:
                    raise ValueError(
                        "Missing columns in customized sheet: "
                        + ", ".join(missing_custom_cols)
                    )

                def normalize_invoice(value):
                    if pd.isna(value):
                        return ""
                    return (
                        str(value)
                        .strip()
                        .upper()
                        .replace(" ", "")
                    )

                custom_df["commercial_invoice_no"] = (
                    custom_df["commercial_invoice_no"]
                    .apply(normalize_invoice)
                )

                df["tax_invoice_lookup"] = (
                    df["tax_invoice_no"].apply(normalize_invoice)
                )

                # Aggregate multiple customized rows for an invoice
                # instead of dropping every row except the first.
                def join_invoice_values(series):
                    values = []
                    for value in series:
                        if pd.isna(value) or not str(value).strip():
                            continue
                        value = str(value).strip()
                        if value not in values:
                            values.append(value)
                    return ", ".join(values)

                custom_agg = {
                    "cust_city_name": join_invoice_values,
                    "item_code": join_invoice_values,
                    "fg_qty": join_invoice_values,
                }

                if "group_name" in custom_df.columns:
                    custom_agg["group_name"] = join_invoice_values

                if "item_category" in custom_df.columns:
                    custom_agg["item_category"] = join_invoice_values

                custom_by_invoice = (
                    custom_df.groupby(
                        "commercial_invoice_no",
                        as_index=False,
                    )
                    .agg(custom_agg)
                    .set_index("commercial_invoice_no")
                )

                df["cust_city_name"] = (
                    df["tax_invoice_lookup"]
                    .map(custom_by_invoice["cust_city_name"])
                    .fillna("")
                )

                df["item_code"] = (
                    df["tax_invoice_lookup"]
                    .map(custom_by_invoice["item_code"])
                    .fillna("")
                )

                df["fg_qty_custom"] = (
                    df["tax_invoice_lookup"]
                    .map(custom_by_invoice["fg_qty"])
                    .fillna("")
                )

                if "item_category" in custom_by_invoice.columns:
                    df["item_category"] = (
                        df["tax_invoice_lookup"]
                        .map(custom_by_invoice["item_category"])
                        .fillna("")
                    )

                df.drop(columns=["tax_invoice_lookup"], inplace=True)

            else:
                df["cust_city_name"] = ""
                df["item_code"] = ""
                df["fg_qty_custom"] = ""

        except Exception as e:
            print(
                f"Warning: Could not fetch customized data "
                f"from '{custom_sheet}': "
                f"{type(e).__name__}: {e}"
            )

            df["cust_city_name"] = ""
            df["item_code"] = ""
            df["fg_qty_custom"] = ""

        # ── 6A. Derive category ──────────────────────────────────
        df["category"] = df.apply(
            lambda r: derive_category(
                r["invoice_type_desc"],
                r["customer_name"],
                r["item_category"],
            ),
            axis=1,
        )

        # ── 7. Calculate budgeted freight ────────────────────────
        # This runs after item_code and fg_qty_custom are populated.
        missing_df = None
        try:
            df, missing_df = calculate_budgeted_freight(
                df=df,
                spreadsheet=spreadsheet,
                freight_sheet_name=sales_freight_db,
                custom_df=custom_df,
                invoice_column="tax_invoice_no",
                return_missing=True,
            )

        except Exception as e:
            print(
                "Warning: Could not calculate budgeted freight: "
                f"{type(e).__name__}: {e}"
            )
            st.error(
                "Could not calculate budgeted freight: "
                f"{type(e).__name__}: {e}"
            )
            df["budgeted_freight_cost"] = 0.0

        # ── 7A. Missing-models report (FG / ADVANCE BOOKING / AMSTRADSCH
        #        sales invoices whose model is not in the sales freight sheet).
        #        Covers every invoice in the uploaded file, including
        #        duplicates that are skipped below.
        if missing_df is not None:
            try:
                create_missing_models_report(
                    missing_df=missing_df,
                    source_df=df,
                    target_sheet_name=target_sheet_name,
                    freight_sheet_name=sales_freight_db,
                    invoice_column="tax_invoice_no",
                    date_column="invoice_doc_date",
                    state_key="sales_upload_missing_report",
                    source_label="upload",
                )
            except Exception as e:
                st.warning(f"Could not build missing-models report: {e}")

        # ── 8. Add ID and created date ────────────────────────────
        df.insert(
            0,
            "id",
            [uuid.uuid4().hex for _ in range(len(df))],
        )

        df["created_date"] = date.today().strftime("%Y-%m-%d")

        # ── 9. Target worksheet setup ─────────────────────────────
        try:
            worksheet = spreadsheet.worksheet(target_sheet_name)
            all_rows = gsheet_call(lambda: worksheet.get_all_values())
        except gspread.exceptions.WorksheetNotFound:
            worksheet = spreadsheet.add_worksheet(
                title=target_sheet_name,
                rows=max(len(df) + 100, 1000),
                cols=max(len(df.columns) + 10, 20),
            )
            all_rows = []

        def normalize_header(col):
            return (
                str(col)
                .strip()
                .lower()
                .replace(" ", "_")
                .replace(".", "")
                .replace("(", "")
                .replace(")", "")
            )

        if all_rows and any(str(h).strip() for h in all_rows[0]):
            sheet_headers = [str(h).strip() for h in all_rows[0]]
        else:
            sheet_headers = df.columns.tolist()

        existing_normalized = {
            normalize_header(header) for header in sheet_headers
        }

        for col in df.columns:
            normalized_col = normalize_header(col)

            if normalized_col not in existing_normalized:
                sheet_headers.append(col)
                existing_normalized.add(normalized_col)

        if worksheet.col_count < len(sheet_headers):
            worksheet.resize(cols=len(sheet_headers))

        worksheet.update(
            range_name="A1",
            values=[sheet_headers],
            value_input_option="RAW",
        )

        # ── 10. Skip existing invoices ────────────────────────────
        normalized_headers = [
            normalize_header(header) for header in sheet_headers
        ]

        existing_invoices = set()

        if "tax_invoice_no" in normalized_headers and len(all_rows) > 1:
            invoice_idx = normalized_headers.index("tax_invoice_no")

            for row in all_rows[1:]:
                if invoice_idx < len(row):
                    invoice_no = str(row[invoice_idx]).strip().upper()
                    if invoice_no:
                        existing_invoices.add(invoice_no)

        df_normalized = df.copy()
        df_normalized.columns = [
            normalize_header(col) for col in df_normalized.columns
        ]

        df_normalized["_invoice_check"] = (
            df_normalized["tax_invoice_no"]
            .astype(str)
            .str.strip()
            .str.upper()
        )

        initial_count = len(df_normalized)

        df_normalized = df_normalized[
            ~df_normalized["_invoice_check"].isin(existing_invoices)
        ].copy()

        df_normalized.drop(columns=["_invoice_check"], inplace=True)

        skipped_count = initial_count - len(df_normalized)

        if df_normalized.empty:
            msg = (
                f"All {skipped_count} record(s) already exist in "
                f"'{target_sheet_name}'. No new records added."
            )
            show_popup(msg, type="warning")
            st.warning(msg)
            return True

        # ── 11. Align columns and append ──────────────────────────
        aligned_df = pd.DataFrame(index=df_normalized.index)

        for header in sheet_headers:
            normalized_header = normalize_header(header)

            if normalized_header in df_normalized.columns:
                aligned_df[header] = df_normalized[normalized_header]
            else:
                aligned_df[header] = ""

        aligned_df = aligned_df.astype(object).where(
            pd.notna(aligned_df), ""
        )

        new_rows = aligned_df.values.tolist()

        worksheet.append_rows(
            new_rows,
            value_input_option="RAW",
        )

        st.cache_data.clear()

        uploaded_months = (
            df_normalized["month"].dropna().unique().tolist()
            if "month" in df_normalized.columns
            else []
        )

        success_msg = (
            f"Successfully appended {len(new_rows)} new record(s) "
            f"for month(s): {', '.join(uploaded_months)}!"
        )

        if skipped_count > 0:
            success_msg += (
                f" Skipped {skipped_count} duplicate invoices."
                if skipped_count > 1
                else " Skipped 1 duplicate invoice."
            )

        show_popup(success_msg, type="success")
        st.success(success_msg)

        return True

    except Exception as e:
        show_popup(
            f"Error processing file upload: {str(e)}",
            type="error",
        )
        print(f"Upload Error: {type(e).__name__}: {e}")
        return False

def map_item_category(value):
    """RM / WIP -> SPARES, TRADING -> REP. Everything else is left as is."""
    if pd.isna(value):
        return value
    text = str(value).strip().upper()
    # RM / WIP as standalone tokens, so "FORM" or "PLATFORM" don't match
    if re.search(r"(?<![A-Z0-9])(RM|WIP|EXPENSE|CONSUMABLE)(?![A-Z0-9])", text):
        return "SPARES"
    if "TRADING" in text:
        return "REP"
    return str(value).strip()


def join_categories(series):
    """Unique categories joined by '/', also de-duplicating already-joined values."""
    seen = []
    for v in series.dropna().astype(str):
        for part in v.split("/"):
            part = part.strip()
            if part and part not in seen:
                seen.append(part)
    return "/".join(seen)


def upload_customised_report(uploaded_customised_file, target_sheet_name):
    try:
        custom_data = pd.read_excel(uploaded_customised_file)

        # Clean column names
        custom_data.columns = (
            custom_data.columns.str.lower()
            .str.strip()
            .str.replace(" ", "_")
            .str.replace(".", "", regex=False)
        )

        # Exclude summary / count rows
        first_col = custom_data.columns[0]
        count_mask = custom_data[first_col].astype(str).str.lower().str.contains(
            "count", na=False
        )
        custom_data = custom_data[~count_mask].copy()

        # Validate required columns
        required_cols = [
            "commercial_invoice_no",
            "item_code",
            "invoice_type_desc",
            "fg_qty",
            "item_category",
        ]

        missing_cols = [
            col for col in required_cols
            if col not in custom_data.columns
        ]

        if missing_cols:
            raise ValueError(
                f"Missing required columns: {', '.join(missing_cols)}"
            )

        # Normalize invoice type
        custom_data["invoice_type_desc"] = (
            custom_data["invoice_type_desc"]
            .astype(str)
            .str.strip()
            .str.upper()
        )

        # Convert quantity to numeric
        custom_data["fg_qty"] = pd.to_numeric(
            custom_data["fg_qty"], errors="coerce"
        ).fillna(0)

        # Map item category: RM/WIP -> SPARES, TRADING -> REP
        custom_data["item_category"] = custom_data["item_category"].apply(
            map_item_category
        )

        # Calculate quantity ONLY for FG - SALES INVOICE rows.
        # All other invoice types remain in the dataset.
        custom_data["fg_qty_calculated"] = custom_data["fg_qty"].where(
            custom_data["invoice_type_desc"].isin([
                "FG - SALES INVOICE",
                "ADVANCE BOOKING-SALES INVOICE",
                "AMSTRADSCH - SALES INVOICE",
            ]),
            0,
        )
        # Group each invoice + model.
        # This retains models appearing only in SRT or other invoice types.
        modelwise_df = (
            custom_data.groupby(
                ["commercial_invoice_no", "item_code"],
                as_index=False,
                sort=False,
                dropna=False,
            )
            .agg(
                customer_name=(
                    "customer_name", "first"
                ) if "customer_name" in custom_data.columns else (
                    "commercial_invoice_no", "first"
                ),
                group_name=(
                    "group_name", "first"
                ) if "group_name" in custom_data.columns else (
                    "commercial_invoice_no", "first"
                ),
                cust_city_name=(
                    "cust_city_name", "first"
                ) if "cust_city_name" in custom_data.columns else (
                    "commercial_invoice_no", "first"
                ),
                fg_qty=("fg_qty_calculated", "sum"),
                item_category = ("item_category",join_categories)
            )
        )

        # Join unique values
        def join_unique(series):
            values = series.dropna().astype(str).str.strip()
            values = values[values != ""]
            return ", ".join(values.drop_duplicates())

        # Combine models and corresponding FG quantities invoice-wise
        grouped_df = (
            modelwise_df.groupby(
                "commercial_invoice_no",
                as_index=False,
                sort=False,
                dropna=False,
            )
            .agg(
                customer_name=("customer_name", "first"),
                group_name=("group_name", join_unique),
                cust_city_name=("cust_city_name", "first"),
                item_code=("item_code", join_unique),
                fg_qty=(
                    "fg_qty",
                    lambda s: ", ".join(
                        str(int(v)) if float(v).is_integer() else str(v)
                        for v in s
                    ),
                ),
                item_category = ("item_category", join_categories)
            )
        )

        # Arrange output columns
        output_cols = [
            "customer_name",
            "commercial_invoice_no",
            "item_code",
            "group_name",
            "cust_city_name",
            "fg_qty",
            "item_category",
        ]

        grouped_df = grouped_df[
            [col for col in output_cols if col in grouped_df.columns]
        ]

        # Upload to Google Sheets
        spreadsheet = connect_gsheet()

        if grouped_df.empty:
            show_popup("No records found to upload.", type="warning")
            return False

        prepared_df = grouped_df.fillna("")
        data_to_write = (
            [prepared_df.columns.tolist()]
            + prepared_df.astype(str).values.tolist()
        )

        try:
            worksheet = spreadsheet.worksheet(target_sheet_name)
        except Exception:
            worksheet = spreadsheet.add_worksheet(
                title=target_sheet_name,
                rows=max(len(data_to_write) + 10, 100),
                cols=max(len(data_to_write[0]), 10),
            )

        worksheet.clear()
        worksheet.update(
            range_name="A1",
            values=data_to_write,
            value_input_option="RAW",
        )

        st.cache_data.clear()

        show_popup(
            f"Successfully uploaded {len(grouped_df)} invoices "
            f"to '{target_sheet_name}'!",
            type="success",
        )

        return True

    except Exception as e:
        import traceback
        traceback.print_exc()

        show_popup(
            f"Error in upload_customised_report function: {e}",
            type="error",
        )
        return False

# WITH ADDING CATEGORY COLUMN
import numpy as np


def derive_purchase_category(item_category, purchaseorsrt):
    """
    purchase / srt  +  FINISHED_GOODS / other categories  ->
    purchase-FG, purchase-SPARES, purchase-FG/SPARES,
    srt-FG, srt-SPARES, srt-FG/SPARES
    """
    source = str(purchaseorsrt or "").strip().lower()
    if source not in ("purchase", "srt"):
        return ""

    categories = [
        re.sub(r"[\s-]+", "_", part.strip().casefold())
        for part in str(item_category or "").split(",")
        if part.strip() and part.strip().casefold() != "nan"
    ]

    if not categories:
        return ""

    has_fg = any(c == "finished_goods" for c in categories)
    has_other = any(c != "finished_goods" for c in categories)

    if has_fg and has_other:
        suffix = "FG/SPARES"
    elif has_fg:
        suffix = "FG"
    else:
        suffix = "SPARES"

    return f"{source}-{suffix}"


def upload_inward_data_excel(uploaded_file, target_sheet_name: str):
    # Clear the missing-models report from a previous upload.
    st.session_state.pop("purchase_upload_missing_report", None)

    try:
        # ── 1. Read Excel file ──────────────────────────────────────────
        df = pd.read_excel(uploaded_file)

        # Standardize column names
        df.columns = [
            str(col)
            .strip()
            .lower()
            .replace(" ", "_")
            .replace(".", "")
            .replace("(", "")
            .replace(")", "")
            for col in df.columns
        ]

        selected_columns = [
            "location_name",
            "grn_no",
            "grn_document_no",
            "grn_document_date",
            "item_code",
            "item_category",
            "supplier_name",
            "challan_no",
            "challan_date",
            "grn_qty",
            "group_display_name",
            "basic",
            "cgst_input_9%",
            "igst_input_18%",
            "sgst_input_9%",
            "total",
            "transporter_name",
            "vehicle_no",
            "vehicle_type",
            "approx_distance",
        ]

        # Ensure all selected columns exist
        for col in selected_columns:
            if col not in df.columns:
                df[col] = ""

        # ── 2. Remove summary/count rows ───────────────────────────────
        first_col = df.columns[0]
        count_mask = (
            df[first_col]
            .astype(str)
            .str.lower()
            .str.contains("count", na=False)
        )
        df = df[~count_mask].copy()

        # Parse GRN document dates
        parsed_dates = pd.to_datetime(
            df["grn_document_date"],
            format="%d/%m/%Y",
            errors="coerce",
        )

        if parsed_dates.isna().all():
            parsed_dates = pd.to_datetime(
                df["grn_document_date"], errors="coerce"
            )

        df = df[parsed_dates.notna()].copy()

        if df.empty:
            show_popup(
                "No valid transaction rows found after dropping "
                "count/summary rows.",
                type="error",
            )
            return False

        df = df[selected_columns].copy()

        # ── 3. Clean GRN document numbers ───────────────────────────────
        def clean_doc_no(val):
            val_str = str(val).strip()
            if val_str.endswith(".0"):
                val_str = val_str[:-2]
            return val_str

        df["grn_document_no"] = (
            df["grn_document_no"].apply(clean_doc_no)
        )

        # ── 4. Convert numeric columns ─────────────────────────────────
        numeric_cols = [
            "grn_qty",
            "basic",
            "cgst_input_9%",
            "igst_input_18%",
            "sgst_input_9%",
            "total",
        ]

        for col in numeric_cols:
            df[col] = pd.to_numeric(
                df[col], errors="coerce"
            ).fillna(0)

        # Normalize item and category fields
        for col in [
            "item_code",
            "item_category",
            "group_display_name",
        ]:
            df[col] = (
                df[col]
                .fillna("")
                .astype(str)
                .str.strip()
            )

        # ── 5. Item-wise quantities for ALL item codes ─────────────────────

        # Normalize category values: Finished Goods / finished_goods
        category_normalized = (
            df["item_category"]
            .str.casefold()
            .str.replace(r"[\s-]+", "_", regex=True)
        )

        finished_goods_mask = (
            category_normalized == "finished_goods"
        )

        # Keep all valid item codes from every category.
        # Quantity is actual grn_qty for Finished Goods and 0 otherwise.
        itemwise_df = df.loc[
            df["item_code"].ne("")
            & df["item_code"].str.casefold().ne("nan"),
            ["grn_document_no", "item_code", "grn_qty"],
        ].copy()

        # Set quantity to zero for non-Finished Goods rows.
        itemwise_df["fg_qty_custom"] = (
            itemwise_df["grn_qty"].where(
                finished_goods_mask.loc[itemwise_df.index],
                0,
            )
        )

        # Combine duplicate item codes within each GRN.
        # Finished Goods quantities are summed; other categories contribute 0.
        itemwise_df = (
            itemwise_df
            .groupby(
                ["grn_document_no", "item_code"],
                as_index=False,
                sort=False,
            )["fg_qty_custom"]
            .sum()
        )

        # Format quantities without unnecessary decimal places.
        def format_qty(value):
            value = float(value)
            return (
                str(int(value))
                if value.is_integer()
                else str(value)
            )

        # Build aligned item codes and item-wise quantities.
        itemwise_summary = (
            itemwise_df
            .groupby(
                "grn_document_no",
                as_index=False,
                sort=False,
            )
            .agg(
                item_code=(
                    "item_code",
                    lambda s: ", ".join(s.astype(str)),
                ),
                fg_qty_custom=(
                    "fg_qty_custom",
                    lambda s: ", ".join(s.map(format_qty)),
                ),
            )
        )

        # ── 6. Aggregate the main data by GRN document ──────────────────
        string_cols = [
            "location_name",
            "grn_no",
            "grn_document_no",
            "grn_document_date",
            "item_category",
            "supplier_name",
            "challan_no",
            "challan_date",
            "group_display_name",
            "transporter_name",
            "vehicle_no",
            "vehicle_type",
            "approx_distance",
        ]

        def unique_join(series):
            unique_vals = [
                str(v).strip()
                for v in series.dropna().unique()
                if str(v).strip() != ""
            ]
            return ", ".join(unique_vals)

        agg_dict = {
            col: "sum" for col in numeric_cols
        }
        agg_dict.update({
            col: unique_join
            for col in string_cols
            if col != "grn_document_no"
        })

        df = (
            df.groupby(
                "grn_document_no",
                as_index=False,
                sort=False,
            )
            .agg(agg_dict)
        )

        # Merge Finished Goods item-wise details
        df = df.merge(
            itemwise_summary,
            on="grn_document_no",
            how="left",
        )

        # Blank item details where the GRN has no Finished Goods items
        df["item_code"] = df["item_code"].fillna("")
        df["fg_qty_custom"] = (
            df["fg_qty_custom"].fillna("")
        )

        # Use the first date if multiple dates were joined
        df["grn_document_date"] = (
            df["grn_document_date"]
            .apply(
                lambda x: str(x).split(",")[0].strip()
                if x else ""
            )
        )

        # Derive purchase/SRT category
        prefix_series = (
            df["grn_no"]
            .astype(str)
            .str.split("-")
            .str[0]
            .str.strip()
        )

        category_map = {
            "0500": "purchase",
            "0501": "srt",
        }

        df["purchaseorsrt"] = (
            prefix_series.map(category_map).fillna("")
        )

        # Parse dates after aggregation
        parsed_dates = pd.to_datetime(
            df["grn_document_date"],
            format="%d/%m/%Y",
            errors="coerce",
        )

        if parsed_dates.isna().all():
            parsed_dates = pd.to_datetime(
                df["grn_document_date"],
                errors="coerce",
            )

        # ── 7. Connect to Google Sheets ────────────────────────────────
        spreadsheet = connect_gsheet()

        df.insert(
            0,
            "id",
            [uuid.uuid4().hex for _ in range(len(df))],
        )

        df["month"] = parsed_dates.dt.strftime("%b-%y")
        df["created_date"] = date.today().strftime("%Y-%m-%d")
        df["grn_document_date"] = parsed_dates.dt.strftime(
            "%d/%m/%Y"
        )

        # ── 7A. Calculate budgeted freight cost ────────────────────────
        df, missing_df = calculate_budgeted_freight(
            df=df,
            spreadsheet=spreadsheet,
            invoice_column="grn_document_no",
            custom_df=None,  # Change if your mapping sheet is different
            freight_sheet_name=purchase_freight_db,
            return_missing=True,
        )

        # ── 7B. Missing-models report (FINISHED_GOODS items whose model
        #        is not in the purchase freight sheet). Covers every GRN
        #        in the uploaded file, including duplicates skipped below.
        try:
            create_missing_models_report(
                missing_df=missing_df,
                source_df=df,
                target_sheet_name=target_sheet_name,
                freight_sheet_name=purchase_freight_db,
                invoice_column="grn_document_no",
                date_column="grn_document_date",
                state_key="purchase_upload_missing_report",
                source_label="upload",
            )
        except Exception as e:
            st.warning(f"Could not build missing-models report: {e}")

        # ── 7C. Derive category (purchase-FG / purchase-SPARES /
        #        purchase-FG/SPARES / srt-FG / srt-SPARES / srt-FG/SPARES)
        df["category"] = df.apply(
            lambda r: derive_purchase_category(
                r["item_category"],
                r["purchaseorsrt"],
            ),
            axis=1,
        )

        # ── 8. Target worksheet and duplicate checking ─────────────────
        try:
            worksheet = spreadsheet.worksheet(
                target_sheet_name
            )
            all_rows = gsheet_call(
                lambda: worksheet.get_all_values()
            )
        except gspread.exceptions.WorksheetNotFound:
            worksheet = spreadsheet.add_worksheet(
                title=target_sheet_name,
                rows=1000,
                cols=len(df.columns) + 2,
            )
            all_rows = []

        existing_invoices = set()

        if len(all_rows) > 1:
            headers_lower = [
                str(h).strip().lower()
                for h in all_rows[0]
            ]

            if "grn_document_no" in headers_lower:
                grn_col_idx = headers_lower.index(
                    "grn_document_no"
                )

                for row in all_rows[1:]:
                    if len(row) > grn_col_idx:
                        raw_val = str(
                            row[grn_col_idx]
                        ).strip()

                        if raw_val:
                            existing_invoices.add(
                                clean_doc_no(raw_val)
                            )

        initial_count = len(df)

        df = df[
            ~df["grn_document_no"]
            .apply(clean_doc_no)
            .isin(existing_invoices)
        ].copy()

        skipped_count = initial_count - len(df)

        if df.empty:
            msg = (
                f"All {skipped_count} record(s) in this file "
                f"already exist in '{target_sheet_name}'. "
                "No new records added."
            )
            show_popup(msg, type="warning")
            st.warning(msg)
            return True

        # ── 9. Prepare and write rows ─────────────────────────────────
        df = df.replace({np.nan: None})
        df = df.where(df.notnull(), "")

        has_existing_header = (
            len(all_rows) > 0
            and any(str(h).strip() for h in all_rows[0])
        )

        if has_existing_header:
            # Keep the sheet's own column order and add any new
            # columns (e.g. "category") to the end of its header row.
            sheet_headers = [str(h).strip() for h in all_rows[0]]
            existing_lower = {h.lower() for h in sheet_headers}

            for col in df.columns:
                if col.lower() not in existing_lower:
                    sheet_headers.append(col)
                    existing_lower.add(col.lower())

            if worksheet.col_count < len(sheet_headers):
                worksheet.resize(cols=len(sheet_headers))

            worksheet.update(
                range_name="A1",
                values=[sheet_headers],
                value_input_option="RAW",
            )

            df_cols_lower = {c.lower(): c for c in df.columns}

            new_rows = []
            for _, row in df.iterrows():
                new_rows.append([
                    row[df_cols_lower[h.lower()]]
                    if h.lower() in df_cols_lower
                    else ""
                    for h in sheet_headers
                ])

            worksheet.append_rows(
                new_rows,
                value_input_option="RAW",
            )
        else:
            new_rows = df.values.tolist()
            headers = df.columns.tolist()
            worksheet.clear()
            worksheet.update(
                [headers] + new_rows,
                value_input_option="RAW",
            )

        st.cache_data.clear()

        uploaded_months = (
            df["month"].dropna().unique().tolist()
        )

        success_msg = (
            f"Successfully appended {len(df)} new record(s) "
            f"for month(s): {', '.join(uploaded_months)}!"
        )

        if skipped_count > 0:
            success_msg += (
                f" (Skipped {skipped_count} existing "
                "duplicate invoice(s))."
            )

        show_popup(success_msg, type="success")
        st.success(success_msg)
        return True

    except Exception as e:
        show_popup(
            f"Error processing file upload: {str(e)}",
            type="error",
        )
        print(f"Upload Error: {e}")
        return False

    
# # WITHOUT ADDING CATEGORY COLUMN
# def upload_inward_data_excel(uploaded_file, target_sheet_name: str):
#     # Clear the missing-models report from a previous upload.
#     st.session_state.pop("purchase_upload_missing_report", None)

#     try:
#         # ── 1. Read Excel file ──────────────────────────────────────────
#         df = pd.read_excel(uploaded_file)

#         # Standardize column names
#         df.columns = [
#             str(col)
#             .strip()
#             .lower()
#             .replace(" ", "_")
#             .replace(".", "")
#             .replace("(", "")
#             .replace(")", "")
#             for col in df.columns
#         ]

#         selected_columns = [
#             "location_name",
#             "grn_no",
#             "grn_document_no",
#             "grn_document_date",
#             "item_code",
#             "item_category",
#             "supplier_name",
#             "challan_no",
#             "challan_date",
#             "grn_qty",
#             "group_display_name",
#             "basic",
#             "cgst_input_9%",
#             "igst_input_18%",
#             "sgst_input_9%",
#             "total",
#             "transporter_name",
#             "vehicle_no",
#             "vehicle_type",
#             "approx_distance",
#         ]

#         # Ensure all selected columns exist
#         for col in selected_columns:
#             if col not in df.columns:
#                 df[col] = ""

#         # ── 2. Remove summary/count rows ───────────────────────────────
#         first_col = df.columns[0]
#         count_mask = (
#             df[first_col]
#             .astype(str)
#             .str.lower()
#             .str.contains("count", na=False)
#         )
#         df = df[~count_mask].copy()

#         # Parse GRN document dates
#         parsed_dates = pd.to_datetime(
#             df["grn_document_date"],
#             format="%d/%m/%Y",
#             errors="coerce",
#         )

#         if parsed_dates.isna().all():
#             parsed_dates = pd.to_datetime(
#                 df["grn_document_date"], errors="coerce"
#             )

#         df = df[parsed_dates.notna()].copy()

#         if df.empty:
#             show_popup(
#                 "No valid transaction rows found after dropping "
#                 "count/summary rows.",
#                 type="error",
#             )
#             return False

#         df = df[selected_columns].copy()

#         # ── 3. Clean GRN document numbers ───────────────────────────────
#         def clean_doc_no(val):
#             val_str = str(val).strip()
#             if val_str.endswith(".0"):
#                 val_str = val_str[:-2]
#             return val_str

#         df["grn_document_no"] = (
#             df["grn_document_no"].apply(clean_doc_no)
#         )

#         # ── 4. Convert numeric columns ─────────────────────────────────
#         numeric_cols = [
#             "grn_qty",
#             "basic",
#             "cgst_input_9%",
#             "igst_input_18%",
#             "sgst_input_9%",
#             "total",
#         ]

#         for col in numeric_cols:
#             df[col] = pd.to_numeric(
#                 df[col], errors="coerce"
#             ).fillna(0)

#         # Normalize item and category fields
#         for col in [
#             "item_code",
#             "item_category",
#             "group_display_name",
#         ]:
#             df[col] = (
#                 df[col]
#                 .fillna("")
#                 .astype(str)
#                 .str.strip()
#             )

#         # ── 5. Item-wise quantities for ALL item codes ─────────────────────

#         # Normalize category values: Finished Goods / finished_goods
#         category_normalized = (
#             df["item_category"]
#             .str.casefold()
#             .str.replace(r"[\s-]+", "_", regex=True)
#         )

#         finished_goods_mask = (
#             category_normalized == "finished_goods"
#         )

#         # Keep all valid item codes from every category.
#         # Quantity is actual grn_qty for Finished Goods and 0 otherwise.
#         itemwise_df = df.loc[
#             df["item_code"].ne("")
#             & df["item_code"].str.casefold().ne("nan"),
#             ["grn_document_no", "item_code", "grn_qty"],
#         ].copy()

#         # Set quantity to zero for non-Finished Goods rows.
#         itemwise_df["fg_qty_custom"] = (
#             itemwise_df["grn_qty"].where(
#                 finished_goods_mask.loc[itemwise_df.index],
#                 0,
#             )
#         )

#         # Combine duplicate item codes within each GRN.
#         # Finished Goods quantities are summed; other categories contribute 0.
#         itemwise_df = (
#             itemwise_df
#             .groupby(
#                 ["grn_document_no", "item_code"],
#                 as_index=False,
#                 sort=False,
#             )["fg_qty_custom"]
#             .sum()
#         )

#         # Format quantities without unnecessary decimal places.
#         def format_qty(value):
#             value = float(value)
#             return (
#                 str(int(value))
#                 if value.is_integer()
#                 else str(value)
#             )

#         # Build aligned item codes and item-wise quantities.
#         itemwise_summary = (
#             itemwise_df
#             .groupby(
#                 "grn_document_no",
#                 as_index=False,
#                 sort=False,
#             )
#             .agg(
#                 item_code=(
#                     "item_code",
#                     lambda s: ", ".join(s.astype(str)),
#                 ),
#                 fg_qty_custom=(
#                     "fg_qty_custom",
#                     lambda s: ", ".join(s.map(format_qty)),
#                 ),
#             )
#         )

#         # ── 6. Aggregate the main data by GRN document ──────────────────
#         string_cols = [
#             "location_name",
#             "grn_no",
#             "grn_document_no",
#             "grn_document_date",
#             "item_category",
#             "supplier_name",
#             "challan_no",
#             "challan_date",
#             "group_display_name",
#             "transporter_name",
#             "vehicle_no",
#             "vehicle_type",
#             "approx_distance",
#         ]

#         def unique_join(series):
#             unique_vals = [
#                 str(v).strip()
#                 for v in series.dropna().unique()
#                 if str(v).strip() != ""
#             ]
#             return ", ".join(unique_vals)

#         agg_dict = {
#             col: "sum" for col in numeric_cols
#         }
#         agg_dict.update({
#             col: unique_join
#             for col in string_cols
#             if col != "grn_document_no"
#         })

#         df = (
#             df.groupby(
#                 "grn_document_no",
#                 as_index=False,
#                 sort=False,
#             )
#             .agg(agg_dict)
#         )

#         # Merge Finished Goods item-wise details
#         df = df.merge(
#             itemwise_summary,
#             on="grn_document_no",
#             how="left",
#         )

#         # Blank item details where the GRN has no Finished Goods items
#         df["item_code"] = df["item_code"].fillna("")
#         df["fg_qty_custom"] = (
#             df["fg_qty_custom"].fillna("")
#         )

#         # Use the first date if multiple dates were joined
#         df["grn_document_date"] = (
#             df["grn_document_date"]
#             .apply(
#                 lambda x: str(x).split(",")[0].strip()
#                 if x else ""
#             )
#         )

#         # Derive purchase/SRT category
#         prefix_series = (
#             df["grn_no"]
#             .astype(str)
#             .str.split("-")
#             .str[0]
#             .str.strip()
#         )

#         category_map = {
#             "0500": "purchase",
#             "0501": "srt",
#         }

#         df["purchaseorsrt"] = (
#             prefix_series.map(category_map).fillna("")
#         )

#         # Parse dates after aggregation
#         parsed_dates = pd.to_datetime(
#             df["grn_document_date"],
#             format="%d/%m/%Y",
#             errors="coerce",
#         )

#         if parsed_dates.isna().all():
#             parsed_dates = pd.to_datetime(
#                 df["grn_document_date"],
#                 errors="coerce",
#             )

#         # ── 7. Connect to Google Sheets ────────────────────────────────
#         spreadsheet = connect_gsheet()

#         df.insert(
#             0,
#             "id",
#             [uuid.uuid4().hex for _ in range(len(df))],
#         )

#         df["month"] = parsed_dates.dt.strftime("%b-%y")
#         df["created_date"] = date.today().strftime("%Y-%m-%d")
#         df["grn_document_date"] = parsed_dates.dt.strftime(
#             "%d/%m/%Y"
#         )


#         # ── 7A. Calculate budgeted freight cost ────────────────────────
#         df, missing_df = calculate_budgeted_freight(
#             df=df,
#             spreadsheet=spreadsheet,
#             invoice_column="grn_document_no",
#             custom_df=None,  # Change if your mapping sheet is different
#             freight_sheet_name=purchase_freight_db,
#             return_missing=True,
#         )

#         # ── 7B. Missing-models report (FINISHED_GOODS items whose model
#         #        is not in the purchase freight sheet). Covers every GRN
#         #        in the uploaded file, including duplicates skipped below.
#         try:
#             create_missing_models_report(
#                 missing_df=missing_df,
#                 source_df=df,
#                 target_sheet_name=target_sheet_name,
#                 freight_sheet_name=purchase_freight_db,
#                 invoice_column="grn_document_no",
#                 date_column="grn_document_date",
#                 state_key="purchase_upload_missing_report",
#                 source_label="upload",
#             )
#         except Exception as e:
#             st.warning(f"Could not build missing-models report: {e}")



#         # ── 8. Target worksheet and duplicate checking ─────────────────
#         try:
#             worksheet = spreadsheet.worksheet(
#                 target_sheet_name
#             )
#             all_rows = gsheet_call(
#                 lambda: worksheet.get_all_values()
#             )
#         except gspread.exceptions.WorksheetNotFound:
#             worksheet = spreadsheet.add_worksheet(
#                 title=target_sheet_name,
#                 rows=1000,
#                 cols=len(df.columns) + 2,
#             )
#             all_rows = []

#         existing_invoices = set()

#         if len(all_rows) > 1:
#             headers_lower = [
#                 str(h).strip().lower()
#                 for h in all_rows[0]
#             ]

#             if "grn_document_no" in headers_lower:
#                 grn_col_idx = headers_lower.index(
#                     "grn_document_no"
#                 )

#                 for row in all_rows[1:]:
#                     if len(row) > grn_col_idx:
#                         raw_val = str(
#                             row[grn_col_idx]
#                         ).strip()

#                         if raw_val:
#                             existing_invoices.add(
#                                 clean_doc_no(raw_val)
#                             )

#         initial_count = len(df)

#         df = df[
#             ~df["grn_document_no"]
#             .apply(clean_doc_no)
#             .isin(existing_invoices)
#         ].copy()

#         skipped_count = initial_count - len(df)

#         if df.empty:
#             msg = (
#                 f"All {skipped_count} record(s) in this file "
#                 f"already exist in '{target_sheet_name}'. "
#                 "No new records added."
#             )
#             show_popup(msg, type="warning")
#             st.warning(msg)
#             return True

#         # ── 9. Prepare and write rows ─────────────────────────────────
#         df = df.replace({np.nan: None})
#         new_rows = df.where(df.notnull(), "").values.tolist()

#         if len(all_rows) > 0:
#             worksheet.append_rows(
#                 new_rows,
#                 value_input_option="RAW",
#             )
#         else:
#             headers = df.columns.tolist()
#             worksheet.clear()
#             worksheet.update(
#                 [headers] + new_rows,
#                 value_input_option="RAW",
#             )

#         st.cache_data.clear()

#         uploaded_months = (
#             df["month"].dropna().unique().tolist()
#         )

#         success_msg = (
#             f"Successfully appended {len(df)} new record(s) "
#             f"for month(s): {', '.join(uploaded_months)}!"
#         )

#         if skipped_count > 0:
#             success_msg += (
#                 f" (Skipped {skipped_count} existing "
#                 "duplicate invoice(s))."
#             )

#         show_popup(success_msg, type="success")
#         st.success(success_msg)
#         return True

#     except Exception as e:
#         show_popup(
#             f"Error processing file upload: {str(e)}",
#             type="error",
#         )
#         print(f"Upload Error: {e}")
#         return False



# WITH CREATED DATE:

def missing_updates(
    from_date=None,
    to_date=None,
    filter_locations=None,
    invoice_dt_col : str = "invoice_date_col",
    target_sheet_name: str = None,
):

  try:
    if not target_sheet_name:
        raise ValueError(
            "target_sheet_name is required (use a sheet name from secrets.toml)."
        )

    # 1. Fetch data from Google Sheet
    spreadsheet = connect_gsheet()
    worksheet = spreadsheet.worksheet(target_sheet_name)
    records = gsheet_call(lambda: worksheet.get_all_records())

    if not records:
      show_popup("No records found in the sheet.", type="warning")
      return pd.DataFrame()

    df = pd.DataFrame(records)

    # Standardize column names
    df.columns = [str(col).strip().lower() for col in df.columns]

    # Ensure required columns exist
    required_cols = ["created_date", "location_name"]
    for col in required_cols:
      if col not in df.columns:
        show_popup(f"Missing required column: '{col}'", type="error")
        return pd.DataFrame()

    # 2. Parse dates safely
    df["created_date_parsed"] = pd.to_datetime(
        df["created_date"], errors="coerce"
    ).dt.date

    # Parse invoice_doc_date in dd/mm/YYYY format
    df["invoice_date_parsed"] = pd.to_datetime(
        df[invoice_dt_col].astype(str).str.strip(),
        format="%d/%m/%Y",
        errors="coerce"
    ).dt.date

    parsed_from = pd.to_datetime(from_date).date() if from_date else None
    parsed_to = pd.to_datetime(to_date).date() if to_date else None

    # 3. Apply Optional Date Range Filter
    if parsed_from and parsed_to:
      df = df[
          (df["invoice_date_parsed"] >= parsed_from)
          & (df["invoice_date_parsed"] <= parsed_to)
      ]
    elif parsed_from:
      df = df[df["invoice_date_parsed"] >= parsed_from]
    elif parsed_to:
      df = df[df["invoice_date_parsed"] <= parsed_to]

    # 4. Apply Optional Location Filter (Multiple locations support)
    if filter_locations:
      if isinstance(filter_locations, str):
        filter_locations = [filter_locations]

      clean_locations = [
          str(loc).strip().lower()
          for loc in filter_locations
          if str(loc).strip()
      ]
      if clean_locations:
        df = df[
            df["location_name"]
            .astype(str)
            .str.strip()
            .str.lower()
            .isin(clean_locations)
        ]

    # 5. Filter for records created at least 3 days prior to today
    cutoff_date = date.today() - timedelta(days=4)
    df = df[df["created_date_parsed"] <= cutoff_date]

    # 6. Editable columns list (Fixed missing comma after "bill_receiving_status")
    editable_columns = [
        "provisional_freight_amount",
        "lr_charges",
        "loading_charges",
        "unloading_charges",
        "detension_charges",
        "point_charges",
        "po_no",
        "bill_no",
        "bill_date",
        "bill_receiving_status",
        "remark",
    ]

    # Check which editable columns exist in the DataFrame
    existing_editable_cols = [c for c in editable_columns if c in df.columns]

    if not existing_editable_cols:
      show_popup(
          "No editable columns found in dataset to evaluate missing updates.",
          type="warning",
      )
      return pd.DataFrame()

    # 7. Create a boolean mask where ALL editable columns must be empty or 0
    # Start with True for all rows
    missing_mask = pd.Series(True, index=df.index)

    for col in existing_editable_cols:
      # Convert series to clean strings for standard comparison
      str_val = df[col].astype(str).str.strip().str.lower()

      # Column is considered empty if it is NaN, empty string, 'none', 'nan', '0', or '0.0'
      col_empty_or_zero = (
          df[col].isna()
          | (str_val == "")
          | (str_val == "none")
          | (str_val == "nan")
          | (str_val == "0")
          | (str_val == "0.0")
          | (df[col] == 0)
      )

      # Accumulate using AND logic (&): every editable field must be empty or 0
      missing_mask = missing_mask & col_empty_or_zero

    # Filter dataset for records where ALL editable fields are missing/unupdated
    missing_updates_df = df[missing_mask].copy()

    # Cleanup temporary helper column
    missing_updates_df.drop(
        columns=["created_date_parsed"], inplace=True, errors="ignore"
    )

    if missing_updates_df.empty:
      show_popup(
          "No missing updates found matching your criteria.", type="info"
      )

    return missing_updates_df

  except Exception as e:
    print(f"Error in missing_updates function: {e}")
    show_popup(f"Error in missing_updates function: {e}", type="error")
    return pd.DataFrame()








# BEFORE ADDING CATEGORY COLUMN

# # After removing st.rerun

# import io
# import re
# import time
# import uuid
# import gspread
# import numpy as np
# import pandas as pd
# import streamlit as st
# from gspread.utils import rowcol_to_a1
# from google.auth.transport.requests import Request
# from datetime import datetime, timedelta,date
# from google.oauth2.service_account import Credentials



# # ──────────────────────────────────────────────
# # Google Sheet names — ALL come from .streamlit/secrets.toml
# # ([connections.gsheets]). Do not hard-code sheet names anywhere else.
# # ──────────────────────────────────────────────
# _gsheets_cfg = st.secrets["connections"]["gsheets"]

# sales_db = str(_gsheets_cfg["sales_sheet"]).strip()
# custom_db = str(_gsheets_cfg["custom_sheet"]).strip()
# purchase_db = str(_gsheets_cfg["purchase_sheet"]).strip()
# # freight_db = str(_gsheets_cfg["freight_sheet"]).strip()
# sales_freight_db = str(_gsheets_cfg["sales_freight_sheet"]).strip()
# purchase_freight_db = str(_gsheets_cfg["purchase_freight_sheet"]).strip()

# # Missing-model report filters (also from secrets.toml)
# #   sales    -> only rows whose invoice_type_desc is in this list
# #   purchase -> only rows whose item_category is in this list
# sales_missing_model_invoice_types = list(
#     _gsheets_cfg["sales_missing_model_invoice_types"]
# )
# purchase_missing_model_item_categories = list(
#     _gsheets_cfg["purchase_missing_model_item_categories"]
# )


# def get_freight_sheet_for_target(target_sheet_name):
#     """
#     Return the freight rate sheet that belongs to a target sheet.
#     Mapping (all names from secrets.toml):
#         sales_sheet    -> sales_freight_sheet
#         purchase_sheet -> purchase_freight_sheet
#     """
#     target = str(target_sheet_name).strip().lower()

#     if target == sales_db.lower():
#         return sales_freight_db
#     if target == purchase_db.lower():
#         return purchase_freight_db

#     raise ValueError(
#         f"No freight sheet is configured for target sheet '{target_sheet_name}'."
#     )


# def _normalize_filter_value(value):
#     """
#     Make filter values comparable regardless of case/spacing:
#         'FG - SALES INVOICE' == 'fg-sales invoice'
#         'FINISHED_GOODS'     == 'Finished Goods' == 'finished-goods'
#     """
#     if pd.isna(value):
#         return ""
#     text = str(value).upper().replace("_", " ")
#     text = re.sub(r"\s*-\s*", "-", text)      # remove spaces around hyphens
#     text = re.sub(r"\s+", " ", text).strip()  # collapse whitespace
#     return text


# def get_missing_model_filter(target_sheet_name):
#     """
#     Return (filter_column, allowed_values, require_positive_qty)
#     for the missing-model report.

#         sales_sheet    -> invoice_type_desc in sales_missing_model_invoice_types
#         purchase_sheet -> item_category     in purchase_missing_model_item_categories
#                           AND item qty > 0

#     Why qty > 0 for purchase: one GRN row can hold several categories
#     (e.g. "FINISHED_GOODS, SPARES"). During upload, non-Finished-Goods
#     items are stored with qty 0, so qty > 0 identifies the FG items.
#     """
#     target = str(target_sheet_name).strip().lower()

#     if target == sales_db.lower():
#         return "invoice_type_desc", sales_missing_model_invoice_types, False
#     if target == purchase_db.lower():
#         return "item_category", purchase_missing_model_item_categories, True

#     raise ValueError(
#         f"No missing-model filter is configured for '{target_sheet_name}'."
#     )


# def filter_missing_models(missing_df, source_df, target_sheet_name):
#     """
#     Keep only missing models whose source row passes the target's filter.
#     The filter column may contain comma-joined values
#     (e.g. "FINISHED_GOODS, SPARES"); a row passes if ANY value is allowed.
#     Returns (filtered_missing_df, filter_column).
#     """
#     filter_column, allowed_values, require_positive_qty = (
#         get_missing_model_filter(target_sheet_name)
#     )

#     if missing_df is None or missing_df.empty:
#         return missing_df, filter_column

#     if filter_column not in source_df.columns:
#         raise ValueError(
#             f"Column '{filter_column}' not found in '{target_sheet_name}' data. "
#             "Cannot build the missing-models report."
#         )

#     allowed = {_normalize_filter_value(v) for v in allowed_values}

#     def row_is_allowed(value):
#         if pd.isna(value):
#             return False
#         parts = {_normalize_filter_value(p) for p in str(value).split(",")}
#         return bool(parts & allowed)

#     keep = (
#         source_df[filter_column]
#         .reindex(missing_df["_row_index"])
#         .apply(row_is_allowed)
#         .to_numpy(dtype=bool, copy=True)
#     )

#     if require_positive_qty:
#         qty = pd.to_numeric(missing_df["qty"], errors="coerce").fillna(0)
#         keep = keep & (qty > 0).to_numpy(dtype=bool)

#     filtered = missing_df.loc[keep].copy()
#     return filtered, filter_column


# def create_missing_models_report(
#     missing_df,
#     source_df,
#     target_sheet_name,
#     freight_sheet_name,
#     invoice_column,
#     date_column,
#     state_key,
#     source_label,
#     from_date=None,
#     to_date=None,
# ):
#     """
#     Filter missing models, build the Excel and store it in
#     st.session_state[state_key] for app.py to show a download button.

#     Used by:
#         refresh_budgeted_freight  -> state_key "freight_missing_report"
#         process_and_upload_excel  -> state_key "sales_upload_missing_report"
#         upload_inward_data_excel  -> state_key "purchase_upload_missing_report"

#     Returns the number of missing models (0 = nothing missing).
#     """
#     st.session_state.pop(state_key, None)

#     missing_df, filter_column = filter_missing_models(
#         missing_df=missing_df,
#         source_df=source_df,
#         target_sheet_name=target_sheet_name,
#     )

#     if missing_df is None or missing_df.empty:
#         st.info(
#             f"All models (filtered by '{filter_column}') are present "
#             f"in '{freight_sheet_name}'."
#         )
#         return 0

#     # For uploads no date range is selected: use the file's own dates.
#     if (from_date is None or to_date is None) and date_column in source_df.columns:
#         dates = pd.to_datetime(
#             source_df[date_column], errors="coerce", dayfirst=True
#         ).dropna()
#         if not dates.empty:
#             from_date = from_date or dates.min().date()
#             to_date = to_date or dates.max().date()

#     excel_bytes = build_missing_models_excel(
#         missing_df=missing_df,
#         source_df=source_df,
#         target_sheet_name=target_sheet_name,
#         freight_sheet_name=freight_sheet_name,
#         invoice_column=invoice_column,
#         date_column=date_column,
#         from_date=from_date,
#         to_date=to_date,
#         extra_detail_columns=[filter_column],
#     )

#     model_count = int(missing_df["item_code"].nunique())

#     st.session_state[state_key] = {
#         "data": excel_bytes,
#         "file_name": (
#             f"missing_models_{source_label}_{target_sheet_name}_"
#             f"{from_date or 'start'}_to_{to_date or 'end'}.xlsx"
#         ),
#         "model_count": model_count,
#         "target_sheet": target_sheet_name,
#         "freight_sheet": freight_sheet_name,
#     }
#     return model_count


# # ──────────────────────────────────────────────
# # Connection & UI Layer (Fixed Connection Drops)
# # ──────────────────────────────────────────────

# # ──────────────────────────────────────────────
# # Google Sheets Connection / Resilient API Layer
# # ──────────────────────────────────────────────

# # Google APIs can temporarily return 429/5xx responses.  Do not immediately
# # fail the Streamlit request; retry only transient errors with exponential backoff.
# TRANSIENT_GSHEET_STATUS_CODES = {429, 500, 502, 503, 504}


# def _is_transient_gsheet_error(exc: Exception) -> bool:
#     """Return True when an exception is likely temporary and safe to retry."""
#     try:
#         response = getattr(exc, "response", None)
#         status_code = getattr(response, "status_code", None)
#         if status_code in TRANSIENT_GSHEET_STATUS_CODES:
#             return True
#     except Exception:
#         pass

#     text = str(exc).lower()
#     transient_terms = (
#         "service is currently unavailable",
#         "service unavailable",
#         "timed out",
#         "timeout",
#         "connection reset",
#         "connection aborted",
#         "connection broken",
#         "temporarily unavailable",
#         "remote end closed",
#         "502",
#         "503",
#         "504",
#         "429",
#     )
#     return any(term in text for term in transient_terms)


# def _run_gsheet_call(operation, max_retries: int = 4, base_delay: float = 1.0):
#     """Execute one Google Sheets operation with exponential backoff."""
#     last_error = None

#     for attempt in range(max_retries):
#         try:
#             return operation()
#         except Exception as exc:
#             last_error = exc

#             if not _is_transient_gsheet_error(exc) or attempt >= max_retries - 1:
#                 raise

#             # 1s, 2s, 4s ... plus a tiny cap keeps retries predictable.
#             delay = min(base_delay * (2 ** attempt), 8.0)
#             time.sleep(delay)

#     raise last_error


# @st.cache_resource(ttl=1800, show_spinner=False)
# def get_gsheet_conn():
#     """Create one reusable gspread client per Streamlit process."""
#     gsheets = st.secrets["connections"]["gsheets"]

#     creds_dict = {
#         "type": gsheets["type"],
#         "project_id": gsheets["project_id"],
#         "private_key_id": gsheets["private_key_id"],
#         "private_key": gsheets["private_key"],
#         "client_email": gsheets["client_email"],
#         "client_id": gsheets["client_id"],
#         "auth_uri": gsheets["auth_uri"],
#         "token_uri": gsheets["token_uri"],
#     }

#     scopes = [
#         "https://www.googleapis.com/auth/spreadsheets",
#         "https://www.googleapis.com/auth/drive",
#     ]

#     creds = Credentials.from_service_account_info(creds_dict, scopes=scopes)

#     if not creds.valid or creds.expired:
#         creds.refresh(Request())

#     return gspread.authorize(creds)


# @st.cache_resource(ttl=1800, show_spinner=False)
# def connect_gsheet():
#     """Open the configured spreadsheet with retry handling for transient errors."""
#     spreadsheet_id = st.secrets["connections"]["gsheets"]["spreadsheet_id"]

#     try:
#         client = get_gsheet_conn()
#         return _run_gsheet_call(
#             lambda: client.open_by_key(spreadsheet_id),
#             max_retries=4,
#             base_delay=1.0,
#         )
#     except Exception:
#         # If the cached client became stale, rebuild it once on the next attempt.
#         try:
#             get_gsheet_conn.clear()
#         except Exception:
#             pass
#         raise


# def gsheet_call(operation, max_retries: int = 4):
#     """Public helper for individual worksheet reads/writes.

#     Use this around get_all_records(), get_all_values(), update(), batch_update(),
#     etc. so a temporary Google 503 does not immediately break the app.
#     """
#     return _run_gsheet_call(operation, max_retries=max_retries, base_delay=1.0)


# def show_popup(message, type="success"):
#     if type == "success":
#         st.toast(f"✅ {message}")
#     elif type == "error":
#         st.toast(f"❌ {message}")
#     elif type == "warning":
#         st.toast(f"⚠️ {message}")
#     elif type == "info":
#         st.toast(f"ℹ️ {message}")


# # ──────────────────────────────────────────────
# # Data Ingestion & Month Replacement Layer
# # ──────────────────────────────────────────────
# # Before adding fg_qty_custom column and item Code

# # def process_and_upload_excel(uploaded_file, target_sheet_name: str, custom_sheet: str):
# #     try:
# #         # ── 1. Read Excel file into Pandas DataFrame ─────────────────────────
# #         df = pd.read_excel(uploaded_file)

# #         # Standardize column names
# #         df.columns = [
# #             str(col)
# #             .strip()
# #             .lower()
# #             .replace(" ", "_")
# #             .replace(".", "")
# #             .replace("(", "")
# #             .replace(")", "")
# #             for col in df.columns
# #         ]

# #         selected_columns = [
# #             "location_name",
# #             "invoice_type_desc",
# #             "invoice_doc_date",
# #             "tax_invoice_no",
# #             "customer_name",
# #             "place_of_supply",
# #             "fg_qty",
# #             "selling_fc_value",
# #             "igst",
# #             "cgst",
# #             "sgst",
# #             "invoiced_value_fc",
# #             "transporter_name",
# #             "challan_no",
# #             "vehicle_no",
# #             "vehicle_type",
# #             "approx_distance",
# #             "eway_bill_no",
# #         ]

# #         # Ensure all selected columns exist in incoming dataframe
# #         for col in selected_columns:
# #             if col not in df.columns:
# #                 if col == "invoice_doc_date":
# #                     show_popup(
# #                         "Excel file missing required column: 'invoice_doc_date'",
# #                         type="error",
# #                     )
# #                     return False
# #                 df[col] = ""

# #         # ── EXCLUDE SUMMARY / COUNT ROWS ─────────────────────────────────────
# #         first_col = df.columns[0]
# #         count_mask = (
# #             df[first_col].astype(str).str.lower().str.contains("count", na=False)
# #         )
# #         df = df[~count_mask]

# #         # Convert dates and drop invalid/empty date rows
# #         parsed_dates = pd.to_datetime(
# #             df["invoice_doc_date"], format="%d/%m/%Y", errors="coerce"
# #         )

# #         if parsed_dates.isna().all():
# #             parsed_dates = pd.to_datetime(
# #                 df["invoice_doc_date"], errors="coerce"
# #             )

# #         valid_date_mask = parsed_dates.notna()
# #         df = df[valid_date_mask].copy()

# #         if df.empty:
# #             show_popup(
# #                 "No valid transaction rows found after dropping count/summary rows.",
# #                 type="error",
# #             )
# #             return False

# #         # Filter to selected target columns & format tax_invoice_no
# #         df = df[selected_columns]
# #         df["tax_invoice_no"] = df["tax_invoice_no"].astype(str).str.strip()

# #         # ── GROUPBY AGGREGATION ──────────────────────────────────────────────
# #         numeric_cols = [
# #             "fg_qty",
# #             "selling_fc_value",
# #             "igst",
# #             "cgst",
# #             "sgst",
# #             "invoiced_value_fc",
# #         ]
# #         string_cols = [
# #             "location_name",
# #             "invoice_type_desc",
# #             "invoice_doc_date",
# #             "customer_name",
# #             "place_of_supply",
# #             "transporter_name",
# #             "challan_no",
# #             "vehicle_no",
# #             "vehicle_type",
# #             "approx_distance",
# #             "eway_bill_no",
# #         ]

# #         # Ensure numeric columns are coerced properly before summing
# #         for col in numeric_cols:
# #             df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0)

# #         # Helper function to join distinct non-null string values with comma
# #         def unique_join(series):
# #             unique_vals = [
# #                 str(v).strip()
# #                 for v in series.dropna().unique()
# #                 if str(v).strip() != ""
# #             ]
# #             return ", ".join(unique_vals)

# #         # Build aggregation mapping
# #         agg_dict = {col: "sum" for col in numeric_cols}
# #         agg_dict.update({col: unique_join for col in string_cols})

# #         # Apply GroupBy on tax_invoice_no
# #         df = df.groupby("tax_invoice_no", as_index=False).agg(agg_dict)

# #         # Re-parse invoice_doc_date post aggregation (take the first date if multiple exist)
# #         df["invoice_doc_date"] = df["invoice_doc_date"].apply(
# #             lambda x: x.split(",")[0].strip() if x else ""
# #         )
# #         parsed_dates = pd.to_datetime(
# #             df["invoice_doc_date"], format="%d/%m/%Y", errors="coerce"
# #         )
# #         if parsed_dates.isna().all():
# #             parsed_dates = pd.to_datetime(
# #                 df["invoice_doc_date"], errors="coerce"
# #             )

# #         # ── MAP CUST_CITY_NAME FROM CUSTOMIZED SHEET ────────────────────────
# #         spreadsheet = connect_gsheet()

# #         try:
# #             custom_ws = spreadsheet.worksheet(custom_sheet)
# #             custom_records = gsheet_call(lambda: custom_ws.get_all_records())

# #             if custom_records:
# #                 custom_df = pd.DataFrame(custom_records)
# #                 custom_df.columns = [
# #                     str(c).strip().lower() for c in custom_df.columns
# #                 ]

# #                 if (
# #                     "commercial_invoice_no" in custom_df.columns
# #                     and "cust_city_name" in custom_df.columns
# #                 ):
# #                     custom_df["commercial_invoice_no"] = (
# #                         custom_df["commercial_invoice_no"]
# #                         .astype(str)
# #                         .str.strip()
# #                         .str.upper()
# #                     )
# #                     df["tax_invoice_lookup"] = (
# #                         df["tax_invoice_no"]
# #                         .astype(str)
# #                         .str.strip()
# #                         .str.upper()
# #                     )

# #                     city_map_df = custom_df[
# #                         custom_df["cust_city_name"].astype(str).str.strip()
# #                         != ""
# #                     ].drop_duplicates(subset=["commercial_invoice_no"])
# #                     city_map = dict(
# #                         zip(
# #                             city_map_df["commercial_invoice_no"],
# #                             city_map_df["cust_city_name"],
# #                         )
# #                     )

# #                     df["cust_city_name"] = (
# #                         df["tax_invoice_lookup"].map(city_map).fillna("")
# #                     )
# #                     df.drop(columns=["tax_invoice_lookup"], inplace=True)
# #                 else:
# #                     df["cust_city_name"] = ""
# #             else:
# #                 df["cust_city_name"] = ""
# #         except Exception as e:
# #             print(f"Warning: Could not fetch city map from '{custom_sheet}': {e}")
# #             df["cust_city_name"] = ""

# #         # ── 2. Add Unique ID, Processed Month, and Formatting ────────────────
# #         df.insert(0, "id", [uuid.uuid4().hex for _ in range(len(df))])
# #         print("Today date is: ",date.today())
# #         df["month"] = parsed_dates.dt.strftime("%b-%y")
# #         df["created_date"] = date.today().strftime("%Y-%m-%d")  
# #         df["invoice_doc_date"] = parsed_dates.dt.strftime("%d/%m/%Y")

# #         # ── 3. Target Worksheet Setup & Deduplication Check ──────────────────
# #         try:
# #             worksheet = spreadsheet.worksheet(target_sheet_name)
# #             all_rows = gsheet_call(lambda: worksheet.get_all_values())
# #         except gspread.exceptions.WorksheetNotFound:
# #             worksheet = spreadsheet.add_worksheet(
# #                 title=target_sheet_name, rows=1000, cols=len(df.columns) + 2
# #             )
# #             all_rows = []

# #         existing_invoices = set()

# #         if len(all_rows) > 1:
# #             headers_lower = [str(h).strip().lower() for h in all_rows[0]]
# #             if "tax_invoice_no" in headers_lower:
# #                 tax_inv_col_idx = headers_lower.index("tax_invoice_no")
# #                 existing_invoices = {
# #                     str(row[tax_inv_col_idx]).strip().upper()
# #                     for row in all_rows[1:]
# #                     if len(row) > tax_inv_col_idx
# #                     and str(row[tax_inv_col_idx]).strip()
# #                 }

# #         # ── Filter out duplicate tax_invoice_no rows ──────────────────────────
# #         df["_invoice_check"] = (
# #             df["tax_invoice_no"].astype(str).str.strip().str.upper()
# #         )
# #         initial_count = len(df)

# #         df = df[~df["_invoice_check"].isin(existing_invoices)].copy()
# #         df.drop(columns=["_invoice_check"], inplace=True)

# #         skipped_count = initial_count - len(df)

# #         if df.empty:
# #             msg = f"All {skipped_count} record(s) in this file already exist in '{target_sheet_name}'. No new records added."
# #             show_popup(msg, type="warning")
# #             st.warning(msg)
# #             return True

# #         # Clean NaN/NaT values for JSON compatibility
# #         df = df.replace({np.nan: None})
# #         new_rows = df.where(df.notnull(), "").values.tolist()

# #         # ── 4. Write Data Back to Google Sheet ────────────────────────────────
# #         if len(all_rows) > 0:
# #             worksheet.append_rows(new_rows, value_input_option="USER_ENTERED")
# #         else:
# #             headers = df.columns.tolist()
# #             worksheet.clear()
# #             worksheet.update(
# #                 [headers] + new_rows, value_input_option="USER_ENTERED"
# #             )

# #         st.cache_data.clear()

# #         uploaded_months = df["month"].dropna().unique().tolist()
# #         success_msg = f"Successfully appended {len(df)} new record(s) for month(s): {', '.join(uploaded_months)}!"
# #         if skipped_count > 0:
# #             success_msg += (
# #                 f" (Skipped {skipped_count} existing duplicate invoice(s))."
# #             )

# #         show_popup(success_msg, type="success")
# #         st.success(success_msg)
# #         return True

# #     except Exception as e:
# #         show_popup(f"Error processing file upload: {str(e)}", type="error")
# #         print(f"Upload Error: {e}")
# #         return False


# # item_code and fg_qty_custom columns added
# # def process_and_upload_excel(uploaded_file, target_sheet_name: str, custom_sheet: str):
# #     try:
# #         # ── 1. Read Excel file into Pandas DataFrame ─────────────────────────
# #         df = pd.read_excel(uploaded_file)

# #         # Standardize column names
# #         df.columns = [
# #             str(col)
# #             .strip()
# #             .lower()
# #             .replace(" ", "_")
# #             .replace(".", "")
# #             .replace("(", "")
# #             .replace(")", "")
# #             for col in df.columns
# #         ]

# #         selected_columns = [
# #             "location_name",
# #             "invoice_type_desc",
# #             "invoice_doc_date",
# #             "tax_invoice_no",
# #             "customer_name",
# #             "place_of_supply",
# #             "fg_qty",
# #             "selling_fc_value",
# #             "igst",
# #             "cgst",
# #             "sgst",
# #             "invoiced_value_fc",
# #             "transporter_name",
# #             "challan_no",
# #             "vehicle_no",
# #             "vehicle_type",
# #             "approx_distance",
# #             "eway_bill_no",
# #         ]

# #         # Ensure all selected columns exist in incoming dataframe
# #         for col in selected_columns:
# #             if col not in df.columns:
# #                 if col == "invoice_doc_date":
# #                     show_popup(
# #                         "Excel file missing required column: 'invoice_doc_date'",
# #                         type="error",
# #                     )
# #                     return False
# #                 df[col] = ""

# #         # ── EXCLUDE SUMMARY / COUNT ROWS ─────────────────────────────────────
# #         first_col = df.columns[0]
# #         count_mask = (
# #             df[first_col].astype(str).str.lower().str.contains("count", na=False)
# #         )
# #         df = df[~count_mask]

# #         # Convert dates and drop invalid/empty date rows
# #         parsed_dates = pd.to_datetime(
# #             df["invoice_doc_date"], format="%d/%m/%Y", errors="coerce"
# #         )

# #         if parsed_dates.isna().all():
# #             parsed_dates = pd.to_datetime(
# #                 df["invoice_doc_date"], errors="coerce"
# #             )

# #         valid_date_mask = parsed_dates.notna()
# #         df = df[valid_date_mask].copy()

# #         if df.empty:
# #             show_popup(
# #                 "No valid transaction rows found after dropping count/summary rows.",
# #                 type="error",
# #             )
# #             return False

# #         # Filter to selected target columns & format tax_invoice_no
# #         df = df[selected_columns]
# #         df["tax_invoice_no"] = df["tax_invoice_no"].astype(str).str.strip()

# #         # ── GROUPBY AGGREGATION ──────────────────────────────────────────────
# #         numeric_cols = [
# #             "fg_qty",
# #             "selling_fc_value",
# #             "igst",
# #             "cgst",
# #             "sgst",
# #             "invoiced_value_fc",
# #         ]
# #         string_cols = [
# #             "location_name",
# #             "invoice_type_desc",
# #             "invoice_doc_date",
# #             "customer_name",
# #             "place_of_supply",
# #             "transporter_name",
# #             "challan_no",
# #             "vehicle_no",
# #             "vehicle_type",
# #             "approx_distance",
# #             "eway_bill_no",
# #         ]

# #         # Ensure numeric columns are coerced properly before summing
# #         for col in numeric_cols:
# #             df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0)

# #         # Helper function to join distinct non-null string values with comma
# #         def unique_join(series):
# #             unique_vals = [
# #                 str(v).strip()
# #                 for v in series.dropna().unique()
# #                 if str(v).strip() != ""
# #             ]
# #             return ", ".join(unique_vals)

# #         # Build aggregation mapping
# #         agg_dict = {col: "sum" for col in numeric_cols}
# #         agg_dict.update({col: unique_join for col in string_cols})

# #         # Apply GroupBy on tax_invoice_no
# #         df = df.groupby("tax_invoice_no", as_index=False).agg(agg_dict)

# #         # Re-parse invoice_doc_date post aggregation (take the first date if multiple exist)
# #         df["invoice_doc_date"] = df["invoice_doc_date"].apply(
# #             lambda x: x.split(",")[0].strip() if x else ""
# #         )
# #         parsed_dates = pd.to_datetime(
# #             df["invoice_doc_date"], format="%d/%m/%Y", errors="coerce"
# #         )
# #         if parsed_dates.isna().all():
# #             parsed_dates = pd.to_datetime(
# #                 df["invoice_doc_date"], errors="coerce"
# #             )

# #         # ── MAP CITY, ITEM CODE AND FG QTY FROM CUSTOMIZED SHEET ─────────
# #         spreadsheet = connect_gsheet()

# #         try:
# #             custom_ws = spreadsheet.worksheet(custom_sheet)
# #             custom_records = gsheet_call(
# #                 lambda: custom_ws.get_all_records()
# #             )

# #             if custom_records:
# #                 custom_df = pd.DataFrame(custom_records)

# #                 # Normalize customized sheet headers
# #                 custom_df.columns = [
# #                     str(c).strip().lower() for c in custom_df.columns
# #                 ]

# #                 required_custom_cols = [
# #                     "commercial_invoice_no",
# #                     "cust_city_name",
# #                     "item_code",
# #                     "fg_qty",
# #                 ]

# #                 missing_custom_cols = [
# #                     col for col in required_custom_cols
# #                     if col not in custom_df.columns
# #                 ]

# #                 if missing_custom_cols:
# #                     raise ValueError(
# #                         "Missing columns in customized sheet: "
# #                         + ", ".join(missing_custom_cols)
# #                     )

# #                 # Normalize invoice numbers for matching
# #                 custom_df["commercial_invoice_no"] = (
# #                     custom_df["commercial_invoice_no"]
# #                     .astype(str)
# #                     .str.strip()
# #                     .str.upper()
# #                 )

# #                 df["tax_invoice_lookup"] = (
# #                     df["tax_invoice_no"]
# #                     .astype(str)
# #                     .str.strip()
# #                     .str.upper()
# #                 )

# #                 # Keep one mapping row per invoice
# #                 custom_df = custom_df.drop_duplicates(
# #                     subset=["commercial_invoice_no"],
# #                     keep="first",
# #                 )

# #                 # Create invoice lookup
# #                 custom_map = custom_df.set_index(
# #                     "commercial_invoice_no"
# #                 )[
# #                     ["cust_city_name", "item_code", "fg_qty"]
# #                 ]

# #                 # Map customized fields into sales data
# #                 df["cust_city_name"] = (
# #                     df["tax_invoice_lookup"]
# #                     .map(custom_map["cust_city_name"])
# #                     .fillna("")
# #                 )

# #                 df["item_code"] = (
# #                     df["tax_invoice_lookup"]
# #                     .map(custom_map["item_code"])
# #                     .fillna("")
# #                 )

# #                 df["fg_qty_custom"] = (
# #                     df["tax_invoice_lookup"]
# #                     .map(custom_map["fg_qty"])
# #                     .fillna("")
# #                 )

# #                 df.drop(columns=["tax_invoice_lookup"], inplace=True)

# #             else:
# #                 df["cust_city_name"] = ""
# #                 df["item_code"] = ""
# #                 df["fg_qty_custom"] = ""

# #         except Exception as e:
# #             print(
# #                 f"Warning: Could not fetch customized data "
# #                 f"from '{custom_sheet}': {e}"
# #             )

# #             df["cust_city_name"] = ""
# #             df["item_code"] = ""
# #             df["fg_qty_custom"] = ""

# #         # ── 2. Add Unique ID, Processed Month, and Formatting ────────────────
# #         df.insert(0, "id", [uuid.uuid4().hex for _ in range(len(df))])
# #         print("Today date is: ",date.today())
# #         df["month"] = parsed_dates.dt.strftime("%b-%y")
# #         df["created_date"] = date.today().strftime("%Y-%m-%d")  
# #         df["invoice_doc_date"] = parsed_dates.dt.strftime("%d/%m/%Y")

# #         # ── 3. Target Worksheet Setup & Deduplication Check ──────────────

# #         try:
# #             worksheet = spreadsheet.worksheet(target_sheet_name)
# #             all_rows = gsheet_call(lambda: worksheet.get_all_values())
# #         except gspread.exceptions.WorksheetNotFound:
# #             worksheet = spreadsheet.add_worksheet(
# #                 title=target_sheet_name,
# #                 rows=max(len(df) + 100, 1000),
# #                 cols=max(len(df.columns) + 10, 20),
# #             )
# #             all_rows = []

# #         # Normalize headers for matching, without changing displayed headers
# #         def normalize_header(col):
# #             return (
# #                 str(col).strip().lower()
# #                 .replace(" ", "_")
# #                 .replace(".", "")
# #                 .replace("(", "")
# #                 .replace(")", "")
# #             )

# #         # Get existing Google Sheet headers
# #         if all_rows and any(str(h).strip() for h in all_rows[0]):
# #             sheet_headers = [str(h).strip() for h in all_rows[0]]
# #         else:
# #             sheet_headers = []

# #         # If the sheet has no headers, use DataFrame column names
# #         if not sheet_headers:
# #             sheet_headers = df.columns.tolist()

# #         # Match columns by normalized name
# #         existing_normalized = {
# #             normalize_header(h) for h in sheet_headers
# #         }

# #         # Add any new DataFrame columns missing from the Google Sheet
# #         for col in df.columns:
# #             normalized_col = normalize_header(col)

# #             if normalized_col not in existing_normalized:
# #                 sheet_headers.append(col)
# #                 existing_normalized.add(normalized_col)

# #         # Ensure worksheet has enough columns
# #         if worksheet.col_count < len(sheet_headers):
# #             worksheet.resize(cols=len(sheet_headers))

# #         # Write/update header row, preserving existing column order
# #         worksheet.update(
# #             range_name="A1",
# #             values=[sheet_headers],
# #             value_input_option="RAW",
# #         )

# #         # Build normalized DataFrame column lookup
# #         df_normalized = df.copy()
# #         df_normalized.columns = [
# #             normalize_header(c) for c in df_normalized.columns
# #         ]

# #         # Get existing invoice numbers using the actual header name
# #         normalized_headers = [
# #             normalize_header(h) for h in sheet_headers
# #         ]

# #         existing_invoices = set()

# #         if "tax_invoice_no" in normalized_headers and len(all_rows) > 1:
# #             tax_inv_col_idx = normalized_headers.index("tax_invoice_no")

# #             for row in all_rows[1:]:
# #                 if len(row) > tax_inv_col_idx:
# #                     invoice_no = str(row[tax_inv_col_idx]).strip().upper()

# #                     if invoice_no:
# #                         existing_invoices.add(invoice_no)

# #         # Remove duplicate invoices
# #         df_normalized["_invoice_check"] = (
# #             df_normalized["tax_invoice_no"]
# #             .astype(str).str.strip().str.upper()
# #         )

# #         initial_count = len(df_normalized)

# #         df_normalized = df_normalized[
# #             ~df_normalized["_invoice_check"].isin(existing_invoices)
# #         ].copy()

# #         df_normalized.drop(columns=["_invoice_check"], inplace=True)

# #         skipped_count = initial_count - len(df_normalized)

# #         if df_normalized.empty:
# #             msg = (
# #                 f"All {skipped_count} record(s) already exist in "
# #                 f"'{target_sheet_name}'. No new records added."
# #             )
# #             show_popup(msg, type="warning")
# #             st.warning(msg)
# #             return True

# #         # ── 4. Align values with Google Sheet column names ────────────────

# #         # Create data in exactly the same order as the sheet headers.
# #         # Missing columns are left blank.
# #         aligned_df = pd.DataFrame(index=df_normalized.index)

# #         for header in sheet_headers:
# #             normalized_header = normalize_header(header)

# #             if normalized_header in df_normalized.columns:
# #                 aligned_df[header] = df_normalized[normalized_header]
# #             else:
# #                 aligned_df[header] = ""

# #         # Convert dates/NaN and NumPy values to Google Sheets-compatible data
# #         aligned_df = aligned_df.astype(object).where(
# #             pd.notna(aligned_df), ""
# #         )
# #         aligned_df.to_excel("New data.xlsx", index = False)
# #         new_rows = aligned_df.values.tolist()

# #         # Append rows under the matching headers
# #         # worksheet.append_rows(
# #         #     new_rows,
# #         #     value_input_option="USER_ENTERED",
# #         # )
# #         worksheet.append_rows(
# #             new_rows,
# #             value_input_option="RAW",
# #         )

# #         st.cache_data.clear()

# #         uploaded_months = (
# #             df_normalized["month"].dropna().unique().tolist()
# #             if "month" in df_normalized.columns
# #             else []
# #         )

# #         success_msg = (
# #             f"Successfully appended {len(new_rows)} new record(s) "
# #             f"for month(s): {', '.join(uploaded_months)}!"
# #         )

# #         if skipped_count > 0:
# #             success_msg += (f" Skipped {skipped_count} duplicate invoice(s).")

# #         show_popup(success_msg, type="success")
# #         st.success(success_msg)
# #         return True

# #     except Exception as e:
# #         show_popup(f"Error processing file upload: {str(e)}", type="error")
# #         print(f"Upload Error: {e}")
# #         return False


# # def calculate_budgeted_freight(
# #     df,
# #     spreadsheet,
# #     freight_sheet_name="Model_with_freight",
# #     custom_df=None,
# #     invoice_column="grn_document_no",
# #     date_column="grn_document_date",
# #     from_date=None,
# #     to_date=None,
# #     target_sheet_name=None,
# #     update_existing=False,
# # ):
# #     """
# #     Calculate budgeted freight using the latest Model_with_freight rates.

# #     update_existing=False:
# #         Calculate freight for the supplied DataFrame.

# #     update_existing=True:
# #         Recalculate existing records in target_sheet_name and update
# #         budgeted_freight_cost in Google Sheets.

# #     If dates are omitted, use the minimum and maximum dates from df.
# #     If df has no usable dates and no dates are supplied, process all
# #     existing records when update_existing=True.
# #     """

# #     def normalize_invoice(value):
# #         if pd.isna(value):
# #             return ""
# #         return re.sub(r"\s+", "", str(value).strip().upper())

# #     def normalize_item(value):
# #         if pd.isna(value):
# #             return ""
# #         return re.sub(r"\s+", "", str(value).strip().upper())

# #     def normalize_group(value):
# #         if pd.isna(value):
# #             return ""
# #         return re.sub(r"\s+", " ", str(value).strip()).upper()

# #     def split_values(value):
# #         if pd.isna(value) or not str(value).strip():
# #             return []
# #         return [x.strip() for x in str(value).split(",")]

# #     def to_number(value):
# #         try:
# #             if pd.isna(value):
# #                 return 0.0
# #             return float(str(value).replace(",", "").strip())
# #         except (ValueError, TypeError):
# #             return 0.0

# #     def parse_dates(values):
# #         return pd.to_datetime(
# #             values, errors="coerce", dayfirst=True
# #         )

# #     def normalize_column_name(value):
# #         return (
# #             str(value).strip().lower()
# #             .replace(" ", "_")
# #         )

# #     def column_letter(number):
# #         """Convert a 1-based column number to an Excel column letter."""
# #         result = ""
# #         while number:
# #             number, remainder = divmod(number - 1, 26)
# #             result = chr(65 + remainder) + result
# #         return result

# #     # ---------------------------------------------------------
# #     # 1. Determine the date range from arguments or input df.
# #     # ---------------------------------------------------------
# #     source_df = df.copy()

# #     if from_date is not None:
# #         start_date = pd.to_datetime(from_date, errors="coerce")
# #     else:
# #         start_date = None

# #     if to_date is not None:
# #         end_date = pd.to_datetime(to_date, errors="coerce")
# #     else:
# #         end_date = None

# #     if date_column in source_df.columns:
# #         source_dates = parse_dates(source_df[date_column])
# #         valid_source_dates = source_dates.dropna()

# #         if start_date is None and not valid_source_dates.empty:
# #             start_date = valid_source_dates.min().normalize()

# #         if end_date is None and not valid_source_dates.empty:
# #             end_date = valid_source_dates.max().normalize()

# #     if pd.notna(start_date) if start_date is not None else False:
# #         start_date = pd.Timestamp(start_date).normalize()
# #     else:
# #         start_date = None

# #     if pd.notna(end_date) if end_date is not None else False:
# #         end_date = pd.Timestamp(end_date).normalize()
# #     else:
# #         end_date = None

# #     if start_date is not None and end_date is not None:
# #         if start_date > end_date:
# #             raise ValueError(
# #                 "from_date cannot be later than to_date."
# #             )

# #     # ---------------------------------------------------------
# #     # 2. Load existing sheet data when refreshing records.
# #     # ---------------------------------------------------------
# #     worksheet = None
# #     sheet_row_numbers = None

# #     if update_existing:
# #         if not target_sheet_name:
# #             raise ValueError(
# #                 "target_sheet_name is required when "
# #                 "update_existing=True."
# #             )

# #         worksheet = spreadsheet.worksheet(target_sheet_name)
# #         all_rows = gsheet_call(
# #             lambda: worksheet.get_all_values()
# #         )

# #         if len(all_rows) < 2:
# #             st.info(
# #                 f"No existing records found in "
# #                 f"'{target_sheet_name}'."
# #             )
# #             return pd.DataFrame()

# #         headers = [
# #             normalize_column_name(h) for h in all_rows[0]
# #         ]

# #         existing_df = pd.DataFrame(
# #             all_rows[1:],
# #             columns=headers,
# #         )

# #         # Actual Google Sheets row numbers (header is row 1).
# #         existing_df["_sheet_row"] = range(
# #             2, len(existing_df) + 2
# #         )

# #         if date_column not in existing_df.columns:
# #             raise ValueError(
# #                 f"Date column '{date_column}' was not found "
# #                 f"in '{target_sheet_name}'."
# #             )

# #         existing_dates = parse_dates(
# #             existing_df[date_column]
# #         ).dt.normalize()

# #         date_mask = existing_dates.notna()

# #         if start_date is not None:
# #             date_mask &= existing_dates >= start_date

# #         if end_date is not None:
# #             date_mask &= existing_dates <= end_date

# #         work_df = existing_df.loc[date_mask].copy()

# #         if work_df.empty:
# #             st.info(
# #                 "No records found in the selected date range."
# #             )
# #             return work_df

# #         sheet_row_numbers = work_df["_sheet_row"].tolist()

# #     else:
# #         work_df = source_df.copy()

# #         if date_column in work_df.columns:
# #             work_dates = parse_dates(
# #                 work_df[date_column]
# #             ).dt.normalize()

# #             date_mask = work_dates.notna()

# #             if start_date is not None:
# #                 date_mask &= work_dates >= start_date

# #             if end_date is not None:
# #                 date_mask &= work_dates <= end_date

# #             work_df = work_df.loc[date_mask].copy()

# #     if work_df.empty:
# #         st.warning("No records available to calculate freight.")
# #         return work_df

# #     # Check required columns.
# #     for col in [invoice_column, "item_code", "fg_qty_custom"]:
# #         if col not in work_df.columns:
# #             raise ValueError(
# #                 f"Required column '{col}' is missing from the data."
# #             )

# #     # ---------------------------------------------------------
# #     # 3. Load the latest freight rates.
# #     # ---------------------------------------------------------
# #     freight_ws = spreadsheet.worksheet(freight_sheet_name)
# #     freight_records = gsheet_call(
# #         lambda: freight_ws.get_all_records()
# #     )

# #     work_df["budgeted_freight_cost"] = 0.0

# #     if not freight_records:
# #         st.warning(
# #             f"No freight rates found in '{freight_sheet_name}'."
# #         )
# #         return work_df

# #     freight_df = pd.DataFrame(freight_records)
# #     freight_df.columns = [
# #         normalize_column_name(c)
# #         for c in freight_df.columns
# #     ]

# #     required = ["item_code", "group_name", "freight_cost"]
# #     missing = [
# #         col for col in required
# #         if col not in freight_df.columns
# #     ]

# #     if missing:
# #         raise ValueError(
# #             f"Missing columns in '{freight_sheet_name}': "
# #             + ", ".join(missing)
# #         )

# #     freight_df["item_code"] = freight_df["item_code"].apply(
# #         normalize_item
# #     )
# #     freight_df["group_name"] = freight_df["group_name"].apply(
# #         normalize_group
# #     )
# #     freight_df["freight_cost"] = freight_df[
# #         "freight_cost"
# #     ].apply(to_number)

# #     # (item_code, group_name) -> set of rates
# #     freight_rates = {}

# #     for _, rate_row in freight_df.iterrows():
# #         item = rate_row["item_code"]
# #         group = rate_row["group_name"]

# #         if not item or not group:
# #             continue

# #         freight_rates.setdefault((item, group), set()).add(
# #             rate_row["freight_cost"]
# #         )

# #     # ---------------------------------------------------------
# #     # 4. Build invoice-to-group mapping.
# #     # ---------------------------------------------------------
# #     groups_source = (
# #         custom_df
# #         if custom_df is not None and not custom_df.empty
# #         else work_df
# #     )

# #     normalized_cols = {
# #         normalize_column_name(c): c
# #         for c in groups_source.columns
# #     }

# #     group_invoice_col = normalized_cols.get(
# #         "commercial_invoice_no"
# #     ) or normalized_cols.get(invoice_column)

# #     group_col = (
# #         normalized_cols.get("group_name")
# #         or normalized_cols.get("group_display_name")
# #     )

# #     invoice_groups = {}

# #     if group_invoice_col and group_col:
# #         for _, group_row in groups_source.iterrows():
# #             invoice = normalize_invoice(
# #                 group_row[group_invoice_col]
# #             )

# #             if not invoice:
# #                 continue

# #             groups = {
# #                 normalize_group(g)
# #                 for g in split_values(group_row[group_col])
# #                 if normalize_group(g)
# #             }

# #             invoice_groups.setdefault(invoice, set()).update(
# #                 groups
# #             )

# #     # ---------------------------------------------------------
# #     # 5. Calculate freight for each invoice.
# #     # ---------------------------------------------------------
# #     missing_items = set()
# #     ambiguous_items = set()
# #     no_item_count = 0

# #     for idx, row in work_df.iterrows():
# #         invoice = normalize_invoice(row.get(invoice_column, ""))

# #         items = split_values(row.get("item_code", ""))
# #         quantities = split_values(row.get("fg_qty_custom", ""))

# #         if not items:
# #             no_item_count += 1
# #             continue

# #         if len(items) != len(quantities):
# #             st.warning(
# #                 f"Invoice {invoice}: {len(items)} item codes but "
# #                 f"{len(quantities)} quantities. "
# #                 "Please check the item/quantity mapping."
# #             )

# #         groups_for_invoice = invoice_groups.get(invoice, set())
# #         total_freight = 0.0

# #         for i, item in enumerate(items):
# #             item_code = normalize_item(item)

# #             if not item_code:
# #                 continue

# #             qty = (
# #                 to_number(quantities[i])
# #                 if i < len(quantities)
# #                 else 0.0
# #             )

# #             if qty <= 0:
# #                 continue

# #             matching_keys = [
# #                 key for key in freight_rates
# #                 if key[0] == item_code
# #             ]

# #             if not matching_keys:
# #                 missing_items.add(item_code)
# #                 continue

# #             # Prefer rates matching the invoice's group.
# #             group_keys = [
# #                 key for key in matching_keys
# #                 if key[1] in groups_for_invoice
# #             ]

# #             if group_keys:
# #                 matching_keys = group_keys

# #             if len(matching_keys) != 1:
# #                 ambiguous_items.add(item_code)
# #                 continue

# #             costs = freight_rates[matching_keys[0]]

# #             if len(costs) != 1:
# #                 ambiguous_items.add(item_code)
# #                 continue

# #             total_freight += qty * next(iter(costs))

# #         work_df.at[idx, "budgeted_freight_cost"] = round(
# #             total_freight, 2
# #         )

# #     # ---------------------------------------------------------
# #     # 6. Update existing Google Sheets rows if requested.
# #     # ---------------------------------------------------------
# #     if update_existing:
# #         headers = [
# #             normalize_column_name(h)
# #             for h in all_rows[0]
# #         ]

# #         if "budgeted_freight_cost" in headers:
# #             freight_col_number = (
# #                 headers.index("budgeted_freight_cost") + 1
# #             )
# #         else:
# #             freight_col_number = len(headers) + 1

# #             worksheet.update_cell(
# #                 1,
# #                 freight_col_number,
# #                 "budgeted_freight_cost",
# #             )

# #         col = column_letter(freight_col_number)
# #         updates = []

# #         for (_, result_row), sheet_row in zip(
# #             work_df.iterrows(), sheet_row_numbers
# #         ):
# #             updates.append({
# #                 "range": f"{col}{sheet_row}",
# #                 "values": [[
# #                     float(result_row["budgeted_freight_cost"])
# #                 ]],
# #             })

# #         if updates:
# #             worksheet.batch_update(
# #                 updates,
# #                 value_input_option="RAW",
# #             )

# #         st.cache_data.clear()

# #         st.success(
# #             f"Updated freight for {len(work_df)} existing "
# #             f"record(s) in '{target_sheet_name}'."
# #         )

# #     # ---------------------------------------------------------
# #     # 7. Diagnostics.
# #     # ---------------------------------------------------------
# #     if missing_items:
# #         st.warning(
# #             "Item codes missing from the freight sheet: "
# #             + ", ".join(sorted(missing_items))
# #         )

# #     if ambiguous_items:
# #         st.warning(
# #             "Ambiguous freight rates; those items were skipped: "
# #             + ", ".join(sorted(ambiguous_items))
# #         )

# #     if no_item_count:
# #         st.info(
# #             f"{no_item_count} record(s) have no item codes."
# #         )

# #     st.write(
# #         "Total calculated budgeted freight: "
# #         f"{work_df['budgeted_freight_cost'].sum():,.2f}"
# #     )

# #     return work_df


# def calculate_budgeted_freight(
#     df,
#     spreadsheet,
#     freight_sheet_name=None,
#     custom_df=None,
#     invoice_column = str,
#     return_missing=False,
# ):
#     """
#     Calculate budgeted_freight_cost for every row of df.

#     return_missing=False -> returns df            (old behaviour, unchanged)
#     return_missing=True  -> returns (df, missing_df)
#         missing_df has one row per (invoice, model) whose item_code is
#         present in the target data but NOT in the freight sheet.
#         Columns: _row_index, invoice_no, item_code, qty
#     """
#     if not freight_sheet_name:
#         raise ValueError(
#             "freight_sheet_name is required. Pass sales_freight_db or "
#             "purchase_freight_db (configured in secrets.toml)."
#         )

#     missing_rows = []

#     def _result(frame):
#         if not return_missing:
#             return frame
#         missing_df = pd.DataFrame(
#             missing_rows,
#             columns=["_row_index", "invoice_no", "item_code", "qty"],
#         )
#         return frame, missing_df

#     def normalize_invoice(value):
#         if pd.isna(value):
#             return ""
#         return re.sub(r"\s+", "", str(value).strip().upper())

#     def normalize_item(value):
#         if pd.isna(value):
#             return ""
#         return re.sub(r"\s+", "", str(value).strip().upper())

#     def normalize_group(value):
#         if pd.isna(value):
#             return ""
#         return re.sub(r"\s+", " ", str(value).strip()).upper()

#     def split_values(value):
#         if pd.isna(value) or not str(value).strip():
#             return []
#         return [x.strip() for x in str(value).split(",")]

#     def to_number(value):
#         try:
#             return float(str(value).replace(",", "").strip())
#         except (ValueError, TypeError):
#             return 0.0

#     # Initialize the output column.
#     df["budgeted_freight_cost"] = 0.0

#     # Read the freight rate sheet.
#     freight_ws = spreadsheet.worksheet(freight_sheet_name)
#     freight_records = gsheet_call(
#         lambda: freight_ws.get_all_records()
#     )

#     if not freight_records:
#         st.warning(
#             f"No freight rates found in '{freight_sheet_name}'. "
#             "Budgeted freight will remain zero."
#         )
#         # Freight sheet is empty, so every model in df is missing.
#         for idx, row in df.iterrows():
#             items = split_values(row.get("item_code", ""))
#             quantities = split_values(row.get("fg_qty_custom", ""))
#             for i, item in enumerate(items):
#                 item_code = normalize_item(item)
#                 if item_code:
#                     missing_rows.append({
#                         "_row_index": idx,
#                         "invoice_no": normalize_invoice(row.get(invoice_column, "")),
#                         "item_code": item_code,
#                         "qty": to_number(quantities[i]) if i < len(quantities) else 0.0,
#                     })
#         return _result(df)

#     freight_df = pd.DataFrame(freight_records)
#     freight_df.columns = [
#         str(col).strip().lower().replace(" ", "_")
#         for col in freight_df.columns
#     ]

#     required = ["item_code", "group_name", "freight_cost"]
#     missing = [col for col in required if col not in freight_df.columns]

#     if missing:
#         raise ValueError(
#             f"Missing columns in '{freight_sheet_name}': "
#             + ", ".join(missing)
#         )

#     freight_df["item_code"] = freight_df["item_code"].apply(normalize_item)
#     freight_df["group_name"] = freight_df["group_name"].apply(normalize_group)
#     freight_df["freight_cost"] = freight_df["freight_cost"].apply(to_number)

#     # Create lookup: (item_code, group_name) -> freight_cost.
#     # If duplicate keys have different rates, treat them as ambiguous.
#     freight_rates = {}

#     for _, row in freight_df.iterrows():
#         key = (row["item_code"], row["group_name"])
#         if not key[0] or not key[1]:
#             continue
#         freight_rates.setdefault(key, set()).add(row["freight_cost"])

#     # Get group information for each customized invoice, if available.
#     invoice_groups = {}

#     if custom_df is not None and not custom_df.empty:
#         normalized_cols = {
#             str(col).strip().lower().replace(" ", "_"): col
#             for col in custom_df.columns
#         }

#         invoice_col = normalized_cols.get("commercial_invoice_no")
#         group_col = normalized_cols.get("group_name")

#         if invoice_col and group_col:
#             for _, row in custom_df.iterrows():
#                 invoice = normalize_invoice(row[invoice_col])
#                 groups = split_values(row[group_col])

#                 if invoice:
#                     invoice_groups.setdefault(invoice, set()).update(
#                         normalize_group(group)
#                         for group in groups
#                         if normalize_group(group)
#                     )

#     missing_items = set()
#     ambiguous_items = set()
#     unmatched_invoices = 0

#     for idx, row in df.iterrows():
#         invoice = normalize_invoice(row.get(invoice_column, ""))
#         # invoice = normalize_invoice(row.get("tax_invoice_no", ""))

#         items = split_values(row.get("item_code", ""))
#         quantities = split_values(row.get("fg_qty_custom", ""))

#         if not items:
#             unmatched_invoices += 1
#             continue

#         if len(items) != len(quantities):
#             st.warning(
#                 f"Invoice {invoice}: {len(items)} item code(s) but "
#                 f"{len(quantities)} quantity value(s). "
#                 "Please check the customized sheet."
#             )

#         groups_for_invoice = invoice_groups.get(invoice, set())
#         total_freight = 0.0

#         for i, item in enumerate(items):
#             item_code = normalize_item(item)

#             if not item_code:
#                 continue

#             qty = to_number(quantities[i]) if i < len(quantities) else 0.0

#             matching_keys = [
#                 key for key in freight_rates
#                 if key[0] == item_code
#             ]

#             # Model present in target data but not in the freight sheet.
#             # Checked BEFORE the qty filter so zero-qty models are reported too.
#             if not matching_keys:
#                 missing_items.add(item_code)
#                 missing_rows.append({
#                     "_row_index": idx,
#                     "invoice_no": invoice,
#                     "item_code": item_code,
#                     "qty": qty,
#                 })
#                 continue

#             # Zero or negative quantities do not add freight.
#             if qty <= 0:
#                 continue

#             # Prefer rates for the invoice's known group(s).
#             group_keys = [
#                 key for key in matching_keys
#                 if key[1] in groups_for_invoice
#             ]

#             if group_keys:
#                 matching_keys = group_keys

#             # Accept a rate only if exactly one unambiguous
#             # item/group key and one cost remain.
#             if len(matching_keys) != 1:
#                 ambiguous_items.add(item_code)
#                 continue

#             costs = freight_rates[matching_keys[0]]

#             if len(costs) != 1:
#                 ambiguous_items.add(item_code)
#                 continue

#             freight_cost = next(iter(costs))
#             total_freight += qty * freight_cost

#         df.at[idx, "budgeted_freight_cost"] = round(total_freight, 2)

#     # if missing_items:
#     #     st.warning(
#     #         "These item codes were not found in the freight sheet: "
#     #         + ", ".join(sorted(missing_items)))

#     if ambiguous_items:
#         st.warning(
#             "Multiple possible freight rates found for these item codes. "
#             "Those items were skipped to avoid using the wrong rate: "
#             + ", ".join(sorted(ambiguous_items)))

#     if unmatched_invoices:
#         st.info(
#             f"{unmatched_invoices} invoice(s) have no item codes to calculate.")

#     st.write(
#         "Total calculated budgeted freight: "
#         f"{df['budgeted_freight_cost'].sum():,.2f}")

#     return _result(df)


# def build_missing_models_excel(
#     missing_df,
#     source_df,
#     target_sheet_name,
#     freight_sheet_name,
#     invoice_column,
#     date_column,
#     from_date=None,
#     to_date=None,
#     extra_detail_columns=None,
# ):
#     """
#     Build an in-memory Excel file listing models that exist in the
#     target sheet but are missing from the freight sheet.

#     Sheets:
#       Missing_Models  - one row per model (summary)
#       Invoice_Details - one row per invoice/model occurrence
#     Returns bytes, or None when nothing is missing.
#     """
#     if missing_df is None or missing_df.empty:
#         return None

#     detail = missing_df.copy()

#     # Bring in date (and location, if the sheet has it) from the source rows.
#     wanted_cols = [date_column, "location_name"] + list(extra_detail_columns or [])
#     extra_cols = [c for c in dict.fromkeys(wanted_cols) if c in source_df.columns]
#     if extra_cols:
#         detail = detail.join(source_df[extra_cols], on="_row_index")

#     detail = detail.drop(columns=["_row_index"]).rename(columns={
#         "invoice_no": invoice_column,
#         "item_code": "item_code (model)",
#     })

#     # Summary: one row per missing model.
#     summary = (
#         missing_df.groupby("item_code")
#         .agg(
#             invoice_count=("invoice_no", "nunique"),
#             total_qty=("qty", "sum"),
#         )
#         .reset_index()
#         .rename(columns={"item_code": "item_code (model)"})
#     )

#     if date_column in detail.columns:
#         dates = pd.to_datetime(detail[date_column], errors="coerce", dayfirst=True)
#         date_span = (
#             pd.DataFrame({"item_code (model)": detail["item_code (model)"], "_d": dates})
#             .groupby("item_code (model)")["_d"]
#             .agg(first_date="min", last_date="max")
#             .reset_index()
#         )
#         for col in ("first_date", "last_date"):
#             date_span[col] = date_span[col].dt.strftime("%d/%m/%Y")
#         summary = summary.merge(date_span, on="item_code (model)", how="left")

#     summary["target_sheet"] = target_sheet_name
#     summary["freight_sheet"] = freight_sheet_name
#     summary["date_range"] = f"{from_date or 'earliest'} to {to_date or 'latest'}"
#     summary = summary.sort_values(
#         ["invoice_count", "item_code (model)"], ascending=[False, True]
#     )

#     buffer = io.BytesIO()
#     with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
#         summary.to_excel(writer, sheet_name="Missing_Models", index=False)
#         detail.to_excel(writer, sheet_name="Invoice_Details", index=False)

#         for ws in writer.sheets.values():
#             for column_cells in ws.columns:
#                 width = max(len(str(c.value or "")) for c in column_cells)
#                 ws.column_dimensions[column_cells[0].column_letter].width = min(width + 2, 50)
#             ws.freeze_panes = "A2"

#     return buffer.getvalue()



# def refresh_budgeted_freight(
#     target_sheet_name,
#     freight_sheet_name=None,
#     invoice_column="grn_document_no",
#     date_column="grn_document_date",
#     from_date=None,
#     to_date=None,
#     custom_df=None,
# ):
#     """
#     Refresh budgeted_freight_cost for existing Google Sheets records.

#     If from_date/to_date are omitted, all records with valid dates
#     in the target worksheet are refreshed.

#     Updates only budgeted_freight_cost; all other columns are preserved.

#     freight_sheet_name=None -> picked automatically from secrets.toml:
#         sales_sheet    -> sales_freight_sheet
#         purchase_sheet -> purchase_freight_sheet

#     Models present in the target data but missing from the freight sheet
#     are saved as an Excel file in st.session_state["freight_missing_report"]
#     so app.py can show a download button.
#     """

#     # Clear any report from a previous run.
#     st.session_state.pop("freight_missing_report", None)

#     try:
#         # 0. Resolve the freight sheet for this target sheet.
#         if not freight_sheet_name:
#             freight_sheet_name = get_freight_sheet_for_target(target_sheet_name)

#         # 1. Connect to Google Sheets.
#         spreadsheet = connect_gsheet()

#         # 2. Read existing target worksheet.
#         worksheet = spreadsheet.worksheet(target_sheet_name)

#         all_rows = gsheet_call(
#             lambda: worksheet.get_all_values()
#         )

#         if len(all_rows) < 2:
#             st.warning(
#                 f"No existing records found in '{target_sheet_name}'."
#             )
#             return False

#         # 3. Standardize header names.
#         headers = [
#             str(col).strip().lower().replace(" ", "_")
#             for col in all_rows[0]
#         ]

#         if len(headers) != len(set(headers)):
#             raise ValueError(
#                 "Duplicate column names found in the target worksheet."
#             )

#         required_columns = [
#             invoice_column.lower(),
#             date_column.lower(),
#             "item_code",
#             "fg_qty_custom",
#         ]

#         missing = [
#             col for col in required_columns
#             if col not in headers
#         ]

#         if missing:
#             raise ValueError(
#                 "Required columns missing from target worksheet: "
#                 + ", ".join(missing)
#             )

#         # Preserve the actual worksheet row number for every record.
#         records = []

#         for sheet_row_number, values in enumerate(
#             all_rows[1:], start=2
#         ):
#             padded_values = values + [""] * (
#                 len(headers) - len(values)
#             )

#             record = dict(zip(headers, padded_values[:len(headers)]))
#             record["_sheet_row"] = sheet_row_number
#             records.append(record)

#         existing_df = pd.DataFrame(records)

#         # 4. Parse dates and select records to refresh.
#         parsed_dates = pd.to_datetime(
#             existing_df[date_column.lower()],
#             errors="coerce",
#             dayfirst=True,
#         ).dt.normalize()

#         date_mask = parsed_dates.notna()

#         if from_date is not None:
#             start_date = pd.to_datetime(
#                 from_date, errors="coerce"
#             )

#             if pd.isna(start_date):
#                 raise ValueError("Invalid from_date.")

#             date_mask &= parsed_dates >= start_date.normalize()

#         if to_date is not None:
#             end_date = pd.to_datetime(
#                 to_date, errors="coerce"
#             )

#             if pd.isna(end_date):
#                 raise ValueError("Invalid to_date.")

#             date_mask &= parsed_dates <= end_date.normalize()

#         if (
#             from_date is not None
#             and to_date is not None
#             and start_date.normalize() > end_date.normalize()
#         ):
#             raise ValueError(
#                 "from_date cannot be later than to_date."
#             )

#         selected_df = existing_df.loc[date_mask].copy()

#         if selected_df.empty:
#             st.info("No records found in the selected date range.")
#             return True

#         # Keep the original sheet row numbers separately.
#         selected_row_numbers = (
#             selected_df["_sheet_row"].astype(int).tolist()
#         )

#         # Remove the internal helper column before calculation.
#         selected_df = selected_df.drop(columns=["_sheet_row"])

#         # 5. Calculate using the latest freight rates.
#         calculated_df, missing_df = calculate_budgeted_freight(
#             df=selected_df,
#             spreadsheet=spreadsheet,
#             freight_sheet_name=freight_sheet_name,
#             custom_df=custom_df,
#             invoice_column=invoice_column.lower(),
#             return_missing=True,
#         )

#         # 5A. Missing-models report (filtered by invoice type / FG category).
#         #     Freight calculation above is NOT affected by this filter.
#         create_missing_models_report(
#             missing_df=missing_df,
#             source_df=selected_df,
#             target_sheet_name=target_sheet_name,
#             freight_sheet_name=freight_sheet_name,
#             invoice_column=invoice_column.lower(),
#             date_column=date_column.lower(),
#             state_key="freight_missing_report",
#             source_label="refresh",
#             from_date=from_date,
#             to_date=to_date,
#         )

#         if "budgeted_freight_cost" not in calculated_df.columns:
#             raise ValueError(
#                 "Freight calculation did not produce "
#                 "'budgeted_freight_cost'."
#             )

#         # 6. Find or create the freight output column.
#         freight_column_name = "budgeted_freight_cost"

#         if freight_column_name in headers:
#             freight_col_number = headers.index(freight_column_name) + 1
#         else:
#             freight_col_number = len(headers) + 1

#             worksheet.update_cell(
#                 1,
#                 freight_col_number,
#                 freight_column_name,
#             )

#         # Convert column number to Google Sheets column letter.
#         def column_letter(number):
#             result = ""

#             while number:
#                 number, remainder = divmod(number - 1, 26)
#                 result = chr(65 + remainder) + result

#             return result

#         column = column_letter(freight_col_number)

#         # Reset the entire column to a numeric format.
#         worksheet.format(
#             f"{column}2:{column}",
#             {
#                 "numberFormat": {
#                     "type": "NUMBER",
#                     "pattern": "0.00",
#                 }
#             },
#         )

#         # 7. Update ONLY the freight cells in existing rows.
#         updates = []

#         for (_, row), sheet_row in zip(
#             calculated_df.iterrows(),
#             selected_row_numbers,
#         ):
#             value = pd.to_numeric(
#                 row["budgeted_freight_cost"],
#                 errors="coerce",
#             )

#             if pd.isna(value):
#                 freight_value = ""
#             else:
#                 freight_value = float(value)

#             updates.append({
#                 "range": f"{column}{sheet_row}",
#                 "values": [[freight_value]],
#             })

#         if updates:
#             worksheet.batch_update(
#                 updates,
#                 value_input_option="RAW",
#             )

#             # Explicitly reset the format AFTER writing the values.
#             worksheet.format(
#                 f"{column}2:{column}",
#                 {
#                     "numberFormat": {
#                         "type": "NUMBER",
#                         "pattern": "0.00",
#                     }
#                 },
#             )

#         # 8. Clear cached Streamlit data.
#         st.cache_data.clear()

#         message = (
#             f"Freight refresh completed. Updated "
#             f"{len(updates)} record(s) in '{target_sheet_name}'."
#         )

#         if from_date is not None or to_date is not None:
#             message += (
#                 f" Date range: {from_date or 'earliest'} "
#                 f"to {to_date or 'latest'}."
#             )

#         st.success(message)

#         return True

#     except Exception as e:
#         st.error(f"Freight refresh failed: {e}")
#         print(f"Freight refresh error: {e}")
#         return False
# # for selected date range in refresh_budgeted_freight


# # def refresh_budgeted_freight(
# #     target_sheet_name,
# #     freight_sheet_name="Model_with_freight",
# #     invoice_column="grn_document_no",
# #     date_column="grn_document_date",
# #     from_date=None,
# #     to_date=None,
# #     custom_df=None,
# # ):
# #     """
# #     Refresh budgeted_freight_cost for existing Google Sheets records.

# #     If from_date/to_date are omitted, all records with valid dates
# #     in the target worksheet are refreshed.

# #     Updates only budgeted_freight_cost; all other columns are preserved.
# #     """

# #     try:
# #         # 1. Connect to Google Sheets.
# #         spreadsheet = connect_gsheet()

# #         # 2. Read existing target worksheet.
# #         worksheet = spreadsheet.worksheet(target_sheet_name)

# #         all_rows = gsheet_call(
# #             lambda: worksheet.get_all_values()
# #         )

# #         if len(all_rows) < 2:
# #             st.warning(
# #                 f"No existing records found in '{target_sheet_name}'."
# #             )
# #             return False

# #         # 3. Standardize header names.
# #         headers = [
# #             str(col).strip().lower().replace(" ", "_")
# #             for col in all_rows[0]
# #         ]

# #         if len(headers) != len(set(headers)):
# #             raise ValueError(
# #                 "Duplicate column names found in the target worksheet."
# #             )

# #         required_columns = [
# #             invoice_column.lower(),
# #             date_column.lower(),
# #             "item_code",
# #             "fg_qty_custom",
# #         ]

# #         missing = [
# #             col for col in required_columns
# #             if col not in headers
# #         ]

# #         if missing:
# #             raise ValueError(
# #                 "Required columns missing from target worksheet: "
# #                 + ", ".join(missing)
# #             )

# #         # Preserve the actual worksheet row number for every record.
# #         records = []

# #         for sheet_row_number, values in enumerate(
# #             all_rows[1:], start=2
# #         ):
# #             padded_values = values + [""] * (
# #                 len(headers) - len(values)
# #             )

# #             record = dict(zip(headers, padded_values[:len(headers)]))
# #             record["_sheet_row"] = sheet_row_number
# #             records.append(record)

# #         existing_df = pd.DataFrame(records)

# #         # 4. Parse dates and select records to refresh.
# #         parsed_dates = pd.to_datetime(
# #             existing_df[date_column.lower()],
# #             errors="coerce",
# #             dayfirst=True,
# #         ).dt.normalize()

# #         date_mask = parsed_dates.notna()

# #         if from_date is not None:
# #             start_date = pd.to_datetime(
# #                 from_date, errors="coerce"
# #             )

# #             if pd.isna(start_date):
# #                 raise ValueError("Invalid from_date.")

# #             date_mask &= parsed_dates >= start_date.normalize()

# #         if to_date is not None:
# #             end_date = pd.to_datetime(
# #                 to_date, errors="coerce"
# #             )

# #             if pd.isna(end_date):
# #                 raise ValueError("Invalid to_date.")

# #             date_mask &= parsed_dates <= end_date.normalize()

# #         if (
# #             from_date is not None
# #             and to_date is not None
# #             and start_date.normalize() > end_date.normalize()
# #         ):
# #             raise ValueError(
# #                 "from_date cannot be later than to_date."
# #             )

# #         selected_df = existing_df.loc[date_mask].copy()

# #         if selected_df.empty:
# #             st.info("No records found in the selected date range.")
# #             return True

# #         # Keep the original sheet row numbers separately.
# #         selected_row_numbers = (
# #             selected_df["_sheet_row"].astype(int).tolist()
# #         )

# #         # Remove the internal helper column before calculation.
# #         selected_df = selected_df.drop(columns=["_sheet_row"])

# #         # 5. Calculate using the latest freight rates.
# #         calculated_df = calculate_budgeted_freight(
# #             df=selected_df,
# #             spreadsheet=spreadsheet,
# #             freight_sheet_name=freight_sheet_name,
# #             custom_df=custom_df,
# #             invoice_column=invoice_column.lower(),
# #         )
# #         calculated_df.to_excel("new_data.xlsx", index = False)
# #         if "budgeted_freight_cost" not in calculated_df.columns:
# #             raise ValueError(
# #                 "Freight calculation did not produce "
# #                 "'budgeted_freight_cost'."
# #             )

# #         # 6. Find or create the freight output column.
# #         freight_column_name = "budgeted_freight_cost"

# #         if freight_column_name in headers:
# #             freight_col_number = (
# #                 headers.index(freight_column_name) + 1
# #             )
# #         else:
# #             freight_col_number = len(headers) + 1

# #             worksheet.update_cell(
# #                 1,
# #                 freight_col_number,
# #                 freight_column_name,
# #             )

# #         # Convert a 1-based column number to a Sheets column letter.
# #         def column_letter(number):
# #             result = ""

# #             while number:
# #                 number, remainder = divmod(number - 1, 26)
# #                 result = chr(65 + remainder) + result

# #             return result

# #         column = column_letter(freight_col_number)

# #         # 7. Update ONLY the freight cells in existing rows.
# #         updates = []

# #         for (_, row), sheet_row in zip(
# #             calculated_df.iterrows(),
# #             selected_row_numbers,
# #         ):
# #             freight_value = float(row["budgeted_freight_cost"])

# #             updates.append({
# #                 "range": f"{column}{sheet_row}",
# #                 "values": [[freight_value]],
# #             })

# #         if updates:
# #             worksheet.batch_update(
# #                 updates,
# #                 value_input_option="RAW",
# #             )

# #         # 8. Clear cached Streamlit data.
# #         st.cache_data.clear()

# #         message = (
# #             f"Freight refresh completed. Updated "
# #             f"{len(updates)} record(s) in '{target_sheet_name}'."
# #         )

# #         if from_date is not None or to_date is not None:
# #             message += (
# #                 f" Date range: {from_date or 'earliest'} "
# #                 f"to {to_date or 'latest'}."
# #             )

# #         st.success(message)

# #         return True

# #     except Exception as e:
# #         st.error(f"Freight refresh failed: {e}")
# #         print(f"Freight refresh error: {e}")
# #         return False
# # # But budgeted freight cost saved in google sheet in the form 1903-07-27?

# def process_and_upload_excel(
#     uploaded_file,
#     target_sheet_name: str,
#     custom_sheet: str,
# ):
#     # Clear the missing-models report from a previous upload.
#     st.session_state.pop("sales_upload_missing_report", None)

#     try:
#         # ── 1. Read Excel file into Pandas DataFrame ──────────────
#         df = pd.read_excel(uploaded_file)

#         df.columns = [
#             str(col)
#             .strip()
#             .lower()
#             .replace(" ", "_")
#             .replace(".", "")
#             .replace("(", "")
#             .replace(")", "")
#             for col in df.columns
#         ]

#         selected_columns = [
#             "location_name",
#             "invoice_type_desc",
#             "invoice_doc_date",
#             "tax_invoice_no",
#             "customer_name",
#             "place_of_supply",
#             "fg_qty",
#             "selling_fc_value",
#             "igst",
#             "cgst",
#             "sgst",
#             "invoiced_value_fc",
#             "transporter_name",
#             "challan_no",
#             "vehicle_no",
#             "vehicle_type",
#             "approx_distance",
#             "eway_bill_no",
#         ]

#         for col in selected_columns:
#             if col not in df.columns:
#                 if col == "invoice_doc_date":
#                     show_popup(
#                         "Excel file missing required column: "
#                         "'invoice_doc_date'",
#                         type="error",
#                     )
#                     return False
#                 df[col] = ""

#         # ── 2. Remove summary/count rows ─────────────────────────
#         first_col = df.columns[0]

#         count_mask = (
#             df[first_col]
#             .astype(str)
#             .str.lower()
#             .str.contains("count", na=False)
#         )
#         df = df[~count_mask].copy()

#         # ── 3. Parse invoice dates ────────────────────────────────
#         parsed_dates = pd.to_datetime(
#             df["invoice_doc_date"],
#             format="%d/%m/%Y",
#             errors="coerce",
#         )

#         if parsed_dates.isna().all():
#             parsed_dates = pd.to_datetime(
#                 df["invoice_doc_date"],
#                 dayfirst=True,
#                 errors="coerce",
#             )

#         df["_parsed_invoice_date"] = parsed_dates
#         df = df[df["_parsed_invoice_date"].notna()].copy()

#         if df.empty:
#             show_popup(
#                 "No valid transaction rows found after dropping "
#                 "count/summary rows and invalid dates.",
#                 type="error",
#             )
#             return False

#         df = df[selected_columns + ["_parsed_invoice_date"]].copy()

#         df["tax_invoice_no"] = (
#             df["tax_invoice_no"].astype(str).str.strip()
#         )

#         df = df[df["tax_invoice_no"].ne("")].copy()

#         # ── 4. Group by invoice ──────────────────────────────────
#         numeric_cols = [
#             "fg_qty",
#             "selling_fc_value",
#             "igst",
#             "cgst",
#             "sgst",
#             "invoiced_value_fc",
#         ]

#         string_cols = [
#             "location_name",
#             "invoice_type_desc",
#             "customer_name",
#             "place_of_supply",
#             "transporter_name",
#             "challan_no",
#             "vehicle_no",
#             "vehicle_type",
#             "approx_distance",
#             "eway_bill_no",
#         ]

#         for col in numeric_cols:
#             df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0)

#         def unique_join(series):
#             values = [
#                 str(value).strip()
#                 for value in series.dropna().unique()
#                 if str(value).strip()
#             ]
#             return ", ".join(values)

#         agg_dict = {col: "sum" for col in numeric_cols}
#         agg_dict.update({col: unique_join for col in string_cols})
#         agg_dict["_parsed_invoice_date"] = "min"

#         df = (
#             df.groupby("tax_invoice_no", as_index=False)
#             .agg(agg_dict)
#         )

#         parsed_dates = df["_parsed_invoice_date"]

#         df["invoice_doc_date"] = parsed_dates.dt.strftime("%d/%m/%Y")
#         df["month"] = parsed_dates.dt.strftime("%b-%y")
#         df.drop(columns=["_parsed_invoice_date"], inplace=True)

#         # ── 5. Connect to Google Sheets ──────────────────────────
#         spreadsheet = connect_gsheet()

#         # ── 6. Fetch customized data ─────────────────────────────
#         custom_df = pd.DataFrame()

#         try:
#             custom_ws = spreadsheet.worksheet(custom_sheet)

#             custom_records = gsheet_call(
#                 lambda: custom_ws.get_all_records()
#             )

#             if custom_records:
#                 custom_df = pd.DataFrame(custom_records)

#                 custom_df.columns = [
#                     str(col).strip().lower().replace(" ", "_")
#                     for col in custom_df.columns
#                 ]

#                 required_custom_cols = [
#                     "commercial_invoice_no",
#                     "cust_city_name",
#                     "item_code",
#                     "fg_qty",
#                 ]

#                 missing_custom_cols = [
#                     col for col in required_custom_cols
#                     if col not in custom_df.columns
#                 ]

#                 if missing_custom_cols:
#                     raise ValueError(
#                         "Missing columns in customized sheet: "
#                         + ", ".join(missing_custom_cols)
#                     )

#                 def normalize_invoice(value):
#                     if pd.isna(value):
#                         return ""
#                     return (
#                         str(value)
#                         .strip()
#                         .upper()
#                         .replace(" ", "")
#                     )

#                 custom_df["commercial_invoice_no"] = (
#                     custom_df["commercial_invoice_no"]
#                     .apply(normalize_invoice)
#                 )

#                 df["tax_invoice_lookup"] = (
#                     df["tax_invoice_no"].apply(normalize_invoice)
#                 )

#                 # Aggregate multiple customized rows for an invoice
#                 # instead of dropping every row except the first.
#                 def join_invoice_values(series):
#                     values = []
#                     for value in series:
#                         if pd.isna(value) or not str(value).strip():
#                             continue
#                         value = str(value).strip()
#                         if value not in values:
#                             values.append(value)
#                     return ", ".join(values)

#                 custom_agg = {
#                     "cust_city_name": join_invoice_values,
#                     "item_code": join_invoice_values,
#                     "fg_qty": join_invoice_values,
#                 }

#                 if "group_name" in custom_df.columns:
#                     custom_agg["group_name"] = join_invoice_values

#                 custom_by_invoice = (
#                     custom_df.groupby(
#                         "commercial_invoice_no",
#                         as_index=False,
#                     )
#                     .agg(custom_agg)
#                     .set_index("commercial_invoice_no")
#                 )

#                 df["cust_city_name"] = (
#                     df["tax_invoice_lookup"]
#                     .map(custom_by_invoice["cust_city_name"])
#                     .fillna("")
#                 )

#                 df["item_code"] = (
#                     df["tax_invoice_lookup"]
#                     .map(custom_by_invoice["item_code"])
#                     .fillna("")
#                 )

#                 df["fg_qty_custom"] = (
#                     df["tax_invoice_lookup"]
#                     .map(custom_by_invoice["fg_qty"])
#                     .fillna("")
#                 )

#                 df.drop(columns=["tax_invoice_lookup"], inplace=True)

#             else:
#                 df["cust_city_name"] = ""
#                 df["item_code"] = ""
#                 df["fg_qty_custom"] = ""

#         except Exception as e:
#             print(
#                 f"Warning: Could not fetch customized data "
#                 f"from '{custom_sheet}': "
#                 f"{type(e).__name__}: {e}"
#             )

#             df["cust_city_name"] = ""
#             df["item_code"] = ""
#             df["fg_qty_custom"] = ""

#         # ── 7. Calculate budgeted freight ────────────────────────
#         # This runs after item_code and fg_qty_custom are populated.
#         missing_df = None
#         try:
#             df, missing_df = calculate_budgeted_freight(
#                 df=df,
#                 spreadsheet=spreadsheet,
#                 freight_sheet_name=sales_freight_db,
#                 custom_df=custom_df,
#                 invoice_column="tax_invoice_no",
#                 return_missing=True,
#             )

#         except Exception as e:
#             print(
#                 "Warning: Could not calculate budgeted freight: "
#                 f"{type(e).__name__}: {e}"
#             )
#             st.error(
#                 "Could not calculate budgeted freight: "
#                 f"{type(e).__name__}: {e}"
#             )
#             df["budgeted_freight_cost"] = 0.0

#         # ── 7A. Missing-models report (FG / ADVANCE BOOKING / AMSTRADSCH
#         #        sales invoices whose model is not in the sales freight sheet).
#         #        Covers every invoice in the uploaded file, including
#         #        duplicates that are skipped below.
#         if missing_df is not None:
#             try:
#                 create_missing_models_report(
#                     missing_df=missing_df,
#                     source_df=df,
#                     target_sheet_name=target_sheet_name,
#                     freight_sheet_name=sales_freight_db,
#                     invoice_column="tax_invoice_no",
#                     date_column="invoice_doc_date",
#                     state_key="sales_upload_missing_report",
#                     source_label="upload",
#                 )
#             except Exception as e:
#                 st.warning(f"Could not build missing-models report: {e}")

#         # ── 8. Add ID and created date ────────────────────────────
#         df.insert(
#             0,
#             "id",
#             [uuid.uuid4().hex for _ in range(len(df))],
#         )

#         df["created_date"] = date.today().strftime("%Y-%m-%d")

#         # ── 9. Target worksheet setup ─────────────────────────────
#         try:
#             worksheet = spreadsheet.worksheet(target_sheet_name)
#             all_rows = gsheet_call(lambda: worksheet.get_all_values())
#         except gspread.exceptions.WorksheetNotFound:
#             worksheet = spreadsheet.add_worksheet(
#                 title=target_sheet_name,
#                 rows=max(len(df) + 100, 1000),
#                 cols=max(len(df.columns) + 10, 20),
#             )
#             all_rows = []

#         def normalize_header(col):
#             return (
#                 str(col)
#                 .strip()
#                 .lower()
#                 .replace(" ", "_")
#                 .replace(".", "")
#                 .replace("(", "")
#                 .replace(")", "")
#             )

#         if all_rows and any(str(h).strip() for h in all_rows[0]):
#             sheet_headers = [str(h).strip() for h in all_rows[0]]
#         else:
#             sheet_headers = df.columns.tolist()

#         existing_normalized = {
#             normalize_header(header) for header in sheet_headers
#         }

#         for col in df.columns:
#             normalized_col = normalize_header(col)

#             if normalized_col not in existing_normalized:
#                 sheet_headers.append(col)
#                 existing_normalized.add(normalized_col)

#         if worksheet.col_count < len(sheet_headers):
#             worksheet.resize(cols=len(sheet_headers))

#         worksheet.update(
#             range_name="A1",
#             values=[sheet_headers],
#             value_input_option="RAW",
#         )

#         # ── 10. Skip existing invoices ────────────────────────────
#         normalized_headers = [
#             normalize_header(header) for header in sheet_headers
#         ]

#         existing_invoices = set()

#         if "tax_invoice_no" in normalized_headers and len(all_rows) > 1:
#             invoice_idx = normalized_headers.index("tax_invoice_no")

#             for row in all_rows[1:]:
#                 if invoice_idx < len(row):
#                     invoice_no = str(row[invoice_idx]).strip().upper()
#                     if invoice_no:
#                         existing_invoices.add(invoice_no)

#         df_normalized = df.copy()
#         df_normalized.columns = [
#             normalize_header(col) for col in df_normalized.columns
#         ]

#         df_normalized["_invoice_check"] = (
#             df_normalized["tax_invoice_no"]
#             .astype(str)
#             .str.strip()
#             .str.upper()
#         )

#         initial_count = len(df_normalized)

#         df_normalized = df_normalized[
#             ~df_normalized["_invoice_check"].isin(existing_invoices)
#         ].copy()

#         df_normalized.drop(columns=["_invoice_check"], inplace=True)

#         skipped_count = initial_count - len(df_normalized)

#         if df_normalized.empty:
#             msg = (
#                 f"All {skipped_count} record(s) already exist in "
#                 f"'{target_sheet_name}'. No new records added."
#             )
#             show_popup(msg, type="warning")
#             st.warning(msg)
#             return True

#         # ── 11. Align columns and append ──────────────────────────
#         aligned_df = pd.DataFrame(index=df_normalized.index)

#         for header in sheet_headers:
#             normalized_header = normalize_header(header)

#             if normalized_header in df_normalized.columns:
#                 aligned_df[header] = df_normalized[normalized_header]
#             else:
#                 aligned_df[header] = ""

#         aligned_df = aligned_df.astype(object).where(
#             pd.notna(aligned_df), ""
#         )

#         new_rows = aligned_df.values.tolist()

#         worksheet.append_rows(
#             new_rows,
#             value_input_option="RAW",
#         )

#         st.cache_data.clear()

#         uploaded_months = (
#             df_normalized["month"].dropna().unique().tolist()
#             if "month" in df_normalized.columns
#             else []
#         )

#         success_msg = (
#             f"Successfully appended {len(new_rows)} new record(s) "
#             f"for month(s): {', '.join(uploaded_months)}!"
#         )

#         if skipped_count > 0:
#             success_msg += (
#                 f" Skipped {skipped_count} duplicate invoice(s)."
#             )

#         show_popup(success_msg, type="success")
#         st.success(success_msg)

#         return True

#     except Exception as e:
#         show_popup(
#             f"Error processing file upload: {str(e)}",
#             type="error",
#         )
#         print(f"Upload Error: {type(e).__name__}: {e}")
#         return False

# def upload_customised_report(uploaded_customised_file, target_sheet_name):
#     try:
#         custom_data = pd.read_excel(uploaded_customised_file)

#         # Clean column names
#         custom_data.columns = (
#             custom_data.columns.str.lower()
#             .str.strip()
#             .str.replace(" ", "_")
#             .str.replace(".", "", regex=False)
#         )

#         # Exclude summary / count rows
#         first_col = custom_data.columns[0]
#         count_mask = custom_data[first_col].astype(str).str.lower().str.contains(
#             "count", na=False
#         )
#         custom_data = custom_data[~count_mask].copy()

#         # Validate required columns
#         required_cols = [
#             "commercial_invoice_no",
#             "item_code",
#             "invoice_type_desc",
#             "fg_qty",
#         ]

#         missing_cols = [
#             col for col in required_cols
#             if col not in custom_data.columns
#         ]

#         if missing_cols:
#             raise ValueError(
#                 f"Missing required columns: {', '.join(missing_cols)}"
#             )

#         # Normalize invoice type
#         custom_data["invoice_type_desc"] = (
#             custom_data["invoice_type_desc"]
#             .astype(str)
#             .str.strip()
#             .str.upper()
#         )

#         # Convert quantity to numeric
#         custom_data["fg_qty"] = pd.to_numeric(
#             custom_data["fg_qty"], errors="coerce"
#         ).fillna(0)

#         # Calculate quantity ONLY for FG - SALES INVOICE rows.
#         # All other invoice types remain in the dataset.
#         # custom_data["fg_qty_calculated"] = custom_data["fg_qty"].where(
#         #     custom_data["invoice_type_desc"] == "FG - SALES INVOICE",
#         #     0,
#         # )

#         custom_data["fg_qty_calculated"] = custom_data["fg_qty"].where(
#             custom_data["invoice_type_desc"].isin([
#                 "FG - SALES INVOICE",
#                 "ADVANCE BOOKING-SALES INVOICE",
#                 "AMSTRADSCH - SALES INVOICE",
#             ]),
#             0,
#         )
#         # Group each invoice + model.
#         # This retains models appearing only in SRT or other invoice types.
#         modelwise_df = (
#             custom_data.groupby(
#                 ["commercial_invoice_no", "item_code"],
#                 as_index=False,
#                 sort=False,
#                 dropna=False,
#             )
#             .agg(
#                 customer_name=(
#                     "customer_name", "first"
#                 ) if "customer_name" in custom_data.columns else (
#                     "commercial_invoice_no", "first"
#                 ),
#                 group_name=(
#                     "group_name", "first"
#                 ) if "group_name" in custom_data.columns else (
#                     "commercial_invoice_no", "first"
#                 ),
#                 cust_city_name=(
#                     "cust_city_name", "first"
#                 ) if "cust_city_name" in custom_data.columns else (
#                     "commercial_invoice_no", "first"
#                 ),
#                 fg_qty=("fg_qty_calculated", "sum"),
#             )
#         )

#         # Join unique values
#         def join_unique(series):
#             values = series.dropna().astype(str).str.strip()
#             values = values[values != ""]
#             return ", ".join(values.drop_duplicates())

#         # Combine models and corresponding FG quantities invoice-wise
#         grouped_df = (
#             modelwise_df.groupby(
#                 "commercial_invoice_no",
#                 as_index=False,
#                 sort=False,
#                 dropna=False,
#             )
#             .agg(
#                 customer_name=("customer_name", "first"),
#                 group_name=("group_name", join_unique),
#                 cust_city_name=("cust_city_name", "first"),
#                 item_code=("item_code", join_unique),
#                 fg_qty=(
#                     "fg_qty",
#                     lambda s: ", ".join(
#                         str(int(v)) if float(v).is_integer() else str(v)
#                         for v in s
#                     ),
#                 ),
#             )
#         )

#         # Arrange output columns
#         output_cols = [
#             "customer_name",
#             "commercial_invoice_no",
#             "item_code",
#             "group_name",
#             "cust_city_name",
#             "fg_qty",
#         ]

#         grouped_df = grouped_df[
#             [col for col in output_cols if col in grouped_df.columns]
#         ]

#         # Upload to Google Sheets
#         spreadsheet = connect_gsheet()

#         if grouped_df.empty:
#             show_popup("No records found to upload.", type="warning")
#             return False

#         prepared_df = grouped_df.fillna("")
#         data_to_write = (
#             [prepared_df.columns.tolist()]
#             + prepared_df.astype(str).values.tolist()
#         )

#         try:
#             worksheet = spreadsheet.worksheet(target_sheet_name)
#         except Exception:
#             worksheet = spreadsheet.add_worksheet(
#                 title=target_sheet_name,
#                 rows=max(len(data_to_write) + 10, 100),
#                 cols=max(len(data_to_write[0]), 10),
#             )

#         worksheet.clear()
#         worksheet.update(
#             range_name="A1",
#             values=data_to_write,
#             value_input_option="RAW",
#         )

#         st.cache_data.clear()

#         show_popup(
#             f"Successfully uploaded {len(grouped_df)} invoices "
#             f"to '{target_sheet_name}'!",
#             type="success",
#         )

#         return True

#     except Exception as e:
#         import traceback
#         traceback.print_exc()

#         show_popup(
#             f"Error in upload_customised_report function: {e}",
#             type="error",
#         )
#         return False


# # def upload_customised_report(uploaded_customised_file, target_sheet_name):
# #     try:
# #         custom_data = pd.read_excel(uploaded_customised_file)
        
# #         # Clean column names
# #         custom_data.columns = (
# #             custom_data.columns.str.lower()
# #             .str.strip()
# #             .str.replace(" ", "_")
# #             .str.replace(".", "", regex=False)
# #         )

# #         # ── EXCLUDE SUMMARY / COUNT ROWS ─────────────────────────────────────
# #         first_col = custom_data.columns[0]
# #         count_mask = custom_data[first_col].astype(str).str.lower().str.contains("count", na=False)
# #         custom_data = custom_data[~count_mask]
        
# #         selected_cols = ["customer_name", "commercial_invoice_no", "item_code", "group_name", "cust_city_name"] 
# #         custom_data = custom_data[[col for col in selected_cols if col in custom_data.columns]]

# #         # Helper to join unique, non-null values with commas
# #         def join_unique(series):
# #             unique_vals = series.dropna().astype(str).str.strip().unique()
# #             unique_vals = [val for val in unique_vals if val != ""]
# #             return ", ".join(unique_vals)

# #         # Group by commercial_invoice_no and aggregate other columns
# #         grouped_df = (
# #             custom_data.groupby("commercial_invoice_no", as_index=False)
# #             .agg(join_unique)
# #         )

# #         # ── Replace / Populate Target Worksheet ───────────────────
# #         spreadsheet = connect_gsheet()
        
# #         try:
# #             worksheet = spreadsheet.worksheet(target_sheet_name)
# #             worksheet.clear()
# #         except Exception:
# #             rows_needed = str(max(len(grouped_df) + 10, 100))
# #             cols_needed = str(max(len(grouped_df.columns) + 2, 10))
# #             worksheet = spreadsheet.add_worksheet(title=target_sheet_name, rows=rows_needed, cols=cols_needed)

# #         prepared_df = grouped_df.fillna("")
# #         data_to_write = [prepared_df.columns.tolist()] + prepared_df.astype(str).values.tolist()

# #         worksheet.update("A1", data_to_write)

# #         st.cache_data.clear()
# #         show_popup(f"Successfully overwritten '{target_sheet_name}'!", type="success")
# #         return True  # Return True instead of grouped_df

# #     except Exception as e:
# #         print(f"Error in upload_customised_report function: {e}")
# #         show_popup(f"Error in upload_customised_report function: {e}", type="error")
# #         return False  # Return False instead of None


# # def upload_inward_data_excel(
# #     uploaded_file, target_sheet_name: str):
# #   try:
# #     # ── 1. Read Excel file into Pandas DataFrame ─────────────────────────
# #     df = pd.read_excel(uploaded_file)

# #     # Standardize column names
# #     df.columns = [
# #         str(col)
# #         .strip()
# #         .lower()
# #         .replace(" ", "_")
# #         .replace(".", "")
# #         .replace("(", "")
# #         .replace(")", "")
# #         for col in df.columns
# #     ]
    
# #     selected_columns = [
# #         "location_name",
# #         "grn_no",
# #         "grn_document_no",
# #         "grn_document_date",
# #         "item_category",
# #         "supplier_name",
# #         "challan_no",
# #         "challan_date",
# #         "grn_qty",
# #         "group_display_name",
# #         "basic",
# #         "cgst_input_9%",
# #         "igst_input_18%",
# #         "sgst_input_9%",
# #         "total",
# #         "transporter_name",
# #         "vehicle_no",
# #         "vehicle_type",
# #         "approx_distance",
# #     ]

# #     # Ensure all selected columns exist in incoming dataframe
# #     for col in selected_columns:
# #       if col not in df.columns:
# #         df[col] = ""

# #     # ── EXCLUDE SUMMARY / COUNT ROWS ─────────────────────────────────────
# #     first_col = df.columns[0]
# #     count_mask = (
# #         df[first_col].astype(str).str.lower().str.contains("count", na=False)
# #     )
# #     df = df[~count_mask]

# #     # Convert dates and drop invalid/empty date rows
# #     parsed_dates = pd.to_datetime(
# #         df["grn_document_date"], format="%d/%m/%Y", errors="coerce"
# #     )

# #     if parsed_dates.isna().all():
# #       parsed_dates = pd.to_datetime(
# #           df["grn_document_date"], errors="coerce"
# #       )

# #     valid_date_mask = parsed_dates.notna()
# #     df = df[valid_date_mask].copy()

# #     if df.empty:
# #       show_popup(
# #           "No valid transaction rows found after dropping count/summary rows.",
# #           type="error",
# #       )
# #       return False

# #     # Filter to selected target columns & format grn_document_no strictly
# #     df = df[selected_columns]

# #     # Clean grn_document_no (handle float conversions like 1001.0 -> '1001')
# #     def clean_doc_no(val):
# #       val_str = str(val).strip()
# #       if val_str.endswith(".0"):
# #         val_str = val_str[:-2]
# #       return val_str

# #     df["grn_document_no"] = df["grn_document_no"].apply(clean_doc_no)

# #     # ── GROUPBY AGGREGATION ──────────────────────────────────────────────
# #     numeric_cols = [
# #         "grn_qty",
# #         "basic",
# #         "cgst_input_9%",
# #         "igst_input_18%",
# #         "sgst_input_9%",
# #         "total",
# #     ]
# #     string_cols = [
# #         "location_name",
# #         "grn_no",
# #         "grn_document_no",
# #         "grn_document_date",
# #         "item_category",
# #         "supplier_name",
# #         "challan_no",
# #         "challan_date",
# #         "group_display_name",
# #         "transporter_name",
# #         "vehicle_no",
# #         "vehicle_type",
# #         "approx_distance",
# #     ]

# #     # Ensure numeric columns are coerced properly before summing
# #     for col in numeric_cols:
# #       df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0)

# #     # Helper function to join distinct non-null string values with comma
# #     def unique_join(series):
# #       unique_vals = [
# #           str(v).strip() for v in series.dropna().unique() if str(v).strip() != ""
# #       ]
# #       return ", ".join(unique_vals)

# #     # Build aggregation mapping
# #     agg_dict = {col: "sum" for col in numeric_cols}
# #     agg_dict.update({col: unique_join for col in string_cols if col != "grn_document_no"})

# #     # Apply GroupBy on grn_document_no
# #     df = df.groupby("grn_document_no", as_index=False).agg(agg_dict)

# #     # Re-parse grn_document_date post aggregation (take the first date if multiple exist)
# #     df["grn_document_date"] = df["grn_document_date"].apply(
# #         lambda x: str(x).split(",")[0].strip() if x else ""
# #     )

# #     prefix_series = df["grn_no"].astype(str).str.split("-").str[0].str.strip()
# #     category_map = {"0500": "purchase", "0501": "srt"}
# #     df["purchaseorsrt"] = prefix_series.map(category_map).fillna("")

# #     parsed_dates = pd.to_datetime(
# #         df["grn_document_date"], format="%d/%m/%Y", errors="coerce"
# #     )
# #     if parsed_dates.isna().all():
# #       parsed_dates = pd.to_datetime(
# #           df["grn_document_date"], errors="coerce"
# #       )

# #     # ── Connect to Google Sheets ──────────────────────────────────────────
# #     spreadsheet = connect_gsheet()

# #     # Add Unique ID, Processed Month, and Formatting
# #     df.insert(0, "id", [uuid.uuid4().hex for _ in range(len(df))])
# #     df["month"] = parsed_dates.dt.strftime("%b-%y")
# #     df["created_date"] = date.today().strftime("%Y-%m-%d")
# #     df["grn_document_date"] = parsed_dates.dt.strftime("%d/%m/%Y")

# #     # ── 3. Target Worksheet Setup & Strict Deduplication Check ──────────
# #     try:
# #       worksheet = spreadsheet.worksheet(target_sheet_name)
# #       all_rows = gsheet_call(lambda: worksheet.get_all_values())
# #     except gspread.exceptions.WorksheetNotFound:
# #       worksheet = spreadsheet.add_worksheet(
# #           title=target_sheet_name, rows=1000, cols=len(df.columns) + 2
# #       )
# #       all_rows = []

# #     existing_invoices = set()

# #     if len(all_rows) > 1:
# #       # Normalize headers from Google Sheet
# #       headers_lower = [str(h).strip().lower() for h in all_rows[0]]
# #       if "grn_document_no" in headers_lower:
# #         tax_inv_col_idx = headers_lower.index("grn_document_no")
        
# #         # Build set of existing cleaned grn_document_no values
# #         for row in all_rows[1:]:
# #           if len(row) > tax_inv_col_idx:
# #             raw_val = str(row[tax_inv_col_idx]).strip()
# #             if raw_val:
# #               existing_invoices.add(clean_doc_no(raw_val))

# #     # ── Filter out duplicate grn_document_no rows ────────────────────────
# #     initial_count = len(df)
    
# #     # Strictly match normalized strings
# #     df = df[~df["grn_document_no"].apply(clean_doc_no).isin(existing_invoices)].copy()

# #     skipped_count = initial_count - len(df)

# #     if df.empty:
# #       msg = (
# #           f"All {skipped_count} record(s) in this file already exist in"
# #           f" '{target_sheet_name}'. No new records added."
# #       )
# #       show_popup(msg, type="warning")
# #       st.warning(msg)
# #       return True

# #     # Clean NaN/NaT values for JSON compatibility
# #     df = df.replace({np.nan: None})
# #     new_rows = df.where(df.notnull(), "").values.tolist()

# #     # ── 4. Write Data Back to Google Sheet ───────────────────────────────
# #     if len(all_rows) > 0:
# #       worksheet.append_rows(new_rows, value_input_option="RAW")
# #     #   worksheet.append_rows(new_rows, value_input_option="USER_ENTERED")
# #     else:
# #       headers = df.columns.tolist()
# #       worksheet.clear()
# #       worksheet.update(
# #           [headers] + new_rows, value_input_option="RAW"
# #         #   [headers] + new_rows, value_input_option="USER_ENTERED"
# #       )

# #     st.cache_data.clear()

# #     uploaded_months = df["month"].dropna().unique().tolist()
# #     success_msg = (
# #         f"Successfully appended {len(df)} new record(s) for month(s):"
# #         f" {', '.join(uploaded_months)}!"
# #     )
# #     if skipped_count > 0:
# #       success_msg += (
# #           f" (Skipped {skipped_count} existing duplicate invoice(s)).")

# #     show_popup(success_msg, type="success")
# #     st.success(success_msg)
# #     return True

# #   except Exception as e:
# #     show_popup(f"Error processing file upload: {str(e)}", type="error")
# #     print(f"Upload Error: {e}")
# #     return False



# def upload_inward_data_excel(uploaded_file, target_sheet_name: str):
#     # Clear the missing-models report from a previous upload.
#     st.session_state.pop("purchase_upload_missing_report", None)

#     try:
#         # ── 1. Read Excel file ──────────────────────────────────────────
#         df = pd.read_excel(uploaded_file)

#         # Standardize column names
#         df.columns = [
#             str(col)
#             .strip()
#             .lower()
#             .replace(" ", "_")
#             .replace(".", "")
#             .replace("(", "")
#             .replace(")", "")
#             for col in df.columns
#         ]

#         selected_columns = [
#             "location_name",
#             "grn_no",
#             "grn_document_no",
#             "grn_document_date",
#             "item_code",
#             "item_category",
#             "supplier_name",
#             "challan_no",
#             "challan_date",
#             "grn_qty",
#             "group_display_name",
#             "basic",
#             "cgst_input_9%",
#             "igst_input_18%",
#             "sgst_input_9%",
#             "total",
#             "transporter_name",
#             "vehicle_no",
#             "vehicle_type",
#             "approx_distance",
#         ]

#         # Ensure all selected columns exist
#         for col in selected_columns:
#             if col not in df.columns:
#                 df[col] = ""

#         # ── 2. Remove summary/count rows ───────────────────────────────
#         first_col = df.columns[0]
#         count_mask = (
#             df[first_col]
#             .astype(str)
#             .str.lower()
#             .str.contains("count", na=False)
#         )
#         df = df[~count_mask].copy()

#         # Parse GRN document dates
#         parsed_dates = pd.to_datetime(
#             df["grn_document_date"],
#             format="%d/%m/%Y",
#             errors="coerce",
#         )

#         if parsed_dates.isna().all():
#             parsed_dates = pd.to_datetime(
#                 df["grn_document_date"], errors="coerce"
#             )

#         df = df[parsed_dates.notna()].copy()

#         if df.empty:
#             show_popup(
#                 "No valid transaction rows found after dropping "
#                 "count/summary rows.",
#                 type="error",
#             )
#             return False

#         df = df[selected_columns].copy()

#         # ── 3. Clean GRN document numbers ───────────────────────────────
#         def clean_doc_no(val):
#             val_str = str(val).strip()
#             if val_str.endswith(".0"):
#                 val_str = val_str[:-2]
#             return val_str

#         df["grn_document_no"] = (
#             df["grn_document_no"].apply(clean_doc_no)
#         )

#         # ── 4. Convert numeric columns ─────────────────────────────────
#         numeric_cols = [
#             "grn_qty",
#             "basic",
#             "cgst_input_9%",
#             "igst_input_18%",
#             "sgst_input_9%",
#             "total",
#         ]

#         for col in numeric_cols:
#             df[col] = pd.to_numeric(
#                 df[col], errors="coerce"
#             ).fillna(0)

#         # Normalize item and category fields
#         for col in [
#             "item_code",
#             "item_category",
#             "group_display_name",
#         ]:
#             df[col] = (
#                 df[col]
#                 .fillna("")
#                 .astype(str)
#                 .str.strip()
#             )

#         # ── 5. Item-wise quantities for ALL item codes ─────────────────────

#         # Normalize category values: Finished Goods / finished_goods
#         category_normalized = (
#             df["item_category"]
#             .str.casefold()
#             .str.replace(r"[\s-]+", "_", regex=True)
#         )

#         finished_goods_mask = (
#             category_normalized == "finished_goods"
#         )

#         # Keep all valid item codes from every category.
#         # Quantity is actual grn_qty for Finished Goods and 0 otherwise.
#         itemwise_df = df.loc[
#             df["item_code"].ne("")
#             & df["item_code"].str.casefold().ne("nan"),
#             ["grn_document_no", "item_code", "grn_qty"],
#         ].copy()

#         # Set quantity to zero for non-Finished Goods rows.
#         itemwise_df["fg_qty_custom"] = (
#             itemwise_df["grn_qty"].where(
#                 finished_goods_mask.loc[itemwise_df.index],
#                 0,
#             )
#         )

#         # Combine duplicate item codes within each GRN.
#         # Finished Goods quantities are summed; other categories contribute 0.
#         itemwise_df = (
#             itemwise_df
#             .groupby(
#                 ["grn_document_no", "item_code"],
#                 as_index=False,
#                 sort=False,
#             )["fg_qty_custom"]
#             .sum()
#         )

#         # Format quantities without unnecessary decimal places.
#         def format_qty(value):
#             value = float(value)
#             return (
#                 str(int(value))
#                 if value.is_integer()
#                 else str(value)
#             )

#         # Build aligned item codes and item-wise quantities.
#         itemwise_summary = (
#             itemwise_df
#             .groupby(
#                 "grn_document_no",
#                 as_index=False,
#                 sort=False,
#             )
#             .agg(
#                 item_code=(
#                     "item_code",
#                     lambda s: ", ".join(s.astype(str)),
#                 ),
#                 fg_qty_custom=(
#                     "fg_qty_custom",
#                     lambda s: ", ".join(s.map(format_qty)),
#                 ),
#             )
#         )

#         # ── 6. Aggregate the main data by GRN document ──────────────────
#         string_cols = [
#             "location_name",
#             "grn_no",
#             "grn_document_no",
#             "grn_document_date",
#             "item_category",
#             "supplier_name",
#             "challan_no",
#             "challan_date",
#             "group_display_name",
#             "transporter_name",
#             "vehicle_no",
#             "vehicle_type",
#             "approx_distance",
#         ]

#         def unique_join(series):
#             unique_vals = [
#                 str(v).strip()
#                 for v in series.dropna().unique()
#                 if str(v).strip() != ""
#             ]
#             return ", ".join(unique_vals)

#         agg_dict = {
#             col: "sum" for col in numeric_cols
#         }
#         agg_dict.update({
#             col: unique_join
#             for col in string_cols
#             if col != "grn_document_no"
#         })

#         df = (
#             df.groupby(
#                 "grn_document_no",
#                 as_index=False,
#                 sort=False,
#             )
#             .agg(agg_dict)
#         )

#         # Merge Finished Goods item-wise details
#         df = df.merge(
#             itemwise_summary,
#             on="grn_document_no",
#             how="left",
#         )

#         # Blank item details where the GRN has no Finished Goods items
#         df["item_code"] = df["item_code"].fillna("")
#         df["fg_qty_custom"] = (
#             df["fg_qty_custom"].fillna("")
#         )

#         # Use the first date if multiple dates were joined
#         df["grn_document_date"] = (
#             df["grn_document_date"]
#             .apply(
#                 lambda x: str(x).split(",")[0].strip()
#                 if x else ""
#             )
#         )

#         # Derive purchase/SRT category
#         prefix_series = (
#             df["grn_no"]
#             .astype(str)
#             .str.split("-")
#             .str[0]
#             .str.strip()
#         )

#         category_map = {
#             "0500": "purchase",
#             "0501": "srt",
#         }

#         df["purchaseorsrt"] = (
#             prefix_series.map(category_map).fillna("")
#         )

#         # Parse dates after aggregation
#         parsed_dates = pd.to_datetime(
#             df["grn_document_date"],
#             format="%d/%m/%Y",
#             errors="coerce",
#         )

#         if parsed_dates.isna().all():
#             parsed_dates = pd.to_datetime(
#                 df["grn_document_date"],
#                 errors="coerce",
#             )

#         # ── 7. Connect to Google Sheets ────────────────────────────────
#         spreadsheet = connect_gsheet()

#         df.insert(
#             0,
#             "id",
#             [uuid.uuid4().hex for _ in range(len(df))],
#         )

#         df["month"] = parsed_dates.dt.strftime("%b-%y")
#         df["created_date"] = date.today().strftime("%Y-%m-%d")
#         df["grn_document_date"] = parsed_dates.dt.strftime(
#             "%d/%m/%Y"
#         )


#         # ── 7A. Calculate budgeted freight cost ────────────────────────
#         df, missing_df = calculate_budgeted_freight(
#             df=df,
#             spreadsheet=spreadsheet,
#             invoice_column="grn_document_no",
#             custom_df=None,  # Change if your mapping sheet is different
#             freight_sheet_name=purchase_freight_db,
#             return_missing=True,
#         )

#         # ── 7B. Missing-models report (FINISHED_GOODS items whose model
#         #        is not in the purchase freight sheet). Covers every GRN
#         #        in the uploaded file, including duplicates skipped below.
#         try:
#             create_missing_models_report(
#                 missing_df=missing_df,
#                 source_df=df,
#                 target_sheet_name=target_sheet_name,
#                 freight_sheet_name=purchase_freight_db,
#                 invoice_column="grn_document_no",
#                 date_column="grn_document_date",
#                 state_key="purchase_upload_missing_report",
#                 source_label="upload",
#             )
#         except Exception as e:
#             st.warning(f"Could not build missing-models report: {e}")



#         # ── 8. Target worksheet and duplicate checking ─────────────────
#         try:
#             worksheet = spreadsheet.worksheet(
#                 target_sheet_name
#             )
#             all_rows = gsheet_call(
#                 lambda: worksheet.get_all_values()
#             )
#         except gspread.exceptions.WorksheetNotFound:
#             worksheet = spreadsheet.add_worksheet(
#                 title=target_sheet_name,
#                 rows=1000,
#                 cols=len(df.columns) + 2,
#             )
#             all_rows = []

#         existing_invoices = set()

#         if len(all_rows) > 1:
#             headers_lower = [
#                 str(h).strip().lower()
#                 for h in all_rows[0]
#             ]

#             if "grn_document_no" in headers_lower:
#                 grn_col_idx = headers_lower.index(
#                     "grn_document_no"
#                 )

#                 for row in all_rows[1:]:
#                     if len(row) > grn_col_idx:
#                         raw_val = str(
#                             row[grn_col_idx]
#                         ).strip()

#                         if raw_val:
#                             existing_invoices.add(
#                                 clean_doc_no(raw_val)
#                             )

#         initial_count = len(df)

#         df = df[
#             ~df["grn_document_no"]
#             .apply(clean_doc_no)
#             .isin(existing_invoices)
#         ].copy()

#         skipped_count = initial_count - len(df)

#         if df.empty:
#             msg = (
#                 f"All {skipped_count} record(s) in this file "
#                 f"already exist in '{target_sheet_name}'. "
#                 "No new records added."
#             )
#             show_popup(msg, type="warning")
#             st.warning(msg)
#             return True

#         # ── 9. Prepare and write rows ─────────────────────────────────
#         df = df.replace({np.nan: None})
#         new_rows = df.where(df.notnull(), "").values.tolist()

#         if len(all_rows) > 0:
#             worksheet.append_rows(
#                 new_rows,
#                 value_input_option="RAW",
#             )
#         else:
#             headers = df.columns.tolist()
#             worksheet.clear()
#             worksheet.update(
#                 [headers] + new_rows,
#                 value_input_option="RAW",
#             )

#         st.cache_data.clear()

#         uploaded_months = (
#             df["month"].dropna().unique().tolist()
#         )

#         success_msg = (
#             f"Successfully appended {len(df)} new record(s) "
#             f"for month(s): {', '.join(uploaded_months)}!"
#         )

#         if skipped_count > 0:
#             success_msg += (
#                 f" (Skipped {skipped_count} existing "
#                 "duplicate invoice(s))."
#             )

#         show_popup(success_msg, type="success")
#         st.success(success_msg)
#         return True

#     except Exception as e:
#         show_popup(
#             f"Error processing file upload: {str(e)}",
#             type="error",
#         )
#         print(f"Upload Error: {e}")
#         return False


# # WITH CREATED DATE:

# def missing_updates(
#     from_date=None,
#     to_date=None,
#     filter_locations=None,
#     invoice_dt_col : str = "invoice_date_col",
#     target_sheet_name: str = None,
# ):

#   try:
#     if not target_sheet_name:
#         raise ValueError(
#             "target_sheet_name is required (use a sheet name from secrets.toml)."
#         )

#     # 1. Fetch data from Google Sheet
#     spreadsheet = connect_gsheet()
#     worksheet = spreadsheet.worksheet(target_sheet_name)
#     records = gsheet_call(lambda: worksheet.get_all_records())

#     if not records:
#       show_popup("No records found in the sheet.", type="warning")
#       return pd.DataFrame()

#     df = pd.DataFrame(records)

#     # Standardize column names
#     df.columns = [str(col).strip().lower() for col in df.columns]

#     # Ensure required columns exist
#     required_cols = ["created_date", "location_name"]
#     for col in required_cols:
#       if col not in df.columns:
#         show_popup(f"Missing required column: '{col}'", type="error")
#         return pd.DataFrame()

#     # 2. Parse dates safely
#     df["created_date_parsed"] = pd.to_datetime(
#         df["created_date"], errors="coerce"
#     ).dt.date

#     # Parse invoice_doc_date in dd/mm/YYYY format
#     df["invoice_date_parsed"] = pd.to_datetime(
#         df[invoice_dt_col].astype(str).str.strip(),
#         format="%d/%m/%Y",
#         errors="coerce"
#     ).dt.date

#     parsed_from = pd.to_datetime(from_date).date() if from_date else None
#     parsed_to = pd.to_datetime(to_date).date() if to_date else None

#     # 3. Apply Optional Date Range Filter
#     if parsed_from and parsed_to:
#       df = df[
#           (df["invoice_date_parsed"] >= parsed_from)
#           & (df["invoice_date_parsed"] <= parsed_to)
#       ]
#     elif parsed_from:
#       df = df[df["invoice_date_parsed"] >= parsed_from]
#     elif parsed_to:
#       df = df[df["invoice_date_parsed"] <= parsed_to]

#     # 4. Apply Optional Location Filter (Multiple locations support)
#     if filter_locations:
#       if isinstance(filter_locations, str):
#         filter_locations = [filter_locations]

#       clean_locations = [
#           str(loc).strip().lower()
#           for loc in filter_locations
#           if str(loc).strip()
#       ]
#       if clean_locations:
#         df = df[
#             df["location_name"]
#             .astype(str)
#             .str.strip()
#             .str.lower()
#             .isin(clean_locations)
#         ]

#     # 5. Filter for records created at least 3 days prior to today
#     cutoff_date = date.today() - timedelta(days=4)
#     df = df[df["created_date_parsed"] <= cutoff_date]

#     # 6. Editable columns list (Fixed missing comma after "bill_receiving_status")
#     editable_columns = [
#         "provisional_freight_amount",
#         "lr_charges",
#         "loading_charges",
#         "unloading_charges",
#         "detension_charges",
#         "point_charges",
#         "po_no",
#         "bill_no",
#         "bill_date",
#         "bill_receiving_status",
#         "remark",
#     ]

#     # Check which editable columns exist in the DataFrame
#     existing_editable_cols = [c for c in editable_columns if c in df.columns]

#     if not existing_editable_cols:
#       show_popup(
#           "No editable columns found in dataset to evaluate missing updates.",
#           type="warning",
#       )
#       return pd.DataFrame()

#     # 7. Create a boolean mask where ALL editable columns must be empty or 0
#     # Start with True for all rows
#     missing_mask = pd.Series(True, index=df.index)

#     for col in existing_editable_cols:
#       # Convert series to clean strings for standard comparison
#       str_val = df[col].astype(str).str.strip().str.lower()

#       # Column is considered empty if it is NaN, empty string, 'none', 'nan', '0', or '0.0'
#       col_empty_or_zero = (
#           df[col].isna()
#           | (str_val == "")
#           | (str_val == "none")
#           | (str_val == "nan")
#           | (str_val == "0")
#           | (str_val == "0.0")
#           | (df[col] == 0)
#       )

#       # Accumulate using AND logic (&): every editable field must be empty or 0
#       missing_mask = missing_mask & col_empty_or_zero

#     # Filter dataset for records where ALL editable fields are missing/unupdated
#     missing_updates_df = df[missing_mask].copy()

#     # Cleanup temporary helper column
#     missing_updates_df.drop(
#         columns=["created_date_parsed"], inplace=True, errors="ignore"
#     )

#     if missing_updates_df.empty:
#       show_popup(
#           "No missing updates found matching your criteria.", type="info"
#       )

#     return missing_updates_df

#   except Exception as e:
#     print(f"Error in missing_updates function: {e}")
#     show_popup(f"Error in missing_updates function: {e}", type="error")
#     return pd.DataFrame()

