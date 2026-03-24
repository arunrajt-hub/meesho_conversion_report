"""
Meesho Conversion Report
Loads the DRS report, calculates daywise conversion per Location, pushes to Google Sheets.
Conversion = (Waybills with Status=DEL) / (Total Waybills) for each Location + DRS Date.

When run with --sheet, also sends Conversion, Delivered, UN-DEL > 3 Attempts, AGEING to WhatsApp.
Use --no-whatsapp to skip WhatsApp.

Source: Shared Drive folder (set MEESHO_DRS_DRIVE_FOLDER_ID) or local Downloads/script dir.
Anyone can drop drs_report*.xlsx in the Shared Drive folder and run the script.

Usage:
    python meesho_conversion_report.py --sheet
    python meesho_conversion_report.py --sheet --drive-folder FOLDER_ID
    python meesho_conversion_report.py --sheet --no-whatsapp   # Skip WhatsApp
    python meesho_conversion_report.py --output conversion.csv
"""

import argparse
import os
from datetime import date
from pathlib import Path

try:
    import pandas as pd
except ImportError:
    print("Install: pip install pandas openpyxl")
    raise

DOWNLOADS = Path.home() / "Downloads"
SCRIPT_DIR = Path(__file__).resolve().parent
SERVICE_ACCOUNT_FILE = SCRIPT_DIR / "service_account_key.json"
SPREADSHEET_ID = "1qnqzVf-S41F4S6DN8CRtXVgk-BcsaW377aVVEyFrnzg"
WORKSHEET_NAME = "Conversion"
DELIVERED_WORKSHEET_NAME = "Delivered"
UNDEL_AGEING_WORKSHEET_NAME = "UN-DEL Ageing"
UNDEL_GT3_WORKSHEET_NAME = "UN-DEL > 3 Attempts"
AGEING_WORKSHEET_NAME = "AGEING"
AGEING_GT7_WORKSHEET_NAME = "AGEING > 7 days"
RAW_WORKSHEET_NAME = "DRS_Data"  # Full Excel data


def _fmt_pct(x) -> str:
    """Format conversion as percentage string."""
    return f"{float(x) * 100:.2f}%" if pd.notna(x) else ""


def _order_by_location(pivot: pd.DataFrame, loc_col: str) -> pd.DataFrame:
    """Sort pivot rows by the last numeric column (Average/Total) descending."""
    numeric_cols = [c for c in pivot.columns if c != loc_col and pd.api.types.is_numeric_dtype(pivot[c])]
    if not numeric_cols:
        return pivot
    sort_col = numeric_cols[-1]
    return pivot.sort_values(sort_col, ascending=False, na_position="last").reset_index(drop=True)


def compute_daywise_conversion(df: pd.DataFrame) -> pd.DataFrame:
    """
    Daywise conversion per Location with Total row/column (weighted average).
    Value = (Count Waybill No where Status=DEL) / (Count Waybill No) for each Location + DRS Date.
    Output: Location | 01-Mar | 02-Mar | ... | Total (row-wise weighted avg), plus Total row (col-wise).
    """
    df = df.copy()
    df["DRS_Date"] = pd.to_datetime(df["DRS Date"]).dt.date
    df["DRS_Date_Label"] = pd.to_datetime(df["DRS Date"]).dt.strftime("%d-%b")
    loc_col = "Location"
    if loc_col not in df.columns:
        raise ValueError(f"Column '{loc_col}' not found")
    if "Status" not in df.columns:
        raise ValueError("Column 'Status' not found")
    agg = df.groupby([loc_col, "DRS_Date", "DRS_Date_Label"]).agg(
        total=("Waybill No", "count"),
        del_count=("Status", lambda s: s.astype(str).str.upper().str.strip().eq("DEL").sum()),
    ).reset_index()
    agg["conversion"] = agg["del_count"] / agg["total"].replace(0, pd.NA)
    date_order = agg.drop_duplicates("DRS_Date_Label").set_index("DRS_Date_Label")["DRS_Date"].to_dict()
    date_cols = sorted(
        agg["DRS_Date_Label"].unique(),
        key=lambda x: date_order.get(x, pd.Timestamp.min),
    )
    # Pivot: Location as rows, DRS dates as columns
    pivot = agg.pivot(index=loc_col, columns="DRS_Date_Label", values="conversion").reset_index()
    pivot = pivot[[loc_col] + date_cols]
    # Weighted avg per location (across all days) -> Total column
    loc_totals = agg.groupby(loc_col).agg(total=("total", "sum"), del_count=("del_count", "sum")).reset_index()
    loc_totals["Average"] = loc_totals["del_count"] / loc_totals["total"]
    loc_totals = loc_totals.set_index(loc_col)["Average"]
    pivot["Average"] = pivot[loc_col].map(loc_totals)
    pivot = _order_by_location(pivot, loc_col)
    # Weighted avg per day (across all locations) -> Average row
    day_totals = agg.groupby("DRS_Date_Label").agg(total=("total", "sum"), del_count=("del_count", "sum")).reset_index()
    day_totals["conv"] = day_totals["del_count"] / day_totals["total"]
    day_totals = day_totals.set_index("DRS_Date_Label")["conv"]
    avg_row = {"Location": "Average"}
    for col in date_cols:
        avg_row[col] = day_totals.get(col, pd.NA)
    grand_total = agg["del_count"].sum() / agg["total"].sum()
    avg_row["Average"] = grand_total
    pivot = pd.concat([pivot, pd.DataFrame([avg_row])], ignore_index=True)
    # Format as percentage strings
    for col in date_cols + ["Average"]:
        pivot[col] = pivot[col].apply(_fmt_pct)
    return pivot


def _find_col(df: pd.DataFrame, candidates: list[str]) -> str | None:
    """Return first matching column (case-insensitive)."""
    cols_lower = {c.lower().strip(): c for c in df.columns}
    for cand in candidates:
        if cand.lower() in cols_lower:
            return cols_lower[cand.lower()]
    return None


def compute_daywise_conversion_cod(df: pd.DataFrame) -> pd.DataFrame:
    """
    COD DEL = (waybills with Status=DEL and Delivery Payment type in COD+CASH+RIDERAPP_UPI) /
              (total waybills with Delivery Payment type in COD+CASH+RIDERAPP_UPI)
    """
    pay_col = _find_col(df, ["Delivery Payment type", "Delivery Payment Type", "delivery_payment_type", "Payment Type"])
    if not pay_col:
        return pd.DataFrame()
    pay_vals = df[pay_col].astype(str).str.replace("\xa0", " ", regex=False).str.upper().str.strip()
    cod_df = df[pay_vals.isin(["COD", "CASH", "RIDERAPP_UPI", "CASH ON DELIVERY"])].copy()
    if cod_df.empty:
        return pd.DataFrame()
    return compute_daywise_conversion(cod_df)


def compute_daywise_conversion_1_attempt(df: pd.DataFrame) -> pd.DataFrame:
    """
    Daywise conversion per Location for waybills with Attempt Count = 1 only.
    Conversion = (Waybill No with Status=DEL) / (Total Waybill No) where Attempt Count == 1.
    """
    attempt_col = _find_col(df, ["Attempt Count", "attempt_count"])
    if not attempt_col:
        return pd.DataFrame()
    attempt_vals = pd.to_numeric(df[attempt_col], errors="coerce").fillna(0).astype(int)
    one_attempt_df = df[attempt_vals == 1].copy()
    if one_attempt_df.empty:
        return pd.DataFrame()
    return compute_daywise_conversion(one_attempt_df)


def _get_drs_agg(df: pd.DataFrame):
    """Shared aggregation: total and del_count per (Location, DRS_Date)."""
    df = df.copy()
    df["DRS_Date"] = pd.to_datetime(df["DRS Date"]).dt.date
    df["DRS_Date_Label"] = pd.to_datetime(df["DRS Date"]).dt.strftime("%d-%b")
    loc_col = "Location"
    if loc_col not in df.columns or "Status" not in df.columns:
        raise ValueError("Columns 'Location' and 'Status' required")
    agg = df.groupby([loc_col, "DRS_Date", "DRS_Date_Label"]).agg(
        total=("Waybill No", "count"),
        del_count=("Status", lambda s: s.astype(str).str.upper().str.strip().eq("DEL").sum()),
    ).reset_index()
    return agg


def compute_delivered_count_trend(df: pd.DataFrame) -> pd.DataFrame:
    """
    Daywise delivered count per Location.
    Value = count of Waybill No where Status=DEL for each Location + DRS Date.
    Includes Total row and Total column (sum of counts).
    """
    agg = _get_drs_agg(df)
    loc_col = "Location"
    date_order = agg.drop_duplicates("DRS_Date_Label").set_index("DRS_Date_Label")["DRS_Date"].to_dict()
    date_cols = sorted(
        agg["DRS_Date_Label"].unique(),
        key=lambda x: date_order.get(x, pd.Timestamp.min),
    )
    pivot = agg.pivot(index=loc_col, columns="DRS_Date_Label", values="del_count").reset_index()
    pivot = pivot[[loc_col] + date_cols]
    for col in date_cols:
        pivot[col] = pivot[col].fillna(0).astype(int)
    # Total column: sum per location
    loc_totals = agg.groupby(loc_col)["del_count"].sum()
    pivot["Total"] = pivot[loc_col].map(loc_totals)
    pivot = pivot.sort_values("Total", ascending=False).reset_index(drop=True)
    # Total row: sum per day
    day_totals = agg.groupby("DRS_Date_Label")["del_count"].sum()
    total_row = {"Location": "Total"}
    for col in date_cols:
        total_row[col] = day_totals.get(col, 0)
    total_row["Total"] = agg["del_count"].sum()
    pivot = pd.concat([pivot, pd.DataFrame([total_row])], ignore_index=True)
    return pivot


def compute_undel_ageing_trend(df: pd.DataFrame) -> pd.DataFrame:
    """
    Hub-wise count of Waybill No with Status=UNDEL, by Attempt Count.
    Rows: Location (hub), Columns: Attempt Count (1, 2, 3, ...), Values: count.
    """
    loc_col = "Location"
    if loc_col not in df.columns or "Status" not in df.columns or "Attempt Count" not in df.columns:
        raise ValueError("Columns 'Location', 'Status', 'Attempt Count' required")
    undel = df[df["Status"].str.upper().str.replace(" ", "") == "UNDEL"].copy()
    undel["Attempt_Count"] = undel["Attempt Count"].fillna(0).astype(int)
    agg = undel.groupby([loc_col, "Attempt_Count"])["Waybill No"].count().reset_index(name="count")
    attempt_cols = sorted(agg["Attempt_Count"].unique())
    pivot = agg.pivot(index=loc_col, columns="Attempt_Count", values="count").reset_index()
    pivot = pivot[[loc_col] + attempt_cols]
    pivot.columns = [loc_col] + [f"Attempt {c}" for c in attempt_cols]
    attempt_col_names = [f"Attempt {c}" for c in attempt_cols]
    for col in attempt_col_names:
        pivot[col] = pivot[col].fillna(0).astype(int)
    loc_totals = agg.groupby(loc_col)["count"].sum()
    pivot["Total"] = pivot[loc_col].map(loc_totals)
    pivot = _order_by_location(pivot, loc_col)
    total_row = {loc_col: "Total"}
    for i, ac in enumerate(attempt_cols):
        total_row[attempt_col_names[i]] = agg[agg["Attempt_Count"] == ac]["count"].sum()
    total_row["Total"] = agg["count"].sum()
    pivot = pd.concat([pivot, pd.DataFrame([total_row])], ignore_index=True)
    return pivot


def compute_ageing_gt7_extract(df: pd.DataFrame, today: date | None = None) -> pd.DataFrame:
    """
    UNDEL waybills with ageing > 7 days. Ageing = Today - scan time.
    Columns: S. No, Location, DRS No, Employee Name, Waybill No, Ageing days, Attempt Count, Amount payable, Delivery Payment type, is_otp_verified.
    """
    loc_col = "Location"
    scan_col = "scan time"
    req_cols = ["Location", "DRS No", "Employee Name", "Waybill No", "Attempt Count", "Amount payable", "Delivery Payment type"]
    for c in req_cols + [scan_col, "Status"]:
        if c not in df.columns:
            raise ValueError(f"Column '{c}' not found")
    today = today or date.today()
    undel = df[df["Status"].str.upper().str.replace(" ", "") == "UNDEL"].copy()
    undel["scan_dt"] = pd.to_datetime(undel[scan_col], errors="coerce")
    undel = undel[undel["scan_dt"].notna()]
    undel["Ageing days"] = (pd.Timestamp(today) - undel["scan_dt"]).dt.days
    if "is_otp_verified" not in undel.columns:
        undel["is_otp_verified"] = ""
    result = undel[undel["Ageing days"] > 7][req_cols + ["Ageing days", "is_otp_verified"]].copy()
    result = result[["Location", "DRS No", "Employee Name", "Waybill No", "Ageing days", "Attempt Count", "Amount payable", "Delivery Payment type", "is_otp_verified"]]
    result["_amt"] = pd.to_numeric(result["Amount payable"], errors="coerce").fillna(0)
    result = result.sort_values(["Ageing days", "_amt", "Location", "Waybill No"], ascending=[False, False, True, True]).drop(columns=["_amt"])
    result = result.drop_duplicates(subset=["Waybill No"], keep="first").reset_index(drop=True)
    result.insert(0, "S. No", range(1, len(result) + 1))
    return result


def compute_undel_gt3_extract(df: pd.DataFrame) -> pd.DataFrame:
    """
    Waybill No with Status=UNDEL and Attempt Count > 3.
    Columns: Location, Waybill No, DRS Date, Attempt Count, Amount payable, Delivery Payment type.
    """
    req_cols = ["Location", "Waybill No", "DRS Date", "Attempt Count", "Amount payable", "Delivery Payment type"]
    for c in req_cols:
        if c not in df.columns:
            raise ValueError(f"Column '{c}' not found")
    undel = df[df["Status"].str.upper().str.replace(" ", "") == "UNDEL"].copy()
    undel["Attempt_Count"] = pd.to_numeric(undel["Attempt Count"], errors="coerce").fillna(0).astype(int)
    result = undel[undel["Attempt_Count"] > 3][req_cols].copy()
    result["DRS Date"] = pd.to_datetime(result["DRS Date"]).dt.date
    result["_amt"] = pd.to_numeric(result["Amount payable"], errors="coerce").fillna(0)
    result = result.sort_values(["Attempt Count", "_amt", "Location", "DRS Date"], ascending=[False, False, True, True]).drop(columns=["_amt"])
    result = result.drop_duplicates(subset=["Waybill No"], keep="first").reset_index(drop=True)
    result.insert(0, "S. No", range(1, len(result) + 1))
    return result


def compute_ageing_trend(df: pd.DataFrame, today: date | None = None) -> pd.DataFrame:
    """
    Location-wise count of UNDEL shipments by ageing days.
    Ageing = Today - scan time (in days).
    Columns: 0 Days, 1 Day, ..., 14 Days, >15 Days (ageing 15+ combined), Total.
    """
    loc_col = "Location"
    scan_col = "scan time"
    if loc_col not in df.columns or "Status" not in df.columns or scan_col not in df.columns:
        raise ValueError(f"Columns '{loc_col}', 'Status', '{scan_col}' required")
    today = today or date.today()
    undel = df[df["Status"].str.upper().str.replace(" ", "") == "UNDEL"].copy()
    undel["scan_dt"] = pd.to_datetime(undel[scan_col], errors="coerce")
    undel = undel[undel["scan_dt"].notna()]
    undel["Ageing_Days"] = (pd.Timestamp(today) - undel["scan_dt"]).dt.days.clip(lower=0)
    undel = undel[undel["Ageing_Days"] >= 0]
    undel["Ageing_Bucket"] = undel["Ageing_Days"].apply(lambda d: d if d <= 14 else ">15")
    agg = undel.groupby([loc_col, "Ageing_Bucket"])["Waybill No"].count().reset_index(name="count")
    age_col_names = [f"{d} Days" for d in range(15)] + [">15 Days"]
    pivot = agg.pivot(index=loc_col, columns="Ageing_Bucket", values="count").reset_index()
    bucket_to_col = {d: f"{d} Days" for d in range(15)}
    bucket_to_col[">15"] = ">15 Days"
    pivot = pivot.rename(columns=bucket_to_col)
    for col in age_col_names:
        if col not in pivot.columns:
            pivot[col] = 0
    pivot = pivot[[loc_col] + age_col_names]
    for col in age_col_names:
        pivot[col] = pd.to_numeric(pivot[col], errors="coerce").fillna(0).astype(int)
    pivot["Total"] = pivot[age_col_names].sum(axis=1)
    pivot = pivot.sort_values("Total", ascending=False).reset_index(drop=True)
    total_row = {loc_col: "Total", **{c: pivot[c].sum() for c in age_col_names}, "Total": pivot["Total"].sum()}
    pivot = pd.concat([pivot, pd.DataFrame([total_row])], ignore_index=True)
    return pivot


def find_drs_file(input_path: str | None, drive_folder_id: str | None = None) -> Path:
    """Find DRS report - explicit path, Shared Drive (if configured), or latest in Downloads."""
    if input_path and os.path.exists(input_path):
        return Path(input_path)
    # Try Shared Drive folder (anyone can drop file there)
    folder_id = None
    try:
        from drive_source_utils import fetch_latest_file_from_drive, get_drive_folder_id
        folder_id = drive_folder_id or get_drive_folder_id("MEESHO_DRS_DRIVE_FOLDER_ID")
        if folder_id and SERVICE_ACCOUNT_FILE.exists():
            path = fetch_latest_file_from_drive(
                folder_id=folder_id,
                pattern=["drs_report*.xlsx", "query_result*.xlsx"],
                service_account_path=SERVICE_ACCOUNT_FILE,
            )
            if path:
                print(f"  Source: Shared Drive (latest drs_report or query_result)")
                return path
    except ImportError:
        pass
    # Fallback: local folders
    for folder in [DOWNLOADS, SCRIPT_DIR]:
        candidates = list(folder.glob("drs_report*.xlsx")) + list(folder.glob("query_result*.xlsx"))
        if candidates:
            return max(candidates, key=lambda p: p.stat().st_mtime)
    if input_path:
        return Path(input_path)  # Will raise when read
    raise FileNotFoundError(
        f"No drs_report*.xlsx or query_result*.xlsx found. Set MEESHO_DRS_DRIVE_FOLDER_ID or "
        f"place file in {DOWNLOADS} or {SCRIPT_DIR}"
    )


def load_drs(path: Path) -> pd.DataFrame:
    """Load DRS Excel."""
    df = pd.read_excel(path, engine="openpyxl")
    # Fix typo in column name if present
    if "Volumentric weight" in df.columns:
        df = df.rename(columns={"Volumentric weight": "Volumetric weight"})
    return df


def print_summary(df: pd.DataFrame) -> None:
    """Print summary statistics."""
    print("\n--- DRS Report Summary ---")
    print(f"  Rows: {len(df):,}")
    print(f"  Columns: {len(df.columns)}")
    if "Status" in df.columns:
        print(f"\n  Status counts:")
        for k, v in df["Status"].value_counts().items():
            print(f"    {k}: {v:,}")
    if "DRS status" in df.columns:
        print(f"\n  DRS status:")
        for k, v in df["DRS status"].value_counts().items():
            print(f"    {k}: {v:,}")
    if "Customer Name" in df.columns:
        print(f"\n  Top 5 customers by volume:")
        for k, v in df["Customer Name"].value_counts().head().items():
            print(f"    {k}: {v:,}")
    pay_col = _find_col(df, ["Delivery Payment type", "Delivery Payment Type", "delivery_payment_type"])
    if pay_col:
        print(f"\n  Delivery Payment type:")
        for k, v in df[pay_col].value_counts().items():
            print(f"    {k}: {v:,}")
        pay_norm = df[pay_col].astype(str).str.replace("\xa0", " ", regex=False).str.upper().str.strip()
        cod_mask = pay_norm.isin(["COD", "CASH", "RIDERAPP_UPI", "CASH ON DELIVERY"])
        cod_count = cod_mask.sum()
        if "Status" in df.columns:
            cod_del = (cod_mask & df["Status"].astype(str).str.upper().str.strip().eq("DEL")).sum()
            print(f"    (COD+CASH+RIDERAPP_UPI waybills: {cod_count:,}, delivered: {cod_del:,})")
        else:
            print(f"    (COD+CASH+RIDERAPP_UPI waybills: {cod_count:,})")


def _df_to_values(df: pd.DataFrame) -> list[list]:
    """Convert DataFrame to list of lists for Google Sheets update."""
    if df.empty:
        return []
    df_fill = df.fillna("").astype(str)
    header = [str(c) for c in df_fill.columns]
    data = [[str(v) for v in row] for row in df_fill.itertuples(index=False, name=None)]
    return [header] + data


def push_to_sheet(
    df: pd.DataFrame,
    spreadsheet_id: str = SPREADSHEET_ID,
    worksheet_name: str = WORKSHEET_NAME,
    raw_df: pd.DataFrame | None = None,
    delivered_df: pd.DataFrame | None = None,
    undel_ageing_df: pd.DataFrame | None = None,
    undel_gt3_df: pd.DataFrame | None = None,
    ageing_df: pd.DataFrame | None = None,
    ageing_gt7_df: pd.DataFrame | None = None,
    cod_conversion_df: pd.DataFrame | None = None,
    conv_1_attempt_df: pd.DataFrame | None = None,
) -> bool:
    """Push to Google Sheet: Conversion (all + COD + 1 Attempt), Delivered, UN-DEL Ageing, UN-DEL > 3 Attempts, AGEING, AGEING > 7 days (if provided), DRS_Data (if raw_df)."""
    try:
        import gspread
        from google.oauth2.service_account import Credentials
        from gspread_dataframe import set_with_dataframe
    except ImportError as e:
        print(f"  [ERROR] Install: pip install gspread google-auth gspread-dataframe")
        return False
    if not SERVICE_ACCOUNT_FILE.exists():
        print(f"  [ERROR] service_account_key.json not found at {SERVICE_ACCOUNT_FILE}")
        return False
    scopes = [
        "https://www.googleapis.com/auth/spreadsheets",
        "https://www.googleapis.com/auth/drive",
    ]
    creds = Credentials.from_service_account_file(str(SERVICE_ACCOUNT_FILE), scopes=scopes)
    gc = gspread.authorize(creds)
    sh = gc.open_by_key(spreadsheet_id)

    MIN_ROWS, MIN_COLS = 1000, 26  # Ensure full worksheet visible

    def _ensure_worksheet_size(ws, min_rows: int = MIN_ROWS, min_cols: int = MIN_COLS) -> None:
        """Expand worksheet if smaller than minimum so all cells are accessible."""
        try:
            if ws.row_count < min_rows or ws.col_count < min_cols:
                ws.resize(rows=max(ws.row_count, min_rows), cols=max(ws.col_count, min_cols))
        except Exception:
            pass

    # Conversion summary: main table + COD table (if provided)
    try:
        ws = sh.worksheet(worksheet_name)
    except gspread.WorksheetNotFound:
        ws = sh.sheet1
    ws.clear()
    rows = []
    rows.append(["Conversion (All)"])
    df_conv = df.rename(columns={"Location": "Conversion"}) if "Location" in df.columns else df
    rows.extend(_df_to_values(df_conv))
    if cod_conversion_df is not None and len(cod_conversion_df) > 0:
        rows.append([])
        rows.append(["Conversion (COD)"])
        cod_conv = cod_conversion_df.rename(columns={"Location": "Conversion (COD)"}) if "Location" in cod_conversion_df.columns else cod_conversion_df
        rows.extend(_df_to_values(cod_conv))
    if conv_1_attempt_df is not None and len(conv_1_attempt_df) > 0:
        rows.append([])
        rows.append(["FAD"])
        conv_1a = conv_1_attempt_df.rename(columns={"Location": "FAD"}) if "Location" in conv_1_attempt_df.columns else conv_1_attempt_df
        rows.extend(_df_to_values(conv_1a))
    if rows:
        ws.update(values=rows, range_name="A1", value_input_option="USER_ENTERED")
        # Right-align "Average" header cells
        try:
            from gspread.utils import rowcol_to_a1
            for i, row in enumerate(rows):
                if row and len(row) > 0 and str(row[-1]) == "Average":
                    row_1b, col_1b = i + 1, len(row)
                    ws.format(rowcol_to_a1(row_1b, col_1b), {"horizontalAlignment": "RIGHT"})
        except Exception:
            pass  # Formatting is best-effort
        # Conditional formatting for conversion % (red <50%, yellow 50-70%, green >70%)
        try:
            ncols = max(len(r) for r in rows if r) if rows else 1
            body = {
                "requests": [
                    {
                        "addConditionalFormatRule": {
                            "rule": {
                                "ranges": [{
                                    "sheetId": ws.id,
                                    "startRowIndex": 1,
                                    "endRowIndex": min(50, len(rows) + 1),
                                    "startColumnIndex": 1,
                                    "endColumnIndex": min(ncols, 26),
                                }],
                                "booleanRule": {
                                    "condition": {"type": "NUMBER_LESS", "values": [{"userEnteredValue": "0.5"}]},
                                    "format": {"backgroundColor": {"red": 1, "green": 0.8, "blue": 0.8}},
                                },
                            },
                            "index": 0,
                        }
                    },
                    {
                        "addConditionalFormatRule": {
                            "rule": {
                                "ranges": [{
                                    "sheetId": ws.id,
                                    "startRowIndex": 1,
                                    "endRowIndex": min(50, len(rows) + 1),
                                    "startColumnIndex": 1,
                                    "endColumnIndex": min(ncols, 26),
                                }],
                                "booleanRule": {
                                    "condition": {"type": "NUMBER_BETWEEN", "values": [{"userEnteredValue": "0.5"}, {"userEnteredValue": "0.7"}]},
                                    "format": {"backgroundColor": {"red": 1, "green": 1, "blue": 0.8}},
                                },
                            },
                            "index": 1,
                        }
                    },
                    {
                        "addConditionalFormatRule": {
                            "rule": {
                                "ranges": [{
                                    "sheetId": ws.id,
                                    "startRowIndex": 1,
                                    "endRowIndex": min(50, len(rows) + 1),
                                    "startColumnIndex": 1,
                                    "endColumnIndex": min(ncols, 26),
                                }],
                                "booleanRule": {
                                    "condition": {"type": "NUMBER_GREATER_EQ", "values": [{"userEnteredValue": "0.7"}]},
                                    "format": {"backgroundColor": {"red": 0.8, "green": 1, "blue": 0.8}},
                                },
                            },
                            "index": 2,
                        }
                    },
                ]
            }
            ws.spreadsheet.batch_update(body)
        except Exception as e:
            print(f"  [WARN] Could not apply conditional formatting: {e}")
    _ensure_worksheet_size(ws)
    print(f"  Pushed conversion ({len(df):,} + COD + 1 Attempt rows) to: {sh.title} / {ws.title}")
    # Delivered count trend
    if delivered_df is not None and len(delivered_df) > 0:
        try:
            del_ws = sh.worksheet(DELIVERED_WORKSHEET_NAME)
        except gspread.WorksheetNotFound:
            del_ws = sh.add_worksheet(title=DELIVERED_WORKSHEET_NAME, rows=50, cols=20)
        del_ws.clear()
        del_df = delivered_df.rename(columns={"Location": "Delivered"}) if "Location" in delivered_df.columns else delivered_df
        set_with_dataframe(del_ws, del_df, row=1, include_column_header=True, resize=False)
        try:
            from gspread.utils import rowcol_to_a1
            total_col = len(del_df.columns)
            if total_col > 0:
                del_ws.format(rowcol_to_a1(1, total_col), {"horizontalAlignment": "RIGHT"})
        except Exception:
            pass
        _ensure_worksheet_size(del_ws)
        print(f"  Pushed delivered count ({len(delivered_df):,} rows) to: {sh.title} / {del_ws.title}")
    # UN-DEL Ageing
    if undel_ageing_df is not None and len(undel_ageing_df) > 0:
        try:
            undel_ws = sh.worksheet(UNDEL_AGEING_WORKSHEET_NAME)
        except gspread.WorksheetNotFound:
            undel_ws = sh.add_worksheet(title=UNDEL_AGEING_WORKSHEET_NAME, rows=50, cols=20)
        undel_ws.clear()
        undel_age = undel_ageing_df.rename(columns={"Location": "UN-DEL Ageing"}) if "Location" in undel_ageing_df.columns else undel_ageing_df
        set_with_dataframe(undel_ws, undel_age, row=1, include_column_header=True, resize=False)
        _ensure_worksheet_size(undel_ws)
        print(f"  Pushed UN-DEL ageing ({len(undel_ageing_df):,} rows) to: {sh.title} / {undel_ws.title}")
    # UN-DEL > 3 Attempts
    if undel_gt3_df is not None:
        try:
            gt3_ws = sh.worksheet(UNDEL_GT3_WORKSHEET_NAME)
        except gspread.WorksheetNotFound:
            gt3_ws = sh.add_worksheet(title=UNDEL_GT3_WORKSHEET_NAME, rows=max(1000, len(undel_gt3_df) + 10), cols=10)
        gt3_ws.clear()
        set_with_dataframe(gt3_ws, undel_gt3_df, row=1, include_column_header=True, resize=False)
        print(f"  Pushed UN-DEL > 3 attempts ({len(undel_gt3_df):,} rows) to: {sh.title} / {gt3_ws.title}")
    # AGEING
    if ageing_df is not None and len(ageing_df) > 0:
        try:
            age_ws = sh.worksheet(AGEING_WORKSHEET_NAME)
        except gspread.WorksheetNotFound:
            age_ws = sh.add_worksheet(title=AGEING_WORKSHEET_NAME, rows=50, cols=30)
        age_ws.clear()
        age_df = ageing_df.rename(columns={"Location": "AGEING"}) if "Location" in ageing_df.columns else ageing_df
        set_with_dataframe(age_ws, age_df, row=1, include_column_header=True, resize=False)
        _ensure_worksheet_size(age_ws)
        print(f"  Pushed ageing ({len(ageing_df):,} rows) to: {sh.title} / {age_ws.title}")
    # AGEING > 7 days
    if ageing_gt7_df is not None:
        try:
            age7_ws = sh.worksheet(AGEING_GT7_WORKSHEET_NAME)
        except gspread.WorksheetNotFound:
            age7_ws = sh.add_worksheet(title=AGEING_GT7_WORKSHEET_NAME, rows=max(1000, len(ageing_gt7_df) + 10), cols=10)
        age7_ws.clear()
        age7_df = ageing_gt7_df.rename(columns={"Location": "AGEING > 7 days"}) if "Location" in ageing_gt7_df.columns else ageing_gt7_df
        set_with_dataframe(age7_ws, age7_df, row=1, include_column_header=True, resize=False)
        print(f"  Pushed AGEING > 7 days ({len(ageing_gt7_df):,} rows) to: {sh.title} / {age7_ws.title}")
    # Full Excel data
    if raw_df is not None and len(raw_df) > 0:
        try:
            raw_ws = sh.worksheet(RAW_WORKSHEET_NAME)
        except gspread.WorksheetNotFound:
            raw_ws = sh.add_worksheet(title=RAW_WORKSHEET_NAME, rows=max(1000, len(raw_df) + 10), cols=min(30, len(raw_df.columns) + 5))
        raw_ws.clear()
        set_with_dataframe(raw_ws, raw_df, row=1, include_column_header=True, resize=False)
        _ensure_worksheet_size(raw_ws)
        print(f"  Pushed full data ({len(raw_df):,} rows) to: {sh.title} / {raw_ws.title}")
    return True


def _col_index_to_letter(n: int) -> str:
    """1-based column index to Excel letter (1=A, 27=AA)."""
    if n < 1:
        return "A"
    s = ""
    while n > 0:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def _find_last_row_conversion_block(all_vals: list, title_row_0: int) -> int:
    """
    Last 0-based row index for a Conversion block (header + data rows including Total/Average row).
    title_row_0: 0-based row where col A is the section title (e.g. Conversion (All)).
    """
    header_row_0 = title_row_0 + 1
    j = header_row_0 + 1
    last = header_row_0
    while j < len(all_vals):
        r = all_vals[j]
        if not r or not str(r[0]).strip():
            break
        t0 = str(r[0]).strip()
        if t0 in ("Conversion (All)", "Conversion (COD)", "FAD") and j > header_row_0:
            return j - 1
        last = j
        j += 1
    return last


def _conversion_whatsapp_merged_ranges(ws, title: str) -> list[str] | None:
    """
    Build [A:Location, start:end] ranges for WhatsApp: column A + last 7 day columns + Average.
    Ranges use the same rows for header through last data row (dynamic row count).
    """
    all_vals = ws.get_all_values()
    title_row_0 = None
    for i, row in enumerate(all_vals):
        if row and str(row[0]).strip() == title:
            title_row_0 = i
            break
    if title_row_0 is None:
        print(f"    [WARN] Section '{title}' not found in Conversion sheet")
        return None
    header_row_0 = title_row_0 + 1
    if header_row_0 >= len(all_vals):
        return None
    header = list(all_vals[header_row_0])
    while header and not str(header[-1]).strip():
        header.pop()
    if len(header) < 3:
        print(f"    [WARN] Header row for '{title}' too short")
        return None
    num_cols = len(header)
    last_col_name = str(header[-1]).strip().lower()
    if last_col_name != "average":
        print(f"    [WARN] Last column expected 'Average', got '{header[-1]}' — using last column anyway")
    # Columns: 1 = name, 2..num_cols-1 = dates, num_cols = Average
    start_date_col = max(2, num_cols - 7)
    end_col = num_cols
    last_row_0 = _find_last_row_conversion_block(all_vals, title_row_0)
    header_row_1based = header_row_0 + 1
    last_row_1based = last_row_0 + 1
    sl = _col_index_to_letter(start_date_col)
    el = _col_index_to_letter(end_col)
    rh, lr = header_row_1based, last_row_1based
    left = f"A{rh}:A{lr}"
    right = f"{sl}{rh}:{el}{lr}"
    n_date_cols = end_col - start_date_col  # includes Average
    print(f"    {title}: merged {left} + {right} ({n_date_cols} cols: last 7 days + Average)")
    return [left, right]


def _send_conversion_sheets_to_whatsapp(spreadsheet_id: str) -> None:
    """Send Conversion-related sheets (Conversion, Delivered, UN-DEL > 3 Attempts, AGEING) to WhatsApp."""
    try:
        import gspread
        from google.oauth2.service_account import Credentials
        from whatsapp_sheet_image import (
            send_sheet_range_to_whatsapp,
            send_sheet_merged_ranges_to_whatsapp,
            _get_last_row_with_data,
            _get_last_col_with_data,
        )
    except ImportError:
        print("  [WARN] WhatsApp skip: install gspread google-auth, and whatsapp_sheet_image deps")
        return
    if not SERVICE_ACCOUNT_FILE.exists():
        return
    try:
        creds = Credentials.from_service_account_file(
            str(SERVICE_ACCOUNT_FILE),
            scopes=["https://www.googleapis.com/auth/spreadsheets", "https://www.googleapis.com/auth/drive"],
        )
        gc = gspread.authorize(creds)
        sh = gc.open_by_key(spreadsheet_id)
        print("-" * 40)
        print("  Sending Conversion sheets to WhatsApp...")
        # Conversion: 3 tables (All, COD, FAD) — dynamic columns: last 7 days + Average, dynamic rows
        try:
            conv_ws = sh.worksheet(WORKSHEET_NAME)
            for caption in ("Conversion (All)", "Conversion (COD)", "FAD"):
                ranges = _conversion_whatsapp_merged_ranges(conv_ws, caption)
                if not ranges:
                    continue
                print(f"    Sending {caption}...")
                send_sheet_merged_ranges_to_whatsapp(conv_ws, ranges=ranges, caption=caption)
        except Exception as e:
            print(f"    Conversion skipped: {e}")
        # Delivered
        try:
            del_ws = sh.worksheet(DELIVERED_WORKSHEET_NAME)
            last_col = _get_last_col_with_data(del_ws, 1, 15)
            rng = f"A1:{last_col}7"
            print(f"    Delivered {rng}...")
            send_sheet_range_to_whatsapp(del_ws, range=rng, caption="Delivered")
        except Exception as e:
            print(f"    Delivered skipped: {e}")
        # UN-DEL > 3 Attempts
        try:
            gt3_ws = sh.worksheet(UNDEL_GT3_WORKSHEET_NAME)
            last_row = _get_last_row_with_data(gt3_ws, "G")
            rng = f"A1:G{last_row}"
            print(f"    UN-DEL > 3 Attempts {rng}...")
            send_sheet_range_to_whatsapp(gt3_ws, range=rng, caption="UN-DEL > 3 Attempts")
        except Exception as e:
            print(f"    UN-DEL > 3 Attempts skipped: {e}")
        # AGEING
        try:
            age_ws = sh.worksheet(AGEING_WORKSHEET_NAME)
            last_col = _get_last_col_with_data(age_ws, 1, 30)
            rng = f"A1:{last_col}7"
            print(f"    AGEING {rng}...")
            send_sheet_range_to_whatsapp(age_ws, range=rng, caption="AGEING")
        except Exception as e:
            print(f"    AGEING skipped: {e}")
        print("  WhatsApp done.")
    except Exception as e:
        print(f"  [WARN] WhatsApp send failed: {e}")


def main():
    ap = argparse.ArgumentParser(description="Meesho Conversion / DRS report - load and push to Google Sheet")
    ap.add_argument("--input", "-i", help="Path to drs_report*.xlsx (default: latest in Downloads)")
    ap.add_argument("--output", "-o", help="Save as CSV to this path")
    ap.add_argument("--summary", action="store_true", help="Print summary statistics")
    ap.add_argument("--sheet", action="store_true", help="Push to Google Sheet")
    ap.add_argument("--sheet-id", default=SPREADSHEET_ID, help="Google Sheet ID (view-only source)")
    ap.add_argument("--sheet-tab", default=WORKSHEET_NAME, help="Worksheet/tab name")
    ap.add_argument("--copy-first", action="store_true", help="Copy sheet first (for view-only source), then push to copy")
    ap.add_argument("--share-copy-with", metavar="EMAIL", help="Share the copy with this email (use with --copy-first)")
    ap.add_argument("--drive-folder", metavar="ID", help="Shared Drive folder ID for source file (or set MEESHO_DRS_DRIVE_FOLDER_ID)")
    ap.add_argument("--no-whatsapp", action="store_true", help="Skip WhatsApp send after pushing to sheet")
    args = ap.parse_args()

    path = find_drs_file(args.input, drive_folder_id=args.drive_folder)
    print(f"  Loading: {path}")
    raw_df = load_drs(path)
    print(f"  Loaded: {len(raw_df):,} rows")
    raw_df = raw_df.drop_duplicates(subset=["Waybill No"], keep="last")  # keep last = most recent status (DEL if delivered)
    print(f"  After dedup (Waybill No): {len(raw_df):,} rows")

    df = compute_daywise_conversion(raw_df)
    cod_conversion_df = compute_daywise_conversion_cod(raw_df)
    conv_1_attempt_df = compute_daywise_conversion_1_attempt(raw_df)
    delivered_df = compute_delivered_count_trend(raw_df)
    undel_ageing_df = compute_undel_ageing_trend(raw_df)
    undel_gt3_df = compute_undel_gt3_extract(raw_df)
    ageing_df = compute_ageing_trend(raw_df)
    ageing_gt7_df = compute_ageing_gt7_extract(raw_df)
    print(f"  Conversion table: {len(df)} locations, {len(df.columns)-1} dates")
    print(f"  Delivered count table: {len(delivered_df)} rows")
    print(f"  UN-DEL ageing table: {len(undel_ageing_df)} rows")
    print(f"  UN-DEL > 3 attempts: {len(undel_gt3_df)} rows")
    print(f"  Ageing table: {len(ageing_df)} rows")

    if args.summary:
        print_summary(raw_df)

    if args.sheet:
        raw_df_sorted = raw_df.copy()
        if "DRS Date" in raw_df_sorted.columns and "Location" in raw_df_sorted.columns:
            raw_df_sorted = raw_df_sorted.sort_values(by=["DRS Date", "Location"], ascending=[False, True])
        sheet_id = args.sheet_id
        if args.copy_first:
            from sheet_copy_utils import copy_sheet_for_analysis, save_last_copy_id
            copy_id = copy_sheet_for_analysis(
                source_id=args.sheet_id,
                copy_title=f"Meesho Reports - {date.today().isoformat()}",
                share_with_email=args.share_copy_with,
            )
            if copy_id:
                sheet_id = copy_id
                save_last_copy_id(copy_id)
            else:
                print("  [WARN] Copy failed, falling back to original sheet ID (may fail if view-only)")
        ok = push_to_sheet(df, sheet_id, args.sheet_tab, raw_df=raw_df_sorted, delivered_df=delivered_df, undel_ageing_df=undel_ageing_df, undel_gt3_df=undel_gt3_df, ageing_df=ageing_df, ageing_gt7_df=ageing_gt7_df, cod_conversion_df=cod_conversion_df, conv_1_attempt_df=conv_1_attempt_df)
        if ok and not args.no_whatsapp:
            _send_conversion_sheets_to_whatsapp(sheet_id)

    if args.output:
        out = Path(args.output)
        df.to_csv(out, index=False, encoding="utf-8")
        print(f"  Saved CSV: {out}")
    elif not args.summary:
        out = SCRIPT_DIR / "meesho_conversion.csv"
        df.to_csv(out, index=False, encoding="utf-8")
        print(f"  Saved CSV: {out}")

    if not args.summary:
        print_summary(raw_df)


if __name__ == "__main__":
    main()
