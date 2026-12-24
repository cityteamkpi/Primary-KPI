import io
import math
import random
import re
import time
import numpy as np
import pandas as pd
import gspread
from gspread.exceptions import APIError
from googleapiclient.http import MediaIoBaseDownload


def call_with_retry(fn, max_retries=6, base_delay=1.5, label="Sheets API"):
    """Retries gspread/Sheets API calls on HTTP 429 rate limits with jittered backoff."""
    for attempt in range(max_retries):
        try:
            return fn()
        except APIError as e:
            resp = getattr(e, "response", None)
            status = getattr(resp, "status_code", None)
            is_429 = (status == 429) or ("429" in str(e)) or ("Quota exceeded" in str(e))
            if not is_429 or attempt == max_retries - 1:
                raise
            sleep_s = base_delay * (2 ** attempt) + random.uniform(0.25, 0.9)
            print(f"   ⚠️ {label} 429 quota hit; retrying in {sleep_s:.1f}s (attempt {attempt + 1}/{max_retries})...")
            time.sleep(sleep_s)


def find_folder_id(drive_service, folder_name):
    """Finds a folder ID by name across My Drive and Shared Drives."""
    safe_name = folder_name.replace("'", "\\'")
    query = f"name = '{safe_name}' and mimeType = 'application/vnd.google-apps.folder' and trashed = false"
    results = drive_service.files().list(
        q=query,
        fields="files(id)",
        supportsAllDrives=True,
        includeItemsFromAllDrives=True,
        corpora="allDrives",
    ).execute()
    items = results.get("files", [])
    return items[0]["id"] if items else None


def resolve_folder_id(drive_service, folder_name, folder_label="Folder"):
    """Resolves a folder name to an ID. Raises ValueError if provided but not found."""
    if not folder_name:
        return None
    folder_id = find_folder_id(drive_service, folder_name)
    if not folder_id:
        raise ValueError(f"No {folder_label.lower()} folder found with name: {folder_name}")
    return folder_id


def resolve_folder_path(drive_service, path_parts):
    """Traverses a folder path in Google Drive / Shared Drives and returns the target folder ID."""
    parent_id = None
    for part in path_parts:
        safe_name = part.replace("'", "\\'")
        q = f"name = '{safe_name}' and mimeType = 'application/vnd.google-apps.folder' and trashed = false"
        if parent_id:
            q += f" and '{parent_id}' in parents"
        res = drive_service.files().list(
            q=q,
            fields="files(id, name)",
            supportsAllDrives=True,
            includeItemsFromAllDrives=True,
            corpora="allDrives",
        ).execute()
        files = res.get("files", [])
        if not files:
            return resolve_folder_id(drive_service, path_parts[-1], path_parts[-1])
        parent_id = files[0]["id"]
    return parent_id


def find_file_id(drive_service, filename, folder_id=None, mime_type=None):
    """Searches for a file by name and optional parent/MIME type across Shared Drives."""
    safe_name = filename.replace("'", "\\'")
    query = "trashed = false"
    if folder_id:
        query += f" and '{folder_id}' in parents"

    exact_query = f"{query} and name = '{safe_name}'"
    if mime_type:
        exact_query += f" and mimeType = '{mime_type}'"

    results = drive_service.files().list(
        q=exact_query,
        fields="files(id, parents, mimeType, name)",
        supportsAllDrives=True,
        includeItemsFromAllDrives=True,
        corpora="allDrives",
    ).execute()

    items = results.get("files", [])
    if items:
        return items[0]

    base_name = filename.rsplit(".", 1)[0] if "." in filename else filename
    safe_base = base_name.replace("'", "\\'")
    fallback_query = f"{query} and (name = '{safe_base}' or name contains '{safe_base}')"

    results = drive_service.files().list(
        q=fallback_query,
        fields="files(id, parents, mimeType, name)",
        supportsAllDrives=True,
        includeItemsFromAllDrives=True,
        corpora="allDrives",
    ).execute()

    items = results.get("files", [])
    if not items:
        return None
    if len(items) > 1:
        print(f"Warning: Found {len(items)} files matching '{filename}'. Using the first one.")
    return items[0]


def download_drive_file(drive_service, filename, folder_id=None):
    """Downloads a file (or exports a Google Sheet to XLSX) into a BytesIO stream."""
    target = find_file_id(drive_service, filename, folder_id)
    if not target:
        raise FileNotFoundError(f"No file found with name: {filename}")

    file_id = target["id"]
    mime_type = target.get("mimeType", "")
    parents = target.get("parents", [])
    parent_id = parents[0] if parents else folder_id

    if mime_type == "application/vnd.google-apps.spreadsheet":
        request = drive_service.files().export_media(
            fileId=file_id,
            mimeType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    else:
        request = drive_service.files().get_media(
            fileId=file_id,
            supportsAllDrives=True,
        )

    fh = io.BytesIO()
    downloader = MediaIoBaseDownload(fh, request)
    done = False
    max_retries = 5

    while not done:
        for attempt in range(max_retries):
            try:
                status, done = downloader.next_chunk()
                if status:
                    print(f"   Download Progress: {int(status.progress() * 100)}%", end="\r")
                break
            except Exception as e:
                if attempt == max_retries - 1:
                    print(f"\n❌ Failed to download chunk for {filename} after {max_retries} attempts.")
                    raise e
                wait_time = 2 ** attempt
                print(f"\n⚠️ Download timeout/error: {e}. Retrying in {wait_time}s...")
                time.sleep(wait_time)

    fh.seek(0)
    return fh, parent_id, file_id


def parse_numeric_cell(val, default=np.nan):
    """Safely parses numeric values from sheet cells."""
    if val is None or (isinstance(val, float) and np.isnan(val)):
        return default
    s = str(val).strip().replace(",", "").replace("$", "").replace("%", "")
    if s == "" or s.lower() in {"nan", "none", "tbd", "n/a"}:
        return default
    try:
        num = float(s)
        return int(num) if num.is_integer() else num
    except ValueError:
        return default


def get_grid_metric(rows, row_label_patterns, col_header_patterns, default=np.nan, max_header_rows=25):
    """Finds a numeric value in a 2D sheet grid by row label and column header regexes."""
    if isinstance(row_label_patterns, str):
        row_label_patterns = [row_label_patterns]
    if isinstance(col_header_patterns, str):
        col_header_patterns = [col_header_patterns]

    target_col = None
    header_row_idx = None
    for r_idx, row in enumerate(rows[:max_header_rows]):
        for c_idx, cell in enumerate(row):
            cell_clean = str(cell).strip()
            if cell_clean and any(re.search(pat, cell_clean, re.IGNORECASE) for pat in col_header_patterns):
                target_col = c_idx
                header_row_idx = r_idx
                break
        if target_col is not None:
            break

    if target_col is None:
        return default

    for r_idx in range(header_row_idx + 1, len(rows)):
        row = rows[r_idx]
        label_cells = [str(row[c]).strip() for c in range(min(target_col, len(row)))]
        if any(
            re.search(pat, cell, re.IGNORECASE)
            for cell in label_cells
            for pat in row_label_patterns
        ):
            raw_val = row[target_col] if target_col < len(row) else ""
            return parse_numeric_cell(raw_val, default=default)

    return default


def get_cumulative_quarter_metric(rows, row_label_patterns, active_quarter, fy_prefix="FY27", default=0, max_header_rows=25):
    """Sums a metric across Q1..active_quarter by matching '<FY> <Qx> Goal' columns."""
    quarter_order = ["Q1", "Q2", "Q3", "Q4"]
    q_clean = str(active_quarter).strip().upper()
    if q_clean not in quarter_order:
        q_clean = "Q1"

    quarters_to_sum = quarter_order[: quarter_order.index(q_clean) + 1]
    total = 0.0
    found_any = False

    for q in quarters_to_sum:
        col_pat = rf"^{re.escape(fy_prefix)}\s*{q}\s*Goal$"
        val = get_grid_metric(
            rows,
            row_label_patterns=row_label_patterns,
            col_header_patterns=col_pat,
            default=np.nan,
            max_header_rows=max_header_rows,
        )
        if pd.notna(val):
            total += float(val)
            found_any = True

    if not found_any:
        return default
    return int(total) if float(total).is_integer() else round(total, 2)


def load_program_goal_grids(
    drive_service,
    gc,
    program_goal_files,
    fy_prefix="FY27",
    folder_path=None,
    open_sleep=1.0,
    read_sleep=0.4,
):
    """
    Opens each unique KPI Goal workbook/worksheet ONCE with 429 retries and returns:
      - grids_by_program: {program: rows_2d}
      - unique_tabs_count: int
    """
    if folder_path is None:
        folder_path = ["CityTeam Impact Data", "CityTeam KPIs", fy_prefix, "Program Goals"]

    goals_folder_id = resolve_folder_path(drive_service, folder_path)
    opened_workbooks = {}
    grid_cache = {}
    grids_by_program = {}

    for program, (file_name, tab_name) in program_goal_files.items():
        cache_key = (file_name, tab_name)
        if cache_key not in grid_cache:
            if file_name not in opened_workbooks:
                file_info = find_file_id(drive_service, file_name, goals_folder_id)
                if not file_info:
                    raise FileNotFoundError(f"Could not find goal file '{file_name}' in Program Goals folder.")
                opened_workbooks[file_name] = call_with_retry(
                    lambda fid=file_info["id"]: gc.open_by_key(fid),
                    label=f"open_by_key({file_name})",
                )
                time.sleep(open_sleep)

            ss = opened_workbooks[file_name]
            try:
                ws = call_with_retry(
                    lambda ss=ss, t=tab_name: ss.worksheet(t),
                    label=f"worksheet({file_name}:{tab_name})",
                )
            except gspread.WorksheetNotFound:
                ws = call_with_retry(
                    lambda ss=ss: ss.get_worksheet(0),
                    label=f"get_worksheet(0:{file_name})",
                )

            rows = call_with_retry(
                lambda ws=ws: ws.get_all_values(),
                label=f"get_all_values({file_name}:{tab_name})",
            )
            grid_cache[cache_key] = rows
            time.sleep(read_sleep)

        grids_by_program[program] = grid_cache[cache_key]

    return grids_by_program, len(grid_cache)


def load_program_goal_metrics(
    drive_service,
    gc,
    program_goal_files,
    active_quarter,
    metric_specs,
    fy_prefix="FY27",
    folder_path=None,
    grids_by_program=None,
):
    """
    Extracts requested metrics per program using preloaded grids if provided,
    otherwise reads each unique (file_name, tab_name) once.
    """
    if grids_by_program is None:
        grids_by_program, _ = load_program_goal_grids(
            drive_service=drive_service,
            gc=gc,
            program_goal_files=program_goal_files,
            fy_prefix=fy_prefix,
            folder_path=folder_path,
        )

    col_header_pattern = rf"^{re.escape(fy_prefix)}\s*{re.escape(active_quarter)}\s*Goal$"
    results = {key: {} for key in metric_specs}

    for program, rows in grids_by_program.items():
        for key, spec in metric_specs.items():
            mode = spec.get("mode", "point")
            default_val = spec.get("default", 0)
            patterns = spec["patterns"]

            if mode == "cumulative":
                results[key][program] = get_cumulative_quarter_metric(
                    rows,
                    row_label_patterns=patterns,
                    active_quarter=active_quarter,
                    fy_prefix=fy_prefix,
                    default=default_val,
                )
            else:
                results[key][program] = get_grid_metric(
                    rows,
                    row_label_patterns=patterns,
                    col_header_patterns=col_header_pattern,
                    default=default_val,
                )

    return results


def load_raw(fh, header_row=3, start_col=1):
    """Loads XLSX from defined header row and strips empty rows/cols and 'Unnamed' columns."""
    df = pd.read_excel(fh, header=header_row, engine="openpyxl")
    df = df.iloc[:, start_col:]
    df = df.dropna(how="all").reset_index(drop=True)
    df = df.loc[:, ~df.columns.astype(str).str.match(r"^Unnamed")]
    return df


def write_tab(ss, tab_name, dataframe, include_index=False, include_column_header=True, ws_cache=None, write_sleep=1.2):
    """
    Writes a DataFrame to a Google Sheet tab with 429 retries and optional worksheet-title caching.
    """
    if ws_cache is None:
        all_ws = call_with_retry(lambda: ss.worksheets(), label=f"worksheets({tab_name})")
        ws_cache = {ws.title: ws for ws in all_ws}

    if tab_name in ws_cache:
        ws = ws_cache[tab_name]
        call_with_retry(lambda ws=ws: ws.clear(), label=f"clear({tab_name})")
    else:
        rows = max(100, len(dataframe) + 100)
        cols = max(20, len(dataframe.columns) + 5)
        ws = call_with_retry(
            lambda: ss.add_worksheet(title=tab_name, rows=rows, cols=cols),
            label=f"add_worksheet({tab_name})",
        )
        ws_cache[tab_name] = ws

    df_write = dataframe.copy()
    for col in df_write.columns:
        if pd.api.types.is_datetime64_any_dtype(df_write[col]):
            df_write[col] = df_write[col].dt.strftime("%Y-%m-%d").fillna("")
        elif pd.api.types.is_integer_dtype(df_write[col]):
            df_write[col] = df_write[col].fillna(0).astype(int)
        elif pd.api.types.is_float_dtype(df_write[col]):
            df_write[col] = df_write[col].fillna(0)
        else:
            df_write[col] = df_write[col].fillna("")

    def to_safe(val):
        if val is None or val is pd.NaT:
            return ""
        if isinstance(val, float) and math.isnan(val):
            return ""
        if hasattr(val, "isoformat"):
            return val.isoformat()
        if hasattr(val, "item"):
            return val.item()
        return val

    if include_column_header:
        data = [df_write.columns.tolist()] + [[to_safe(v) for v in row] for row in df_write.values.tolist()]
    else:
        data = [[to_safe(v) for v in row] for row in df_write.values.tolist()]

    call_with_retry(
        lambda: ws.update(data, value_input_option="RAW"),
        label=f"update({tab_name})",
    )
    print(f"   ✅ '{tab_name}' written ({len(dataframe)} rows)")
    time.sleep(write_sleep)