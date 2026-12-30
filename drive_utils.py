import http.client
import io
import math
import random
import re
import threading
import time
import numpy as np
import pandas as pd
import gspread
import requests
from gspread.exceptions import APIError
from googleapiclient.http import MediaIoBaseDownload
from urllib3.exceptions import ProtocolError

_TRANSIENT_CONNECTION_ERRORS = (
    requests.exceptions.ConnectionError,
    requests.exceptions.Timeout,
    ProtocolError,
    http.client.RemoteDisconnected,
    ConnectionResetError,
    BrokenPipeError,
    TimeoutError,
)

# Request-scoped, thread-safe caches to avoid redundant Drive/Sheets API calls
# across processors within a single `task=all` invocation.
_CACHE_LOCK = threading.Lock()
_FOLDER_ID_CACHE = {}
_FOLDER_PATH_CACHE = {}
_FILE_ID_CACHE = {}
_DOWNLOAD_CACHE = {}
_OPENED_WORKBOOKS_CACHE = {}
_WORKBOOK_TABS_CACHE = {}
_GOAL_GRID_CACHE = {}


def reset_drive_cache():
    """Clears all request-scoped Drive/Sheets caches."""
    with _CACHE_LOCK:
        _FOLDER_ID_CACHE.clear()
        _FOLDER_PATH_CACHE.clear()
        _FILE_ID_CACHE.clear()
        _DOWNLOAD_CACHE.clear()
        _OPENED_WORKBOOKS_CACHE.clear()
        _WORKBOOK_TABS_CACHE.clear()
        _GOAL_GRID_CACHE.clear()


def get_cached_download(filename, folder_id=None):
    """Returns (BytesIO, parent_id, file_id) if previously downloaded in this request, else None."""
    key = (folder_id, filename)
    with _CACHE_LOCK:
        cached = _DOWNLOAD_CACHE.get(key)
    if cached is None:
        return None
    raw_bytes, parent_id, file_id = cached
    return io.BytesIO(raw_bytes), parent_id, file_id


def call_with_retry(fn, max_retries=6, base_delay=1.5, label="Sheets API"):
    """Retries gspread/Sheets API calls on HTTP 429 rate limits and transient connection drops."""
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
        except _TRANSIENT_CONNECTION_ERRORS as e:
            if attempt == max_retries - 1:
                raise
            sleep_s = base_delay * (2 ** attempt) + random.uniform(0.25, 0.9)
            print(f"   ⚠️ {label} connection error ({e}); retrying in {sleep_s:.1f}s (attempt {attempt + 1}/{max_retries})...")
            time.sleep(sleep_s)


def find_folder_id(drive_service, folder_name):
    """Finds a folder ID by name across My Drive and Shared Drives (cached per request)."""
    with _CACHE_LOCK:
        if folder_name in _FOLDER_ID_CACHE:
            return _FOLDER_ID_CACHE[folder_name]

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
    folder_id = items[0]["id"] if items else None
    if folder_id:
        with _CACHE_LOCK:
            _FOLDER_ID_CACHE[folder_name] = folder_id
    return folder_id


def resolve_folder_id(drive_service, folder_name, folder_label="Folder"):
    """Resolves a folder name to an ID. Raises ValueError if provided but not found."""
    if not folder_name:
        return None
    folder_id = find_folder_id(drive_service, folder_name)
    if not folder_id:
        raise ValueError(f"No {folder_label.lower()} folder found with name: {folder_name}")
    return folder_id


def resolve_folder_path(drive_service, path_parts):
    """Traverses a folder path in Google Drive / Shared Drives and returns the target folder ID (cached per request)."""
    cache_key = tuple(path_parts)
    with _CACHE_LOCK:
        if cache_key in _FOLDER_PATH_CACHE:
            return _FOLDER_PATH_CACHE[cache_key]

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
            resolved = resolve_folder_id(drive_service, path_parts[-1], path_parts[-1])
            with _CACHE_LOCK:
                _FOLDER_PATH_CACHE[cache_key] = resolved
            return resolved
        parent_id = files[0]["id"]
    with _CACHE_LOCK:
        _FOLDER_PATH_CACHE[cache_key] = parent_id
    return parent_id


def find_file_id(drive_service, filename, folder_id=None, mime_type=None):
    """Searches for a file by name and optional parent/MIME type across Shared Drives (cached per request)."""
    cache_key = (filename, folder_id, mime_type)
    with _CACHE_LOCK:
        if cache_key in _FILE_ID_CACHE:
            return _FILE_ID_CACHE[cache_key]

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
        with _CACHE_LOCK:
            _FILE_ID_CACHE[cache_key] = items[0]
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
    with _CACHE_LOCK:
        _FILE_ID_CACHE[cache_key] = items[0]
    return items[0]


def download_drive_file(drive_service, filename, folder_id=None, use_cache=True):
    """Downloads a file (or exports a Google Sheet to XLSX) into a BytesIO stream (cached per request)."""
    if use_cache:
        cached = get_cached_download(filename, folder_id)
        if cached is not None:
            print(f"   (cache hit) Reusing downloaded '{filename}'")
            return cached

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

    raw_bytes = fh.getvalue()
    if use_cache:
        with _CACHE_LOCK:
            _DOWNLOAD_CACHE[(folder_id, filename)] = (raw_bytes, parent_id, file_id)
    return io.BytesIO(raw_bytes), parent_id, file_id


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
    open_sleep=0.3,
    read_sleep=0.2,
):
    """
    Opens each unique KPI Goal workbook/worksheet ONCE per request (shared across
    processors) with 429 retries and returns:
      - grids_by_program: {program: rows_2d}
      - unique_tabs_count: int
    """
    if folder_path is None:
        folder_path = ["CityTeam Impact Data", "CityTeam KPIs", fy_prefix, "Program Goals"]

    folder_key = tuple(folder_path)
    goals_folder_id = None
    unique_tabs = set()
    grids_by_program = {}

    for program, (file_name, tab_name) in program_goal_files.items():
        cache_key = (folder_key, file_name, tab_name)
        unique_tabs.add(cache_key)

        with _CACHE_LOCK:
            rows = _GOAL_GRID_CACHE.get(cache_key)

        if rows is None:
            if goals_folder_id is None:
                goals_folder_id = resolve_folder_path(drive_service, folder_path)

            file_info = find_file_id(drive_service, file_name, goals_folder_id)
            if not file_info:
                raise FileNotFoundError(f"Could not find goal file '{file_name}' in Program Goals folder.")

            file_id = file_info["id"]
            with _CACHE_LOCK:
                ss = _OPENED_WORKBOOKS_CACHE.get(file_id)

            if ss is None:
                ss = call_with_retry(
                    lambda fid=file_id: gc.open_by_key(fid),
                    label=f"open_by_key({file_name})",
                )
                with _CACHE_LOCK:
                    _OPENED_WORKBOOKS_CACHE[file_id] = ss
                if open_sleep > 0:
                    time.sleep(open_sleep)

            with _CACHE_LOCK:
                cached_tabs = _WORKBOOK_TABS_CACHE.get(file_id)

            if cached_tabs is None:
                all_ws = call_with_retry(
                    lambda ss=ss: ss.worksheets(),
                    label=f"worksheets({file_name})",
                )
                cached_tabs = (all_ws, {w.title: w for w in all_ws})
                with _CACHE_LOCK:
                    _WORKBOOK_TABS_CACHE[file_id] = cached_tabs

            all_ws, ws_by_title = cached_tabs
            ws = ws_by_title.get(tab_name)
            if ws is None:
                if not all_ws:
                    raise gspread.WorksheetNotFound(f"No worksheets found in '{file_name}'")
                ws = all_ws[0]

            rows = call_with_retry(
                lambda ws=ws: ws.get_all_values(),
                label=f"get_all_values({file_name}:{tab_name})",
            )
            with _CACHE_LOCK:
                _GOAL_GRID_CACHE[cache_key] = rows
            if read_sleep > 0:
                time.sleep(read_sleep)

        grids_by_program[program] = rows

    return grids_by_program, len(unique_tabs)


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


def write_tab(
    ss,
    tab_name,
    dataframe,
    include_index=False,
    include_column_header=True,
    ws_cache=None,
    write_sleep=0.4,
    value_input_option="RAW",
):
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
        if isinstance(val, float) and (math.isnan(val) or math.isinf(val)):
            return ""
        if isinstance(val, str) and val.lower() in ("nan", "nat", "inf", "-inf"):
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
        lambda: ws.update(data, value_input_option=value_input_option),
        label=f"update({tab_name})",
    )
    print(f"   ✅ '{tab_name}' written ({len(dataframe)} rows)")
    time.sleep(write_sleep)