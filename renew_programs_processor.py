#!/usr/bin/env python3
"""
Renew Programs Processing Pipeline
Processes Graduates, Occupancy, Retention, Reasons for Exit, and ECM Clients tabs.
Includes Weekly (FY26+), Monthly, and Quarterly Average tabs for Graduates.
Also exports 'Current Spiritual Mentorship' combining Renew and Turning Point clients.
Dynamically pulls quarterly goals/capacity by city and annual graduate projections from Shared Drives.
"""

import re
import time
import warnings
import pandas as pd
import numpy as np
import gspread
from auth_utils import get_services
from drive_utils import (
    resolve_folder_id,
    resolve_folder_path,
    download_drive_file,
    find_file_id,
    load_raw,
    write_tab,
    parse_numeric_cell,
    load_program_goal_metrics,
    get_cumulative_quarter_metric,
)
import constants

warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")

# Normalized set of intern program titles (case-insensitive)
INTERN_PROGRAM_NAMES = {
    "program graduate intern",
    "leadership module",
    "cdac trainee",
}

# Category Mapping for Canonical Renew Programs
RENEW_PROGRAM_CATEGORY = {
    "Chester Renew": "Renew",
    "GV Renew": "Renew",
    "Oakland Renew": "Renew",
    "Portland Renew": "Renew",
    "San Jose Men Renew": "Renew",
}

RENEW_PROGRAMS = list(RENEW_PROGRAM_CATEGORY.keys())

# Turning Point Program -> Category mapping (including report variants)
TP_PROGRAM_CATEGORY = {
    "Chester Men Turning Point": "Men Turning Point",
    "Oakland Men Turning Point": "Men Turning Point",
    "San Jose Men Turning Point": "Men Turning Point",
    "Portland Men Turning Point": "Men Turning Point",
    "Chester Women Turning Point": "Women Turning Point",
    "Chester Women Turning Point Number of Children": "Women Turning Point",
    "Chester Women's Turning Point": "Women Turning Point",
    "GV Turning Point": "Women Turning Point",
    "GV Turning Point Number of Children": "Women Turning Point",
    "Heritage Home": "Women Turning Point",
    "Heritage Home Number of Children": "Women Turning Point",
    "Oakland Women Turning Point": "Women Turning Point",
    "Oakland Women Turning Point Number of Children": "Women Turning Point",
    "Portland Community of Hope": "Women Turning Point",
    "Portland Community of Hope Number of Children": "Women Turning Point",
    "San Jose Youth Collective": "Women Turning Point",
    "San Jose Youth Collective Number of Children": "Women Turning Point",
    "Chester Turning Point": "Turning Point",
}

TP_CANONICAL_MAP = {
    "chester men turning point": "Chester Men Turning Point",
    "oakland men turning point": "Oakland Men Turning Point",
    "san jose men turning point": "San Jose Men Turning Point",
    "portland men turning point": "Portland Men Turning Point",
    "chester women turning point": "Chester Women Turning Point",
    "chester women turning point number of children": "Chester Women Turning Point",
    "chester women's turning point": "Chester Women Turning Point",
    "gv turning point": "GV Turning Point",
    "gv turning point number of children": "GV Turning Point",
    "heritage home": "Heritage Home",
    "heritage home number of children": "Heritage Home",
    "oakland women turning point": "Oakland Women Turning Point",
    "oakland women turning point number of children": "Oakland Women Turning Point",
    "portland community of hope": "Portland Community of Hope",
    "portland community of hope number of children": "Portland Community of Hope",
    "san jose youth collective": "San Jose Youth Collective",
    "san jose youth collective number of children": "San Jose Youth Collective",
    "chester turning point": "Chester Turning Point",
}

# 6-month programs get +100% (2.0x Capacity); remaining Renew programs are 1-year (+33% -> 1.33x Capacity)
RENEW_SIX_MONTH_PROGRAMS = {
    "Portland Renew",
    "GV Renew",
}


def get_program_goal_files(fy_label):
    """Mapping of Program Enrolling -> (City KPI Goal Filename, Worksheet Tab Name) for active FY."""
    return {
        "Chester Renew":      (f"Chester {fy_label} KPI Goals",        "Men Renew"),
        "Oakland Renew":      (f"Oakland {fy_label} KPI Goals",        "Men Renew"),
        "Portland Renew":     (f"Portland {fy_label} KPI Goals",       "Men Renew"),
        "San Jose Men Renew": (f"San Jose Men {fy_label} KPI Goals",   "Men Renew"),
        "GV Renew":           (f"San Jose Women {fy_label} KPI Goals", "GV Renew"),
    }


def is_graduation_reason(val):
    """Existing keyword rule for identifying graduation exit reasons."""
    if pd.isna(val) or str(val).strip() == "":
        return False
    v = str(val).lower().strip()
    return any(x in v for x in ["graduation", "completer", "completion", "internship ended"])


def get_fy_bounds(fy_label):
    """Returns (start_ts, end_ts) for a FY label like 'FY27' (Sept 1 - Aug 31)."""
    match = re.search(r"(\d{2,4})$", str(fy_label or "").strip())
    if not match:
        raise ValueError(f"Could not parse fiscal year from '{fy_label}'.")
    raw_yr = int(match.group(1))
    fy_year = 2000 + raw_yr if raw_yr < 100 else raw_yr
    start_ts = pd.Timestamp(f"{fy_year - 1}-09-01")
    end_ts = pd.Timestamp(f"{fy_year}-08-31")
    return start_ts, end_ts


def _open_sheet_with_retry(gc, file_id, max_retries=4):
    delay = 2.0
    for attempt in range(max_retries):
        try:
            return gc.open_by_key(file_id)
        except gspread.exceptions.APIError as e:
            if "429" in str(e) and attempt < max_retries - 1:
                time.sleep(delay)
                delay *= 2
                continue
            raise


def _load_goal_rows_cache(drive_service, gc, active_fy):
    """
    Opens each KPI Goals workbook and reads each needed tab once,
    returning {(file_name, tab_name): rows}.
    """
    goal_files = get_program_goal_files(active_fy)
    goals_folder_id = resolve_folder_path(
        drive_service,
        ["CityTeam Impact Data", "CityTeam KPIs", active_fy, "Program Goals"],
    )

    opened_workbooks = {}
    tab_rows_cache = {}

    for _, (file_name, tab_name) in goal_files.items():
        cache_key = (file_name, tab_name)
        if cache_key in tab_rows_cache:
            continue

        if file_name not in opened_workbooks:
            file_info = find_file_id(drive_service, file_name, goals_folder_id)
            if not file_info:
                raise FileNotFoundError(f"Could not find goal file '{file_name}' in Program Goals folder.")
            opened_workbooks[file_name] = _open_sheet_with_retry(gc, file_info["id"])
            time.sleep(1.2)

        ss = opened_workbooks[file_name]
        try:
            ws = ss.worksheet(tab_name)
        except gspread.WorksheetNotFound:
            ws = ss.get_worksheet(0)

        rows = ws.get_all_values()
        time.sleep(1.2)
        tab_rows_cache[cache_key] = rows

    return tab_rows_cache


def load_fy27_kpi_goals(drive_service, gc, active_quarter, active_fy):
    """
    Reads each city's KPI Goals sheet for active_fy using shared drive_utils helpers:
      - Capacity: active quarter point value
      - Occupancy: active quarter point value
      - Graduates: cumulative sum from Q1 through active_quarter
    """
    metrics = load_program_goal_metrics(
        drive_service=drive_service,
        gc=gc,
        program_goal_files=get_program_goal_files(active_fy),
        active_quarter=active_quarter,
        fy_prefix=active_fy,
        folder_path=["CityTeam Impact Data", "CityTeam KPIs", active_fy, "Program Goals"],
        metric_specs={
            "capacity":  {"patterns": r"^capacity$",  "mode": "point",      "default": np.nan},
            "occupancy": {"patterns": r"^occupancy$", "mode": "point",      "default": np.nan},
            "graduates": {"patterns": r"^graduates",  "mode": "cumulative", "default": 0},
        },
    )
    return metrics["capacity"], metrics["occupancy"], metrics["graduates"]


def load_quarterly_and_annual_graduate_goals(drive_service, gc, active_fy, tab_rows_cache=None):
    """
    Reads cached KPI Goals rows once per (file_name, tab_name) and computes:
      - quarterly_map: {program: {"Q1": ..., "Q2": ..., "Q3": ..., "Q4": ...}}
      - annual_map:    {program: Q4 cumulative/annual goal}
    """
    if tab_rows_cache is None:
        tab_rows_cache = _load_goal_rows_cache(drive_service, gc, active_fy)

    goal_files = get_program_goal_files(active_fy)
    quarterly_map = {}
    annual_map = {}

    for program, cache_key in goal_files.items():
        rows = tab_rows_cache[cache_key]
        q_cum = {
            q: get_cumulative_quarter_metric(
                rows,
                row_label_patterns=r"^graduates",
                active_quarter=q,
                fy_prefix=active_fy,
                default=0,
            )
            for q in ("Q1", "Q2", "Q3", "Q4")
        }

        q_vals = {
            "Q1": q_cum["Q1"],
            "Q2": q_cum["Q2"] - q_cum["Q1"],
            "Q3": q_cum["Q3"] - q_cum["Q2"],
            "Q4": q_cum["Q4"] - q_cum["Q3"],
        }
        quarterly_map[program] = q_vals
        annual_map[program] = q_cum["Q4"]

    return quarterly_map, annual_map


def load_graduate_projections(drive_service, gc, active_quarter=None):
    """
    Reads next-quarter graduate projections from:
      CityTeam Impact Data -> Apricot Report Incoming -> Fiscal Year Renew Graduate Projections

    Expected headers: Program (col A), Q2 Projection, Q3 Projection, Q4 Projection.
    Maps Q1 -> Q2, Q2 -> Q3, Q3 -> Q4; returns empty/NaN for Q4 (not needed).
    """
    next_quarter_map = {
        "Q1": "Q2",
        "Q2": "Q3",
        "Q3": "Q4",
    }
    q_norm = str(active_quarter or "").strip().upper()
    target_q = next_quarter_map.get(q_norm)
    if not target_q:
        return {}

    proj_folder_id = resolve_folder_path(
        drive_service,
        ["CityTeam Impact Data", "Apricot Report Incoming"]
    )
    proj_file_name = "Fiscal Year Renew Graduate Projections"
    file_info = find_file_id(drive_service, proj_file_name, proj_folder_id)
    if not file_info:
        raise FileNotFoundError(f"Could not find '{proj_file_name}' in Apricot Report Incoming folder.")

    ss = _open_sheet_with_retry(gc, file_info["id"])
    try:
        ws = ss.worksheet("Sheet1")
    except gspread.WorksheetNotFound:
        ws = ss.get_worksheet(0)

    rows = ws.get_all_values()
    if not rows:
        return {}

    headers = [str(h).strip().lower() for h in rows[0]]
    quarter_col_idx = {}
    for q in ("Q2", "Q3", "Q4"):
        candidates = (f"{q.lower()} projection", q.lower())
        for idx, h in enumerate(headers):
            if h in candidates:
                quarter_col_idx[q] = idx
                break

    if target_q not in quarter_col_idx:
        return {}

    col_idx = quarter_col_idx[target_q]
    projections_map = {}
    for row in rows[1:]:
        if not row or not str(row[0]).strip():
            continue
        prog_name = str(row[0]).strip()
        raw_val = row[col_idx] if col_idx < len(row) else ""
        projections_map[prog_name] = parse_numeric_cell(raw_val, default=np.nan)

    return projections_map


def get_intern_program_value(row):
    """
    Prioritization Rule:
    - If either Post Graduate or Intern Program is null, prioritize non-null.
    - If they contradict (both populated and different), prioritize Post Graduate.
    """
    post_grad = row.get("Post Graduate Program Association_6619")
    intern_prog = row.get("Intern Program_6619")

    post_str = str(post_grad).strip() if pd.notna(post_grad) and str(post_grad).strip().lower() != "nan" else None
    intern_str = str(intern_prog).strip() if pd.notna(intern_prog) and str(intern_prog).strip().lower() != "nan" else None

    if post_str:
        return post_str
    return intern_str


def run_renew_processing(
    input_file="Renew Programs Report.xlsx",
    module_file="Renew Module Progress.xlsx",
    output_file="Renew Programs Report - Processed",
    input_folder_name=None,
    output_folder_name=None
):
    RAW_DATA_HEADER_ROW = 3
    RAW_DATA_START_COL  = 1

    COL_RECORD_ID      = "Record Id_102"
    COL_NAME           = "Name_2057"
    COL_PROGRAM        = "Program Enrolling_2091"
    COL_START_DATE     = "Start Date_2090"
    COL_EXIT_DATE      = "Exit Date_2100"
    COL_EXIT_REASON    = "Primary Reason for Exit_2102"
    COL_CHILD          = "Name of Child_6313"
    COL_SJ_CASE_MGR    = "San Jose Men Case Managers_4668"

    COL_CHECKIN_DATE   = "Checkin Date_6583"
    COL_HOW_CHECKED    = "How Checked_6584"
    COL_ENGAGEMENT     = "Status of Member Engagement_6386"
    COL_SM_START_DATE  = "Start Date for Mentoring_4365"

    CITY_MODULE_MAP = {
        "Oakland": [
            (1, "Module 1 Begin Date_3365"),
            (2, "Module 2 Begin Date_3898"),
            (3, "Module 3 Begin Date_3529"),
            (4, "Module 4 Begin Date_4244")
        ],
        "Portland": [
            (1, "Module 1 Begin Date_3702"),
            (2, "Module 2 Begin Date_4014"),
            (3, "Module 3 Begin Date_4082"),
            (4, "Module 4 Begin Date_4160")
        ],
        "Chester": [
            (1, "Module 1 Begin Date_4396"),
            (2, "Module 2 Begin Date_4479"),
            (3, "Module 3 Begin Date_4586"),
            (4, "Module 4 Begin Date_7204")
        ],
        "San Jose Men": [
            (1, "Module 1 Begin Date_2604"),
            (2, "Module 2 Begin Date_2670"),
            (3, "Module 3 Begin Date_2768"),
            (4, "Module 4 Begin Date_2834")
        ],
        "San Jose Women": [
            (1, "Module 1 Begin Date_2604"),
            (2, "Module 2 Begin Date_2670"),
            (3, "Module 3 Begin Date_2768"),
            (4, "Module 4 Begin Date_2834")
        ]
    }

    ALL_MODULE_DATE_COLS = list({col for mods in CITY_MODULE_MAP.values() for _, col in mods})

    drive_service, gc, _ = get_services()
    constants.sync_constants()

    q_start_ts     = pd.Timestamp(constants.CURRENT_Q_START)
    q_end_ts       = pd.Timestamp(constants.CURRENT_Q_END)
    active_fy      = constants.FY_LABEL
    active_quarter = constants.get_fiscal_quarter(q_start_ts)
    cohort_start   = q_start_ts - pd.DateOffset(months=1)
    far_future     = pd.Timestamp("2099-12-31")

    fy_start_ts, _ = get_fy_bounds(active_fy)
    prior_fy_num = int(re.search(r"(\d{2,4})$", active_fy).group(1)) - 1
    prior_fy_label = f"FY{prior_fy_num:02d}" if prior_fy_num < 100 else f"FY{prior_fy_num}"
    prior_fy_start, prior_fy_end = get_fy_bounds(prior_fy_label)

    print(f"📅 Active Reporting Quarter: {active_fy} {active_quarter}")

    PROGRAM_CAPACITY, OCCUPANCY_GOAL, PROGRAM_GOALS = load_fy27_kpi_goals(
        drive_service, gc, active_quarter, active_fy
    )
    tab_rows_cache = _load_goal_rows_cache(drive_service, gc, active_fy)
    PROGRAM_QUARTERLY_GOALS, PROGRAM_ANNUAL_GOALS = load_quarterly_and_annual_graduate_goals(
        drive_service, gc, active_fy, tab_rows_cache=tab_rows_cache
    )
    PROGRAM_PROJECTIONS = load_graduate_projections(
        drive_service, gc, active_quarter=active_quarter
    )

    input_folder_id  = resolve_folder_id(drive_service, input_folder_name, "Input")
    output_folder_id = resolve_folder_id(drive_service, output_folder_name, "Output")

    print(f"Downloading {input_file}...")
    fh, _, _ = download_drive_file(drive_service, input_file, input_folder_id)
    df_raw = load_raw(fh, header_row=RAW_DATA_HEADER_ROW, start_col=RAW_DATA_START_COL)

    print(f"Downloading {module_file}...")
    fh_mod, _, _ = download_drive_file(drive_service, module_file, input_folder_id)
    df_mod_raw = load_raw(fh_mod, header_row=RAW_DATA_HEADER_ROW, start_col=RAW_DATA_START_COL)

    for df_target in [df_raw, df_mod_raw]:
        df_target["_INTERN_RESOLVED"] = df_target.apply(get_intern_program_value, axis=1)

    dup_cols = [c for c in df_mod_raw.columns if c in df_raw.columns and c != COL_RECORD_ID]
    df_mod_clean = df_mod_raw.drop(columns=dup_cols)
    df_raw = df_raw.merge(df_mod_clean, on=COL_RECORD_ID, how="left")

    for col in ALL_MODULE_DATE_COLS + [COL_CHECKIN_DATE, COL_HOW_CHECKED, COL_ENGAGEMENT, COL_SM_START_DATE, "Acquired Spiritual Mentor_5136", "Acquired Sponsor_5137"]:
        if col not in df_raw.columns:
            df_raw[col] = np.nan

    df_all_prep = df_raw.copy()
    df_all_prep[COL_START_DATE] = pd.to_datetime(df_all_prep[COL_START_DATE], errors="coerce")
    df_all_prep[COL_EXIT_DATE]  = pd.to_datetime(df_all_prep[COL_EXIT_DATE],  errors="coerce")
    df_all_prep[COL_PROGRAM]    = df_all_prep[COL_PROGRAM].replace({
        "House of Grace": "GV Renew",
        "San Jose Women Renew": "GV Renew",
    })

    df_base = df_all_prep[df_all_prep[COL_PROGRAM].isin(RENEW_PROGRAMS)].reset_index(drop=True)

    def normalize_tp_program(program_name):
        if pd.isna(program_name):
            return None
        s = str(program_name).strip()
        key = re.sub(r"\s+number of children$", "", s.lower()).strip()
        if key in TP_CANONICAL_MAP:
            return TP_CANONICAL_MAP[key]
        if s in TP_PROGRAM_CATEGORY:
            return s.replace("Chester Women's Turning Point", "Chester Women Turning Point")
        return None

    df_tp_base = df_all_prep.copy()
    df_tp_base["_TP_PROG"] = df_tp_base[COL_PROGRAM].apply(normalize_tp_program)
    df_tp_base = df_tp_base[df_tp_base["_TP_PROG"].notna()].copy()
    df_tp_base[COL_PROGRAM] = df_tp_base["_TP_PROG"]
    df_tp_base = df_tp_base.drop(columns=["_TP_PROG"]).reset_index(drop=True)

    def assign_city_custom(program_name):
        prog_str = str(program_name).strip().lower()
        if any(x in prog_str for x in ["san jose women", "sj wp", "house of grace", "gv renew", "gv turning point", "heritage home", "san jose youth"]):
            return "San Jose Women"
        if "san jose men" in prog_str or "sj men" in prog_str:
            return "San Jose Men"
        if "chester" in prog_str:
            return "Chester"
        if "oakland" in prog_str:
            return "Oakland"
        if "portland" in prog_str:
            return "Portland"
        return "Other"

    def categorize_exit_reason(val):
        if pd.isna(val) or str(val).strip() == "":
            return None
        v = str(val).lower().strip()
        if is_graduation_reason(v): return "Graduation"
        if any(x in v for x in ['relapse', 'drug', 'detox', 'fentanyl', 'paraph', 'blackout', 'deviating']): return "Relapse"
        if any(x in v for x in ['discipline', 'conduct', 'behavior', 'threat', 'violence', 'awol', '30 day review', 'incident']): return "Discipline"
        if any(x in v for x in ['family', 'child', 'wife', 'daughter', 'son', 'mother', 'reunif']): return "Family"
        if any(x in v for x in ['medical', 'mental', 'health', 'hospital', 'cognitive', 'ssi', 'out of scope']): return "Medical/Mental Health"
        if any(x in v for x in ['legal', 'parole', 'probation', 'warrant', 'criminal', 'remanded', 'county', 'immigr']): return "Legal"
        if any(x in v for x in ['transfer', 'another program', 'different program', 'forward', 'other program']): return "Transfer"
        if any(x in v for x in ['housing', 'sle', 'perm housing']): return "Housing"
        if any(x in v for x in ['job', 'work', 'employ']): return "Job"
        if any(x in v for x in ['relationship']): return "Relationship"
        if any(x in v for x in ['not eligible', 'duplicate', 'accident', 'test client', 'mistake', 'lied', 'restart', 'not accepted']): return "Not Eligible/Admin"
        if any(x in v for x in ['self', 'not ready', 'voluntary', 'chose', 'decided', 'walked', 'left', "wasn't ready", 'refused']): return "Self Exit"
        return "Unknown/Other"

    def fmt_date(df, col):
        return pd.to_datetime(df[col], errors="coerce").dt.strftime("%Y-%m-%d").fillna("")

    def calc_days_in_program(df):
        today = pd.Timestamp.now().normalize()
        start = pd.to_datetime(df[COL_START_DATE], errors="coerce")
        exit_dt = pd.to_datetime(df[COL_EXIT_DATE], errors="coerce")
        end = exit_dt.fillna(today)

        days = (end - start).dt.days
        return days.where(start.notna(), np.nan)

    def calc_days_time_window(days):
        if pd.isna(days):
            return np.nan
        if days <= 7:
            return "7days"
        elif days <= 30:
            return "8~30days"
        elif days <= 60:
            return "31~60days"
        elif days <= 90:
            return "61~90days"
        else:
            return "90~days"

    def calc_spiritual_mentor(row):
        is_active = pd.isna(row.get(COL_EXIT_DATE))
        if is_active:
            val = row.get("Acquired Spiritual Mentor_5136")
            return 1 if str(val).strip().lower() == "yes" else 0
        return np.nan

    def calc_aa_sponsor(row):
        is_active = pd.isna(row.get(COL_EXIT_DATE))
        if is_active:
            val = row.get("Acquired Sponsor_5137")
            return 1 if str(val).strip().lower() == "yes" else 0
        return np.nan

    def calc_sm_on_or_before_mod2(row):
        sm_start_val = row.get(COL_SM_START_DATE)
        if pd.isna(sm_start_val):
            return 0
        sm_start_dt = pd.to_datetime(sm_start_val, errors="coerce")
        if pd.isna(sm_start_dt):
            return 0

        city = row.get("City")
        mod_cols = CITY_MODULE_MAP.get(city, [])

        mod2_col = None
        for num, col_name in mod_cols:
            if num == 2:
                mod2_col = col_name
                break

        if not mod2_col:
            return 0

        mod2_val = row.get(mod2_col)
        if pd.isna(mod2_val):
            return 0
        mod2_dt = pd.to_datetime(mod2_val, errors="coerce")
        if pd.isna(mod2_dt):
            return 0

        return 1 if sm_start_dt <= mod2_dt else 0

    def calculate_current_module(row):
        if pd.notna(row.get(COL_EXIT_DATE)):
            return np.nan

        city = row.get("City")
        mod_cols = CITY_MODULE_MAP.get(city)
        if not mod_cols:
            return np.nan

        latest_num = None
        for num, col_name in mod_cols:
            val = row.get(col_name)
            if pd.notna(val):
                d = pd.to_datetime(val, errors="coerce")
                if pd.notna(d):
                    latest_num = num

        return latest_num if latest_num is not None else np.nan

    def calc_theoretical_max(row):
        cap_num = parse_numeric_cell(row.get("Capacity"), default=np.nan)
        if pd.isna(cap_num):
            return np.nan
        prog = str(row.get(COL_PROGRAM, "")).strip()
        multiplier = 2.0 if prog in RENEW_SIX_MONTH_PROGRAMS else 1.33
        return int(round(float(cap_num) * multiplier))

    def get_fy(date):
        return date.year + 1 if date.month >= 9 else date.year

    def get_fy_label(date):
        fy = get_fy(date)
        return f"FY{str(fy)[-2:]}"

    def get_week_num(date):
        fy = get_fy(date)
        fy_start = pd.Timestamp(f"{fy-1}-09-01")
        delta = (date - fy_start).days
        return min(52, max(1, delta // 7 + 1))

    def get_week_label(date):
        return f"Week {get_week_num(date)}"

    def get_fy_week_label(date):
        return f"{get_fy_label(date)} Week {get_week_num(date)}"

    def get_month(date):
        return date.strftime("%B")

    def get_fy_month(date):
        return date.strftime("%B %Y")

    def get_quarter(date):
        m = date.month
        if m in [9, 10, 11]: return "Q1"
        elif m in [12, 1, 2]: return "Q2"
        elif m in [3, 4, 5]: return "Q3"
        else: return "Q4"

    def get_fy_quarter(date):
        return f"{get_fy_label(date)} {get_quarter(date)}"

    def compute_kpi_averages(df_source, date_col, period_fn, fy_period_fn=None, is_weekly=False, filter_flag_col=None, min_fy=None):
        if df_source.empty:
            return pd.DataFrame()

        df = df_source.copy()

        if date_col in df.columns:
            df["_Date"] = pd.to_datetime(df[date_col], errors="coerce")
            if COL_EXIT_DATE in df.columns:
                df["_Date"] = df["_Date"].fillna(pd.to_datetime(df[COL_EXIT_DATE], errors="coerce"))
        elif COL_EXIT_DATE in df.columns:
            df["_Date"] = pd.to_datetime(df[COL_EXIT_DATE], errors="coerce")
        else:
            return pd.DataFrame()

        df = df.dropna(subset=["_Date"])

        if filter_flag_col and filter_flag_col in df.columns:
            df = df[pd.to_numeric(df[filter_flag_col], errors="coerce") == 1]

        if df.empty:
            return pd.DataFrame()

        min_date = df["_Date"].min()
        max_date = pd.Timestamp.now()

        timeline = pd.date_range(start=min_date, end=max_date, freq='D')
        df_timeline = pd.DataFrame({"_Date": timeline})
        df_timeline["_period"] = df_timeline["_Date"].apply(period_fn)
        df_timeline["_fy_period"] = df_timeline["_Date"].apply(fy_period_fn) if fy_period_fn else df_timeline["_period"]
        df_timeline["_fy"] = df_timeline["_Date"].apply(get_fy_label)

        if is_weekly:
            df_timeline["_week_date"] = df_timeline["_Date"].apply(lambda d: (d - pd.Timedelta(days=d.weekday())).strftime("%Y-%m-%d"))
        else:
            df_timeline["_week_date"] = df_timeline["_Date"].dt.strftime("%Y-%m-%d")

        if min_fy:
            df_timeline = df_timeline[df_timeline["_fy"] >= min_fy]

        if df_timeline.empty:
            return pd.DataFrame()

        unique_periods = df_timeline.groupby("_fy_period", sort=False).first().reset_index()

        df["_fy_period"] = df["_Date"].apply(fy_period_fn) if fy_period_fn else df["_Date"].apply(period_fn)
        counts = df.groupby(["_fy_period", COL_PROGRAM]).size().to_dict()

        rows = []
        for _, p_row in unique_periods.iterrows():
            fy_period = p_row["_fy_period"]
            period = p_row["_period"]
            fy = p_row["_fy"]
            date_val = p_row["_week_date"] if is_weekly else p_row["_Date"].strftime("%Y-%m-%d")

            for prog in RENEW_PROGRAMS:
                cat_val = RENEW_PROGRAM_CATEGORY.get(prog, "Renew")
                city_val = assign_city_custom(prog)

                total_count = float(counts.get((fy_period, prog), 0))

                rows.append({
                    "FY": fy,
                    "Period": period,
                    "FY Period": fy_period,
                    "Date": date_val,
                    "Category": cat_val,
                    "City": city_val,
                    "Program": prog,
                    "Average": total_count
                })

        return pd.DataFrame(rows)

    def write_averages_tab(out_ss, tab_name, df_avg, period_col_name):
        if df_avg.empty:
            return

        df_out = df_avg.rename(columns={
            "Period": period_col_name,
            "FY Period": f"FY {period_col_name}"
        })

        cols = ["FY", period_col_name, f"FY {period_col_name}", "Date", "Category", "City", "Program", "Average"]
        df_out = df_out[[c for c in cols if c in df_out.columns]]

        write_tab(out_ss, tab_name, df_out)
        print(f"✅ {tab_name} written")

    def process_graduates(df_base):
        df = df_base.copy()

        df["_is_grad"] = df[COL_EXIT_REASON].apply(is_graduation_reason).astype(int)
        df = (df.sort_values(["_is_grad", COL_EXIT_DATE], ascending=[False, False])
                .drop_duplicates(subset=[COL_RECORD_ID, COL_PROGRAM, COL_START_DATE], keep="first"))

        df = df[df[COL_EXIT_DATE].notna() & (df["_is_grad"] == 1)].drop(columns=["_is_grad"]).copy()

        df["City"]            = df[COL_PROGRAM].apply(assign_city_custom)
        df["Year"]            = df[COL_EXIT_DATE].apply(constants.get_fiscal_year)
        df["Quarter"]         = df[COL_EXIT_DATE].apply(constants.get_fiscal_quarter)
        df["Year Q"]          = (df["Year"].fillna("") + " " + df["Quarter"].fillna("")).str.strip()
        df["Month"]           = pd.to_datetime(df[COL_EXIT_DATE], errors="coerce").dt.strftime("%Y-%m-01").fillna("")
        df["Days in Program"] = calc_days_in_program(df)

        df["Q1 goal"] = df[COL_PROGRAM].map(lambda p: PROGRAM_QUARTERLY_GOALS.get(p, {}).get("Q1", 0))
        df["Q2 goal"] = df[COL_PROGRAM].map(lambda p: PROGRAM_QUARTERLY_GOALS.get(p, {}).get("Q2", 0))
        df["Q3 goal"] = df[COL_PROGRAM].map(lambda p: PROGRAM_QUARTERLY_GOALS.get(p, {}).get("Q3", 0))
        df["Q4 goal"] = df[COL_PROGRAM].map(lambda p: PROGRAM_QUARTERLY_GOALS.get(p, {}).get("Q4", 0))

        df["Current FY Q Goal"]     = df[COL_PROGRAM].map(PROGRAM_GOALS)
        df["Current FY Goal"]       = df[COL_PROGRAM].map(PROGRAM_ANNUAL_GOALS)
        df["Next FY Q Projection"]  = df[COL_PROGRAM].map(PROGRAM_PROJECTIONS)
        df["Capacity"]              = df[COL_PROGRAM].map(PROGRAM_CAPACITY)
        df["Theoretical Maximum"]   = df.apply(calc_theoretical_max, axis=1)

        for k, (w_start, w_end) in constants.ACTUALS_WINDOWS.items():
            df[k] = (df[COL_EXIT_DATE].notna() & (df[COL_EXIT_DATE] >= pd.Timestamp(w_start)) & (df[COL_EXIT_DATE] <= pd.Timestamp(w_end))).astype(int)

        cols = [
            COL_RECORD_ID, COL_NAME, COL_PROGRAM, COL_START_DATE, COL_EXIT_DATE, "Days in Program", COL_EXIT_REASON,
            "City", "Year", "Quarter", "Year Q", "Month",
            "Q1 goal", "Q2 goal", "Q3 goal", "Q4 goal",
            "Current FY Q Goal", "Current FY Goal", "Next FY Q Projection", "Capacity", "Theoretical Maximum"
        ] + list(constants.ACTUALS_WINDOWS.keys())

        df = df[[c for c in cols if c in df.columns]].copy()

        df[COL_START_DATE] = fmt_date(df, COL_START_DATE)
        df[COL_EXIT_DATE]  = fmt_date(df, COL_EXIT_DATE)
        return df.reset_index(drop=True)

    def was_active_on(start_date, exit_date, ref_date):
        ref = pd.Timestamp(ref_date)
        if pd.isnull(start_date) or start_date > ref:
            return 0
        if pd.isnull(exit_date) or exit_date > ref:
            return 1
        return 0

    def process_occupancy(df_source, include_tp=False):
        df = df_source.copy()
        df["_no_exit"] = df[COL_EXIT_DATE].isna().astype(int)
        df = (df.sort_values(["_no_exit", COL_START_DATE], ascending=[False, False])
                .drop_duplicates(subset=[COL_RECORD_ID], keep="first")
                .drop(columns=["_no_exit"]))

        df["City"] = df[COL_PROGRAM].apply(assign_city_custom)
        df[constants.OCC_PRIOR_LABEL]   = df.apply(lambda r: was_active_on(r[COL_START_DATE], r[COL_EXIT_DATE], constants.OCC_PRIOR_DATE), axis=1)
        df[constants.OCC_CURRENT_LABEL] = df.apply(lambda r: was_active_on(r[COL_START_DATE], r[COL_EXIT_DATE], constants.OCC_CURRENT_DATE), axis=1)

        def count_kids_only(row):
            if row["City"] != "San Jose Women":
                return 0
            val = row.get(COL_CHILD)
            if pd.isna(val) or str(val).strip() == "":
                return 0
            parts = re.split(r'[,&]|\band\b', str(val).strip(), flags=re.IGNORECASE)
            return len([p for p in parts if p.strip()])

        df["Number of Children"] = df.apply(count_kids_only, axis=1)

        if include_tp:
            df["Program Type"] = np.where(df[COL_PROGRAM].isin(RENEW_PROGRAMS), "Renew", "Turning Point")
            df["Capacity"]           = df[COL_PROGRAM].map(PROGRAM_CAPACITY)
            df["Goal"]               = df[COL_PROGRAM].map(OCCUPANCY_GOAL)
        else:
            df["Capacity"]           = df[COL_PROGRAM].map(PROGRAM_CAPACITY)
            df["Goal"]               = df[COL_PROGRAM].map(OCCUPANCY_GOAL)

        df["Prior FY Occupancy"] = np.nan

        df["Days in Program"]    = calc_days_in_program(df)
        df["Days(Time Window)"]  = df["Days in Program"].apply(calc_days_time_window)
        df["Current Module"]     = df.apply(calculate_current_module, axis=1)

        df["Spiritual Mentor"]      = df.apply(calc_spiritual_mentor, axis=1)
        df["SM on or before Mod2?"] = df.apply(calc_sm_on_or_before_mod2, axis=1)
        df["AA Sponsor"]            = df.apply(calc_aa_sponsor, axis=1)

        extra_cols = ["Program Type"] if include_tp else []
        target_cols = [
            COL_RECORD_ID, COL_NAME, COL_PROGRAM, *extra_cols, COL_START_DATE, COL_EXIT_DATE, "Days in Program",
            "Days(Time Window)", "City", constants.OCC_PRIOR_LABEL, constants.OCC_CURRENT_LABEL,
            COL_CHILD, "Number of Children", COL_SJ_CASE_MGR, "Current Module",
            COL_SM_START_DATE, "Spiritual Mentor", "SM on or before Mod2?", "AA Sponsor", COL_ENGAGEMENT
        ] + ALL_MODULE_DATE_COLS + ["Capacity", "Goal", "Prior FY Occupancy"]

        df = df[[c for c in target_cols if c in df.columns]].copy()

        df[COL_START_DATE]    = fmt_date(df, COL_START_DATE)
        df[COL_EXIT_DATE]     = fmt_date(df, COL_EXIT_DATE)
        df[COL_SM_START_DATE] = fmt_date(df, COL_SM_START_DATE)

        for date_col in ALL_MODULE_DATE_COLS:
            if date_col in df.columns:
                df[date_col] = fmt_date(df, date_col)

        return df.reset_index(drop=True)

    def process_retention(df_base):
        df = df_base.copy()

        df[COL_START_DATE] = pd.to_datetime(df[COL_START_DATE], errors="coerce")
        df[COL_EXIT_DATE]  = pd.to_datetime(df[COL_EXIT_DATE],  errors="coerce")

        df["_no_exit"] = df[COL_EXIT_DATE].isna().astype(int)
        df = (df.sort_values(["_no_exit", COL_EXIT_DATE], ascending=[False, False])
                .drop_duplicates(subset=[COL_RECORD_ID, COL_PROGRAM, COL_START_DATE], keep="first")
                .drop(columns=["_no_exit"]))

        today_ts = pd.Timestamp.now().normalize()
        day_31_date = df[COL_START_DATE] + pd.Timedelta(days=31)
        exit_date_filled = df[COL_EXIT_DATE].fillna(far_future)

        df["Exit Reason Category"] = df[COL_EXIT_REASON].apply(categorize_exit_reason)
        df["Days in Program"]      = calc_days_in_program(df)
        is_graduated = df[COL_EXIT_DATE].notna() & df[COL_EXIT_REASON].apply(is_graduation_reason)

        in_up_to_date_cohort = (
            (df[COL_START_DATE] >= cohort_start) &
            (df[COL_START_DATE] <= today_ts)
        )

        reached_31_up_to_today = (
            in_up_to_date_cohort &
            (day_31_date >= q_start_ts) &
            (day_31_date <= today_ts) &
            (exit_date_filled >= day_31_date)
        )
        df["Achieved 31 days"] = reached_31_up_to_today.astype(int)

        is_active_today = exit_date_filled > today_ts
        tenure_today = (today_ts - df[COL_START_DATE]).dt.days
        still_or_grad_31 = (
            in_up_to_date_cohort &
            (tenure_today >= 31) &
            (is_active_today | is_graduated)
        )
        df["Still in Program(31days)/Graduated"] = still_or_grad_31.astype(int)

        q3_cohort_start = q_start_ts - pd.DateOffset(months=4)
        q3_start_ts     = q_start_ts - pd.DateOffset(months=3)
        q3_end_ts       = q_start_ts - pd.Timedelta(days=1)

        in_q3_cohort = (
            (df[COL_START_DATE] >= q3_cohort_start) &
            (df[COL_START_DATE] <= q3_end_ts)
        )

        reached_31_q3 = (
            in_q3_cohort &
            (day_31_date >= q3_start_ts) &
            (day_31_date <= q3_end_ts) &
            (exit_date_filled >= day_31_date)
        )
        df["Achieved 31 days (Last Q)"] = reached_31_q3.astype(int)

        tenure_at_q3_end = (q3_end_ts - df[COL_START_DATE]).dt.days
        still_or_grad_31_q3 = (
            reached_31_q3 &
            (tenure_at_q3_end >= 31) &
            (is_active_today | is_graduated)
        )
        df["Still in Program(31days)/Graduated(Last Q)"] = still_or_grad_31_q3.astype(int)

        # Whole prior fiscal year cohort (anchored to prior_fy_start .. prior_fy_end)
        in_prior_fy_cohort = (
            (df[COL_START_DATE] >= prior_fy_start) &
            (df[COL_START_DATE] <= prior_fy_end)
        )
        df["Prior FY Cohort"] = in_prior_fy_cohort.astype(int)

        reached_31_prior_fy = (
            in_prior_fy_cohort &
            (day_31_date >= prior_fy_start) &
            (day_31_date <= prior_fy_end) &
            (exit_date_filled >= day_31_date)
        )
        df["Achieved 31 days (Prior FY)"] = reached_31_prior_fy.astype(int)

        tenure_at_prior_fy_end = (prior_fy_end - df[COL_START_DATE]).dt.days
        active_at_prior_fy_end = exit_date_filled > prior_fy_end
        still_or_grad_31_prior_fy = (
            reached_31_prior_fy &
            (tenure_at_prior_fy_end >= 31) &
            (active_at_prior_fy_end | is_graduated)
        )
        df["Still in Program(31days)/Graduated(Prior FY)"] = still_or_grad_31_prior_fy.astype(int)

        in_current_q_cohort = (
            (df[COL_START_DATE] >= cohort_start) &
            (df[COL_START_DATE] <= q_end_ts)
        )

        gap = (df[COL_EXIT_DATE].fillna(q_end_ts) - df[COL_START_DATE]).dt.days
        is_active_at_q_end = exit_date_filled > q_end_ts

        df["City"]     = df[COL_PROGRAM].apply(assign_city_custom)
        df["Capacity"] = df[COL_PROGRAM].map(PROGRAM_CAPACITY)

        df["Year"]    = df[COL_START_DATE].apply(constants.get_fiscal_year)
        df["Quarter"] = df[COL_START_DATE].apply(constants.get_fiscal_quarter)
        df["Year Q"]  = (df["Year"].fillna("") + " " + df["Quarter"].fillna("")).str.strip()

        df["Entered Since Prior FY"] = (df[COL_EXIT_DATE].isna() | (gap > 30)).astype(int)
        df["Exit After 30 Days"]     = (df[COL_EXIT_DATE].notna() & (gap >= 31) & (~is_graduated)).astype(int)
        not_completer_or_grad = ~df[COL_EXIT_REASON].fillna("").astype(str).str.lower().str.contains(
            r"completer|graduation", regex=True
        )
        enrollment_days = (df[COL_EXIT_DATE] - df[COL_START_DATE]).dt.days
        df["Exit Before 30 Days"]  = (
            not_completer_or_grad &
            (enrollment_days < 31) &
            df[COL_EXIT_DATE].notna() &
            (df[COL_START_DATE] >= q_start_ts) &
            (df[COL_START_DATE] <= q_end_ts)
        ).astype(int)
        df["Graduated"]              = is_graduated.astype(int)
        df["Still in Program"]       = (in_current_q_cohort & is_active_at_q_end).astype(int)

        cols = [
            COL_RECORD_ID, COL_NAME, COL_PROGRAM, COL_START_DATE, COL_EXIT_DATE, "Days in Program", COL_EXIT_REASON,
            "Exit Reason Category", "City", "Year", "Quarter", "Year Q", "Capacity",
            "Entered Since Prior FY", "Exit After 30 Days", "Exit Before 30 Days",
            "Graduated", "Still in Program",
            "Still in Program(31days)/Graduated", "Achieved 31 days",
            "Still in Program(31days)/Graduated(Last Q)", "Achieved 31 days (Last Q)",
            "Prior FY Cohort", "Achieved 31 days (Prior FY)", "Still in Program(31days)/Graduated(Prior FY)"
        ]
        df = df[[c for c in cols if c in df.columns]].copy()

        df[COL_START_DATE] = fmt_date(df, COL_START_DATE)
        df[COL_EXIT_DATE]  = fmt_date(df, COL_EXIT_DATE)
        return df.reset_index(drop=True)

    def process_exit_reasons(df_base):
        df = df_base.copy()

        df[COL_START_DATE] = pd.to_datetime(df[COL_START_DATE], errors="coerce")
        df[COL_EXIT_DATE]  = pd.to_datetime(df[COL_EXIT_DATE],  errors="coerce")

        df = df[df[COL_EXIT_DATE].notna()].copy()
        df = (
            df.sort_values([COL_EXIT_DATE, COL_START_DATE], ascending=[False, False], na_position="last")
            .drop_duplicates(subset=[COL_RECORD_ID, COL_PROGRAM, COL_EXIT_DATE], keep="first")
            .copy()
        )

        reason_lower = df[COL_EXIT_REASON].fillna("").astype(str).str.lower()
        df = df[~reason_lower.str.contains(r"completer|graduation", regex=True)].copy()

        df["Exit Reason Category"] = df[COL_EXIT_REASON].apply(categorize_exit_reason)
        df["Year"]    = df[COL_EXIT_DATE].apply(constants.get_fiscal_year)
        df["Quarter"] = df[COL_EXIT_DATE].apply(constants.get_fiscal_quarter)
        df["Year Q"]  = (df["Year"].fillna("") + " " + df["Quarter"].fillna("")).str.strip()

        cols = [
            COL_NAME,
            COL_RECORD_ID,
            COL_PROGRAM,
            COL_START_DATE,
            COL_EXIT_DATE,
            COL_EXIT_REASON,
            "Exit Reason Category",
            "Year",
            "Quarter",
            "Year Q",
        ]
        df = df[[c for c in cols if c in df.columns]].copy()

        df[COL_START_DATE] = fmt_date(df, COL_START_DATE)
        df[COL_EXIT_DATE]  = fmt_date(df, COL_EXIT_DATE)
        return df.reset_index(drop=True)

    def process_ecm_clients(df_mod_raw):
        df = df_mod_raw.copy()
        if COL_ENGAGEMENT not in df.columns:
            return pd.DataFrame()

        is_enrolled = df[COL_ENGAGEMENT].fillna("").astype(str).str.strip().str.lower() == "enrolled"
        df_ecm = df[is_enrolled].copy()

        df_ecm["_start_dt"] = pd.to_datetime(df_ecm[COL_START_DATE], errors="coerce")

        df_ecm = (
            df_ecm.sort_values(by="_start_dt", ascending=False)
            .drop_duplicates(subset=[COL_RECORD_ID], keep="first")
            .drop(columns=["_start_dt"])
            .reset_index(drop=True)
        )

        def assign_ecm_city(row):
            prog = str(row.get(COL_PROGRAM, "")).strip()
            intern_prog = str(row.get("_INTERN_RESOLVED", "")).strip()

            prog_lower = prog.lower()
            intern_lower = intern_prog.lower()

            if prog_lower in INTERN_PROGRAM_NAMES or "intern" in prog_lower or (intern_prog and intern_lower != "nan"):
                target_str = intern_lower if (intern_prog and intern_lower != "nan") else prog_lower

                if "chester" in target_str:
                    return "Chester"
                elif "oakland" in target_str:
                    return "Oakland"
                elif "portland" in target_str:
                    return "Portland"
                elif "san jose men" in target_str or "sj men" in target_str or "mp" in target_str:
                    return "San Jose Men"
                elif any(x in target_str for x in ["san jose women", "sj women", "wp", "house of grace", "gv", "heritage home", "san jose youth"]):
                    return "San Jose Women"

            if any(x in prog_lower for x in ["sj wp", "wp transition", "heritage home", "san jose youth"]):
                return "San Jose Women"

            return assign_city_custom(prog)

        df_ecm["City"] = df_ecm.apply(assign_ecm_city, axis=1)

        return df_ecm

    print("Processing Graduates...")
    df_grad = process_graduates(df_base)

    print("Processing Occupancy...")
    df_occ = process_occupancy(df_base, include_tp=False)

    print("Processing Current Spiritual Mentorship...")
    df_occ_all = pd.concat([df_base, df_tp_base], ignore_index=True)
    df_occ_all = process_occupancy(df_occ_all, include_tp=True)

    print("Processing Retention...")
    df_ret = process_retention(df_base)

    print("Processing Reasons for Exit...")
    df_exit_reasons = process_exit_reasons(df_base)

    print("Processing ECM Clients...")
    df_ecm = process_ecm_clients(df_mod_raw)

    processed_file = find_file_id(drive_service, output_file, output_folder_id, "application/vnd.google-apps.spreadsheet")
    if processed_file:
        spreadsheet = _open_sheet_with_retry(gc, processed_file['id'])
        print(f"📄 Opened existing: '{output_file}'")
    else:
        file_metadata = {
            'name': output_file,
            'mimeType': 'application/vnd.google-apps.spreadsheet',
            'parents': [output_folder_id]
        }
        new_sheet = drive_service.files().create(body=file_metadata, supportsAllDrives=True).execute()
        spreadsheet = _open_sheet_with_retry(gc, new_sheet['id'])
        print(f"📄 Created new: '{output_file}'")

    write_tab(spreadsheet, "Raw Data",                     df_raw)
    write_tab(spreadsheet, "Renew Graduates",              df_grad)
    write_tab(spreadsheet, "Occupancy",                    df_occ)
    write_tab(spreadsheet, "Current Spiritual Mentorship", df_occ_all)
    write_tab(spreadsheet, "Retention",                    df_ret)
    write_tab(spreadsheet, "Reasons for Exit",             df_exit_reasons)
    write_tab(spreadsheet, "ECM Clients",                  df_ecm)

    print("\nComputing Renew Graduates Averages...")
    write_averages_tab(
        spreadsheet, "Graduates Weekly Avg",
        compute_kpi_averages(df_grad, COL_EXIT_DATE, get_week_label, get_fy_week_label, is_weekly=True, min_fy="FY26"),
        "Week"
    )
    write_averages_tab(
        spreadsheet, "Graduates Monthly Avg",
        compute_kpi_averages(df_grad, COL_EXIT_DATE, get_month, get_fy_month),
        "Month"
    )
    write_averages_tab(
        spreadsheet, "Graduates Quarterly Avg",
        compute_kpi_averages(df_grad, COL_EXIT_DATE, get_quarter, get_fy_quarter),
        "Quarter"
    )

    try:
        spreadsheet.del_worksheet(spreadsheet.worksheet("Sheet1"))
    except Exception:
        pass

    print(f"\n🎉 Processing complete!: {spreadsheet.url}")


if __name__ == "__main__":
    print("🚀 Starting Renew Processing")
    run_renew_processing(
        input_folder_name="Apricot Report Incoming",
        output_folder_name="KPI Processed Data"
    )