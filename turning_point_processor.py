"""
This script processes the Turning Point Report and outputs key KPI tabs,
including Weekly (FY26+), Monthly, and Quarterly average tabs for Graduates and Successfully Housed.
Includes complete zero-filling across all programs up to the current date.
Dynamically pulls FY27 quarterly goals and capacity by city from Shared Drives.
"""

import warnings
import pandas as pd
from auth_utils import get_services
from drive_utils import (
    resolve_folder_id,
    download_drive_file,
    find_file_id,
    load_raw,
    write_tab,
    load_program_goal_metrics,
)
import constants

warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")

# Normalized set of intern program titles (case-insensitive)
INTERN_PROGRAM_NAMES = {
    "program graduate intern",
    "leadership module",
    "cdac trainee",
}

# Map programs to high-level categories
TP_PROGRAM_CATEGORY = {
    "Chester Men Turning Point": "Men Turning Point",
    "Oakland Men Turning Point": "Men Turning Point",
    "San Jose Men Turning Point": "Men Turning Point",
    "Portland Men Turning Point": "Men Turning Point",
    "Chester Women Turning Point": "Women Turning Point",
    "GV Turning Point": "Women Turning Point",
    "Heritage Home": "Women Turning Point",
    "Oakland Women Turning Point": "Women Turning Point",
    "Portland Community of Hope": "Women Turning Point",
    "San Jose Youth Collective": "Women Turning Point",
    "Oakland Youth Collective": "Women Turning Point",
    "Portland Youth Collective": "Women Turning Point",
    "Chester Turning Point": "Turning Point",
}

PROGRAMS_TO_INCLUDE = [
    "Heritage Home",
    "Oakland Women Turning Point",
    "San Jose Men Turning Point",
    "Chester Men Turning Point",
    "Chester Women Turning Point",
    "GV Turning Point",
    "Oakland Men Turning Point",
    "Oakland Youth Collective",
    "Portland Men Turning Point",
    "Portland Community of Hope",
    "Portland Youth Collective",
    "San Jose Youth Collective",
    "Chester Turning Point",
]

# Mapping of Program Enrolling -> (City KPI Goal Filename, Worksheet Tab Name)
PROGRAM_GOAL_FILES = {
    "Chester Men Turning Point":   ("Chester FY27 KPI Goals",        "Men Turning Point"),
    "Chester Turning Point":       ("Chester FY27 KPI Goals",        "Men Turning Point"),
    "Chester Women Turning Point": ("Chester FY27 KPI Goals",        "Women Turning Point"),
    "Oakland Men Turning Point":   ("Oakland FY27 KPI Goals",        "Men Turning Point"),
    "Oakland Youth Collective":    ("Oakland FY27 KPI Goals",        "Men Turning Point"),
    "Oakland Women Turning Point": ("Oakland FY27 KPI Goals",        "Women Turning Point"),
    "Portland Men Turning Point":  ("Portland FY27 KPI Goals",       "Men Turning Point"),
    "Portland Youth Collective":   ("Portland FY27 KPI Goals",       "Men Turning Point"),
    "Portland Community of Hope":  ("Portland FY27 KPI Goals",       "Women Turning Point"),
    "San Jose Men Turning Point":  ("San Jose Men FY27 KPI Goals",   "Men Turning Point"),
    "GV Turning Point":            ("San Jose Women FY27 KPI Goals", "GV Turning Point"),
    "Heritage Home":               ("San Jose Women FY27 KPI Goals", "Heritage Home"),
    "San Jose Youth Collective":   ("San Jose Women FY27 KPI Goals", "Youth Collective"),
}

CHILDREN_FILE_NAME = "Children in All Programs merged.xlsx"
CHILDREN_LIVING_STATUSES = {"yes", "overnight visits"}


def load_fy27_tp_kpi_goals(drive_service, gc, active_quarter):
    """
    Reads each city's FY27 KPI Goals sheet using shared drive_utils helpers:
      - Capacity: active quarter point value
      - Occupancy: active quarter point value (non-cumulative)
      - Graduates: cumulative sum Q1..active_quarter
      - Successfully Housed: cumulative sum Q1..active_quarter from row named 'Successfully Housed'
    """
    metrics = load_program_goal_metrics(
        drive_service=drive_service,
        gc=gc,
        program_goal_files=PROGRAM_GOAL_FILES,
        active_quarter=active_quarter,
        fy_prefix="FY27",
        metric_specs={
            "capacity":  {"patterns": r"^capacity$",            "mode": "point",      "default": 0},
            "occupancy": {"patterns": r"^occupancy$",           "mode": "point",      "default": 0},
            "graduates": {"patterns": r"^graduates",            "mode": "cumulative", "default": 0},
            "housed":    {"patterns": r"^successfully housed$", "mode": "cumulative", "default": 0},
        },
    )
    return metrics["capacity"], metrics["occupancy"], metrics["graduates"], metrics["housed"]


def assign_city_tp(program_name):
    """Maps Turning Point program names to their city."""
    prog_str = str(program_name).strip().lower()
    if any(x in prog_str for x in ["san jose women", "gv turning point", "heritage home", "san jose youth"]):
        return "San Jose Women"
    if "san jose men" in prog_str or "sj men" in prog_str:
        return "San Jose Men"
    if "oakland" in prog_str:
        return "Oakland"
    if "portland" in prog_str:
        return "Portland"
    if "chester" in prog_str:
        return "Chester"
    return "Other"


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


def load_child_counts_by_parent(
    drive_service,
    children_folder_id,
    program_col="Program Enrolling_2091",
    name_col="Name_2057",
    living_col="Living with parent at CT?",
    match_program_fn=None,
    header_row=1,
):
    """
    Downloads 'Children in All Programs merged.xlsx' (header at row 2 -> header_row=1 in load_raw),
    filters 'Living with parent at CT?' to 'Yes' or 'Overnight Visits', and counts
    matching rows grouped by (normalized Program Enrolling_2091, Name_2057).
    """
    print(f"Downloading {CHILDREN_FILE_NAME} (header_row={header_row})...")
    fh, _, _ = download_drive_file(drive_service, CHILDREN_FILE_NAME, children_folder_id)
    df_children = load_raw(fh, header_row=header_row)

    if df_children.empty:
        return {}

    resolved_living_col = living_col if living_col in df_children.columns else next(
        (c for c in df_children.columns if "living with parent" in str(c).lower()), None
    )
    if resolved_living_col is None:
        print("⚠️ Warning: 'Living with parent at CT?' column not found in children report; returning 0 child counts.")
        return {}

    living_norm = df_children[resolved_living_col].astype(str).str.strip().str.lower()
    df_filtered = df_children[living_norm.isin(CHILDREN_LIVING_STATUSES)].copy()
    if df_filtered.empty:
        return {}

    df_filtered["_prog_norm"] = df_filtered[program_col].astype(str).str.strip()
    if match_program_fn:
        df_filtered["_prog_norm"] = df_filtered["_prog_norm"].apply(match_program_fn)

    df_filtered["_name_norm"] = df_filtered[name_col].astype(str).str.strip()
    df_filtered = df_filtered[
        df_filtered["_prog_norm"].notna()
        & (df_filtered["_prog_norm"] != "")
        & (df_filtered["_prog_norm"].str.lower() != "nan")
        & df_filtered["_name_norm"].notna()
        & (df_filtered["_name_norm"] != "")
        & (df_filtered["_name_norm"].str.lower() != "nan")
    ]

    grouped = (
        df_filtered.groupby(["_prog_norm", "_name_norm"])
        .size()
        .reset_index(name="child_row_count")
    )

    return {
        (row["_prog_norm"].lower(), row["_name_norm"].lower()): int(row["child_row_count"])
        for _, row in grouped.iterrows()
    }


def run_turning_point_processing(
    input_file="Turning Point Report.xlsx",
    output_file="Turning Point Report - Processed",
    input_folder_name=None,
    output_folder_name=None,
    children_folder_name="Apricot Report Incoming",
    children_header_row=1,
):
    print("🚀 Starting Turning Point Processing")
    RAW_DATA_HEADER_ROW = 3
    RAW_DATA_START_COL  = 1

    COL_RECORD_ID        = "Record Id_102"
    COL_NAME             = "Name_2057"
    COL_PROGRAM          = "Program Enrolling_2091"
    COL_START_DATE       = "Start Date_2090"
    COL_EXIT_DATE        = "Exit Date_2100"
    COL_EXIT_REASON      = "Primary Reason for Exit_2102"
    COL_HOUSED_OLD       = "Successfully Housed (Is Housing Healthy?)_4368"
    COL_HOUSED_NEW       = "Successfully Housed_7011"
    COL_HOUSING_ACQUIRED = "Date Housing Acquired_7014"
    COL_HOUSING_CHECK    = "Date of Housing Check_5141"

    drive_service, gc, _ = get_services()
    constants.sync_constants()

    q_start_ts     = pd.Timestamp(constants.CURRENT_Q_START)
    active_quarter = constants.get_fiscal_quarter(q_start_ts)

    print(f"📅 Active Reporting Quarter: {constants.get_fiscal_year(q_start_ts)} {active_quarter}")

    TP_CAPACITY, TP_OCC_GOAL, TP_GRAD_GOAL, TP_HOUSED_GOAL = load_fy27_tp_kpi_goals(
        drive_service, gc, active_quarter
    )

    input_folder_id    = resolve_folder_id(drive_service, input_folder_name, "Input")
    output_folder_id   = resolve_folder_id(drive_service, output_folder_name, "Output")
    children_folder_id = resolve_folder_id(drive_service, children_folder_name, "Input")

    print(f"Downloading {input_file}...")
    fh, _, _ = download_drive_file(drive_service, input_file, input_folder_id)
    df_raw = load_raw(fh, header_row=RAW_DATA_HEADER_ROW, start_col=RAW_DATA_START_COL)

    if COL_RECORD_ID in df_raw.columns and COL_NAME in df_raw.columns:
        cols_raw = list(df_raw.columns)
        cols_raw.remove(COL_NAME)
        rec_idx = cols_raw.index(COL_RECORD_ID)
        cols_raw.insert(rec_idx + 1, COL_NAME)
        df_raw = df_raw[cols_raw]

    prog_lower_map = {p.lower(): p for p in PROGRAMS_TO_INCLUDE}
    prog_lower_map["chester women's turning point"] = "Chester Women Turning Point"

    def match_program(val):
        if pd.isna(val):
            return val
        return prog_lower_map.get(str(val).strip().lower(), str(val).strip())

    child_counts_map = load_child_counts_by_parent(
        drive_service=drive_service,
        children_folder_id=children_folder_id,
        program_col=COL_PROGRAM,
        name_col=COL_NAME,
        living_col="Living with parent at CT?",
        match_program_fn=match_program,
        header_row=children_header_row,
    )

    df_base = df_raw.copy()
    df_base[COL_PROGRAM]    = df_base[COL_PROGRAM].replace("Chester Women's Turning Point", "Chester Women Turning Point")
    df_base[COL_START_DATE] = pd.to_datetime(df_base[COL_START_DATE], errors="coerce")
    df_base[COL_EXIT_DATE]  = pd.to_datetime(df_base[COL_EXIT_DATE],  errors="coerce")
    if COL_HOUSING_CHECK in df_base.columns:
        df_base[COL_HOUSING_CHECK] = pd.to_datetime(df_base[COL_HOUSING_CHECK], errors="coerce")
    if COL_HOUSING_ACQUIRED in df_base.columns:
        df_base[COL_HOUSING_ACQUIRED] = pd.to_datetime(df_base[COL_HOUSING_ACQUIRED], errors="coerce")

    df_base["_INTERN_RESOLVED"] = df_base.apply(get_intern_program_value, axis=1)
    df_base["_ORIGINAL_PROGRAM"] = df_base[COL_PROGRAM]

    is_intern = df_base[COL_PROGRAM].astype(str).str.strip().str.lower().isin(INTERN_PROGRAM_NAMES)
    df_base.loc[is_intern, COL_PROGRAM] = df_base.loc[is_intern, "_INTERN_RESOLVED"].apply(match_program)

    def get_week_start(dt_series):
        dt = pd.to_datetime(dt_series, errors="coerce")
        return dt.apply(lambda d: (d - pd.Timedelta(days=d.weekday())).strftime("%Y-%m-%d") if pd.notna(d) else "")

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

    def fmt_date(df, col):
        return pd.to_datetime(df[col], errors="coerce").dt.strftime("%Y-%m-%d").fillna("")

    def process_exited_category(df_base, reasons_list=None):
        df = df_base.copy()

        is_orig_intern = df["_ORIGINAL_PROGRAM"].astype(str).str.strip().str.lower().isin(INTERN_PROGRAM_NAMES)
        df = df[~is_orig_intern].copy()
        df = df[df[COL_PROGRAM].isin(PROGRAMS_TO_INCLUDE)].reset_index(drop=True)

        df["_priority"] = df[COL_EXIT_REASON].isin(reasons_list).astype(int) if reasons_list else 0
        df = (df.sort_values(["_priority", COL_EXIT_DATE], ascending=[False, False])
                .drop_duplicates(subset=[COL_RECORD_ID, COL_PROGRAM, COL_START_DATE], keep="first")
                .drop(columns=["_priority"]))

        mask = df[COL_EXIT_DATE].notna()
        if reasons_list:
            mask &= df[COL_EXIT_REASON].isin(reasons_list)
        df = df[mask].copy()

        df["City"]              = df[COL_PROGRAM].apply(assign_city_tp)
        df["Year"]              = df[COL_EXIT_DATE].apply(constants.get_fiscal_year)
        df["Quarter"]           = df[COL_EXIT_DATE].apply(constants.get_fiscal_quarter)
        df["Year Q"]            = (df["Year"].fillna("") + " " + df["Quarter"].fillna("")).str.strip()
        df["Week"]              = get_week_start(df[COL_EXIT_DATE])
        df["Current FY Q Goal"] = df[COL_PROGRAM].map(TP_GRAD_GOAL).fillna(0).astype(int)

        for k, (w_start, w_end) in constants.ACTUALS_WINDOWS.items():
            df[k] = (df[COL_EXIT_DATE].notna() & (df[COL_EXIT_DATE] >= pd.Timestamp(w_start)) & (df[COL_EXIT_DATE] <= pd.Timestamp(w_end))).astype(int)

        cols = [
            COL_RECORD_ID, COL_NAME, COL_PROGRAM, COL_START_DATE, COL_EXIT_DATE, COL_EXIT_REASON,
            "City", "Year", "Quarter", "Year Q", "Week", "Current FY Q Goal"
        ] + list(constants.ACTUALS_WINDOWS.keys())

        df = df[[c for c in cols if c in df.columns]].copy()
        df[COL_START_DATE] = fmt_date(df, COL_START_DATE)
        df[COL_EXIT_DATE]  = fmt_date(df, COL_EXIT_DATE)
        for k in constants.ACTUALS_WINDOWS.keys():
            if k in df.columns:
                df[k] = df[k].fillna(0).astype(int)
        return df.reset_index(drop=True)

    def was_active_on(start_date, exit_date, ref_date):
        ref = pd.Timestamp(ref_date)
        if pd.isnull(start_date) or start_date > ref:
            return 0
        if pd.isnull(exit_date) or exit_date > ref:
            return 1
        return 0

    def process_occupancy(df_base, child_counts):
        df = df_base[df_base[COL_PROGRAM].isin(PROGRAMS_TO_INCLUDE)].copy()
        df["_no_exit"] = df[COL_EXIT_DATE].isna().astype(int)
        df = (df.sort_values(["_no_exit", COL_START_DATE], ascending=[False, False])
                .drop_duplicates(subset=[COL_RECORD_ID], keep="first")
                .drop(columns=["_no_exit"]))

        df["City"] = df[COL_PROGRAM].apply(assign_city_tp)
        df[constants.OCC_PRIOR_LABEL]   = df.apply(lambda r: was_active_on(r[COL_START_DATE], r[COL_EXIT_DATE], constants.OCC_PRIOR_DATE), axis=1)
        df[constants.OCC_CURRENT_LABEL] = df.apply(lambda r: was_active_on(r[COL_START_DATE], r[COL_EXIT_DATE], constants.OCC_CURRENT_DATE), axis=1)

        def get_child_row_count(row):
            prog = str(row.get(COL_PROGRAM, "")).strip().lower()
            name = str(row.get(COL_NAME, "")).strip().lower()
            return child_counts.get((prog, name), 0)

        df["Number of Children"] = df.apply(get_child_row_count, axis=1)

        df[constants.OCC_CURRENT_LABEL] = pd.to_numeric(df[constants.OCC_CURRENT_LABEL], errors="coerce").fillna(0).astype(int)

        if "Current Period Actuals" in df.columns:
            df["Current Period Actuals"] = df[constants.OCC_CURRENT_LABEL]

        df["Capacity"] = df[COL_PROGRAM].map(TP_CAPACITY)
        df["Goal"]     = df[COL_PROGRAM].map(TP_OCC_GOAL)

        cols = [
            COL_RECORD_ID, COL_NAME, COL_PROGRAM, COL_START_DATE, COL_EXIT_DATE,
            "City", constants.OCC_PRIOR_LABEL, constants.OCC_CURRENT_LABEL,
            "Number of Children", "Capacity", "Goal"
        ]
        df = df[[c for c in cols if c in df.columns]].copy()
        df[COL_START_DATE] = fmt_date(df, COL_START_DATE)
        df[COL_EXIT_DATE]  = fmt_date(df, COL_EXIT_DATE)
        for col in [constants.OCC_PRIOR_LABEL, constants.OCC_CURRENT_LABEL, "Number of Children", "Capacity", "Goal"]:
            if col in df.columns:
                df[col] = pd.to_numeric(df[col], errors="coerce")
        return df.reset_index(drop=True)

    def process_housed(df_raw):
        df = df_raw.copy()
        df[COL_PROGRAM]    = df[COL_PROGRAM].replace("Chester Women's Turning Point", "Chester Women Turning Point")
        df[COL_START_DATE] = pd.to_datetime(df[COL_START_DATE], errors="coerce")
        df[COL_EXIT_DATE]  = pd.to_datetime(df[COL_EXIT_DATE],  errors="coerce")
        if COL_HOUSING_CHECK in df.columns:
            df[COL_HOUSING_CHECK] = pd.to_datetime(df[COL_HOUSING_CHECK], errors="coerce")
        if COL_HOUSING_ACQUIRED in df.columns:
            df[COL_HOUSING_ACQUIRED] = pd.to_datetime(df[COL_HOUSING_ACQUIRED], errors="coerce")

        df["_INTERN_RESOLVED"] = df.apply(get_intern_program_value, axis=1)

        is_intern = df[COL_PROGRAM].astype(str).str.strip().str.lower().isin(INTERN_PROGRAM_NAMES)
        df.loc[is_intern, COL_PROGRAM] = df.loc[is_intern, "_INTERN_RESOLVED"].apply(match_program)

        df = df[df[COL_PROGRAM].isin(PROGRAMS_TO_INCLUDE)].reset_index(drop=True)

        def eval_housed(row):
            exit_dt = row.get(COL_EXIT_DATE)
            if pd.isna(exit_dt):
                return 0

            val_n = str(row.get(COL_HOUSED_NEW, '')).strip().lower() if COL_HOUSED_NEW in row else ''
            has_new_yes = (val_n not in ['', 'nan', 'none', 'nat']) and ('yes' in val_n)

            val_o = str(row.get(COL_HOUSED_OLD, '')).strip().lower() if COL_HOUSED_OLD in row else ''
            has_old_yes = (val_o not in ['', 'nan', 'none', 'nat']) and ('yes' in val_o)

            if get_fy(exit_dt) >= 2027:
                has_acquired = pd.notna(row.get(COL_HOUSING_ACQUIRED)) if COL_HOUSING_ACQUIRED in row else False
                return 1 if (has_new_yes or has_acquired or has_old_yes) else 0

            return 1 if (has_new_yes or has_old_yes) else 0

        df["Successfully Housed?"] = df.apply(eval_housed, axis=1)

        actuals_cols = list(constants.ACTUALS_WINDOWS.keys())
        for k, (w_start, w_end) in constants.ACTUALS_WINDOWS.items():
            df[k] = (
                df[COL_EXIT_DATE].notna() &
                (df[COL_EXIT_DATE] >= pd.Timestamp(w_start)) &
                (df[COL_EXIT_DATE] <= pd.Timestamp(w_end)) &
                (df["Successfully Housed?"] == 1)
            ).astype(int)

        id_actuals = df.groupby([COL_RECORD_ID, COL_PROGRAM])[actuals_cols].max()

        df = (df.sort_values(["Successfully Housed?", COL_EXIT_DATE], ascending=[False, False])
                .drop_duplicates(subset=[COL_RECORD_ID, COL_PROGRAM], keep="first"))

        df = df.drop(columns=actuals_cols).merge(id_actuals, on=[COL_RECORD_ID, COL_PROGRAM], how="left")

        df["City"]     = df[COL_PROGRAM].apply(assign_city_tp)
        df["Year"]     = df[COL_EXIT_DATE].apply(constants.get_fiscal_year)
        df["Quarter"]  = df[COL_EXIT_DATE].apply(constants.get_fiscal_quarter)
        df["Year Q"]   = (df["Year"].fillna("") + " " + df["Quarter"].fillna("")).str.strip()
        df["Week"]     = get_week_start(df[COL_EXIT_DATE])
        df["Capacity"] = df[COL_PROGRAM].map(TP_CAPACITY)
        df["Goal"]     = df[COL_PROGRAM].map(TP_HOUSED_GOAL).fillna(0).astype(int)

        cols = [
            COL_RECORD_ID, COL_NAME, COL_PROGRAM, COL_START_DATE, COL_EXIT_DATE,
            COL_HOUSING_ACQUIRED, COL_HOUSING_CHECK, COL_EXIT_REASON,
            "City", "Year", "Quarter", "Year Q", "Week", "Successfully Housed?", "Capacity", "Goal"
        ] + actuals_cols

        df = df[[c for c in cols if c in df.columns]].copy()
        df[COL_START_DATE] = fmt_date(df, COL_START_DATE)
        df[COL_EXIT_DATE]  = fmt_date(df, COL_EXIT_DATE)
        if COL_HOUSING_ACQUIRED in df.columns:
            df[COL_HOUSING_ACQUIRED] = fmt_date(df, COL_HOUSING_ACQUIRED)
        if COL_HOUSING_CHECK in df.columns:
            df[COL_HOUSING_CHECK] = fmt_date(df, COL_HOUSING_CHECK)
        for k in actuals_cols:
            if k in df.columns:
                df[k] = df[k].fillna(0).astype(int)

        return df.reset_index(drop=True)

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

            for prog in PROGRAMS_TO_INCLUDE:
                cat_val = TP_PROGRAM_CATEGORY.get(prog, "Turning Point")
                city_val = assign_city_tp(prog)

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

    print("Processing Graduates...")
    df_grad = process_exited_category(df_base, reasons_list=["Graduation"])

    print("Processing Occupancy...")
    df_occ = process_occupancy(df_base, child_counts_map)

    print("Processing Housed...")
    df_housed = process_housed(df_raw)

    processed_file = find_file_id(drive_service, output_file, output_folder_id, "application/vnd.google-apps.spreadsheet")
    if processed_file:
        spreadsheet = gc.open_by_key(processed_file['id'])
        print(f"📄 Opened existing spreadsheet: '{output_file}'")
    else:
        file_metadata = {
            'name': output_file,
            'mimeType': 'application/vnd.google-apps.spreadsheet',
            'parents': [output_folder_id]
        }
        new_sheet = drive_service.files().create(body=file_metadata, supportsAllDrives=True).execute()
        spreadsheet = gc.open_by_key(new_sheet['id'])
        print(f"📄 Created new spreadsheet: '{output_file}'")

    write_tab(spreadsheet, "Raw Data",                df_raw)
    write_tab(spreadsheet, "Turning Point Graduates", df_grad)
    write_tab(spreadsheet, "Turning Point Occupancy", df_occ)
    write_tab(spreadsheet, "Successfully Housed",     df_housed)

    print("\nComputing Graduates Averages...")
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

    print("\nComputing Successfully Housed Averages...")
    write_averages_tab(
        spreadsheet, "Successfully Housed Weekly Avg",
        compute_kpi_averages(df_housed, COL_EXIT_DATE, get_week_label, get_fy_week_label, is_weekly=True, filter_flag_col="Successfully Housed?", min_fy="FY26"),
        "Week"
    )
    write_averages_tab(
        spreadsheet, "Successfully Housed Monthly Avg",
        compute_kpi_averages(df_housed, COL_EXIT_DATE, get_month, get_fy_month, filter_flag_col="Successfully Housed?"),
        "Month"
    )
    write_averages_tab(
        spreadsheet, "Successfully Housed Quarterly Avg",
        compute_kpi_averages(df_housed, COL_EXIT_DATE, get_quarter, get_fy_quarter, filter_flag_col="Successfully Housed?"),
        "Quarter"
    )

    try:
        spreadsheet.del_worksheet(spreadsheet.worksheet("Sheet1"))
    except Exception:
        pass

    print(f"\n🎉 Done! View sheet at: {spreadsheet.url}")


if __name__ == "__main__":
    print("🚀 Starting Turning Point Processing")
    run_turning_point_processing(
        input_folder_name="Apricot Report Incoming",
        output_folder_name="KPI Processed Data",
        children_folder_name="Apricot Report Incoming",
        children_header_row=1,
    )