"""
Processes the Turning Point Report and outputs key KPI tabs,
including Weekly (FY26+), Monthly, and Quarterly average tabs for Graduates
and Successfully Housed, with zero-filling and single-pass KPI goal caching.
"""

import warnings
import pandas as pd
from auth_utils import get_services
from drive_utils import (
    call_with_retry,
    resolve_folder_id,
    download_drive_file,
    find_file_id,
    load_raw,
    write_tab,
    load_program_goal_grids,
    load_program_goal_metrics,
    get_cumulative_quarter_metric,
)
import constants

warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")

INTERN_PROGRAM_NAMES = {
    "program graduate intern",
    "leadership module",
    "cdac trainee",
}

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

CHILDREN_FILE_NAME = "Children in All Programs merged.xlsx"
CHILDREN_LIVING_STATUSES = {"yes", "overnight visits"}


def get_tp_program_goal_files(fy_label):
    """Mapping of Program Enrolling -> (City KPI Goal Filename, Worksheet Tab Name) for active FY."""
    return {
        "Chester Men Turning Point":   (f"Chester {fy_label} KPI Goals",        "Men Turning Point"),
        "Chester Turning Point":       (f"Chester {fy_label} KPI Goals",        "Men Turning Point"),
        "Chester Women Turning Point": (f"Chester {fy_label} KPI Goals",        "Women Turning Point"),
        "Oakland Men Turning Point":   (f"Oakland {fy_label} KPI Goals",        "Men Turning Point"),
        "Oakland Youth Collective":    (f"Oakland {fy_label} KPI Goals",        "Men Turning Point"),
        "Oakland Women Turning Point": (f"Oakland {fy_label} KPI Goals",        "Women Turning Point"),
        "Portland Men Turning Point":  (f"Portland {fy_label} KPI Goals",       "Men Turning Point"),
        "Portland Youth Collective":   (f"Portland {fy_label} KPI Goals",       "Men Turning Point"),
        "Portland Community of Hope":  (f"Portland {fy_label} KPI Goals",       "Women Turning Point"),
        "San Jose Men Turning Point":  (f"San Jose Men {fy_label} KPI Goals",   "Men Turning Point"),
        "GV Turning Point":            (f"San Jose Women {fy_label} KPI Goals", "GV Turning Point"),
        "Heritage Home":               (f"San Jose Women {fy_label} KPI Goals", "Heritage Home"),
        "San Jose Youth Collective":   (f"San Jose Women {fy_label} KPI Goals", "Youth Collective"),
    }


def load_all_tp_goals(drive_service, gc, active_quarter, active_fy):
    """Single-pass KPI goal loader: reads each city tab once for active-quarter and Q1-Q4 metrics."""
    goal_files = get_tp_program_goal_files(active_fy)
    folder_path = ["CityTeam Impact Data", "CityTeam KPIs", active_fy, "Program Goals"]

    grids_by_program, unique_tabs = load_program_goal_grids(
        drive_service=drive_service,
        gc=gc,
        program_goal_files=goal_files,
        fy_prefix=active_fy,
        folder_path=folder_path,
    )
    print(f"📊 Loaded {unique_tabs} unique KPI goal tabs (single pass).")

    metrics = load_program_goal_metrics(
        drive_service=drive_service,
        gc=gc,
        program_goal_files=goal_files,
        active_quarter=active_quarter,
        fy_prefix=active_fy,
        folder_path=folder_path,
        grids_by_program=grids_by_program,
        metric_specs={
            "capacity":  {"patterns": r"^capacity$",            "mode": "point",      "default": 0},
            "occupancy": {"patterns": r"^occupancy$",           "mode": "point",      "default": 0},
            "graduates": {"patterns": r"^graduates",            "mode": "cumulative", "default": 0},
            "housed":    {"patterns": r"^successfully housed$", "mode": "cumulative", "default": 0},
        },
    )

    annual_grad = {}
    annual_housed = {}
    for program, rows in grids_by_program.items():
        annual_grad[program] = get_cumulative_quarter_metric(
            rows,
            row_label_patterns=r"^graduates",
            active_quarter="Q4",
            fy_prefix=active_fy,
            default=0,
        )
        annual_housed[program] = get_cumulative_quarter_metric(
            rows,
            row_label_patterns=r"^successfully housed$",
            active_quarter="Q4",
            fy_prefix=active_fy,
            default=0,
        )

    return (
        metrics["capacity"],
        metrics["occupancy"],
        metrics["graduates"],
        metrics["housed"],
        annual_grad,
        annual_housed,
    )


def assign_city_tp(program_name):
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
    post_grad = row.get("Post Graduate Program Association_6619")
    intern_prog = row.get("Intern Program_6619")

    post_str = str(post_grad).strip() if pd.notna(post_grad) and str(post_grad).strip().lower() != "nan" else None
    intern_str = str(intern_prog).strip() if pd.notna(intern_prog) and str(intern_prog).strip().lower() != "nan" else None
    return post_str or intern_str


def load_child_counts_by_parent(
    drive_service,
    children_folder_id,
    program_col="Program Enrolling_2091",
    name_col="Name_2057",
    living_col="Living with parent at CT?",
    match_program_fn=None,
    header_row=1,
):
    print(f"Downloading {CHILDREN_FILE_NAME} (header_row={header_row})...")
    fh, _, _ = download_drive_file(drive_service, CHILDREN_FILE_NAME, children_folder_id)
    df_children = load_raw(fh, header_row=header_row)
    if df_children.empty:
        return {}

    resolved_living_col = living_col if living_col in df_children.columns else next(
        (c for c in df_children.columns if "living with parent" in str(c).lower()), None
    )
    if resolved_living_col is None:
        print("⚠️ Warning: 'Living with parent at CT?' column not found; returning 0 child counts.")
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
    RAW_DATA_START_COL = 1

    COL_RECORD_ID = "Record Id_102"
    COL_NAME = "Name_2057"
    COL_PROGRAM = "Program Enrolling_2091"
    COL_START_DATE = "Start Date_2090"
    COL_EXIT_DATE = "Exit Date_2100"
    COL_EXIT_REASON = "Primary Reason for Exit_2102"
    COL_HOUSED_OLD = "Successfully Housed (Is Housing Healthy?)_4368"
    COL_HOUSED_NEW = "Successfully Housed_7011"
    COL_HOUSING_ACQUIRED = "Date Housing Acquired_7014"
    COL_HOUSING_CHECK = "Date of Housing Check_5141"

    drive_service, gc, _ = get_services()
    constants.sync_constants()

    q_start_ts = pd.Timestamp(constants.CURRENT_Q_START)
    active_fy = constants.FY_LABEL
    active_quarter = constants.get_fiscal_quarter(q_start_ts)
    print(f"📅 Active Reporting Quarter: {active_fy} {active_quarter}")

    (
        tp_capacity,
        tp_occ_goal,
        tp_grad_goal,
        tp_housed_goal,
        tp_annual_grad_goal,
        tp_annual_housed_goal,
    ) = load_all_tp_goals(drive_service, gc, active_quarter, active_fy)

    input_folder_id = resolve_folder_id(drive_service, input_folder_name, "Input")
    output_folder_id = resolve_folder_id(drive_service, output_folder_name, "Output")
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

    def prepare_tp_dataframe(df_source):
        df = df_source.copy()
        df[COL_PROGRAM] = df[COL_PROGRAM].replace("Chester Women's Turning Point", "Chester Women Turning Point")
        df[COL_START_DATE] = pd.to_datetime(df[COL_START_DATE], errors="coerce")
        df[COL_EXIT_DATE] = pd.to_datetime(df[COL_EXIT_DATE], errors="coerce")
        if COL_HOUSING_CHECK in df.columns:
            df[COL_HOUSING_CHECK] = pd.to_datetime(df[COL_HOUSING_CHECK], errors="coerce")
        if COL_HOUSING_ACQUIRED in df.columns:
            df[COL_HOUSING_ACQUIRED] = pd.to_datetime(df[COL_HOUSING_ACQUIRED], errors="coerce")

        df["_INTERN_RESOLVED"] = df.apply(get_intern_program_value, axis=1)
        df["_ORIGINAL_PROGRAM"] = df[COL_PROGRAM]
        is_intern = df[COL_PROGRAM].astype(str).str.strip().str.lower().isin(INTERN_PROGRAM_NAMES)
        df.loc[is_intern, COL_PROGRAM] = df.loc[is_intern, "_INTERN_RESOLVED"].apply(match_program)
        return df

    child_counts_map = load_child_counts_by_parent(
        drive_service=drive_service,
        children_folder_id=children_folder_id,
        program_col=COL_PROGRAM,
        name_col=COL_NAME,
        living_col="Living with parent at CT?",
        match_program_fn=match_program,
        header_row=children_header_row,
    )

    df_base = prepare_tp_dataframe(df_raw)

    def get_week_start(dt_series):
        dt = pd.to_datetime(dt_series, errors="coerce")
        monday = dt - pd.to_timedelta(dt.dt.dayofweek, unit="D")
        return monday.dt.strftime("%Y-%m-%d").fillna("")

    def get_fy(date):
        return date.year + 1 if date.month >= 9 else date.year

    def get_fy_label(date):
        return f"FY{str(get_fy(date))[-2:]}"

    def get_week_num(date):
        fy = get_fy(date)
        fy_start = pd.Timestamp(f"{fy - 1}-09-01")
        return min(52, max(1, (date - fy_start).days // 7 + 1))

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
        if m in (9, 10, 11):
            return "Q1"
        if m in (12, 1, 2):
            return "Q2"
        if m in (3, 4, 5):
            return "Q3"
        return "Q4"

    def get_fy_quarter(date):
        return f"{get_fy_label(date)} {get_quarter(date)}"

    def fmt_date(df, col):
        return pd.to_datetime(df[col], errors="coerce").dt.strftime("%Y-%m-%d").fillna("")

    def process_exited_category(df_prepared, reasons_list=None):
        df = df_prepared.copy()
        is_orig_intern = df["_ORIGINAL_PROGRAM"].astype(str).str.strip().str.lower().isin(INTERN_PROGRAM_NAMES)
        df = df[~is_orig_intern].copy()
        df = df[df[COL_PROGRAM].isin(PROGRAMS_TO_INCLUDE)].reset_index(drop=True)

        df["_priority"] = df[COL_EXIT_REASON].isin(reasons_list).astype(int) if reasons_list else 0
        df = (
            df.sort_values(["_priority", COL_EXIT_DATE], ascending=[False, False])
            .drop_duplicates(subset=[COL_RECORD_ID, COL_PROGRAM, COL_START_DATE], keep="first")
            .drop(columns=["_priority"])
        )

        mask = df[COL_EXIT_DATE].notna()
        if reasons_list:
            mask &= df[COL_EXIT_REASON].isin(reasons_list)
        df = df[mask].copy()

        df["City"] = df[COL_PROGRAM].apply(assign_city_tp)
        df["Year"] = df[COL_EXIT_DATE].apply(constants.get_fiscal_year)
        df["Quarter"] = df[COL_EXIT_DATE].apply(constants.get_fiscal_quarter)
        df["Year Q"] = (df["Year"].fillna("") + " " + df["Quarter"].fillna("")).str.strip()
        df["Week"] = get_week_start(df[COL_EXIT_DATE])
        df["Current FY Q Goal"] = df[COL_PROGRAM].map(tp_grad_goal).fillna(0).astype(int)
        df["Current FY Goal"] = df[COL_PROGRAM].map(tp_annual_grad_goal).fillna(0).astype(int)

        for k, (w_start, w_end) in constants.ACTUALS_WINDOWS.items():
            df[k] = (
                df[COL_EXIT_DATE].notna()
                & (df[COL_EXIT_DATE] >= pd.Timestamp(w_start))
                & (df[COL_EXIT_DATE] <= pd.Timestamp(w_end))
            ).astype(int)

        cols = [
            COL_RECORD_ID, COL_NAME, COL_PROGRAM, COL_START_DATE, COL_EXIT_DATE, COL_EXIT_REASON,
            "City", "Year", "Quarter", "Year Q", "Week", "Current FY Q Goal", "Current FY Goal",
        ] + list(constants.ACTUALS_WINDOWS.keys())

        df = df[[c for c in cols if c in df.columns]].copy()
        df[COL_START_DATE] = fmt_date(df, COL_START_DATE)
        df[COL_EXIT_DATE] = fmt_date(df, COL_EXIT_DATE)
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

    def process_occupancy(df_prepared, child_counts):
        df = df_prepared[df_prepared[COL_PROGRAM].isin(PROGRAMS_TO_INCLUDE)].copy()
        df["_no_exit"] = df[COL_EXIT_DATE].isna().astype(int)
        df = (
            df.sort_values(["_no_exit", COL_START_DATE], ascending=[False, False])
            .drop_duplicates(subset=[COL_RECORD_ID], keep="first")
            .drop(columns=["_no_exit"])
        )

        df["City"] = df[COL_PROGRAM].apply(assign_city_tp)
        df[constants.OCC_PRIOR_LABEL] = df.apply(
            lambda r: was_active_on(r[COL_START_DATE], r[COL_EXIT_DATE], constants.OCC_PRIOR_DATE), axis=1
        )
        df[constants.OCC_CURRENT_LABEL] = df.apply(
            lambda r: was_active_on(r[COL_START_DATE], r[COL_EXIT_DATE], constants.OCC_CURRENT_DATE), axis=1
        )
        df["Number of Children"] = df.apply(
            lambda r: child_counts.get(
                (str(r.get(COL_PROGRAM, "")).strip().lower(), str(r.get(COL_NAME, "")).strip().lower()), 0
            ),
            axis=1,
        )
        df[constants.OCC_CURRENT_LABEL] = pd.to_numeric(df[constants.OCC_CURRENT_LABEL], errors="coerce").fillna(0).astype(int)
        df["Capacity"] = df[COL_PROGRAM].map(tp_capacity)
        df["Goal"] = df[COL_PROGRAM].map(tp_occ_goal)

        cols = [
            COL_RECORD_ID, COL_NAME, COL_PROGRAM, COL_START_DATE, COL_EXIT_DATE,
            "City", constants.OCC_PRIOR_LABEL, constants.OCC_CURRENT_LABEL,
            "Number of Children", "Capacity", "Goal",
        ]
        df = df[[c for c in cols if c in df.columns]].copy()
        df[COL_START_DATE] = fmt_date(df, COL_START_DATE)
        df[COL_EXIT_DATE] = fmt_date(df, COL_EXIT_DATE)
        for col in [constants.OCC_PRIOR_LABEL, constants.OCC_CURRENT_LABEL, "Number of Children", "Capacity", "Goal"]:
            if col in df.columns:
                df[col] = pd.to_numeric(df[col], errors="coerce")
        return df.reset_index(drop=True)

    def process_housed(df_prepared):
        df = df_prepared[df_prepared[COL_PROGRAM].isin(PROGRAMS_TO_INCLUDE)].reset_index(drop=True)

        def eval_housed(row):
            exit_dt = row.get(COL_EXIT_DATE)
            if pd.isna(exit_dt):
                return 0
            val_n = str(row.get(COL_HOUSED_NEW, "")).strip().lower() if COL_HOUSED_NEW in row else ""
            has_new_yes = (val_n not in ("", "nan", "none", "nat")) and ("yes" in val_n)
            val_o = str(row.get(COL_HOUSED_OLD, "")).strip().lower() if COL_HOUSED_OLD in row else ""
            has_old_yes = (val_o not in ("", "nan", "none", "nat")) and ("yes" in val_o)
            if get_fy(exit_dt) >= 2027:
                has_acquired = pd.notna(row.get(COL_HOUSING_ACQUIRED)) if COL_HOUSING_ACQUIRED in row else False
                return 1 if (has_new_yes or has_acquired or has_old_yes) else 0
            return 1 if (has_new_yes or has_old_yes) else 0

        df["Successfully Housed?"] = df.apply(eval_housed, axis=1)

        actuals_cols = list(constants.ACTUALS_WINDOWS.keys())
        for k, (w_start, w_end) in constants.ACTUALS_WINDOWS.items():
            df[k] = (
                df[COL_EXIT_DATE].notna()
                & (df[COL_EXIT_DATE] >= pd.Timestamp(w_start))
                & (df[COL_EXIT_DATE] <= pd.Timestamp(w_end))
                & (df["Successfully Housed?"] == 1)
            ).astype(int)

        id_actuals = df.groupby([COL_RECORD_ID, COL_PROGRAM])[actuals_cols].max()
        df = (
            df.sort_values(["Successfully Housed?", COL_EXIT_DATE], ascending=[False, False])
            .drop_duplicates(subset=[COL_RECORD_ID, COL_PROGRAM], keep="first")
            .drop(columns=actuals_cols)
            .merge(id_actuals, on=[COL_RECORD_ID, COL_PROGRAM], how="left")
        )

        df["City"] = df[COL_PROGRAM].apply(assign_city_tp)
        df["Year"] = df[COL_EXIT_DATE].apply(constants.get_fiscal_year)
        df["Quarter"] = df[COL_EXIT_DATE].apply(constants.get_fiscal_quarter)
        df["Year Q"] = (df["Year"].fillna("") + " " + df["Quarter"].fillna("")).str.strip()
        df["Week"] = get_week_start(df[COL_EXIT_DATE])
        df["Capacity"] = df[COL_PROGRAM].map(tp_capacity)
        df["Current FY Q Goal"] = df[COL_PROGRAM].map(tp_housed_goal).fillna(0).astype(int)
        df["Current FY Goal"] = df[COL_PROGRAM].map(tp_annual_housed_goal).fillna(0).astype(int)

        cols = [
            COL_RECORD_ID, COL_NAME, COL_PROGRAM, COL_START_DATE, COL_EXIT_DATE,
            COL_HOUSING_ACQUIRED, COL_HOUSING_CHECK, COL_EXIT_REASON,
            "City", "Year", "Quarter", "Year Q", "Week", "Successfully Housed?",
            "Capacity", "Current FY Q Goal", "Current FY Goal",
        ] + actuals_cols

        df = df[[c for c in cols if c in df.columns]].copy()
        df[COL_START_DATE] = fmt_date(df, COL_START_DATE)
        df[COL_EXIT_DATE] = fmt_date(df, COL_EXIT_DATE)
        if COL_HOUSING_ACQUIRED in df.columns:
            df[COL_HOUSING_ACQUIRED] = fmt_date(df, COL_HOUSING_ACQUIRED)
        if COL_HOUSING_CHECK in df.columns:
            df[COL_HOUSING_CHECK] = fmt_date(df, COL_HOUSING_CHECK)
        for k in actuals_cols:
            if k in df.columns:
                df[k] = df[k].fillna(0).astype(int)
        return df.reset_index(drop=True)

    def compute_kpi_averages(df_source, date_col, period_fn, fy_period_fn=None, is_weekly=False, filter_flag_col=None, min_fy_num=26):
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

        timeline = pd.date_range(start=df["_Date"].min(), end=pd.Timestamp.now(), freq="D")
        df_timeline = pd.DataFrame({"_Date": timeline})
        df_timeline["_period"] = df_timeline["_Date"].apply(period_fn)
        df_timeline["_fy_period"] = df_timeline["_Date"].apply(fy_period_fn) if fy_period_fn else df_timeline["_period"]
        df_timeline["_fy_num"] = df_timeline["_Date"].apply(get_fy) - 2000
        df_timeline["_fy"] = df_timeline["_Date"].apply(get_fy_label)
        df_timeline["_week_date"] = (
            df_timeline["_Date"].apply(lambda d: (d - pd.Timedelta(days=d.weekday())).strftime("%Y-%m-%d"))
            if is_weekly
            else df_timeline["_Date"].dt.strftime("%Y-%m-%d")
        )

        if min_fy_num is not None:
            df_timeline = df_timeline[df_timeline["_fy_num"] >= min_fy_num]
        if df_timeline.empty:
            return pd.DataFrame()

        unique_periods = df_timeline.groupby("_fy_period", sort=False).first().reset_index()
        df["_fy_period"] = df["_Date"].apply(fy_period_fn) if fy_period_fn else df["_Date"].apply(period_fn)
        counts = df.groupby(["_fy_period", COL_PROGRAM]).size().to_dict()

        rows = []
        for _, p_row in unique_periods.iterrows():
            fy_period = p_row["_fy_period"]
            for prog in PROGRAMS_TO_INCLUDE:
                rows.append({
                    "FY": p_row["_fy"],
                    "Period": p_row["_period"],
                    "FY Period": fy_period,
                    "Date": p_row["_week_date"],
                    "Category": TP_PROGRAM_CATEGORY.get(prog, "Turning Point"),
                    "City": assign_city_tp(prog),
                    "Program": prog,
                    "Average": float(counts.get((fy_period, prog), 0)),
                })
        return pd.DataFrame(rows)

    def write_averages_tab(out_ss, tab_name, df_avg, period_col_name, ws_cache):
        if df_avg.empty:
            return
        df_out = df_avg.rename(columns={"Period": period_col_name, "FY Period": f"FY {period_col_name}"})
        cols = ["FY", period_col_name, f"FY {period_col_name}", "Date", "Category", "City", "Program", "Average"]
        df_out = df_out[[c for c in cols if c in df_out.columns]]
        write_tab(out_ss, tab_name, df_out, ws_cache=ws_cache)

    print("Processing Graduates...")
    df_grad = process_exited_category(df_base, reasons_list=["Graduation"])

    print("Processing Occupancy...")
    df_occ = process_occupancy(df_base, child_counts_map)

    print("Processing Housed...")
    df_housed = process_housed(df_base)

    processed_file = find_file_id(drive_service, output_file, output_folder_id, "application/vnd.google-apps.spreadsheet")
    if processed_file:
        spreadsheet = call_with_retry(lambda: gc.open_by_key(processed_file["id"]), label="open_output_sheet")
        print(f"📄 Opened existing spreadsheet: '{output_file}'")
    else:
        file_metadata = {
            "name": output_file,
            "mimeType": "application/vnd.google-apps.spreadsheet",
            "parents": [output_folder_id],
        }
        new_sheet = drive_service.files().create(body=file_metadata, supportsAllDrives=True).execute()
        spreadsheet = call_with_retry(lambda: gc.open_by_key(new_sheet["id"]), label="open_new_output_sheet")
        print(f"📄 Created new spreadsheet: '{output_file}'")

    ws_cache = {ws.title: ws for ws in call_with_retry(lambda: spreadsheet.worksheets(), label="list_output_tabs")}

    write_tab(spreadsheet, "Raw Data", df_raw, ws_cache=ws_cache)
    write_tab(spreadsheet, "Turning Point Graduates", df_grad, ws_cache=ws_cache)
    write_tab(spreadsheet, "Turning Point Occupancy", df_occ, ws_cache=ws_cache)
    write_tab(spreadsheet, "Successfully Housed", df_housed, ws_cache=ws_cache)

    print("\nComputing Graduates Averages...")
    write_averages_tab(spreadsheet, "Graduates Weekly Avg", compute_kpi_averages(df_grad, COL_EXIT_DATE, get_week_label, get_fy_week_label, is_weekly=True, min_fy_num=26), "Week", ws_cache)
    write_averages_tab(spreadsheet, "Graduates Monthly Avg", compute_kpi_averages(df_grad, COL_EXIT_DATE, get_month, get_fy_month, min_fy_num=None), "Month", ws_cache)
    write_averages_tab(spreadsheet, "Graduates Quarterly Avg", compute_kpi_averages(df_grad, COL_EXIT_DATE, get_quarter, get_fy_quarter, min_fy_num=None), "Quarter", ws_cache)

    print("\nComputing Successfully Housed Averages...")
    write_averages_tab(spreadsheet, "Successfully Housed Weekly Avg", compute_kpi_averages(df_housed, COL_EXIT_DATE, get_week_label, get_fy_week_label, is_weekly=True, filter_flag_col="Successfully Housed?", min_fy_num=26), "Week", ws_cache)
    write_averages_tab(spreadsheet, "Successfully Housed Monthly Avg", compute_kpi_averages(df_housed, COL_EXIT_DATE, get_month, get_fy_month, filter_flag_col="Successfully Housed?", min_fy_num=None), "Month", ws_cache)
    write_averages_tab(spreadsheet, "Successfully Housed Quarterly Avg", compute_kpi_averages(df_housed, COL_EXIT_DATE, get_quarter, get_fy_quarter, filter_flag_col="Successfully Housed?", min_fy_num=None), "Quarter", ws_cache)

    try:
        if "Sheet1" in ws_cache:
            call_with_retry(lambda: spreadsheet.del_worksheet(ws_cache["Sheet1"]), label="del_Sheet1")
    except Exception:
        pass

    print(f"\n🎉 Done! View sheet at: {spreadsheet.url}")


if __name__ == "__main__":
    run_turning_point_processing(
        input_folder_name="Apricot Report Incoming",
        output_folder_name="KPI Processed Data",
        children_folder_name="Apricot Report Incoming",
        children_header_row=1,
    )