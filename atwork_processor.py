#!/usr/bin/env python3
"""
This script processes @Work KPIs and Barriers
"""

import warnings
import pandas as pd
import numpy as np
import gspread
from auth_utils import get_services
from drive_utils import resolve_folder_id, download_drive_file, find_file_id, load_raw, write_tab
import constants

warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")

# Normalized set of intern program titles (case-insensitive)
INTERN_PROGRAM_NAMES = {
    "program graduate intern",
    "leadership module",
    "cdac trainee",
}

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


def combine_columns_with_priority(df, col_new, col_old, target_col, win_start, win_end):
    """
    Combines col_new and col_old into target_col while respecting the fiscal quarter window:
    - Parses both columns as datetimes.
    - Filters both columns so only dates within [win_start, win_end] are valid.
    - Uses col_new if valid and in-window; falls back to col_old if col_old is valid and in-window.
    """
    invalid_tokens = ["", "nan", "none", "nat", "<na>"]

    # Process NEW column
    s_new = df[col_new].astype(str).str.strip().str.lower() if col_new in df.columns else pd.Series("", index=df.index)
    s_new_clean = df[col_new].where(~s_new.isin(invalid_tokens), np.nan) if col_new in df.columns else pd.Series(np.nan, index=df.index)
    dt_new = pd.to_datetime(s_new_clean, errors="coerce")
    dt_new_valid = dt_new.where((dt_new >= win_start) & (dt_new <= win_end), pd.NaT)

    # Process OLD column
    s_old = df[col_old].astype(str).str.strip().str.lower() if col_old in df.columns else pd.Series("", index=df.index)
    s_old_clean = df[col_old].where(~s_old.isin(invalid_tokens), np.nan) if col_old in df.columns else pd.Series(np.nan, index=df.index)
    dt_old = pd.to_datetime(s_old_clean, errors="coerce")
    dt_old_valid = dt_old.where((dt_old >= win_start) & (dt_old <= win_end), pd.NaT)

    # Fallback to dt_old_valid if dt_new_valid is NaT
    df[target_col] = dt_new_valid.fillna(dt_old_valid)
    return df


def _resolve_full_fy_windows():
    """Returns (prior_year_window, two_years_ago_window) as (start_ts, end_ts) tuples."""
    windows = getattr(constants, "ACTUALS_WINDOWS", {}) or {}

    if "Prior Year Actuals" in windows:
        prior_win = tuple(pd.Timestamp(d) for d in windows["Prior Year Actuals"])
    else:
        fy = int(getattr(constants, "fy_num", 2027))
        prior_win = (pd.Timestamp(f"{fy - 2}-09-01"), pd.Timestamp(f"{fy - 1}-08-31"))

    if "2 Years Ago Actuals" in windows:
        two_yr_win = tuple(pd.Timestamp(d) for d in windows["2 Years Ago Actuals"])
    else:
        fy = int(getattr(constants, "fy_num", 2027))
        two_yr_win = (pd.Timestamp(f"{fy - 3}-09-01"), pd.Timestamp(f"{fy - 2}-08-31"))

    return prior_win, two_yr_win


def run_atwork_processing(
    barriers_input_file="Renew Client Barriers at Entry.xlsx",
    atwork_input_file="All Programs @Work Fiscal Year Impacts.xlsx",
    output_file="@Work KPIs and Barriers - Processed",
    input_folder_name=None,
    output_folder_name=None
):
    # =========================================================================
    # Spreadsheet-Specific Constants
    # =========================================================================
    RAW_DATA_HEADER_ROW = 3
    RAW_DATA_START_COL  = 1

    COL_ID         = "Record Id_152"
    COL_PROG       = "Program Enrolling_2091"
    COL_DATE       = "Start Date_2090"
    COL_DATE_ENTER = "Date Entered CityTeam @ Work_3842"
    COL_BARRIER    = "Employment Barriers_3870"
    COL_ASSESS     = "All Assessments Complete (Mod 2 Eligible)_3864"
    COL_HSE        = "Actively Pursing HSE_5575"

    COL_JOB_ACQUIRED_NEW = "Date Job Acquired_7009"
    COL_JOB_ACQUIRED_OLD = "Date Job Acquired_5590"

    VALID_PROGRAMS_ALL           = constants.VALID_PROGRAMS_ALL
    VALID_PROGRAMS_NUM_DEN       = constants.VALID_PROGRAMS_NUM_DEN
    VALID_PROGRAMS_IMPACT        = constants.VALID_PROGRAMS_IMPACT
    VALID_INTERN_PROGRAMS_IMPACT = constants.VALID_INTERN_PROGRAMS_IMPACT

    BARRIER_REMAP = {
        "No driver's license"          : "Driver's License",
        "Suspended driver's license"   : "Driver's License",
        "Lack of stable housing"        : "Housing",
        "Criminal Record"               : "Background Check",
        "No high school diploma or GED" : "Education",
    }

    IC_DATE_COLS = [
        "Electrical Trainee Card Date_5727", "NCCER Date_5728",
        "Blueprint Reading Date_6785", "Forklift Operator Date_5106",
        "OSHA10 Date_5118", "MA Date_5115",
        "Google IT Support Certificate Date_5107", "HAZWOPER Date_5109",
        "HAZMAT Date_5108", "CPR/FA/AED Date_5105", "CADC Date_5789",
        "ServSafe Food Manager Date_5126", "ServSafe Food Handler Date_5125",
        "Material Handling Date_5116",
        "Multi-Core Craft Curriculum Completion Date_5117",
        "RADT Date_5121", "HVAC Date_5113", "CDL Date_6104",
        "CompTIA and/or A+ Date_5104", "OTHER Date_5119",
        "Guard Card Date_6561", "TWIC Date_6631",
        "Google Automate Cybersecurity w/Python Date_6273",
        "CNC Machining Date_5103", "Confined Space Date_6788",
        "DVAT Date_6791", "Fundamentals of Construction Date_6790",
        "HR Associate Date_6789", "Intuit Bookkeeping Date_6105",
        "Massage Therapy Cert Date_7032", "Peer Support Date_7031",
        "Record Expungement Date_6787",
        "Record Expungement Attorney Consultation Date_6879",
        "Traffic Control Date_6786",
    ]

    ACCOMPLISHMENT_IDS = ("_7293", "_7295", "_7297", "_7299")

    EXTRA_WINDOW_COLS = [
        "High School Equivalency (HSE) Date_5110",
        "Bank Account Obtained Date_6640",
        "Driver's License Date_5071",
        "Birth Certificate Obtained Date_6638",
        "State ID Obtained Date_6637",
        "Social Security Card Obtained Date_6639",
        COL_JOB_ACQUIRED_NEW,
        COL_JOB_ACQUIRED_OLD,
    ]

    # =========================================================================
    # 1. Initialize Services
    # =========================================================================
    drive_service, gc, _ = get_services()
    constants.sync_constants()

    prior_year_win, two_year_ago_win = _resolve_full_fy_windows()
    print(f"📅 Prior Year Full Window:  {prior_year_win[0].strftime('%Y-%m-%d')} to {prior_year_win[1].strftime('%Y-%m-%d')}")
    print(f"📅 2 Year Ago Full Window: {two_year_ago_win[0].strftime('%Y-%m-%d')} to {two_year_ago_win[1].strftime('%Y-%m-%d')}")

    input_folder_id  = resolve_folder_id(drive_service, input_folder_name, "Input")
    output_folder_id = resolve_folder_id(drive_service, output_folder_name, "Output")

    # =========================================================================
    # 2. Download and Load Raw Data
    # =========================================================================
    print(f"Downloading {barriers_input_file}...")
    b_fh, _, _ = download_drive_file(drive_service, barriers_input_file, input_folder_id)
    df_raw_barriers = load_raw(b_fh, header_row=RAW_DATA_HEADER_ROW, start_col=RAW_DATA_START_COL)

    print(f"Downloading {atwork_input_file}...")
    a_fh, _, _ = download_drive_file(drive_service, atwork_input_file, input_folder_id)
    df_raw_atwork = load_raw(a_fh, header_row=RAW_DATA_HEADER_ROW, start_col=RAW_DATA_START_COL)

    # =========================================================================
    # 3. Build Need DL lookup from Barriers Raw Data
    # =========================================================================
    _dl_mask = df_raw_barriers[COL_BARRIER].astype(str).str.contains(
        "No driver's license|Suspended driver's license", na=False
    )
    df_dl_lookup = df_raw_barriers[[COL_ID]].copy()
    df_dl_lookup["Need DL"] = _dl_mask.astype(int)
    df_dl_lookup = df_dl_lookup.groupby(COL_ID, sort=False)["Need DL"].max().reset_index()

    # =========================================================================
    # 4. Processing Functions
    # =========================================================================
    def process_barriers_cleaned(df_raw, win_start=None, win_end=None):
        win_start = pd.Timestamp(win_start) if win_start is not None else pd.Timestamp(constants.CURRENT_FY_QX_START)
        win_end   = pd.Timestamp(win_end) if win_end is not None else pd.Timestamp(constants.CURRENT_Q_END)

        df = df_raw.copy()
        df[COL_DATE] = pd.to_datetime(df[COL_DATE], errors="coerce")
        df = df[
            df[COL_DATE].notna() &
            (df[COL_DATE] >= win_start) &
            (df[COL_DATE] <= win_end)
        ]
        df = df.sort_values(COL_DATE, ascending=False).drop_duplicates(subset=[COL_ID], keep="first")
        df = df[df[COL_PROG].isin(VALID_PROGRAMS_NUM_DEN)].reset_index(drop=True)
        if COL_ASSESS in df.columns:
            df = df[df[COL_ASSESS].astype(str).str.strip() == "Yes"].reset_index(drop=True)
        return df

    def process_barriers_numerator(df_raw, win_start=None, win_end=None):
        win_start = pd.Timestamp(win_start) if win_start is not None else pd.Timestamp(constants.CURRENT_FY_QX_START)
        win_end   = pd.Timestamp(win_end) if win_end is not None else pd.Timestamp(constants.CURRENT_Q_END)

        df_src = df_raw.copy()
        if COL_DATE_ENTER in df_src.columns:
            df_src[COL_DATE_ENTER] = pd.to_datetime(df_src[COL_DATE_ENTER], errors="coerce")
            df_src = df_src[
                df_src[COL_DATE_ENTER].notna() &
                (df_src[COL_DATE_ENTER] >= win_start) &
                (df_src[COL_DATE_ENTER] <= win_end)
            ]

        df_src = df_src[df_src[COL_PROG].isin(VALID_PROGRAMS_NUM_DEN)]
        if COL_ASSESS in df_src.columns:
            df_src = df_src[df_src[COL_ASSESS].astype(str).str.strip() == "Yes"]

        # Denominator: dedup by Record Id then Name
        df_den = df_src.drop_duplicates(subset=[COL_ID], keep="first")
        df_den = df_den.drop_duplicates(subset=["Name_2057"], keep="first").reset_index(drop=True)

        # Numerator: expand barriers using vectorized explode
        df_den = df_den.copy()
        df_den["_barriers_list"] = df_den[COL_BARRIER].fillna("").astype(str).apply(
            lambda v: [BARRIER_REMAP.get(b.strip(), b.strip()) for b in v.split("|") if b.strip()] or ["No Barriers"]
        )
        df_den["Barrier Count"] = df_den["_barriers_list"].apply(
            lambda x: 0 if x == ["No Barriers"] else len(x)
        )
        df_num = df_den.explode("_barriers_list").rename(columns={"_barriers_list": "Barrier"})
        df_num = df_num.drop(columns=[COL_BARRIER], errors="ignore").reset_index(drop=True)

        return df_num

    def process_atwork_kpis(df_raw, win_start=None, win_end=None):
        win_start = pd.Timestamp(win_start) if win_start is not None else pd.Timestamp(constants.CURRENT_FY_QX_START)
        win_end   = pd.Timestamp(win_end) if win_end is not None else pd.Timestamp(constants.CURRENT_Q_END)

        df = df_raw.copy()

        df["_INTERN_RESOLVED"] = df.apply(get_intern_program_value, axis=1)

        # Combine _7009 and _5590 into 'Date Job Acquired' with window validation
        df = combine_columns_with_priority(
            df,
            col_new=COL_JOB_ACQUIRED_NEW,
            col_old=COL_JOB_ACQUIRED_OLD,
            target_col="Date Job Acquired",
            win_start=win_start,
            win_end=win_end
        )

        # Detect Accomplishment 1-4 columns by field ID suffix (_7293, _7295, _7297, _7299)
        existing_acc_cols = [
            c for c in df.columns
            if any(str(c).strip().endswith(fid) for fid in ACCOMPLISHMENT_IDS)
        ]

        # Normalize Accomplishment columns so blanks/invalid tokens become true nulls (np.nan)
        invalid_tokens = {"", "nan", "none", "nat", "<na>"}
        for col in existing_acc_cols:
            s_clean = df[col].astype(str).str.strip()
            df[col] = df[col].where(df[col].notna() & (~s_clean.str.lower().isin(invalid_tokens)), np.nan)

        date_cols_all     = [c for c in df.columns if "Date" in c and c not in existing_acc_cols]
        non_date_cols     = [c for c in df.columns if c not in date_cols_all and c != COL_ID]
        existing_ic_cols  = [c for c in IC_DATE_COLS if c in df.columns]
        existing_ext_cols = [c for c in EXTRA_WINDOW_COLS if c in df.columns]

        # Parse all date columns into datetime objects
        for col in date_cols_all:
            df[col] = pd.to_datetime(df[col], errors="coerce")

        # Merge client rows — takes first non-null value for non-date & accomplishment cols, max for date cols
        agg_dict = {col: "first" for col in non_date_cols}
        agg_dict.update({col: "max" for col in date_cols_all})
        df = df.sort_values(COL_DATE, ascending=False).groupby(COL_ID, sort=False).agg(agg_dict).reset_index()

        start_parsed = df[COL_DATE] if COL_DATE in df.columns else pd.Series(pd.NaT, index=df.index)

        # Vectorized eligibility with case-insensitive intern program matching
        prog_series   = df[COL_PROG].astype(str).str.strip()
        intern_series = df["_INTERN_RESOLVED"].astype(str).str.strip()

        is_pgi        = prog_series.str.lower().isin(INTERN_PROGRAM_NAMES)
        program_eligible = (
            (~is_pgi & prog_series.isin(VALID_PROGRAMS_IMPACT)) |
            (is_pgi & intern_series.isin(VALID_INTERN_PROGRAMS_IMPACT))
        )
        start_in_window = start_parsed.notna() & (start_parsed >= win_start) & (start_parsed <= win_end)
        need_mask       = program_eligible & start_in_window

        # Need HSE
        if COL_HSE in df.columns:
            df["Need HSE"] = (df[COL_HSE].astype(str).str.strip() == "Yes").astype(int).where(need_mask, other=0)
        else:
            df["Need HSE"] = 0

        # Need DL — from barriers lookup
        df = df.merge(df_dl_lookup, on=COL_ID, how="left")
        df["Need DL"] = df["Need DL"].fillna(0).astype(int).where(need_mask, other=0)

        # Apply window filter to remaining IC and extra window date columns
        for col in existing_ic_cols + existing_ext_cols:
            if col in df.columns:
                df[col] = df[col].where(
                    df[col].notna() & (df[col] >= win_start) & (df[col] <= win_end),
                    other=pd.NaT,
                )

        # Total IC = in-window IC date columns + count of filled Accomplishment 1-4 columns (no time window)
        ic_date_count = df[existing_ic_cols].notna().sum(axis=1) if existing_ic_cols else 0
        acc_count     = df[existing_acc_cols].notna().sum(axis=1) if existing_acc_cols else 0

        df["Total IC"]   = ic_date_count + acc_count
        df["At least 1"] = (df["Total IC"] >= 1).astype(int)

        # City — vectorized
        city_source = pd.Series(np.where(
            is_pgi & intern_series.notna() & (intern_series != "nan"),
            intern_series, prog_series
        ), index=df.index)
        df["City"] = city_source.apply(constants.assign_city)

        # Convert date cols to strings
        for col in date_cols_all:
            if col in df.columns:
                df[col] = df[col].apply(lambda x: x.strftime("%m/%d/%Y") if pd.notna(x) else "")

        return df.reset_index(drop=True)

    def format_barriers_cleaned_for_write(df_in):
        df_out = df_in.copy()
        if COL_DATE in df_out.columns:
            df_out[COL_DATE] = pd.to_datetime(
                df_out[COL_DATE], errors="coerce"
            ).dt.strftime("%Y-%m-%d").fillna("")
        return df_out

    def format_barriers_numerator_for_write(df_in):
        df_out = df_in.copy()
        if COL_DATE_ENTER in df_out.columns:
            df_out[COL_DATE_ENTER] = pd.to_datetime(
                df_out[COL_DATE_ENTER], errors="coerce"
            ).dt.strftime("%Y-%m-%d").fillna("")
        return df_out

    # =========================================================================
    # 5. Execute Processing
    # =========================================================================
    print("Processing Barriers Cleaned...")
    df_bar_cleaned = process_barriers_cleaned(df_raw_barriers)
    df_bar_cleaned_py = process_barriers_cleaned(df_raw_barriers, *prior_year_win)
    df_bar_cleaned_2y = process_barriers_cleaned(df_raw_barriers, *two_year_ago_win)

    print("Processing Barriers Numerator...")
    df_num = process_barriers_numerator(df_raw_barriers)
    df_num_py = process_barriers_numerator(df_raw_barriers, *prior_year_win)
    df_num_2y = process_barriers_numerator(df_raw_barriers, *two_year_ago_win)

    print("Processing @Work KPIs...")
    df_atwork_proc = process_atwork_kpis(df_raw_atwork)
    df_atwork_proc_py = process_atwork_kpis(df_raw_atwork, *prior_year_win)
    df_atwork_proc_2y = process_atwork_kpis(df_raw_atwork, *two_year_ago_win)

    # =========================================================================
    # 6. Handle Output Spreadsheet
    # =========================================================================
    processed_file = find_file_id(drive_service, output_file, output_folder_id, "application/vnd.google-apps.spreadsheet")
    if processed_file:
        spreadsheet = gc.open_by_key(processed_file['id'])
        print(f"📄 Opened existing: '{output_file}'")
    else:
        file_metadata = {
            'name': output_file,
            'mimeType': 'application/vnd.google-apps.spreadsheet',
            'parents': [output_folder_id]
        }
        new_sheet = drive_service.files().create(body=file_metadata, supportsAllDrives=True).execute()
        spreadsheet = gc.open_by_key(new_sheet['id'])
        print(f"📄 Created new: '{output_file}'")

    # =========================================================================
    # 7. Export Tabs
    # =========================================================================
    write_tab(spreadsheet, "Barriers Raw Data", df_raw_barriers)
    write_tab(spreadsheet, "Barriers Cleaned", format_barriers_cleaned_for_write(df_bar_cleaned))
    write_tab(spreadsheet, "Barriers Numerator", format_barriers_numerator_for_write(df_num))

    write_tab(spreadsheet, "Barriers Cleaned (Prior Year)", format_barriers_cleaned_for_write(df_bar_cleaned_py))
    write_tab(spreadsheet, "Barriers Numerator (Prior Year)", format_barriers_numerator_for_write(df_num_py))

    write_tab(spreadsheet, "Barriers Cleaned (2 Year Ago)", format_barriers_cleaned_for_write(df_bar_cleaned_2y))
    write_tab(spreadsheet, "Barriers Numerator (2 Year Ago)", format_barriers_numerator_for_write(df_num_2y))

    write_tab(spreadsheet, "@Work Raw Data", df_raw_atwork)
    write_tab(spreadsheet, "@Work Processed", df_atwork_proc)
    write_tab(spreadsheet, "@Work Processed (Prior Year)", df_atwork_proc_py)
    write_tab(spreadsheet, "@Work Processed (2 Year Ago)", df_atwork_proc_2y)

    try:
        spreadsheet.del_worksheet(spreadsheet.worksheet("Sheet1"))
    except:
        pass

    print(f"\n🎉 Done!: {spreadsheet.url}")


if __name__ == "__main__":
    print("🚀 Starting @ Work Processing")
    run_atwork_processing(
        input_folder_name="Apricot Report Incoming",
        output_folder_name="KPI Processed Data"
    )