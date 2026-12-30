import time
import warnings
import pandas as pd
import gspread
from zoneinfo import ZoneInfo
from gspread_dataframe import get_as_dataframe
from datetime import datetime
from auth_utils import get_services
from drive_utils import (
    download_drive_file,
    resolve_folder_id,
    find_file_id,
    load_raw,
    write_tab,
    call_with_retry,
    load_program_goal_metrics,
)
import constants

warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")

INTERN_PROGRAM_NAMES = {
    "program graduate intern",
    "leadership module",
    "cdac trainee",
}

MENTOR_PROGRAMS = {
    "Chester Renew", "GV Renew", "Oakland Renew", "Portland Renew", "San Jose Men Renew",
    "Chester Men Turning Point", "Chester Women Turning Point",
    "Oakland Men Turning Point", "Oakland Women Turning Point",
    "Portland Men Turning Point",
    "GV Turning Point", "Heritage Home",
    "San Jose Men Turning Point", "San Jose Youth Collective",
}

PROGRAM_CATEGORY = {
    "Chester Renew": "Renew",
    "GV Renew": "Renew",
    "GV Renew Number of Children": "Renew",
    "Oakland Renew": "Renew",
    "Portland Renew": "Renew",
    "San Jose Men Renew": "Renew",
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
    "Chester Forward": "Forward",
    "GV Men's Forward": "Forward",
    "GV Women's Forward": "Forward",
    "GV Women's Forward Number of Children": "Forward",
    "San Jose Women's House of Light": "Forward",
    "San Jose Women's House of Light Number of Children": "Forward",
    "Oakland Forward Men": "Forward",
    "Oakland Forwad Men": "Forward",
    "Oakland Forward Women": "Forward",
    "Oakland Forward Women Number of Children": "Forward",
    "Portland Forward": "Forward",
    "SJ WP Transition Phase": "Other",
    "GV Immediate Temporary Housing": "Other",
    "GV APH": "APH",
    "Elevate Mayfair Level 1": "Elevate",
    "Elevate Mt View Level 1": "Elevate",
    "Elevate Redwood City Level 1": "Elevate",
}

PROGRAM_GOAL_FILES = {
    "Chester Renew":                 ("Chester FY27 KPI Goals",        "Men Renew"),
    "Oakland Renew":                 ("Oakland FY27 KPI Goals",        "Men Renew"),
    "Portland Renew":                ("Portland FY27 KPI Goals",       "Men Renew"),
    "San Jose Men Renew":            ("San Jose Men FY27 KPI Goals",   "Men Renew"),
    "GV Renew":                      ("San Jose Women FY27 KPI Goals", "GV Renew"),
    "San Jose Women Renew":          ("San Jose Women FY27 KPI Goals", "GV Renew"),
    "Chester Men Turning Point":     ("Chester FY27 KPI Goals",        "Men Turning Point"),
    "Chester Turning Point":         ("Chester FY27 KPI Goals",        "Men Turning Point"),
    "Chester Women Turning Point":   ("Chester FY27 KPI Goals",        "Women Turning Point"),
    "Chester Women's Turning Point": ("Chester FY27 KPI Goals",        "Women Turning Point"),
    "Oakland Men Turning Point":     ("Oakland FY27 KPI Goals",        "Men Turning Point"),
    "Oakland Youth Collective":      ("Oakland FY27 KPI Goals",        "Men Turning Point"),
    "Oakland Women Turning Point":   ("Oakland FY27 KPI Goals",        "Women Turning Point"),
    "Portland Men Turning Point":    ("Portland FY27 KPI Goals",       "Men Turning Point"),
    "Portland Youth Collective":     ("Portland FY27 KPI Goals",       "Men Turning Point"),
    "Portland Community of Hope":    ("Portland FY27 KPI Goals",       "Women Turning Point"),
    "San Jose Men Turning Point":    ("San Jose Men FY27 KPI Goals",   "Men Turning Point"),
    "GV Turning Point":              ("San Jose Women FY27 KPI Goals", "GV Turning Point"),
    "Heritage Home":                 ("San Jose Women FY27 KPI Goals", "Heritage Home"),
    "San Jose Youth Collective":     ("San Jose Women FY27 KPI Goals", "Youth Collective"),
}

WOMEN_PROGRAMS = [
    "Chester Women Turning Point", "Oakland Women Turning Point",
    "GV Turning Point", "Heritage Home", "San Jose Youth Collective",
    "Portland Community of Hope",
    "GV Women's Forward", "San Jose Women's House of Light", "Oakland Forward Women",
    "GV Renew",
]

CHILDREN_FILE_NAME = "Children in All Programs merged.xlsx"
CHILDREN_LIVING_STATUSES = {"yes", "overnight visits"}
CHILDREN_PROGRAM_COL = "Program Enrolling_2091"
CHILDREN_LIVING_COL = "Living with parent at CT?"


def is_post_grad_program_label(val):
    s = str(val).strip().lower()
    return s in INTERN_PROGRAM_NAMES or "intern" in s or "post grad" in s


def normalize_program_name(val):
    if pd.isna(val):
        return ""
    s = str(val).strip()
    if not s or s.lower() == "nan":
        return ""
    aliases = {
        "chester women's turning point": "Chester Women Turning Point",
        "oakland forwad men": "Oakland Forward Men",
        "program graduate intern": "Program Graduate Intern",
        "leadership module": "Leadership Module",
        "cdac trainee": "CDAC Trainee",
        "unassigned post grad": "Unassigned Post Grad",
        "unassigned intern": "Unassigned Post Grad",
    }
    return aliases.get(s.lower(), s)


def load_fy27_occupancy_goals(drive_service, gc, active_quarter):
    metrics = load_program_goal_metrics(
        drive_service=drive_service,
        gc=gc,
        program_goal_files=PROGRAM_GOAL_FILES,
        active_quarter=active_quarter,
        fy_prefix="FY27",
        metric_specs={
            "occupancy": {"patterns": r"^occupancy$", "mode": "point", "default": 0},
        },
    )
    return metrics["occupancy"]


def _clean_optional_str(val):
    if pd.isna(val):
        return None
    s = str(val).strip()
    if not s or s.lower() in {"nan", "none", "nat", "<na>"}:
        return None
    return s


def get_post_grad_program_value(row, col_map=None):
    if col_map is None and hasattr(row, "index"):
        col_map = {str(c).lower().strip(): c for c in row.index}

    candidates = []
    if col_map:
        for key in (
            "parent post grad program",
            "parent post graduate program",
            "post graduate program association_6619",
            "post graduate program association",
            "intern program_6619",
            "intern program",
        ):
            if key in col_map:
                candidates.append(col_map[key])
        for c_lower, c_orig in col_map.items():
            if any(tok in c_lower for tok in ("parent post grad", "parent post graduate", "post graduate program", "intern program")):
                if c_orig not in candidates:
                    candidates.append(c_orig)
    else:
        candidates = [
            "Parent Post Grad Program",
            "Parent Post Graduate Program",
            "Post Graduate Program Association_6619",
            "Post Graduate Program Association",
            "Intern Program_6619",
            "Intern Program",
        ]

    for col_name in candidates:
        if col_name in row:
            cleaned = _clean_optional_str(row[col_name])
            if cleaned:
                return cleaned

    return "Unassigned Post Grad"


def load_child_counts_by_program(drive_service, folder_id, header_row=1):
    print(f"Downloading {CHILDREN_FILE_NAME} (header_row={header_row})...")
    fh, _, _ = download_drive_file(drive_service, CHILDREN_FILE_NAME, folder_id)
    df_children = load_raw(fh, header_row=header_row)

    if df_children.empty:
        return {}, {}

    resolved_parent_exit_col = next(
        (c for c in df_children.columns if str(c).strip().lower() == "parent exit date"),
        None,
    )
    if resolved_parent_exit_col is None:
        print("⚠️  Warning: 'Parent Exit Date' column not found in children report; returning 0 child counts.")
        return {}, {}

    raw_exit = df_children[resolved_parent_exit_col].astype(str).str.strip().str.lower()
    is_null_exit = df_children[resolved_parent_exit_col].isna() | raw_exit.isin({"", "nan", "none", "nat", "<na>"})
    df_children = df_children[is_null_exit].copy()
    if df_children.empty:
        return {}, {}

    resolved_living_col = CHILDREN_LIVING_COL if CHILDREN_LIVING_COL in df_children.columns else next(
        (c for c in df_children.columns if "living with parent" in str(c).lower()), None
    )
    if resolved_living_col is None:
        print("⚠️  Warning: 'Living with parent at CT?' column not found in children report; returning 0 child counts.")
        return {}, {}

    resolved_prog_col = CHILDREN_PROGRAM_COL if CHILDREN_PROGRAM_COL in df_children.columns else next(
        (c for c in df_children.columns if "program enrolling" in str(c).lower()), None
    )
    if resolved_prog_col is None:
        print("⚠️  Warning: 'Program Enrolling_2091' column not found in children report; returning 0 child counts.")
        return {}, {}

    living_norm = df_children[resolved_living_col].astype(str).str.strip().str.lower()
    df_filtered = df_children[living_norm.isin(CHILDREN_LIVING_STATUSES)].copy()
    if df_filtered.empty:
        return {}, {}

    is_post_grad_child = df_filtered[resolved_prog_col].apply(is_post_grad_program_label)

    df_regular = df_filtered[~is_post_grad_child].copy()
    df_regular["_prog"] = df_regular[resolved_prog_col].apply(normalize_program_name)
    df_regular = df_regular[df_regular["_prog"] != ""]
    regular_counts = {
        prog: int(cnt) for prog, cnt in df_regular.groupby("_prog").size().items()
    }

    df_post_grad_ch = df_filtered[is_post_grad_child].copy()
    post_grad_counts = {}
    if not df_post_grad_ch.empty:
        col_map_ch = {str(c).lower().strip(): c for c in df_post_grad_ch.columns}
        df_post_grad_ch["_prog"] = df_post_grad_ch.apply(
            lambda r: normalize_program_name(get_post_grad_program_value(r, col_map_ch)), axis=1
        )
        df_post_grad_ch = df_post_grad_ch[df_post_grad_ch["_prog"] != ""]
        post_grad_counts = {
            prog: int(cnt) for prog, cnt in df_post_grad_ch.groupby("_prog").size().items()
        }

    print(
        f"✅ Loaded child counts — regular programs: {len(regular_counts)} "
        f"({len(df_regular)} rows), post grad assignments: {len(post_grad_counts)} ({len(df_post_grad_ch)} rows)"
    )
    return regular_counts, post_grad_counts


def run_utilization_processing(
    input_report_file       = 'Clients in All Programs.xlsx',
    input_mentorship_file   = 'Mentorship.xlsx',
    input_utilization_file  = 'Clients in All Programs - Processed',
    input_folder_name       = None,
    output_folder_name      = None,
    children_folder_name    = None,
    children_header_row     = 1,
):
    RAW_DATA_HEADER_ROW = 1
    RAW_DATA_START_COL = 1
    COL_PROGRAM_HEADER = "Program Enrolling_2091"

    MENTOR_HEADER_ROW  = 3
    MENTOR_START_COL   = 1

    drive_service, gc, _ = get_services()

    input_folder_id = resolve_folder_id(drive_service, input_folder_name, "Input")
    output_folder_id = resolve_folder_id(drive_service, output_folder_name, "Output")
    children_folder_id = resolve_folder_id(drive_service, children_folder_name, "Input") if children_folder_name else input_folder_id

    print(f"Downloading {input_report_file}...")
    report_stream, _, _ = download_drive_file(drive_service, input_report_file, input_folder_id)
    df_raw = load_raw(report_stream, header_row=RAW_DATA_HEADER_ROW, start_col=RAW_DATA_START_COL)

    col_map_raw = {str(c).lower().strip(): c for c in df_raw.columns}
    df_raw["_POST_GRAD_RESOLVED"] = df_raw.apply(lambda r: get_post_grad_program_value(r, col_map_raw), axis=1)

    regular_children_counts, post_grad_children_counts = load_child_counts_by_program(
        drive_service=drive_service,
        folder_id=children_folder_id,
        header_row=children_header_row,
    )

    df_mentorship = None
    try:
        print(f"Downloading {input_mentorship_file}...")
        m_stream, _, _ = download_drive_file(drive_service, input_mentorship_file, input_folder_id)
        df_mentorship = load_raw(m_stream, header_row=MENTOR_HEADER_ROW, start_col=MENTOR_START_COL)
        print(f"✅ Mentorship loaded: {len(df_mentorship)} rows")
    except Exception as e:
        print(f"⚠️  Could not load Mentorship.xlsx: {e}")

    util_file = find_file_id(drive_service, input_utilization_file, output_folder_id, "application/vnd.google-apps.spreadsheet")
    if not util_file:
        raise FileNotFoundError(f"Google Sheet not found: {input_utilization_file}")
    utilization_file_id = util_file['id']

    if COL_PROGRAM_HEADER in df_raw.columns:
        program_col = COL_PROGRAM_HEADER
    elif any(col.startswith('Program Enrolling') for col in df_raw.columns):
        program_col = [col for col in df_raw.columns if col.startswith('Program Enrolling')][0]
    elif 'Program Enrolling' in df_raw.columns:
        program_col = 'Program Enrolling'
    elif len(df_raw.columns) >= 4:
        program_col = df_raw.columns[3]
    else:
        program_col = df_raw.columns[0]

    spreadsheet = gc.open_by_key(utilization_file_id)
    util_ws_cache = {ws.title: ws for ws in call_with_retry(lambda: spreadsheet.worksheets(), label="worksheets(utilization)")}
    tabs_to_update = ["Renew", "Men Turning Point", "Women Turning Point", "Forward", "Post Grad Program", "Other", "APH", "Elevate"]

    non_post_grad_mask = ~df_raw[program_col].astype(str).str.strip().str.lower().isin(INTERN_PROGRAM_NAMES)
    program_counts = df_raw[non_post_grad_mask][program_col].astype(str).str.strip().value_counts()

    is_post_grad_mask = df_raw[program_col].astype(str).str.strip().str.lower().isin(INTERN_PROGRAM_NAMES)
    df_post_grads = df_raw[is_post_grad_mask].copy()
    df_post_grads["Assigned_Program"] = df_post_grads.apply(lambda r: get_post_grad_program_value(r, col_map_raw), axis=1)
    post_grad_counts_by_program = df_post_grads["Assigned_Program"].dropna().value_counts()

    today_date = datetime.now(ZoneInfo("America/Los_Angeles")).strftime('%-m/%-d/%y')
    preloaded_tabs = {}

    for tab_name in tabs_to_update:
        if tab_name in util_ws_cache:
            sheet = util_ws_cache[tab_name]
            print(f"Updating tab: {tab_name}")
        elif tab_name == "Post Grad Program" and "Program Interns" in util_ws_cache:
            sheet = util_ws_cache["Program Interns"]
            print("Updating legacy tab 'Program Interns' as Post Grad Program")
        else:
            print(f"Warning: Tab '{tab_name}' not found. Skipping.")
            continue

        df_sheet = get_as_dataframe(sheet)
        df_sheet = df_sheet.dropna(how='all')

        if not df_sheet.columns.empty:
            df_sheet = df_sheet.set_index(df_sheet.columns[0])
            df_sheet = df_sheet.loc[:, ~df_sheet.columns.astype(str).str.match(r'^Unnamed')]

        df_sheet.index.name = 'Date'
        df_sheet = df_sheet.copy()

        valid_dates = pd.to_datetime(df_sheet.index, errors='coerce', format='mixed')
        mask = valid_dates.notna()
        df_sheet = df_sheet[mask]
        if not df_sheet.empty:
            df_sheet.index = valid_dates[mask].strftime('%-m/%-d/%y')

        is_post_grad_tab = (tab_name == "Post Grad Program" or sheet.title == "Program Interns")
        active_child_counts = post_grad_children_counts if is_post_grad_tab else regular_children_counts

        if is_post_grad_tab:
            raw_title_cols = [c for c in df_sheet.columns if str(c).strip().lower() in INTERN_PROGRAM_NAMES]
            if raw_title_cols:
                df_sheet = df_sheet.drop(columns=raw_title_cols)

            for prog in post_grad_counts_by_program.index:
                if prog not in df_sheet.columns:
                    df_sheet[prog] = 0

        if not is_post_grad_tab:
            cols_list = list(df_sheet.columns)
            for prog in WOMEN_PROGRAMS:
                children_col = prog + " Number of Children"
                if prog in cols_list and children_col not in cols_list:
                    insert_idx = cols_list.index(prog) + 1
                    df_sheet.insert(insert_idx, children_col, 0)
                    cols_list = list(df_sheet.columns)

        for program in df_sheet.columns:
            clean_prog = str(program).strip()
            if clean_prog.endswith(" Number of Children"):
                base_prog = normalize_program_name(clean_prog[:-len(" Number of Children")])
                df_sheet.loc[today_date, program] = int(active_child_counts.get(base_prog, 0))
                continue

            if is_post_grad_tab:
                count = int(post_grad_counts_by_program.get(clean_prog, 0))
            else:
                count = int(program_counts.get(clean_prog, 0))

            df_sheet.loc[today_date, program] = count

            children_col = clean_prog + " Number of Children"
            if children_col in df_sheet.columns:
                base_prog = normalize_program_name(clean_prog)
                df_sheet.loc[today_date, children_col] = int(active_child_counts.get(base_prog, 0))

        df_sheet.index.name = 'Date'
        df_to_write = df_sheet.reset_index()
        write_tab(spreadsheet, sheet.title, df_to_write, ws_cache=util_ws_cache)
        preloaded_tabs[sheet.title] = df_to_write

    if df_mentorship is not None:
        try:
            COL_START     = "Start Date_2090"
            COL_MENTOR_DT = "Start Date for Mentoring_4365"
            COL_RECORD_ID = "Record Id_102"

            df_m = df_mentorship.copy()

            if COL_START in df_m.columns:
                df_m[COL_START] = pd.to_datetime(df_m[COL_START], errors="coerce")
            if COL_MENTOR_DT in df_m.columns:
                df_m[COL_MENTOR_DT] = pd.to_datetime(df_m[COL_MENTOR_DT], errors="coerce")

            COL_MENTOR = "Acquired Spiritual Mentor_5136"
            if COL_MENTOR in df_m.columns:
                df_m = df_m[df_m[COL_MENTOR].astype(str).str.strip() == "Yes"]

            COL_EXIT = "Exit Date_2100"
            if COL_EXIT in df_m.columns:
                df_m[COL_EXIT] = pd.to_datetime(df_m[COL_EXIT], errors="coerce")
                df_m = df_m[df_m[COL_EXIT].isna()]

            if COL_START in df_m.columns:
                today = pd.Timestamp.now()
                df_m = df_m[df_m[COL_START].notna() & ((today - df_m[COL_START]).dt.days > 60)]

            if COL_RECORD_ID in df_m.columns and COL_START in df_m.columns:
                df_m = df_m.sort_values(COL_START, ascending=False)
                if COL_MENTOR_DT in df_m.columns:
                    df_m = df_m.sort_values([COL_START, COL_MENTOR_DT], ascending=[False, False])
                df_m = df_m.drop_duplicates(subset=[COL_RECORD_ID], keep="first").reset_index(drop=True)

            prog_col_candidates = [c for c in df_m.columns if 'Program Enrolling' in str(c)]
            COL_PROG = prog_col_candidates[0] if prog_col_candidates else None

            if COL_PROG is None:
                raise ValueError("Program Enrolling column not found in Mentorship.xlsx")

            try:
                mentor_sheet = spreadsheet.worksheet("Mentorship")
                mentor_df = pd.DataFrame(mentor_sheet.get_all_records())
                if "Date" in mentor_df.columns:
                    mentor_df["Date"] = pd.to_datetime(mentor_df["Date"], errors="coerce", format="mixed")
                    mentor_df = mentor_df.set_index("Date")
                else:
                    mentor_df = pd.DataFrame()
            except gspread.exceptions.WorksheetNotFound:
                mentor_df = pd.DataFrame()

            if not mentor_df.empty:
                mentor_programs = [c for c in mentor_df.columns if c != "Total" and c in MENTOR_PROGRAMS]
            else:
                mentor_programs = sorted(MENTOR_PROGRAMS)

            df_m = df_m[df_m[COL_PROG].astype(str).str.strip().isin(MENTOR_PROGRAMS)]
            mentor_counts = df_m[COL_PROG].astype(str).str.strip().value_counts()

            new_row = {prog: int(mentor_counts.get(prog, 0)) for prog in mentor_programs}
            new_row["Total"] = int(sum(new_row.values()))

            today_str = today_date
            if mentor_df.empty:
                mentor_df = pd.DataFrame([new_row], index=pd.Index([today_str], name="Date"))
            else:
                mentor_df.index = pd.to_datetime(mentor_df.index, errors="coerce", format="mixed")
                mentor_df = mentor_df[mentor_df.index.notna()]
                mentor_df.index = mentor_df.index.strftime('%-m/%-d/%y')
                mentor_df.index.name = "Date"
                mentor_df.loc[today_str] = new_row

            df_mentor_write = mentor_df.reset_index()
            write_tab(spreadsheet, "Mentorship", df_mentor_write, ws_cache=util_ws_cache)
            preloaded_tabs["Mentorship"] = df_mentor_write
            print(f"✅ Mentorship tab updated: {new_row['Total']} clients")

        except Exception as e:
            print(f"⚠️  Error processing Mentorship tab: {e}")

    print(f"Successfully updated Google Sheet: {input_utilization_file}")
    print(f"Link: https://docs.google.com/spreadsheets/d/{utilization_file_id}")

    run_averages_processing(folder_id=output_folder_id, preloaded_tabs=preloaded_tabs)


def run_averages_processing(
    source_file = 'Clients in All Programs - Processed',
    output_file = 'Clients in All Programs Average',
    source_folder_name = None,
    folder_id = None,
    preloaded_tabs = None,
):
    drive_service, gc, _ = get_services()
    today_pt       = datetime.now(ZoneInfo("America/Los_Angeles"))
    active_quarter = constants.get_fiscal_quarter(today_pt)
    print(f"📅 Active Fiscal Quarter ({today_pt.strftime('%Y-%m-%d')}): {active_quarter}")

    if folder_id is None:
        folder_id = resolve_folder_id(drive_service, source_folder_name, "Source")
    source_folder_id = folder_id
    output_folder_id = folder_id

    src_ss = None
    if preloaded_tabs is None:
        src_file = find_file_id(drive_service, source_file, source_folder_id, "application/vnd.google-apps.spreadsheet")
        if not src_file:
            raise FileNotFoundError(f"Source sheet not found: {source_file}")
        src_ss = gc.open_by_key(src_file['id'])

    out_file = find_file_id(drive_service, output_file, output_folder_id, "application/vnd.google-apps.spreadsheet")
    if out_file:
        out_ss = gc.open_by_key(out_file['id'])
    else:
        file_metadata = {'name': output_file, 'mimeType': 'application/vnd.google-apps.spreadsheet'}
        if output_folder_id:
            file_metadata['parents'] = [output_folder_id]
        new_sheet = drive_service.files().create(body=file_metadata, supportsAllDrives=True).execute()
        out_ss = gc.open_by_key(new_sheet['id'])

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

    def get_week_start_date(date):
        fy = get_fy(date)
        fy_start = pd.Timestamp(f"{fy-1}-09-01")
        week_num = get_week_num(date)
        start_date = fy_start + pd.Timedelta(days=(week_num - 1) * 7)
        return start_date.strftime("%Y-%m-%d")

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

    def get_year(date):
        return get_fy_label(date)

    def get_fy_year(date):
        return get_fy_label(date)

    if preloaded_tabs is None:
        src_ws_cache = {ws.title: ws for ws in call_with_retry(lambda: src_ss.worksheets(), label="worksheets(averages_src)")}
    else:
        src_ws_cache = {title: None for title in preloaded_tabs}
    out_ws_cache = {ws.title: ws for ws in call_with_retry(lambda: out_ss.worksheets(), label="worksheets(averages_out)")}

    def read_tab(tab_name):
        if preloaded_tabs is not None:
            raw_df = preloaded_tabs.get(tab_name)
            if raw_df is None:
                print(f"⚠️  Tab '{tab_name}' not found in '{source_file}'.")
                return None
            df = raw_df.copy()
        else:
            ws = src_ws_cache.get(tab_name)
            if ws is None:
                print(f"⚠️  Tab '{tab_name}' not found in '{source_file}'.")
                return None
            try:
                records = call_with_retry(lambda ws=ws: ws.get_all_records(), label=f"get_all_records({tab_name})")
                df = pd.DataFrame(records)
            except Exception as e:
                print(f"⚠️  Could not read tab '{tab_name}': {e}")
                return None

        try:
            if df.empty or "Date" not in df.columns:
                return None
            df["Date"] = pd.to_datetime(df["Date"], errors="coerce", format="mixed")
            df = df.dropna(subset=["Date"])
            child_cols = [c for c in df.columns if str(c).endswith("Number of Children")]
            prog_cols = [c for c in df.columns if c != "Date" and not str(c).endswith("Number of Children") and str(c) != "Total"]
            if tab_name == "Mentorship":
                prog_cols = [c for c in prog_cols if c in MENTOR_PROGRAMS]
            return df, prog_cols, child_cols
        except Exception as e:
            print(f"⚠️  Could not parse tab '{tab_name}': {e}")
            return None

    def compute_averages(tab_tuples, period_fn, fy_period_fn=None, is_weekly=False, include_child_avg=False):
        rows = []
        for df, prog_cols, child_cols, tab_name in tab_tuples:
            if df.empty:
                continue
            df = df.copy()
            df["_period"] = df["Date"].apply(period_fn)
            df["_fy_period"] = df["Date"].apply(fy_period_fn) if fy_period_fn else df["Date"].apply(period_fn)
            df["_fy"] = df["Date"].apply(get_fy_label)
            if is_weekly:
                df["_week_date"] = df["Date"].apply(get_week_start_date)

            child_col_lookup = {
                normalize_program_name(str(c)[:-len(" Number of Children")]).lower(): c
                for c in child_cols
            }

            for period, grp in df.groupby("_period", sort=False):
                fy = grp["_fy"].iloc[0]
                fy_period = grp["_fy_period"].iloc[0]
                week_date = grp["_week_date"].iloc[0] if is_weekly else grp["Date"].min().strftime("%Y-%m-%d")

                for prog in prog_cols:
                    if prog not in grp.columns:
                        continue
                    vals = pd.to_numeric(grp[prog], errors="coerce").dropna()
                    avg = round(vals.mean(), 2) if not vals.empty else 0

                    cat = "Post Grad" if tab_name in ("Post Grad Program", "Program Interns") else PROGRAM_CATEGORY.get(prog, "Other")

                    row_dict = {
                        "FY": fy,
                        "Period": period,
                        "FY Period": fy_period,
                        "Date": week_date,
                        "Category": cat,
                        "Program": prog,
                        "Average": avg,
                    }

                    if include_child_avg:
                        matched_child_col = child_col_lookup.get(normalize_program_name(prog).lower())
                        if matched_child_col and matched_child_col in grp.columns:
                            c_vals = pd.to_numeric(grp[matched_child_col], errors="coerce").dropna()
                            child_avg = round(c_vals.mean(), 2) if not c_vals.empty else 0
                        else:
                            child_avg = 0
                        row_dict["Average (Child)"] = child_avg

                    rows.append(row_dict)
        return pd.DataFrame(rows)

    def write_averages(tab_name, df_avg, period_col_name, include_child_avg=False):
        df_out = df_avg.rename(columns={
            "Period": period_col_name,
            "FY Period": f"FY {period_col_name}"
        })

        cols = ["FY", period_col_name, f"FY {period_col_name}", "Date", "Category", "Program", "Average"]
        if include_child_avg:
            cols.append("Average (Child)")
        df_out = df_out[[c for c in cols if c in df_out.columns]]

        if tab_name in out_ws_cache:
            ws = out_ws_cache[tab_name]
            existing = pd.DataFrame(call_with_retry(lambda ws=ws: ws.get_all_records(), label=f"get_all_records({tab_name})"))

            if not existing.empty and "Date" in existing.columns and period_col_name in existing.columns:
                merge_key = ["FY", period_col_name, "Category", "Program"]
                existing = existing[~existing.set_index(merge_key).index.isin(df_out.set_index(merge_key).index)]
                df_out = pd.concat([existing, df_out], ignore_index=True)
            else:
                call_with_retry(lambda ws=ws: ws.clear(), label=f"clear({tab_name})")

        write_tab(out_ss, tab_name, df_out, ws_cache=out_ws_cache)
        print(f"✅ {tab_name} written")

    occ_tabs = ["Renew", "Men Turning Point", "Women Turning Point", "Forward", "Post Grad Program", "Other", "APH", "Elevate"]
    occ_tab_tuples = []
    for tab_name in occ_tabs:
        actual_tab = tab_name
        if actual_tab not in src_ws_cache and tab_name == "Post Grad Program" and "Program Interns" in src_ws_cache:
            actual_tab = "Program Interns"
        result = read_tab(actual_tab)
        if result:
            df_tab, prog_cols, child_cols = result
            occ_tab_tuples.append((df_tab, prog_cols, child_cols, actual_tab))

    if occ_tab_tuples:
        write_averages("Occupancy Weekly Avg",    compute_averages(occ_tab_tuples, get_week_label, get_fy_week_label, is_weekly=True, include_child_avg=True), "Week", include_child_avg=True)
        write_averages("Occupancy Monthly Avg",   compute_averages(occ_tab_tuples, get_month, get_fy_month, include_child_avg=True), "Month", include_child_avg=True)
        write_averages("Occupancy Quarterly Avg", compute_averages(occ_tab_tuples, get_quarter, get_fy_quarter, include_child_avg=True), "Quarter", include_child_avg=True)
        write_averages("Occupancy Yearly Avg",    compute_averages(occ_tab_tuples, get_year, get_fy_year, include_child_avg=True), "Year", include_child_avg=True)

    mentorship_result = read_tab("Mentorship")
    if mentorship_result:
        df_m, mentor_progs, mentor_child_cols = mentorship_result
        write_averages("Mentorship Weekly Avg",    compute_averages([(df_m, mentor_progs, mentor_child_cols, "Mentorship")], get_week_label, get_fy_week_label, is_weekly=True), "Week")
        write_averages("Mentorship Monthly Avg",   compute_averages([(df_m, mentor_progs, mentor_child_cols, "Mentorship")], get_month, get_fy_month), "Month")
        write_averages("Mentorship Quarterly Avg", compute_averages([(df_m, mentor_progs, mentor_child_cols, "Mentorship")], get_quarter, get_fy_quarter), "Quarter")
        write_averages("Mentorship Yearly Avg",    compute_averages([(df_m, mentor_progs, mentor_child_cols, "Mentorship")], get_year, get_fy_year), "Year")

    program_goals = {}
    try:
        program_goals = load_fy27_occupancy_goals(drive_service, gc, active_quarter)
        print(f"✅ Loaded FY27 {active_quarter} Occupancy Goals from Program Goals folder")
    except Exception as e:
        print(f"⚠️  Could not load FY27 Occupancy Goals: {e}")

    latest_occ_rows = []
    for df_tab, prog_cols, child_cols, tab_name in occ_tab_tuples:
        if df_tab.empty:
            continue
        latest_date = df_tab["Date"].max()
        latest_row = df_tab[df_tab["Date"] == latest_date].iloc[0]
        child_col_lookup = {
            normalize_program_name(str(c)[:-len(" Number of Children")]).lower(): c
            for c in child_cols
        }
        for prog in prog_cols:
            if prog in latest_row:
                cat = "Post Grad" if tab_name in ("Post Grad Program", "Program Interns") else PROGRAM_CATEGORY.get(prog, "Other")
                matched_child_col = child_col_lookup.get(normalize_program_name(prog).lower())
                child_count = pd.to_numeric(latest_row[matched_child_col], errors="coerce") if matched_child_col and matched_child_col in latest_row else 0
                latest_occ_rows.append({
                    "Date": latest_date.strftime("%-m/%-d/%y"),
                    "Category": cat,
                    "Program": prog,
                    "Count": pd.to_numeric(latest_row[prog], errors="coerce"),
                    "Latest Children Occupancy": 0 if pd.isna(child_count) else round(float(child_count), 2),
                })

    if latest_occ_rows:
        df_latest_occ = pd.DataFrame(latest_occ_rows)
        df_latest_occ["Count"] = df_latest_occ["Count"].fillna(0)

        df_latest_occ["FY Q Goal"] = df_latest_occ.apply(
            lambda r: program_goals.get(r["Program"], 0) if r["Category"] != "Post Grad" else 0, axis=1
        )

        df_latest_occ = df_latest_occ[["Date", "Category", "Program", "Count", "Latest Children Occupancy", "FY Q Goal"]]

        write_tab(out_ss, "Latest Occupancy", df_latest_occ, ws_cache=out_ws_cache)
        print("✅ Latest Occupancy tab written with Latest Children Occupancy and FY Q Goal columns")

    if mentorship_result:
        df_m2, mentor_progs2, _ = mentorship_result
        if not df_m2.empty:
            latest_date = df_m2["Date"].max()
            latest_row = df_m2[df_m2["Date"] == latest_date].iloc[0]
            latest_m_rows = []
            for prog in mentor_progs2:
                if prog in latest_row:
                    latest_m_rows.append({
                        "Date": latest_date.strftime("%-m/%-d/%y"),
                        "Program": prog,
                        "Count": pd.to_numeric(latest_row[prog], errors="coerce")
                    })
            if latest_m_rows:
                df_latest_m = pd.DataFrame(latest_m_rows)
                df_latest_m["Category"] = df_latest_m["Program"].map(PROGRAM_CATEGORY).fillna("Other")
                df_latest_m = df_latest_m[["Date", "Category", "Program", "Count"]]
                write_tab(out_ss, "Latest Mentorship", df_latest_m, ws_cache=out_ws_cache)
                print("✅ Latest Mentorship tab written")

    if "Sheet1" in out_ws_cache:
        try:
            out_ss.del_worksheet(out_ws_cache["Sheet1"])
        except Exception:
            pass

    print(f"✅ Averages done: {out_ss.url}")


if __name__ == "__main__":
    print("🚀 Starting Program Utilization Processing")
    run_utilization_processing()