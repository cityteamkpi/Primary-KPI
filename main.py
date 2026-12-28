# --- Standard Library Imports ---
import argparse
import sys
import traceback

# --- Third-Party Imports ---
import functions_framework

# --- Local Shared Cache Helpers ---
from auth_utils import get_services, reset_services_cache
import constants
from drive_utils import reset_drive_cache


def _init_request_context():
    """Resets request-scoped caches and initializes shared GCP clients once per run."""
    reset_services_cache()
    constants.reset_constants_cache()
    reset_drive_cache()
    get_services()

# ==========================================
# Input and Output Folder Names
# ==========================================

#Folders
input_folder = "Apricot Report Incoming"
output_folder = "Quarterly KPI Processed Data"

# ==========================================
# File configuration is managed within specific processors
# ==========================================


# ==========================================
# Google Cloud Function Handler
# ==========================================

@functions_framework.http
def run_my_script(request):
    """
    HTTP Cloud Function entry point.
    """
    # 1. Extract task: Check JSON body first, then fallback to URL query parameters
    request_json = request.get_json(silent=True) or {}
    task = request_json.get("task") or request.args.get("task", "all")

    print(f"Executing request - Task: {task}, Payload: {request_json}, QueryArgs: {dict(request.args)}")

    print(f"Starting task '{task}'")

    try:
        _init_request_context()
        results = []

        if task in ["renew", "all"]:
            from renew_programs_processor import run_renew_processing
            print("Running Renew Programs Processor...")
            run_renew_processing(
                input_folder_name=input_folder,
                output_folder_name=output_folder
            )
            results.append("Renew Programs Processing Complete.")

        if task in ["alum", "all"]:
            from alum_processor import run_alum_processing
            print("Running Alumni Processor...")
            msg = run_alum_processing(
                input_folder_name=input_folder,
                output_folder_name=output_folder
            )
            results.append(msg)

        if task in ["util", "all"]:
            from program_utilization_processor import run_utilization_processing
            print("Running Program Utilization Processor...")
            run_utilization_processing(
                input_folder_name=input_folder,
                output_folder_name=output_folder
            )
            results.append("Program Utilization Processing Complete.")

        if task in ["impact", "all"]:
            from kpi_impact_processor import run_kpi_impact_processing
            print("Running KPI Impact Processor...")
            run_kpi_impact_processing(
                input_folder_name=input_folder,
                output_folder_name=output_folder
            )
            results.append("KPI Impact Processing Complete.")

        if task in ["tp", "all"]:
            from turning_point_processor import run_turning_point_processing
            print("Running Turning Point Processor...")
            run_turning_point_processing(
                input_folder_name=input_folder,
                output_folder_name=output_folder
            )
            results.append("Turning Point Processing Complete.")

        if task in ["atwork", "all"]:
            from atwork_processor import run_atwork_processing
            print("Running @Work Processor...")
            run_atwork_processing(
                input_folder_name=input_folder,
                output_folder_name=output_folder
            )
            results.append("@Work Processing Complete.")

        if task in ["marketing", "all"]:
            from marketing_processor import run_marketing_processor
            print("Running Marketing Processor...")
            run_marketing_processor()
            results.append("Marketing Processing Complete.")

        if task in ["ops", "all"]:
            from ops_processor import run_ops_processing
            print("Running Ops Processor...")
            run_ops_processing(
                input_folder_name=input_folder
            )
            results.append("Ops Processing Complete.")

        if task in ["attendance", "all"]:
            from attendance_processor import run_attendance_processing
            print("Running Attendance Processor...")
            run_attendance_processing()
            results.append("Attendance Processing Complete.")

        final_msg = " | ".join(results)
        print(f"Success: {final_msg}")
        return final_msg, 200
    except ValueError as e:
        print(f"Configuration Error: {str(e)}")
        return f"Bad Configuration: {str(e)}", 400
    except FileNotFoundError as e:
        print(f"Resource Error: {str(e)}")
        return f"File Not Found: {str(e)}", 404
    except Exception as e:
        print(f"Error during processing: {str(e)}")
        return f"Processing Error: {str(e)}", 500

# ==========================================
# Local Command-Line Interface (CLI)
# ==========================================

if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Local runner for KPI processors")
    parser.add_argument("--task", choices=["renew", "alum", "util", "impact", "tp", "atwork", "marketing", "ops", "attendance", "all"], default="all", help="Task to run")

    args = parser.parse_args()

    try:
        _init_request_context()
        if args.task in ["renew", "all"]:
            from renew_programs_processor import run_renew_processing
            print("Running Renew Programs Processor...")
            run_renew_processing(
                input_folder_name=input_folder,
                output_folder_name=output_folder
            )

        if args.task in ["alum", "all"]:
            from alum_processor import run_alum_processing
            print(f"Running Alumni Processor ...")
            run_alum_processing(
                input_folder_name=input_folder,
                output_folder_name=output_folder
            )

        if args.task in ["util", "all"]:
            from program_utilization_processor import run_utilization_processing
            print("Running Program Utilization Processor...")
            run_utilization_processing(
                input_folder_name=input_folder,
                output_folder_name=output_folder
            )

        if args.task in ["impact", "all"]:
            from kpi_impact_processor import run_kpi_impact_processing
            print("Running KPI Impact Processor...")
            run_kpi_impact_processing(
                input_folder_name=input_folder,
                output_folder_name=output_folder
            )

        if args.task in ["tp", "all"]:
            from turning_point_processor import run_turning_point_processing
            print("Running Turning Point Processor...")
            run_turning_point_processing(
                input_folder_name=input_folder,
                output_folder_name=output_folder
            )

        if args.task in ["atwork", "all"]:
            from atwork_processor import run_atwork_processing
            print("Running @Work Processor...")
            run_atwork_processing(
                input_folder_name=input_folder,
                output_folder_name=output_folder
            )

        if args.task in ["marketing", "all"]:
            from marketing_processor import run_marketing_processor
            print("Running Marketing Processor...")
            run_marketing_processor()

        if args.task in ["ops", "all"]:
            from ops_processor import run_ops_processing
            print("Running Ops Processor...")
            run_ops_processing(
                input_folder_name=input_folder
            )

        if args.task in ["attendance", "all"]:
            from attendance_processor import run_attendance_processing
            print("Running Attendance Processor...")
            run_attendance_processing()
    except Exception as e:
        print(f"Error during CLI execution: {e}")
        traceback.print_exc()
        sys.exit(1)