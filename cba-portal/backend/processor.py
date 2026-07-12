from openpyxl import load_workbook

from risk import (
    build_risk_lookup,
    apply_risk_rule
)

from migration import (
    build_migration_lookup,
    apply_migration_rule
)

from excluded import (
    build_excluded_lookup,
    apply_excluded_rule
)

from status import (
    build_status_lookup,
    apply_status_rule
)

from formatter import apply_dashboard_formatting
from status_amount import build_status_amount_lookup
from risk_amount import build_risk_amount_lookup


def normalize(value):

    if value is None:
        return ""

    return (
        str(value)
        .strip()
        .replace(" ", "")
        .upper()
    )


def process_dashboard(
    dashboard_path,
    risk_path="",
    migration_path="",
    excluded_path="",
    status_path="",
    progress_callback=None,
    log_callback=None,
    cancel_check=None
):

    def log(message):
        if log_callback:
            log_callback(message)

    def progress(value, message=""):
        if progress_callback:
            progress_callback(value, message)

    ###########################################################
    # DASHBOARD
    ###########################################################

    log("Loading Dashboard workbook...")

    wb = load_workbook(dashboard_path)

    ws = wb.active

    total_rows = ws.max_row

    ###########################################################
    # LOOKUPS
    ###########################################################

    risk_lookup = (
        build_risk_lookup(risk_path)
        if risk_path
        else {}
    )

    migration_lookup = (
        build_migration_lookup(migration_path)
        if migration_path
        else {}
    )

    excluded_lookup = (
        build_excluded_lookup(excluded_path)
        if excluded_path
        else set()
    )

    status_lookup = (
        build_status_lookup(status_path)
        if status_path
        else set()
    )

    log(f"Risk Records Loaded : {len(risk_lookup)}")
    log(f"Migration Records Loaded : {len(migration_lookup)}")
    log(f"Excluded Records Loaded : {len(excluded_lookup)}")
    log(f"Status Records Loaded : {len(status_lookup)}")

    ###########################################################
    # COUNTERS
    ###########################################################

    risk_count = 0
    migration_completed_count = 0
    migration_progress_count = 0
    excluded_count = 0
    status_count = 0
    billed_count = 0

    ###########################################################
    # PROCESS
    ###########################################################

    for row in range(2, total_rows + 1):

        if cancel_check and cancel_check():

            log("Processing cancelled.")

            return wb

        dashboard_sp_ampid = normalize(
            ws.cell(row=row, column=1).value
        )

        #######################################################
        # DEFAULT
        #######################################################

        ws.cell(row=row, column=15).value = "WIP"
        ws.cell(row=row, column=16).value = ""

        #######################################################
        # STEP 1 RISK
        #######################################################

        risk_result = apply_risk_rule(
            dashboard_sp_ampid,
            risk_lookup
        )

        if risk_result:

            ws.cell(row=row, column=15).value = "Risk"

            ws.cell(row=row, column=16).value = (
                risk_result["remarks"]
            )

            risk_count += 1

            continue

        #######################################################
        # STEP 2 MIGRATION
        #######################################################

        migration_result = apply_migration_rule(
            dashboard_sp_ampid,
            migration_lookup
        )

        if migration_result:

            ws.cell(row=row, column=15).value = (
                migration_result["status"]
            )

            ws.cell(row=row, column=16).value = (
                migration_result["remarks"]
            )

            if (
                migration_result["status"]
                == "Migrated to CBA"
            ):
                migration_completed_count += 1
            else:
                migration_progress_count += 1

            continue

        #######################################################
        # STEP 3 EXCLUDED
        #######################################################

        excluded_result = apply_excluded_rule(
            dashboard_sp_ampid,
            excluded_lookup
        )

        if excluded_result:

            ws.cell(row=row, column=15).value = "Excluded"

            ws.cell(row=row, column=16).value = ""

            excluded_count += 1

            continue

        #######################################################
        # STEP 4 STATUS
        #######################################################

        status_result = apply_status_rule(
            dashboard_sp_ampid,
            status_lookup
        )

        if status_result:

            ws.cell(row=row, column=15).value = "WIP"

            ws.cell(row=row, column=16).value = (
                "IBR - In Progress"
            )

            status_count += 1

            continue

        #######################################################
        # STEP 5 BILLED
        #######################################################

        ws.cell(row=row, column=15).value = "Billed"

        ws.cell(row=row, column=16).value = "billed"

        billed_count += 1

        #######################################################
        # PROGRESS
        #######################################################

        progress(
            row / total_rows,
            f"Processing Row {row}"
        )

    ###########################################################
    # SUMMARY
    ###########################################################

    log("Processing Completed")

    log(f"Risk : {risk_count}")
    log(f"Migrated to CBA : {migration_completed_count}")
    log(f"Migration In-progress : {migration_progress_count}")
    log(f"Excluded : {excluded_count}")
    log(f"WIP : {status_count}")
    log(f"Billed : {billed_count}")

    progress(
        1.0,
        "Completed"
    )

    status_amount_lookup = build_status_amount_lookup(
        status_path
    )

    risk_amount_lookup = build_risk_amount_lookup(
        risk_path
    )

    apply_dashboard_formatting(
        ws,
        status_amount_lookup,
        risk_amount_lookup
    )

    return wb


