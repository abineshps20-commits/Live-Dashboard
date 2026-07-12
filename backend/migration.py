from openpyxl import load_workbook


def normalize(value):

    if value is None:
        return ""

    return (
        str(value)
        .strip()
        .replace(" ", "")
        .upper()
    )


def build_migration_lookup(migration_path):
    """
    Excel 3

    E = SP AMPID
    G = Migration Status
    """

    if not migration_path:
        return {}

    wb = load_workbook(
        migration_path,
        data_only=True
    )

    ws = wb.active

    lookup = {}

    for row in range(2, ws.max_row + 1):

        sp_ampid = normalize(
            ws.cell(row=row, column=5).value
        )

        if not sp_ampid:
            continue

        migration_status = ws.cell(
            row=row,
            column=7
        ).value

        lookup[sp_ampid] = migration_status

    return lookup


def apply_migration_rule(
    dashboard_sp_ampid,
    migration_lookup
):
    """
    Returns:

    {
        "matched": True,
        "status": "...",
        "remarks": "..."
    }

    or None
    """

    key = normalize(
        dashboard_sp_ampid
    )

    if key not in migration_lookup:
        return None

    migration_status = migration_lookup[key]

    migration_status_text = (
        str(migration_status).strip()
        if migration_status is not None
        else ""
    )

    if normalize(migration_status_text) == "COMPLETED":

        return {
            "matched": True,
            "status": "Migrated to CBA",
            "remarks": "Migration, Completed"
        }

    return {
        "matched": True,
        "status": "Migration In-progress",
        "remarks": f"Migration, {migration_status_text}"
    }