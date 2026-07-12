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


def build_status_lookup(status_path):
    """
    Excel 5

    Column D = SP AMPID
    """

    if not status_path:
        return set()

    wb = load_workbook(
        status_path,
        data_only=True
    )

    ws = wb.active

    lookup = set()

    for row in range(2, ws.max_row + 1):

        sp_ampid = normalize(
            ws.cell(row=row, column=4).value
        )

        if sp_ampid:
            lookup.add(sp_ampid)

    return lookup


def apply_status_rule(
    dashboard_sp_ampid,
    status_lookup
):

    key = normalize(
        dashboard_sp_ampid
    )

    if key in status_lookup:

        return {
            "matched": True,
            "status": "WIP",
            "remarks": "IBR - In Progress"
        }

    return None