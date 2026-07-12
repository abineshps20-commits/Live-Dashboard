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


def build_excluded_lookup(excluded_path):
    """
    Excel 4

    Column A = SP AMPID
    """

    if not excluded_path:
        return set()

    wb = load_workbook(
        excluded_path,
        data_only=True
    )

    ws = wb.active

    lookup = set()

    for row in range(2, ws.max_row + 1):

        sp_ampid = normalize(
            ws.cell(row=row, column=1).value
        )

        if sp_ampid:
            lookup.add(sp_ampid)

    return lookup


def apply_excluded_rule(
    dashboard_sp_ampid,
    excluded_lookup
):

    key = normalize(
        dashboard_sp_ampid
    )

    if key in excluded_lookup:

        return {
            "matched": True,
            "status": "Excluded",
            "remarks": ""
        }

    return None