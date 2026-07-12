from openpyxl import load_workbook


def normalize(value):
    """
    Examples:

    Billing Issue -> BILLINGISSUE
    billingissue -> BILLINGISSUE
    845744545 PDLJS353K -> 845744545PDLJS353K
    """

    if value is None:
        return ""

    return (
        str(value)
        .strip()
        .replace(" ", "")
        .upper()
    )


def build_risk_lookup(risk_path):
    """
    Excel 2 (Risk)

    Key:
        Column F = SP AMPID

    Data:
        Column A = Billing Issue / Invoiced
        Column AD = Remarks

    Returns:
        {
            SPAMPID:
            {
                "type": "...",
                "remarks": "..."
            }
        }
    """

    if not risk_path:
        return {}

    wb = load_workbook(
        risk_path,
        data_only=True
    )

    ws = wb.active

    lookup = {}

    for row in range(2, ws.max_row + 1):

        sp_ampid = normalize(
            ws.cell(row=row, column=6).value
        )

        if not sp_ampid:
            continue

        lookup[sp_ampid] = {
            "type": ws.cell(row=row, column=1).value,
            "remarks": ws.cell(row=row, column=30).value
        }

    return lookup


def apply_risk_rule(
    dashboard_sp_ampid,
    risk_lookup
):
    """
    Step 1 - Risk

    Returns:

    {
        "matched": True/False,
        "status": "Risk",
        "remarks": value_from_AD
    }

    OR

    None
    """

    key = normalize(
        dashboard_sp_ampid
    )

    if key not in risk_lookup:
        return None

    risk_type = normalize(
        risk_lookup[key]["type"]
    )

    if risk_type == "BILLINGISSUE":

        return {
            "matched": True,
            "status": "Risk",
            "remarks": risk_lookup[key]["remarks"]
        }

    return None

