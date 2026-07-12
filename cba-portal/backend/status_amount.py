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


def build_status_amount_lookup(path):

    lookup = {}

    if not path:
        return lookup

    wb = load_workbook(
        path,
        data_only=True
    )

    ws = wb.active

    for row in range(2, ws.max_row + 1):

        key = normalize(
            ws.cell(row=row, column=4).value
        )

        amount = ws.cell(
            row=row,
            column=21
        ).value

        try:

            amount = float(amount)

        except:

            amount = 0

        lookup[key] = (
            lookup.get(key, 0)
            + amount
        )

    return lookup