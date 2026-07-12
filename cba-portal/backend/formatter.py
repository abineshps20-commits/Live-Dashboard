from openpyxl.styles import (
    Font,
    PatternFill,
    Alignment,
    Border,
    Side
)

from openpyxl.utils import get_column_letter


def apply_dashboard_formatting(
    ws,
    status_amount_lookup,
    risk_amount_lookup
):

    ########################################################
    # Headers
    ########################################################

    ws["Q1"] = "Base in USD"
    ws["R1"] = "Risk Amount"

    ########################################################
    # Header Style
    ########################################################

    header_fill = PatternFill(
        fill_type="solid",
        start_color="D9EAF7",
        end_color="D9EAF7"
    )

    header_font = Font(
        name="Calibri",
        size=11,
        bold=True
    )

    header_alignment = Alignment(
        horizontal="center",
        vertical="center"
    )

    thin = Side(
        border_style="thin",
        color="D0D0D0"
    )

    for cell in ws[1]:

        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = header_alignment

        cell.border = Border(
            left=thin,
            right=thin,
            top=thin,
            bottom=thin
        )

    ########################################################
    # Body Style
    ########################################################

    body_font = Font(
        name="Calibri",
        size=11
    )

    body_alignment = Alignment(
        vertical="center"
    )

    max_row = ws.max_row

    for row in range(2, max_row + 1):

        unique_id = ws.cell(
            row=row,
            column=1
        ).value

        key = ""

        if unique_id is not None:

            key = (
                str(unique_id)
                .strip()
                .replace(" ", "")
                .upper()
            )

        ####################################################
        # Column Q
        ####################################################

        ws.cell(
            row=row,
            column=17
        ).value = status_amount_lookup.get(
            key,
            0
        )

        ####################################################
        # Column R
        ####################################################

        ws.cell(
            row=row,
            column=18
        ).value = risk_amount_lookup.get(
            key,
            0
        )

        ####################################################
        # Body Style
        ####################################################

        ws.row_dimensions[row].height = 20

        for col in range(1, 19):

            cell = ws.cell(
                row=row,
                column=col
            )

            cell.font = body_font
            cell.alignment = body_alignment

    ########################################################
    # Column Widths
    ########################################################

    for col in range(1, 19):

        letter = get_column_letter(col)

        max_length = 0

        for cell in ws[letter]:

            try:

                if cell.value:

                    max_length = max(
                        max_length,
                        len(str(cell.value))
                    )

            except:
                pass

        ws.column_dimensions[
            letter
        ].width = min(
            max(max_length + 3, 15),
            60
        )