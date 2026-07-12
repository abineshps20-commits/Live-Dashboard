from openpyxl import load_workbook
import os


def save_final_dashboard(
        template_path,
        output_path,
        dashboard_data
):

    wb = load_workbook(template_path)

    ws = wb["Dashboard"]

    # clear old dashboard rows
    if ws.max_row > 1:
        ws.delete_rows(2, ws.max_row)

    # write new dashboard data
    for row_data in dashboard_data:

        ws.append(row_data)

    wb.save(output_path)

    return output_path