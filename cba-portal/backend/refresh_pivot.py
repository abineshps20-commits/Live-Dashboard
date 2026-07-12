import win32com.client as win32
import time


def refresh_excel_pivots(file_path):

    excel = win32.DispatchEx("Excel.Application")

    excel.Visible = False
    excel.DisplayAlerts = False

    try:

        wb = excel.Workbooks.Open(file_path)

        wb.RefreshAll()

        excel.CalculateUntilAsyncQueriesDone()

        time.sleep(5)

        wb.Save()

        wb.Close()

    finally:

        excel.Quit()