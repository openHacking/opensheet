"""Generate referenced date validation in a selected XLSX date system."""
from datetime import datetime
from pathlib import Path
import sys

from openpyxl import Workbook
from openpyxl.utils.datetime import CALENDAR_MAC_1904, CALENDAR_WINDOWS_1900
from openpyxl.worksheet.datavalidation import DataValidation


system, destination = sys.argv[1:]
output = Path(destination)
if output.exists():
    raise FileExistsError(output)
book = Workbook()
book.epoch = {"1900": CALENDAR_WINDOWS_1900, "1904": CALENDAR_MAC_1904}[system]
sheet = book.active
sheet.title = "Schedule"
for address, month, day, hour in [
    ("I1", 2, 29, 18), ("J1", 3, 2, 0),
    ("A2", 2, 29, 12), ("A3", 2, 26, 0), ("C2", 2, 27, 0), ("C3", 2, 28, 0),
    ("H2", 2, 25, 0), ("I2", 3, 1, 0), ("H3", 2, 26, 0), ("I3", 2, 29, 18),
    ("D2", 2, 28, 0), ("D3", 2, 29, 18), ("E2", 2, 29, 0), ("E3", 3, 1, 0),
    ("B6", 2, 28, 0), ("C6", 2, 28, 0), ("D6", 2, 28, 0),
    ("E6", 2, 29, 18), ("H8", 3, 1, 0), ("I8", 2, 29, 18),
]:
    sheet[address] = datetime(2024, month, day, hour)
    sheet[address].number_format = "yyyy-mm-dd hh:mm"
sheet["A6"] = -1
sheet["H5"] = "=DATE(2024,2,29)"
sheet["H5"].number_format = "yyyy-mm-dd"
for target, operator, first, second, alert in [
    ("A2:A3 C2:C3", "lessThanOrEqual", "$I$1", None, "stop"),
    ("D2:D3", "between", "$H2", "$I2", "warning"),
    ("E2:E3", "between", "DATE(2024,2,29)", "J$1", "stop"),
    ("A6", "lessThanOrEqual", "$I$1", None, "stop"),
    ("B6", "between", "-1", "$I$1", "stop"),
    ("C6", "lessThanOrEqual", "$I$1+1", None, "stop"),
    ("D6", "lessThanOrEqual", "$H$5", None, "stop"),
    ("E6", "between", "$H$8", "$I$8", "stop"),
]:
    rule = DataValidation(
        type="date", operator=operator, formula1=first, formula2=second,
        allow_blank=False, showErrorMessage=True, errorStyle=alert,
    )
    for area in target.split():
        rule.add(area)
    sheet.add_data_validation(rule)
book.save(output)
