"""Generate the referenced time-of-day validation source with openpyxl."""
from pathlib import Path
import sys

from openpyxl import Workbook
from openpyxl.worksheet.datavalidation import DataValidation


output = Path(sys.argv[1])
if output.exists():
    raise FileExistsError(output)
book = Workbook()
sheet = book.active
sheet.title = "Schedule"
for address, value in {
    "H1": 0.25, "I1": 0.75, "J1": 0.75,
    "A2": 0.625, "A3": 0.5, "C2": 0.5, "C3": 0.25,
    "H2": 0.25, "I2": 0.75, "H3": 0.25, "I3": 0.75, "D2": 0.5, "D3": 0.75,
    "E2": 0.5, "E3": 0.625, "A6": 1.25, "B6": 0.5, "C6": 0.5,
    "D6": 0.5, "E6": 0.75, "H5": "=0.75", "H8": 0.875, "I8": 0.75,
}.items():
    sheet[address] = value
    sheet[address].number_format = "[h]:mm" if address == "A6" else "hh:mm"
for target, operator, first, second, alert in [
    ("A2:A3 C2:C3", "lessThanOrEqual", "$I$1", None, "stop"),
    ("D2:D3", "between", "$H2", "$I2", "warning"),
    ("E2:E3", "between", "TIME(8,0,0)", "J$1", "stop"),
    ("A6", "lessThanOrEqual", "$I$1", None, "stop"),
    ("B6", "between", "-0.25", "$I$1", "stop"),
    ("C6", "lessThanOrEqual", "$I$1+0.125", None, "stop"),
    ("D6", "lessThanOrEqual", "$H$5", None, "stop"),
    ("E6", "between", "$H$8", "$I$8", "stop"),
]:
    rule = DataValidation(
        type="time", operator=operator, formula1=first, formula2=second,
        allow_blank=False, showErrorMessage=True, errorStyle=alert,
    )
    for area in target.split():
        rule.add(area)
    sheet.add_data_validation(rule)
book.save(output)
