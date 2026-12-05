"""Generate the referenced whole-number validation source with openpyxl."""
from pathlib import Path
import sys

from openpyxl import Workbook
from openpyxl.worksheet.datavalidation import DataValidation


output = Path(sys.argv[1])
if output.exists():
    raise FileExistsError(output)
book = Workbook()
sheet = book.active
sheet.title = "Inventory"
for address, value in {
    "H1": 8, "J1": 8, "A2": 7, "A3": 4, "C2": 5, "C3": 4,
    "H2": 2, "I2": 8, "H3": 1, "I3": 5, "D2": 4, "D3": 3,
    "E2": 0, "E3": 5, "A6": 3.5, "B6": 3, "C6": 3, "D6": 3, "H5": "=8",
}.items():
    sheet[address] = value
for target, operator, first, second, alert in [
    ("A2:A3 C2:C3", "lessThanOrEqual", "$H$1", None, "stop"),
    ("D2:D3", "between", "$H2", "$I2", "warning"),
    ("E2:E3", "between", "-2", "J$1", "stop"),
    ("A6", "lessThanOrEqual", "$H$1", None, "stop"),
    ("B6", "between", "1.25", "$H$1", "stop"),
    ("C6", "lessThanOrEqual", "$H$1+1", None, "stop"),
    ("D6", "lessThanOrEqual", "$H$5", None, "stop"),
]:
    rule = DataValidation(
        type="whole", operator=operator, formula1=first, formula2=second,
        allow_blank=False, showErrorMessage=True, errorStyle=alert,
    )
    for area in target.split():
        rule.add(area)
    sheet.add_data_validation(rule)
book.save(output)
